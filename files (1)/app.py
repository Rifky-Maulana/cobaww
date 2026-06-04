"""
Sticker generator GUI for BNM warehouse.

Workflow:
1. Open an Excel finished-goods file.
2. App detects packing list groups (one per FGR No).
3. Each row in the table has a 'Cetak Stiker' button.
4. 'Cetak Semua' button generates one PDF with all stickers.
5. PDFs are saved next to the Excel file in a 'stickers_output' folder
   and opened automatically in the default viewer.
"""

import json
import os
import glob
import json
import subprocess
import sys
import tempfile
import traceback
import time
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from excel_reader import read_excel
from sticker_generator import (
    generate_pdf,
    generate_single,
    generate_calibration_pdf,
)


APP_TITLE = "BNM Sticker Generator"
CONFIG_FILENAME = "config.json"
SETTINGS_FILENAME = "settings.json"


def _app_dir():
    """Folder where this script (or bundled exe) lives."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def _settings_path():
    return os.path.join(_app_dir(), SETTINGS_FILENAME)


def load_settings():
    """Load user settings (e.g. save_output toggle). Returns a dict."""
    try:
        with open(_settings_path(), "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_settings(data):
    """Persist user settings to disk."""
    try:
        with open(_settings_path(), "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2)
    except Exception:
        pass


def open_file_native(path):
    """Open a file with the OS default application."""
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.run(["open", path], check=False)
        else:
            subprocess.run(["xdg-open", path], check=False)
    except Exception as e:
        messagebox.showwarning("Tidak bisa membuka file", f"File tersimpan di:\n{path}\n\nError: {e}")


class StickerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1100x600")
        self.minsize(900, 500)

        self.excel_path = None
        self.groups = []
        self.config_path = os.path.join(_app_dir(), CONFIG_FILENAME)

        # Whether to keep PDF files permanently (True) or use a temp folder
        # that gets auto-cleaned (False). Loaded from saved settings, default True.
        self._settings = load_settings()
        self.save_output = tk.BooleanVar(value=self._settings.get("save_output", True))
        # Save the setting to disk whenever it changes
        self.save_output.trace_add("write", self._on_save_output_changed)

        # Clean up leftover temp stickers from previous sessions
        self._cleanup_temp_stickers()

        self._build_ui()

    # ---------- UI ----------
    def _build_ui(self):
        # Top toolbar
        toolbar = ttk.Frame(self, padding=(10, 10, 10, 5))
        toolbar.pack(side=tk.TOP, fill=tk.X)

        ttk.Button(toolbar, text="📂 Buka File Excel", command=self.on_open_excel).pack(side=tk.LEFT)
        self.file_label = ttk.Label(toolbar, text="Belum ada file dimuat", foreground="#666")
        self.file_label.pack(side=tk.LEFT, padx=15)

        # Right side toolbar buttons
        ttk.Button(toolbar, text="🎯 Kalibrasi Posisi", command=self.on_calibration).pack(side=tk.RIGHT)
        ttk.Button(toolbar, text="🖨️ Cetak Semua",
                   command=self.on_print_all).pack(side=tk.RIGHT, padx=(0, 8))
        ttk.Checkbutton(toolbar, text="💾 Simpan file PDF",
                        variable=self.save_output).pack(side=tk.RIGHT, padx=(0, 12))

        # Column headers row
        header_frame = ttk.Frame(self, padding=(10, 5, 10, 0))
        header_frame.pack(side=tk.TOP, fill=tk.X)

        self._cols = [
            ("FGR No.",          90),
            ("Customer",         210),
            ("Item Description", 270),
            ("NOC",              60),
            ("Net (Kg)",         80),
            ("Gross (Kg)",       80),
            ("U/M",              60),
            ("Aksi",             120),
        ]
        for i, (name, w) in enumerate(self._cols):
            lbl = ttk.Label(header_frame, text=name, font=("Segoe UI", 9, "bold"),
                            background="#2c3e50", foreground="white", anchor="center",
                            padding=(4, 6))
            lbl.grid(row=0, column=i, sticky="nsew", padx=1)
            header_frame.grid_columnconfigure(i, minsize=w)

        # Scrollable rows area
        body_outer = ttk.Frame(self)
        body_outer.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=(0, 5))

        self.canvas = tk.Canvas(body_outer, highlightthickness=0, background="white")
        self.scrollbar = ttk.Scrollbar(body_outer, orient=tk.VERTICAL, command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.rows_frame = ttk.Frame(self.canvas)
        self._rows_window = self.canvas.create_window((0, 0), window=self.rows_frame, anchor="nw")

        # Resize handling
        self.rows_frame.bind("<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>",
            lambda e: self.canvas.itemconfigure(self._rows_window, width=e.width))

        # Mouse wheel scrolling (Windows)
        self.canvas.bind_all("<MouseWheel>",
            lambda e: self.canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))

        # Status bar
        self.status = tk.StringVar(value="Siap. Buka file Excel untuk memulai.")
        status_bar = ttk.Label(self, textvariable=self.status, relief=tk.SUNKEN, anchor="w",
                               padding=(10, 4))
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def _clear_rows(self):
        for w in self.rows_frame.winfo_children():
            w.destroy()

    def _render_rows(self):
        self._clear_rows()

        if not self.groups:
            empty = ttk.Label(self.rows_frame,
                              text="Tidak ada packing list terdeteksi dalam file ini.",
                              foreground="#888", padding=20)
            empty.pack()
            return

        widths = [w for _, w in self._cols]

        for i, g in enumerate(self.groups):
            bg = "#f7f9fb" if i % 2 == 0 else "#ffffff"
            row = tk.Frame(self.rows_frame, background=bg)
            row.pack(fill=tk.X)

            cells = [
                g.get("fgr_no", ""),
                g.get("cust_name", ""),
                g.get("item_description", ""),
                str(g.get("noc", "") or ""),
                str(g.get("net_weight", "") or ""),
                str(g.get("gross_weight", "") or ""),
                g.get("um", ""),
            ]

            for col, val in enumerate(cells):
                lbl = tk.Label(row, text=val, background=bg, anchor="w",
                               padx=6, pady=6, wraplength=widths[col] - 12, justify="left")
                lbl.grid(row=0, column=col, sticky="nsew")
                row.grid_columnconfigure(col, minsize=widths[col])

            # Action button
            btn = ttk.Button(row, text="🖨️ Cetak Stiker",
                             command=lambda group=g: self.on_print_single(group))
            btn.grid(row=0, column=len(cells), padx=6, pady=4)
            row.grid_columnconfigure(len(cells), minsize=widths[-1])

    # ---------- Actions ----------
    def on_open_excel(self):
        path = filedialog.askopenfilename(
            title="Pilih file Excel",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")]
        )
        if not path:
            return
        try:
            self.status.set("Memuat data…")
            self.update_idletasks()
            self.groups = read_excel(path)
            self.excel_path = path
            self.file_label.config(
                text=f"📄 {os.path.basename(path)}   —   {len(self.groups)} packing list terdeteksi",
                foreground="#000"
            )
            self._render_rows()
            self.status.set(f"Berhasil memuat {len(self.groups)} packing list.")
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("Gagal membaca Excel", f"{e}")
            self.status.set("Gagal membaca file.")

    def _on_save_output_changed(self, *args):
        """Persist the save_output toggle whenever the user changes it."""
        self._settings["save_output"] = self.save_output.get()
        save_settings(self._settings)

    def _temp_folder(self):
        """Temp folder for non-saved PDFs (auto-cleaned)."""
        out = os.path.join(tempfile.gettempdir(), "bnm_sticker_temp")
        os.makedirs(out, exist_ok=True)
        return out

    def _cleanup_temp_stickers(self, max_age_hours=6):
        """Delete temp sticker PDFs older than max_age_hours from previous runs."""
        try:
            temp_dir = os.path.join(tempfile.gettempdir(), "bnm_sticker_temp")
            if not os.path.isdir(temp_dir):
                return
            cutoff = time.time() - (max_age_hours * 3600)
            for f in glob.glob(os.path.join(temp_dir, "*.pdf")):
                try:
                    if os.path.getmtime(f) < cutoff:
                        os.remove(f)
                except OSError:
                    pass
        except Exception:
            pass

    def _output_folder(self):
        """Return the folder to write PDFs to, based on the save toggle."""
        if not self.save_output.get():
            return self._temp_folder()
        if self.excel_path:
            base = os.path.dirname(self.excel_path)
        else:
            base = _app_dir()
        out = os.path.join(base, "stickers_output")
        os.makedirs(out, exist_ok=True)
        return out

    def on_print_single(self, group):
        try:
            out_dir = self._output_folder()
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            fname = f"sticker_{group['fgr_no']}_{ts}.pdf"
            out_path = os.path.join(out_dir, fname)
            generate_single(group, out_path, self.config_path)
            if self.save_output.get():
                self.status.set(f"PDF tersimpan: {out_path}")
            else:
                self.status.set("PDF dibuka untuk dicetak (tidak disimpan permanen).")
            open_file_native(out_path)
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("Gagal generate PDF", f"{e}")

    def on_print_all(self):
        if not self.groups:
            messagebox.showinfo("Tidak ada data", "Buka file Excel dulu sebelum mencetak.")
            return
        try:
            out_dir = self._output_folder()
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            fname = f"all_stickers_{ts}.pdf"
            out_path = os.path.join(out_dir, fname)
            generate_pdf(self.groups, out_path, self.config_path)
            if self.save_output.get():
                self.status.set(f"PDF tersimpan: {out_path}  ({len(self.groups)} halaman)")
            else:
                self.status.set(f"PDF dibuka untuk dicetak ({len(self.groups)} halaman, tidak disimpan permanen).")
            open_file_native(out_path)
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("Gagal generate PDF", f"{e}")

    def on_calibration(self):
        """Generate a calibration sheet that shows field positions for alignment."""
        try:
            out_dir = self._output_folder()
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            fname = f"calibration_{ts}.pdf"
            out_path = os.path.join(out_dir, fname)
            generate_calibration_pdf(out_path, self.config_path)
            messagebox.showinfo(
                "Kalibrasi",
                "PDF kalibrasi dibuat.\n\n"
                "Print PDF ini ke kertas template, lalu cek apakah setiap teks pas "
                "di dalam kotaknya. Jika geser, edit angka di file 'config.json' "
                "(kolom x_mm / y_mm) lalu ulangi.\n\n"
                f"File: {out_path}"
            )
            open_file_native(out_path)
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("Gagal generate kalibrasi", f"{e}")


def main():
    app = StickerApp()
    # Use a nicer theme on Windows if available
    try:
        style = ttk.Style(app)
        if "vista" in style.theme_names():
            style.theme_use("vista")
        elif "clam" in style.theme_names():
            style.theme_use("clam")
    except Exception:
        pass
    app.mainloop()


if __name__ == "__main__":
    main()
