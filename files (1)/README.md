# BNM Sticker Generator

Aplikasi desktop untuk menggenerate stiker keberangkatan finished goods PT. Bina Niaga Multiusaha secara otomatis dari data Excel.

## Cara Pakai

### 1. Install (sekali saja)

1. Install Python 3.10 atau lebih baru dari https://www.python.org/downloads/
   ⚠️ **Penting:** centang **"Add Python to PATH"** saat instalasi.
2. Double-click `run.bat` — script akan otomatis install library yang dibutuhkan (`openpyxl`, `reportlab`) lalu menjalankan aplikasi.

### 2. Menjalankan aplikasi

- Double-click `run.bat`, atau jalankan `python app.py` dari command prompt.

### 3. Workflow

1. Klik **"📂 Buka File Excel"** → pilih file finished goods (`.xlsx`).
2. Aplikasi otomatis mendeteksi setiap packing list (grup yang diakhiri baris **Sub Total FGR**).
3. Setiap packing list muncul satu baris di tabel, lengkap dengan tombol **"🖨️ Cetak Stiker"**.
4. Klik tombol untuk generate PDF stiker dari packing list tersebut, atau klik **"🖨️ Cetak Semua"** di atas untuk generate semuanya jadi satu PDF multi-halaman.
5. PDF langsung terbuka di aplikasi PDF default — masukkan kertas template ke printer dan print dengan setting **"Actual Size"** (bukan "Fit to Page").
6. File PDF tersimpan di folder `stickers_output/` yang dibuat di samping file Excel.

## Aturan Field di Stiker

| Field            | Sumber Data |
|------------------|-------------|
| Commodity        | `CRSS Strip in Coil ` + isi kolom E (Item Description) tanpa awalan "CRSS" |
| Grade (kanan)    | Kolom I (Grade) + Kolom J (Temper) |
| Cust Code        | Kolom S (Cust. Name) — wrap otomatis ke 2 baris jika panjang |
| Coil No          | Kolom C dari baris **paling atas** (suffix `|1`) dalam grup |
| Size             | Otomatis berdasarkan kolom Q di baris Sub Total:<br>• Q = "Coil" → `[Thickness] x [Width] x coil mm`<br>• Q = "Sheet" → `[Thickness] x [Width] x [Length] mm` |
| Gross Weight     | Kolom O di baris Sub Total |
| Net Weight       | Kolom N di baris Sub Total |
| No of Coils      | Kolom P di baris Sub Total |
| Date & Signature | Tanggal hari ini, format `dd/mm/yyyy` |

## Kalibrasi Posisi Tulisan

Karena tiap printer & template bisa beda sedikit, ada fitur kalibrasi:

1. Di aplikasi, klik **"🎯 Kalibrasi Posisi"** → akan menghasilkan PDF khusus dengan crosshair merah di tiap posisi field.
2. Print PDF tersebut ke kertas template.
3. Lihat apakah tiap teks pas masuk ke kotaknya. Crosshair merah menandai titik anchor tiap field.
4. Kalau geser, buka file `config.json` di Notepad dan ubah angka `x_mm` (geser kiri/kanan) dan `y_mm` (geser atas/bawah) untuk field yang bermasalah.
   - `x_mm` lebih besar = teks geser ke **kanan**
   - `y_mm` lebih besar = teks geser ke **bawah**
   - Semua satuan dalam **milimeter**, diukur dari pojok **kiri-atas** kertas.
5. Save `config.json` dan ulangi langkah 1.

## Struktur File

```
sticker_app/
├── app.py                    # GUI utama (Tkinter)
├── excel_reader.py           # Pembaca & pengelompok data Excel
├── sticker_generator.py      # Generator PDF (reportlab)
├── config.json               # Posisi & font tiap field (bisa diedit)
├── requirements.txt          # Library Python yang dibutuhkan
├── run.bat                   # Launcher Windows
└── README.md                 # Dokumen ini
```

## Tips Setting Printer

- Ukuran kertas: **13.9 x 13.9 cm**. Buat ukuran kustom di printer settings kalau belum ada.
- Scaling: **Actual Size / 100%** — jangan "Fit to Page" karena bisa menggeser posisi.
- Orientation: Portrait.
- Jika printer Anda punya margin minimum yang besar, mungkin perlu menambah margin di config (geser semua `x_mm` dan `y_mm`).

## Troubleshooting

**"Python tidak ditemukan di PATH"** saat double-click `run.bat`
→ Install ulang Python dan pastikan centang "Add Python to PATH".

**Posisi tulisan geser setelah print**
→ Gunakan fitur Kalibrasi (lihat bagian di atas).

**Customer name terpotong**
→ Otomatis wrap ke 2 baris jika lebih dari 34 karakter. Bisa ubah `max_chars_per_line` di `config.json` kalau ingin lebih banyak/sedikit.

**Excel tidak terbaca**
→ Pastikan format `.xlsx` (bukan `.xls` lama). Header harus ada di Row 1 dan Row 2, data mulai Row 3.



Buka Aplikasi
      ↓
Buka File Excel (data FG hari ini)
      ↓
Lihat daftar packing list di tabel
      ↓
       ┌─────────────────────────────────────┐
       │                                     │
  Cetak 1 stiker                     Cetak semua
  (klik tombol di baris)          (klik Cetak Semua)
       │                                     │
       └──────────────┬──────────────────────┘
                      ↓
          PDF terbuka di viewer
                      ↓
         Masukkan kertas template
                      ↓
           Print "Actual Size"
                      ↓
          Stiker siap ditempel ke palet