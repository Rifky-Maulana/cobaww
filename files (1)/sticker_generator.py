"""
Generate sticker PDFs (13.9 x 13.9 cm) for a pre-printed BNM template.
Only writes the data values at configurable positions.
"""

import json
import os
from datetime import datetime

from reportlab.lib.units import mm
from reportlab.pdfgen import canvas


def load_config(config_path):
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)


def _y_from_top(y_mm, page_height_mm):
    """Convert y-from-top (mm) to reportlab y (mm, origin bottom-left)."""
    return (page_height_mm - y_mm) * mm


def _x(x_mm):
    return x_mm * mm


def _wrap_text(text, max_chars):
    """Wrap text to <= 2 lines, splitting on word boundaries when possible."""
    if not text:
        return [""]
    if len(text) <= max_chars:
        return [text]

    words = text.split()
    lines = []
    current = ""
    for w in words:
        if not current:
            current = w
        elif len(current) + 1 + len(w) <= max_chars:
            current = current + " " + w
        else:
            lines.append(current)
            current = w
    if current:
        lines.append(current)
    return lines[:2]  # max 2 lines


def _commodity_parts(group):
    """
    Build the two parts of the COMMODITY line.

    - Left (under 'COMMODITY' label):  literal text 'CRSS Strip in Coil'
    - Right (under 'Grade' label):     grade + temper only, e.g. '301 3/4H'
    """
    grade = (group.get("grade") or "").strip()
    temper = (group.get("temper") or "").strip()
    right = " ".join(p for p in [grade, temper] if p)
    return "CRSS Strip in Coil", right


def _format_size(group, separator=None):
    """
    Build size string based on U/M (column Q at Sub Total row):
    - U/M = 'Coil'  -> '<thickness> mm <sep> <width> mm <sep> Coil mm'
    - U/M = 'Sheet' -> '<thickness> mm <sep> <width> mm <sep> <length> mm'

    `separator` controls the spacing around the 'x'. Default has wide spacing
    to match the approved sticker layout.
    """
    if separator is None:
        separator = "      x      "  # wide spacing around x

    thick = (group.get("thickness") or "").strip()
    width = (group.get("width") or "").strip()
    length = (group.get("length") or "").strip()
    um = (group.get("um") or "").strip().lower()

    # Strip trailing " mm" if present to avoid double "mm"
    def _val(v):
        v = v.strip()
        if v.lower().endswith(" mm"):
            v = v[:-3].strip()
        return v

    t_val = _val(thick)
    w_val = _val(width)

    if um == "sheet":
        l_val = _val(length) if length else ""
        third = l_val if l_val else "Coil"
    else:
        # Default: treat as coil
        third = "Coil"

    return f"{t_val} mm{separator}{w_val} mm{separator}{third} mm"


def _format_number(v):
    """Format a numeric value for the sticker (no trailing .0 for whole numbers)."""
    if v is None or v == "":
        return ""
    try:
        f = float(v)
        if f.is_integer():
            return str(int(f))
        return f"{f:g}"
    except (TypeError, ValueError):
        return str(v)


def _format_weight(v):
    """Format a weight with exactly 2 decimals, e.g. 778 -> '778.00'."""
    if v is None or v == "":
        return ""
    try:
        return f"{float(v):.2f}"
    except (TypeError, ValueError):
        return str(v)


def _format_noc(group):
    """Format NOC with unit suffix, e.g. '9 Coil' (or 'X Sheet' for sheet)."""
    num = _format_number(group.get("noc"))
    if not num:
        return ""
    unit = (group.get("um") or "").strip() or "Coil"
    return f"{num} {unit}"


def _draw_field(c, cfg, page_h, key, text, bold=False):
    """Draw a single text field at the configured position."""
    field = cfg["fields"][key]
    font = cfg["font_bold"] if bold else cfg["font_name"]
    c.setFont(font, field["font_size"])
    c.drawString(
        _x(field["x_mm"]),
        _y_from_top(field["y_mm"], page_h),
        text or ""
    )


def draw_sticker(c, group, cfg, date_str=None):
    """Draw a single sticker on the given canvas (already at correct page)."""
    page_h = cfg["page_height_mm"]

    if date_str is None:
        date_str = datetime.now().strftime(cfg.get("date_format", "%d/%m/%Y"))

    # 1. Commodity (split into two zones aligned with COMMODITY and Grade labels)
    left_text, right_text = _commodity_parts(group)
    _draw_field(c, cfg, page_h, "commodity_left", left_text)
    _draw_field(c, cfg, page_h, "commodity_right", right_text)

    # 2. Customer name (with wrap)
    cust_cfg = cfg["fields"]["cust_name"]
    lines = _wrap_text(group.get("cust_name", ""), cust_cfg.get("max_chars_per_line", 34))
    c.setFont(cfg["font_name"], cust_cfg["font_size"])
    c.drawString(_x(cust_cfg["x_mm"]), _y_from_top(cust_cfg["y_mm"], page_h), lines[0])
    if len(lines) > 1:
        c.drawString(_x(cust_cfg["x_mm"]), _y_from_top(cust_cfg["y_line2_mm"], page_h), lines[1])

    # 3. Coil No (paling atas)
    _draw_field(c, cfg, page_h, "coil_no", group.get("coil_no_first", ""))

    # 4. Size (wide spacing around x; separator can be overridden in config)
    _draw_field(c, cfg, page_h, "size",
                _format_size(group, separator=cfg.get("size_separator")))

    # 5. Gross weight (2 decimals, e.g. 778.00)
    _draw_field(c, cfg, page_h, "gross_weight", _format_weight(group.get("gross_weight")))

    # 6. Net weight (2 decimals)
    _draw_field(c, cfg, page_h, "net_weight", _format_weight(group.get("net_weight")))

    # 7. NOC (with unit suffix, e.g. '9 Coil')
    _draw_field(c, cfg, page_h, "noc", _format_noc(group))

    # 8. Date
    _draw_field(c, cfg, page_h, "date_signature", date_str)

    # 9. Form code below date (e.g. 'F/WRH/09 Rev - 0')
    if "form_code" in cfg.get("fields", {}):
        _draw_field(c, cfg, page_h, "form_code",
                    cfg.get("form_code_text", "F/WRH/09 Rev - 0"))


def generate_pdf(groups, output_path, config_path, date_str=None):
    """Generate a multi-page PDF with one sticker per group."""
    cfg = load_config(config_path)
    page_size = (cfg["page_width_mm"] * mm, cfg["page_height_mm"] * mm)

    c = canvas.Canvas(output_path, pagesize=page_size)
    for g in groups:
        draw_sticker(c, g, cfg, date_str=date_str)
        c.showPage()
    c.save()
    return output_path


def generate_single(group, output_path, config_path, date_str=None):
    """Generate a single-page PDF for one packing list group."""
    return generate_pdf([group], output_path, config_path, date_str=date_str)


def generate_calibration_pdf(output_path, config_path):
    """
    Generate a calibration PDF showing field outlines, position labels,
    and example values. Useful to verify alignment with the printed template.
    """
    cfg = load_config(config_path)
    page_size = (cfg["page_width_mm"] * mm, cfg["page_height_mm"] * mm)
    page_h = cfg["page_height_mm"]

    c = canvas.Canvas(output_path, pagesize=page_size)

    # Draw a sample sticker with placeholder values plus position crosshairs
    sample = {
        "item_description": "CRSS 301 3/4H t 0.4 mm w 24 mm",
        "grade": "301",
        "temper": "3/4H",
        "thickness": "0.4 mm",
        "width": "24 mm",
        "length": "",
        "coil_no_first": "FD-9493-421E",
        "cust_name": "INDOTECH METAL NUSANTARA, PT",
        "cust_code": "LI005",
        "um": "Coil",
        "net_weight": 208,
        "gross_weight": 224,
        "noc": 5,
    }
    draw_sticker(c, sample, cfg)

    # Draw small crosshairs at each field's position
    c.setStrokeColorRGB(1, 0, 0)
    c.setLineWidth(0.3)
    for key, field in cfg["fields"].items():
        x = _x(field["x_mm"])
        y = _y_from_top(field["y_mm"], page_h)
        # Crosshair
        c.line(x - 2 * mm, y, x + 2 * mm, y)
        c.line(x, y - 2 * mm, x, y + 2 * mm)
        # Label
        c.setFont(cfg["font_name"], 5)
        c.setFillColorRGB(1, 0, 0)
        c.drawString(x + 2.5 * mm, y - 1 * mm, f"{key} ({field['x_mm']:.1f},{field['y_mm']:.1f})")
        c.setFillColorRGB(0, 0, 0)

    c.save()
    return output_path


if __name__ == "__main__":
    # Quick test
    import sys
    from excel_reader import read_excel

    excel_path = sys.argv[1] if len(sys.argv) > 1 else "example.xlsx"
    groups = read_excel(excel_path)
    output = "test_stickers.pdf"
    generate_pdf(groups, output, "config.json")
    print(f"Generated: {output} ({len(groups)} sticker(s))")

    cal_output = "test_calibration.pdf"
    generate_calibration_pdf(cal_output, "config.json")
    print(f"Generated calibration: {cal_output}")
