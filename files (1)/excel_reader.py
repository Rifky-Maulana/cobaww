"""
Excel reader for finished goods data.
Groups rows by FGR No prefix (before '|') and identifies Sub Total FGR rows.
"""

import openpyxl
from datetime import datetime


# Column letter -> 0-indexed position
COL = {
    'A': 0,  # No.
    'B': 1,  # Date
    'C': 2,  # Coil No.
    'D': 3,  # Item Code
    'E': 4,  # Item Description
    'F': 5,  # FGR No.
    'G': 6,  # FGR Date
    'H': 7,  # Packing List
    'I': 8,  # Grade
    'J': 9,  # Temper
    'K': 10, # Thickness
    'L': 11, # Width
    'M': 12, # Length
    'N': 13, # Netto weight
    'O': 14, # Gross weight
    'P': 15, # NOC (Number of Coils)
    'Q': 16, # U/M (Kg / Coil / Sheet)
    'R': 17, # Cust. Code
    'S': 18, # Cust. Name
    'T': 19, # Heat No.
    'U': 20, # Cust. Item Code
    'V': 21, # PO No.
    'W': 22, # SC No.
    'X': 23, # Current Process
    'Y': 24, # Item Type
    'Z': 25, # Location detail
    'AA': 26, # Pallet Size
}


def _cell(row, col_letter):
    """Safely get a cell value from a row tuple by column letter."""
    idx = COL[col_letter]
    if idx >= len(row):
        return None
    return row[idx]


def _to_str(v):
    """Convert any cell value to a clean string."""
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, float):
        # Show as int when it's a whole number, else keep decimals trimmed
        if v.is_integer():
            return str(int(v))
        return f"{v:g}"
    return str(v).strip()


def _fgr_prefix(fgr_no):
    """Extract the prefix before '|'. e.g. '223780|2' -> '223780'."""
    s = _to_str(fgr_no)
    if "|" in s:
        return s.split("|", 1)[0]
    return s


def _fgr_suffix(fgr_no):
    """Extract the suffix after '|'. e.g. '223780|2' -> '2'. Returns -1 if no '|'."""
    s = _to_str(fgr_no)
    if "|" in s:
        try:
            return int(s.split("|", 1)[1])
        except ValueError:
            return -1
    return -1


def read_excel(path):
    """
    Read the Excel file and return a list of packing list groups.

    Each group is a dict:
    {
        'fgr_no':           '223784',         # prefix
        'item_description': 'CRSS 301 3/4H t 0.4 mm w 24 mm',
        'grade':            '301',
        'temper':           '3/4H',
        'thickness':        '0.4 mm',
        'width':            '24 mm',
        'length':           '',                # may be empty
        'coil_no_first':    'FD-9493-421E',    # from the |1 row
        'cust_name':        'INDOTECH METAL NUSANTARA, PT',
        'cust_code':        'LI005',
        'um':               'Coil',            # or 'Sheet'
        'net_weight':       208,
        'gross_weight':     224,
        'noc':              5,
        'pallet_size':      '900 * 900',
        'rows':             [ ... raw individual rows ... ],
    }
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active  # first sheet

    # Collect all rows as tuples (skip the 2 header rows)
    all_rows = list(ws.iter_rows(min_row=3, values_only=True))

    # Group rows by FGR prefix, preserving order
    groups = {}      # prefix -> list of row tuples
    order = []       # order of first appearance

    for row in all_rows:
        # skip totally empty rows
        if all((c is None or _to_str(c) == "") for c in row):
            continue

        fgr_raw = _cell(row, 'F')
        prefix = _fgr_prefix(fgr_raw)
        if not prefix:
            continue

        if prefix not in groups:
            groups[prefix] = []
            order.append(prefix)
        groups[prefix].append(row)

    # Build packing list dicts
    result = []
    for prefix in order:
        rows = groups[prefix]

        # Find Sub Total row: E == "Sub Total FGR" OR suffix == 0
        sub_total = None
        individuals = []
        for r in rows:
            e_val = _to_str(_cell(r, 'E')).lower()
            suffix = _fgr_suffix(_cell(r, 'F'))
            if "sub total" in e_val or suffix == 0:
                sub_total = r
            else:
                individuals.append(r)

        # Sort individuals by suffix so |1 comes first
        individuals.sort(key=lambda r: _fgr_suffix(_cell(r, 'F')))

        if not individuals:
            # No individual rows for this group; skip it
            continue

        first = individuals[0]
        st = sub_total if sub_total is not None else first  # fallback

        group = {
            'fgr_no':           prefix,
            'item_description': _to_str(_cell(first, 'E')),
            'grade':            _to_str(_cell(first, 'I')),
            'temper':           _to_str(_cell(first, 'J')),
            'thickness':        _to_str(_cell(first, 'K')),
            'width':            _to_str(_cell(first, 'L')),
            'length':           _to_str(_cell(first, 'M')),
            'coil_no_first':    _to_str(_cell(first, 'C')),
            'cust_name':        _to_str(_cell(st, 'S')) or _to_str(_cell(first, 'S')),
            'cust_code':        _to_str(_cell(st, 'R')) or _to_str(_cell(first, 'R')),
            'um':               _to_str(_cell(st, 'Q')),
            'net_weight':       _cell(st, 'N'),
            'gross_weight':     _cell(st, 'O'),
            'noc':              _cell(st, 'P'),
            'pallet_size':      _to_str(_cell(st, 'AA')),
            'rows':             individuals,
        }
        result.append(group)

    return result


if __name__ == "__main__":
    # Quick test
    import sys
    path = sys.argv[1] if len(sys.argv) > 1 else "example.xlsx"
    groups = read_excel(path)
    for g in groups:
        print(f"FGR {g['fgr_no']}: {g['cust_name']} - {g['noc']} {g['um']} - Net {g['net_weight']} Gross {g['gross_weight']}")
        print(f"   Item: {g['item_description']}")
        print(f"   First coil: {g['coil_no_first']}  Size: {g['thickness']} x {g['width']} x {g['length']}")
        print()
