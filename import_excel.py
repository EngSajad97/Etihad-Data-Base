"""Import motor data from the Excel workbook into the SQLite database.

Usage:
    python import_excel.py [path/to/MOTOR_DATA.xlsx] [--replace]

Every sheet becomes an "area". Columns are matched by header name, so sheets
with different layouts all import correctly. Values such as "45KW " or "81A"
are converted to numbers, and kW/amps that were typed into the wrong column
(as on the FEEDMILL sheet) are detected by their unit and swapped back.
"""
import re
import sys

import openpyxl

from db import default_section_id, get_db, init_db

DEFAULT_XLSX = "data/MOTOR_DATA_1.xlsx"

# Sheets that are exact copies of another sheet and must not be imported twice.
SKIP_SHEETS = {"EXTRACTION3"}

# Normalized header text -> database column.
HEADER_MAP = {
    "MOTOR": "tag",
    "KW": "kw",
    "MOTOR AMPS": "amps",
    "CABLE SIZE": "cable_size",
    "CABLE SIZE DBG": "cable_size",
    "RPM": "rpm",
    "MANUFACTURER COMPANY": "manufacturer",
    "MOTOR TYPE": "motor_type",
    "MOTOR SERIAL NUMBER": "serial_number",
    "MOTOR NAME PLATE": "nameplate",
    "LEVEL": "level",
    "QTY EACH LINE": "qty",
}

MANUFACTURER_FIXES = {
    "SIEMINS": "SIEMENS",
    "SEW EURODRIVE": "SEW-EURODRIVE",
}

NUM_RE = re.compile(r"(\d+(?:\.\d+)?)\s*(KW|A)?\b", re.IGNORECASE)


def clean_text(value):
    if value is None:
        return None
    text = re.sub(r"\s+", " ", str(value)).strip()
    return text or None


def parse_quantity(value):
    """Return (number, unit) from values like '45KW', ' 18.5 kw ', '81A', 0.55."""
    if value is None:
        return None, None
    if isinstance(value, (int, float)):
        return float(value), None
    m = NUM_RE.search(str(value))
    if not m:
        return None, None
    return float(m.group(1)), (m.group(2) or "").upper() or None


def parse_power_and_current(kw_cell, amps_cell):
    kw, kw_unit = parse_quantity(kw_cell)
    amps, amps_unit = parse_quantity(amps_cell)
    # Values typed in the wrong columns: the units give it away.
    if kw_unit == "A" or amps_unit == "KW":
        kw, amps = amps, kw
    return kw, amps


def parse_int(value):
    number, unit = parse_quantity(value)
    return int(round(number)) if number is not None else None


def import_workbook(path, replace=False):
    init_db()
    wb = openpyxl.load_workbook(path, data_only=True)
    db = get_db()
    section_id = default_section_id()
    if replace:
        db.execute("DELETE FROM motors WHERE source = 'excel' AND section_id = ?", (section_id,))

    summary = {}
    for ws in wb.worksheets:
        area = ws.title.strip()
        if area in SKIP_SHEETS:
            continue
        rows = ws.iter_rows(values_only=True)
        headers = next(rows, None)
        if not headers:
            continue

        columns = {}
        for idx, header in enumerate(headers):
            key = clean_text(header)
            if key and key.upper() in HEADER_MAP:
                columns[HEADER_MAP[key.upper()]] = idx

        count = 0
        for row in rows:
            def cell(name):
                idx = columns.get(name)
                return row[idx] if idx is not None and idx < len(row) else None

            tag = clean_text(cell("tag"))
            if not tag or "COMMING SOON" in tag.upper():
                continue

            kw, amps = parse_power_and_current(cell("kw"), cell("amps"))
            manufacturer = clean_text(cell("manufacturer"))
            if manufacturer:
                manufacturer = manufacturer.upper()
                manufacturer = MANUFACTURER_FIXES.get(manufacturer, manufacturer)

            # Any extra text in unnamed columns (e.g. route descriptions) goes to notes.
            used = set(columns.values())
            extras = [clean_text(v) for i, v in enumerate(row)
                      if i not in used and i < len(headers) and clean_text(v)]

            level = cell("level")
            db.execute(
                """INSERT INTO motors (section_id, tag, area, kw, amps, cable_size, rpm,
                       manufacturer, motor_type, serial_number, nameplate,
                       level, qty, notes, source)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'excel')""",
                (
                    section_id, tag, area, kw, amps,
                    clean_text(cell("cable_size")),
                    parse_int(cell("rpm")),
                    manufacturer,
                    clean_text(cell("motor_type")),
                    clean_text(cell("serial_number")),
                    clean_text(cell("nameplate")),
                    clean_text(level),
                    parse_int(cell("qty")),
                    "; ".join(extras) or None,
                ),
            )
            count += 1
        summary[area] = count

    db.commit()
    return summary


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    result = import_workbook(args[0] if args else DEFAULT_XLSX,
                             replace="--replace" in sys.argv)
    for area, n in result.items():
        print(f"{area:16} {n:4} motors")
    print(f"{'TOTAL':16} {sum(result.values()):4} motors")
