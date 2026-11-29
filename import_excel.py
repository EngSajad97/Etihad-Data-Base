"""Read motor lists from Excel workbooks and add them to the database.

Used by the website's "Import Excel" page and from the command line:

    python import_excel.py [path/to/MOTOR_DATA.xlsx] [--replace]

(the command line imports into Extraction Plant > Motor Data).

Every sheet becomes an "area" unless the sheet has an AREA column. Columns are
matched by header name, so sheets with different layouts all import. Values
such as "45KW " or "81A" become numbers, and kW/amps typed into each other's
columns (as on the original FEEDMILL sheet) are detected by unit and swapped.
"""
import re
import sys

import openpyxl

FIELDS = ["tag", "area", "kw", "amps", "cable_size", "rpm", "manufacturer",
          "motor_type", "serial_number", "nameplate", "level", "qty", "notes"]

# Header text with spaces/punctuation removed -> database column.
HEADER_MAP = {
    "MOTOR": "tag", "MOTORTAG": "tag", "TAG": "tag", "MOTORNO": "tag",
    "MOTORID": "tag", "EQUIPMENT": "tag", "EQUIPMENTTAG": "tag",
    "AREA": "area", "SECTION": "area", "LOCATIONAREA": "area",
    "KW": "kw", "POWER": "kw", "POWERKW": "kw", "MOTORKW": "kw",
    "MOTORAMPS": "amps", "AMPS": "amps", "AMP": "amps", "CURRENT": "amps",
    "CURRENTA": "amps", "A": "amps",
    "CABLESIZE": "cable_size", "CABLESIZEDBG": "cable_size", "CABLE": "cable_size",
    "RPM": "rpm", "SPEED": "rpm", "SPEEDRPM": "rpm",
    "MANUFACTURERCOMPANY": "manufacturer", "MANUFACTURER": "manufacturer",
    "MAKE": "manufacturer", "BRAND": "manufacturer", "COMPANY": "manufacturer",
    "MOTORTYPE": "motor_type", "TYPE": "motor_type", "MODEL": "motor_type",
    "MOTORSERIALNUMBER": "serial_number", "SERIALNUMBER": "serial_number",
    "SERIALNO": "serial_number", "SERIAL": "serial_number", "SN": "serial_number",
    "MOTORNAMEPLATE": "nameplate", "NAMEPLATE": "nameplate",
    "LEVEL": "level", "LOCATION": "level", "LEVELLOCATION": "level",
    "QTYEACHLINE": "qty", "QTY": "qty", "QUANTITY": "qty",
    "NOTES": "notes", "NOTE": "notes", "REMARKS": "notes", "REMARK": "notes",
    "DESCRIPTION": "notes",
}

MANUFACTURER_FIXES = {
    "SIEMINS": "SIEMENS",
    "SEW EURODRIVE": "SEW-EURODRIVE",
}

PLACEHOLDER_TAGS = ("COMMING SOON", "COMING SOON")

NUM_RE = re.compile(r"(\d+(?:\.\d+)?)\s*(KW|A)?\b", re.IGNORECASE)


class ExcelError(Exception):
    pass


def clean_text(value):
    if value is None:
        return None
    text = re.sub(r"\s+", " ", str(value)).strip()
    return text or None


def header_key(value):
    text = clean_text(value)
    return re.sub(r"[^A-Z0-9]", "", text.upper()) if text else None


def parse_quantity(value):
    """Return (number, unit) from values like '45KW', ' 18.5 kw ', '81A', 0.55."""
    if value is None or isinstance(value, bool):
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
    number, _unit = parse_quantity(value)
    return int(round(number)) if number is not None else None


def _find_header(ws):
    """Find the header row in the first 10 rows: the one matching most known headers."""
    best = (0, None, None)
    for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
        columns = {}
        for c_idx, value in enumerate(row):
            field = HEADER_MAP.get(header_key(value) or "")
            if field and field not in columns:
                columns[field] = c_idx
        if "tag" in columns and len(columns) > best[0]:
            best = (len(columns), r_idx, (columns, len(row)))
    return best[1], best[2]


def parse_sheet(ws):
    header_row, found = _find_header(ws)
    sheet = {"name": ws.title.strip(), "rows": [], "columns": [], "duplicate_of": None,
             "problem": None}
    if header_row is None:
        sheet["problem"] = "No header row with a MOTOR / TAG column found"
        return sheet
    columns, width = found
    sheet["columns"] = sorted(columns, key=columns.get)
    used = set(columns.values())

    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        def cell(name):
            idx = columns.get(name)
            return row[idx] if idx is not None and idx < len(row) else None

        tag = clean_text(cell("tag"))
        if not tag or any(p in tag.upper() for p in PLACEHOLDER_TAGS):
            continue
        kw, amps = parse_power_and_current(cell("kw"), cell("amps"))
        manufacturer = clean_text(cell("manufacturer"))
        if manufacturer:
            manufacturer = manufacturer.upper()
            manufacturer = MANUFACTURER_FIXES.get(manufacturer, manufacturer)
        # Extra text in unlabeled columns (e.g. route descriptions) goes to notes.
        extras = [clean_text(v) for i, v in enumerate(row)
                  if i not in used and i < width and clean_text(v)]
        notes = "; ".join(filter(None, [clean_text(cell("notes"))] + extras)) or None
        sheet["rows"].append({
            "tag": tag,
            "area": clean_text(cell("area")) or sheet["name"],
            "kw": kw,
            "amps": amps,
            "cable_size": clean_text(cell("cable_size")),
            "rpm": parse_int(cell("rpm")),
            "manufacturer": manufacturer,
            "motor_type": clean_text(cell("motor_type")),
            "serial_number": clean_text(cell("serial_number")),
            "nameplate": clean_text(cell("nameplate")),
            "level": clean_text(cell("level")),
            "qty": parse_int(cell("qty")),
            "notes": notes,
        })
    if not sheet["rows"]:
        sheet["problem"] = "No motors in this sheet"
    return sheet


def _signature(sheet):
    return {(r["tag"].upper(), r["kw"]) for r in sheet["rows"]}


def parse_workbook(source):
    """Parse every sheet. `source` is a path or a file object of an .xlsx file."""
    try:
        wb = openpyxl.load_workbook(source, data_only=True, read_only=True)
    except Exception as exc:
        raise ExcelError("This file can't be read as an Excel workbook (.xlsx). "
                         "If it's an old .xls file, open it in Excel and "
                         "“Save As” .xlsx first.") from exc
    sheets = []
    try:
        for ws in wb.worksheets:
            sheet = parse_sheet(ws)
            # A sheet that repeats an earlier sheet (like EXTRACTION3) is flagged.
            sig = _signature(sheet)
            for earlier in sheets:
                other = _signature(earlier)
                if sig and other and len(sig & other) >= 0.9 * max(len(sig), len(other)):
                    # Keep "EXTRACTION" over its numbered copy "EXTRACTION3".
                    if re.fullmatch(re.escape(sheet["name"]) + r"[\s_-]*(\d+|COPY)",
                                    earlier["name"], re.IGNORECASE):
                        earlier["duplicate_of"] = sheet["name"]
                    else:
                        sheet["duplicate_of"] = earlier["name"]
                    break
            sheets.append(sheet)
    finally:
        wb.close()
    return sheets


def insert_rows(db, section_id, rows, mode="skip"):
    """Add parsed rows to a section.

    mode "skip":   motors whose tag + area already exist in the section are left alone
    mode "update": those motors get the Excel values (empty Excel cells keep the old value)
    mode "add":    every row is added, even if the same tag already exists
    Returns counts {"added", "updated", "skipped"}.
    """
    existing = {}
    for m in db.execute("SELECT id, tag, area FROM motors WHERE section_id = ?", (section_id,)):
        existing.setdefault((m["tag"].upper(), m["area"].upper()), m["id"])
    counts = {"added": 0, "updated": 0, "skipped": 0}
    for r in rows:
        key = (r["tag"].upper(), r["area"].upper())
        if key in existing and mode != "add":
            if mode == "update":
                changes = {f: r[f] for f in FIELDS if r.get(f) not in (None, "")}
                db.execute(
                    f"UPDATE motors SET {', '.join(f + ' = ?' for f in changes)}, "
                    "updated_at = CURRENT_TIMESTAMP WHERE id = ?",
                    list(changes.values()) + [existing[key]])
                counts["updated"] += 1
            else:
                counts["skipped"] += 1
            continue
        db.execute(
            f"INSERT INTO motors (section_id, {', '.join(FIELDS)}, source) "
            f"VALUES (?, {', '.join('?' * len(FIELDS))}, 'excel')",
            [section_id] + [r.get(f) for f in FIELDS])
        # Only motors that were in the section before this import count as
        # "existing": a tag listed twice in the same file (e.g. SW-1) is kept twice.
        counts["added"] += 1
    return counts


def import_workbook(path, replace=False):
    """Command-line / first-start import into Extraction Plant > Motor Data."""
    from db import default_section_id, get_db, init_db
    init_db()
    db = get_db()
    section_id = default_section_id()
    if replace:
        db.execute("DELETE FROM motors WHERE source = 'excel' AND section_id = ?", (section_id,))
    summary = {}
    for sheet in parse_workbook(path):
        if sheet["duplicate_of"]:
            continue
        # Sheets are separate areas; repeated tags within the file are all kept.
        insert_rows(db, section_id, sheet["rows"], mode="add")
        summary[sheet["name"]] = len(sheet["rows"])
    db.commit()
    return summary


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    result = import_workbook(args[0] if args else "data/MOTOR_DATA_1.xlsx",
                             replace="--replace" in sys.argv)
    for area, n in result.items():
        print(f"{area:16} {n:4} motors")
    print(f"{'TOTAL':16} {sum(result.values()):4} motors")
