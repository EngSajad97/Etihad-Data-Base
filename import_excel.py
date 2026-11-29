"""Read motor lists from Excel workbooks and add them to the database.

Used by the website's "Import Excel" page and from the command line:

    python import_excel.py [path/to/MOTOR_DATA.xlsx] [--replace]

(the command line imports into Extraction Plant > Motor Data).

Every sheet becomes an "area" unless the sheet has an AREA column. Columns are
matched by header name, so sheets with different layouts all import. Values
such as "45KW " or "81A" become numbers, and kW/amps typed into each other's
columns (as on the original FEEDMILL sheet) are detected by unit and swapped.
"""
import datetime as dt
import json
import re
import sys

import openpyxl

from fields import BUILTIN_KEYS, motor_field_specs

FIELDS = BUILTIN_KEYS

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
    "SNO": "serial_number", "SNUMBER": "serial_number",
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


def build_header_map(fields):
    """Excel header -> key, for one section's headers. The section's own header
    names come first; the usual motor-sheet names (MOTOR, MOTOR AMPS, ...) also
    work for the built-in headers the section uses."""
    keys = {f["key"] for f in fields}
    header_map = {h: k for h, k in HEADER_MAP.items() if k in keys}
    for f in fields:
        header_map[header_key(f["label"])] = f["key"]
    return header_map


def _two_row_labels(top, sub):
    """Combine a header row with a sub-header row below it, e.g. a merged
    "I CT Rating" over "Primary" | "Secondary" -> "I CT Rating Primary", ...
    A sub-header that repeats the end of its header ("VT Type" over "Type") is dropped."""
    width = max(len(top), len(sub))
    top = list(top) + [None] * (width - len(top))
    sub = list(sub) + [None] * (width - len(sub))
    labels, carry = [], None
    for t, b in zip(top, sub):
        t, b = clean_text(t), clean_text(b)
        if t:
            carry = t
        elif b and carry:  # inside a merged header cell
            t = carry
        if not b or not t:
            labels.append(t or b)
        elif (header_key(t) or "").endswith(header_key(b) or ""):
            labels.append(t)
        else:
            labels.append(f"{t} {b}")
    return labels


def _match(labels, header_map):
    columns = {}
    for c_idx, value in enumerate(labels):
        key = header_map.get(header_key(value) or "")
        if key and key not in columns:
            columns[key] = c_idx
    return columns


def _find_header(ws, header_map):
    """Find the header in the first 10 rows: the row (or pair of rows, for a
    header with Primary/Secondary sub-headers) matching most known headers.
    Returns (first data row, (columns, width)) or (None, None)."""
    rows = list(ws.iter_rows(min_row=1, max_row=11, values_only=True))
    best = (0, None, None)
    for r_idx, row in enumerate(rows[:10]):
        candidates = [(list(row), r_idx + 2)]
        nxt = rows[r_idx + 1] if r_idx + 1 < len(rows) else None
        if nxt is not None:
            values = [v for v in nxt if v not in (None, "")]
            if values and all(isinstance(v, str) for v in values):
                candidates.append((_two_row_labels(row, nxt), r_idx + 3))
        for labels, data_row in candidates:
            columns = _match(labels, header_map)
            if "tag" not in columns:
                continue
            # The tag cell under a real two-row header is empty.
            if data_row == r_idx + 3 and clean_text(nxt[columns["tag"]] if columns["tag"] < len(nxt) else None):
                continue
            if len(columns) > best[0]:
                best = (len(columns), data_row, (columns, len(labels)))
    return best[1], best[2]


def _convert(value, kind, key):
    if kind == "number":
        number, _unit = parse_quantity(value)
        if number is None:
            return None
        return int(round(number)) if key in ("rpm", "qty") else number
    if kind == "date":
        if isinstance(value, (dt.datetime, dt.date)):
            return value.date().isoformat() if isinstance(value, dt.datetime) else value.isoformat()
        return clean_text(value)
    return clean_text(value)


def parse_sheet(ws, fields):
    header_map = build_header_map(fields)
    kinds = {f["key"]: f["kind"] for f in fields}
    tag_label = next((f["label"] for f in fields if f["key"] == "tag"), "Tag")
    data_row, found = _find_header(ws, header_map)
    sheet = {"name": ws.title.strip(), "rows": [], "columns": [], "duplicate_of": None,
             "problem": None}
    if data_row is None:
        sheet["problem"] = f"No header row with a “{tag_label}” column found"
        return sheet
    columns, width = found
    sheet["columns"] = sorted(columns, key=columns.get)
    used = set(columns.values())

    for row in ws.iter_rows(min_row=data_row, values_only=True):
        def cell(name):
            idx = columns.get(name)
            return row[idx] if idx is not None and idx < len(row) else None

        tag = clean_text(cell("tag"))
        if not tag or any(p in tag.upper() for p in PLACEHOLDER_TAGS):
            continue
        item = {k: None for k in FIELDS}
        item["extra"] = {}
        for key, kind in kinds.items():
            value = _convert(cell(key), kind, key)
            if key in item:
                item[key] = value
            elif value not in (None, ""):
                item["extra"][key] = value
        item["tag"] = tag
        if "kw" in kinds or "amps" in kinds:
            kw, amps = parse_power_and_current(cell("kw"), cell("amps"))
            item["kw"] = kw if "kw" in kinds else None
            item["amps"] = amps if "amps" in kinds else None
        if item["manufacturer"]:
            m = item["manufacturer"].upper()
            item["manufacturer"] = MANUFACTURER_FIXES.get(m, m)
        # The sheet name is the area unless there's an Area column.
        item["area"] = (item["area"] or sheet["name"]) if "area" in kinds else ""
        if "notes" in kinds:
            # Extra text in unlabeled columns (e.g. route descriptions) goes to notes.
            extras = [clean_text(v) for i, v in enumerate(row)
                      if i not in used and i < width and clean_text(v)]
            item["notes"] = "; ".join(filter(None, [item["notes"]] + extras)) or None
        sheet["rows"].append(item)
    if not sheet["rows"]:
        sheet["problem"] = "No rows in this sheet"
    return sheet


def _signature(sheet):
    """Whole rows, so sheets that merely share tags (A01, A02...) aren't copies."""
    # The area is left out: it is usually the sheet name, which differs between copies.
    return {json.dumps({k: v for k, v in r.items() if k != "area"}, sort_keys=True,
                       default=str).upper() for r in sheet["rows"]}


def parse_workbook(source, fields=None):
    """Parse every sheet. `source` is a path or a file object of an .xlsx file;
    `fields` are the section's headers (default: the motor headers)."""
    fields = fields or motor_field_specs()
    try:
        wb = openpyxl.load_workbook(source, data_only=True, read_only=True)
    except Exception as exc:
        raise ExcelError("This file can't be read as an Excel workbook (.xlsx). "
                         "If it's an old .xls file, open it in Excel and "
                         "“Save As” .xlsx first.") from exc
    sheets = []
    try:
        for ws in wb.worksheets:
            sheet = parse_sheet(ws, fields)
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

    mode "skip":   items whose tag + area already exist in the section are left alone
    mode "update": those motors get the Excel values (empty Excel cells keep the old value)
    mode "add":    every row is added, even if the same tag already exists
    Returns counts {"added", "updated", "skipped"}.
    """
    existing = {}
    for m in db.execute("SELECT id, tag, area FROM motors WHERE section_id = ?", (section_id,)):
        existing.setdefault((m["tag"].upper(), (m["area"] or "").upper()), m["id"])
    counts = {"added": 0, "updated": 0, "skipped": 0}
    for r in rows:
        key = (r["tag"].upper(), (r.get("area") or "").upper())
        if key in existing and mode != "add":
            if mode == "update":
                changes = {f: r[f] for f in FIELDS if r.get(f) not in (None, "")}
                if r.get("extra"):
                    old = db.execute("SELECT extra FROM motors WHERE id = ?",
                                     (existing[key],)).fetchone()[0]
                    merged = json.loads(old) if old else {}
                    merged.update(r["extra"])
                    changes["extra"] = json.dumps(merged, ensure_ascii=False)
                db.execute(
                    f"UPDATE motors SET {', '.join(f + ' = ?' for f in changes)}, "
                    "updated_at = CURRENT_TIMESTAMP WHERE id = ?",
                    list(changes.values()) + [existing[key]])
                counts["updated"] += 1
            else:
                counts["skipped"] += 1
            continue
        db.execute(
            f"INSERT INTO motors (section_id, {', '.join(FIELDS)}, extra, source) "
            f"VALUES (?, {', '.join('?' * len(FIELDS))}, ?, 'excel')",
            [section_id] + [r.get(f) if f != "area" else (r.get(f) or "") for f in FIELDS]
            + [json.dumps(r["extra"], ensure_ascii=False) if r.get("extra") else None])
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
