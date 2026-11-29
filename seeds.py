"""One-time data loads that run when the site starts.

Each seed runs once: it is recorded in the `seeds` table, so it never runs
again, even if the data it added is later edited or deleted on the site.
"""
import os

import fields as F
from import_excel import insert_rows, parse_workbook

SEEDS_SCHEMA = """
CREATE TABLE IF NOT EXISTS seeds (
    name        TEXT PRIMARY KEY,
    applied_at  TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    summary     TEXT
);
"""

# ---- SwitchGear (data/SwitchGear_Data.xlsx) ------------------------------

SWITCHGEAR_FILE = "data/SwitchGear_Data.xlsx"

# (key or None for a custom header, label, kind, show in list). The labels match
# the Excel headers, with two-row headers joined: "I CT Rating" + "Primary".
_SWITCHGEAR_COMMON = [
    ("tag", "Tag", "text", True),
    ("area", "Area", "text", True),
    ("serial_number", "Serial number", "text", False),
    (None, "Duty", "text", True),
    (None, "CB Rating", "number", True),
    (None, "CB Type", "text", True),
    (None, "I CT Rating Primary", "number", True),
    (None, "I CT Rating Secondary", "number", False),
    (None, "I CT Type", "text", False),
    (None, "Io CT Rating Primary", "number", False),
    (None, "Io CT Rating Secondary", "number", False),
    (None, "Io CT Type", "text", False),
    (None, "VT Rating Primary", "text", False),
    (None, "VT Rating Secondary", "text", False),
    (None, "VT Type", "text", False),
    (None, "VTo Rating Primary", "text", False),
    (None, "VTo Rating Secondary", "text", False),
    (None, "Protection", "text", True),
    (None, "Coming From", "text", True),
    (None, "Going To", "text", True),
    (None, "Transformers", "text", True),
]


def _specs(include_area, include_serial):
    out = []
    for key, label, kind, in_list in _SWITCHGEAR_COMMON:
        if key == "area" and not include_area:
            continue
        if key == "serial_number" and not include_serial:
            continue
        out.append({"key": key, "label": label, "kind": kind, "in_list": in_list})
    return out


SWITCHGEAR_TARGETS = [
    # plant slug, plant name (if it must be created), sheets -> area name, area header?, serial?
    ("sugar", "Sugar Plant", "🍬",
     {"NewPowerPalnt": "New Power Plant", "OldPowerPalnt": "Old Power Plant"}, True, False),
    ("extraction", "Extraction Plant", "🌻", {"Extraction": "Extraction"}, False, False),
    ("flour-mill", "Flour Mill Plant", "🌾", {"FlourMill": "Flour Mill"}, False, True),
]


def _plant_id(db, slug, name, icon):
    row = db.execute("SELECT id FROM plants WHERE slug = ?", (slug,)).fetchone()
    if row:
        return row[0]
    sort = db.execute("SELECT COALESCE(MAX(sort), 0) + 1 FROM plants").fetchone()[0]
    db.execute("INSERT INTO plants (slug, name, icon, sort) VALUES (?, ?, ?, ?)",
               (slug, name, icon, sort))
    return db.execute("SELECT id FROM plants WHERE slug = ?", (slug,)).fetchone()[0]


def _seed_switchgear(db):
    if not os.path.exists(SWITCHGEAR_FILE):
        return "file missing, skipped"
    notes = []
    for slug, plant_name, icon, sheet_areas, with_area, with_serial in SWITCHGEAR_TARGETS:
        plant_id = _plant_id(db, slug, plant_name, icon)
        section = db.execute("SELECT id FROM sections WHERE plant_id = ? AND slug = 'switchgear'",
                             (plant_id,)).fetchone()
        if section:
            if db.execute("SELECT 1 FROM motors WHERE section_id = ? LIMIT 1",
                          (section[0],)).fetchone():
                notes.append(f"{plant_name}: SwitchGear already has data, left alone")
                continue
            section_id = section[0]
        else:
            section_id = db.execute(
                "INSERT INTO sections (plant_id, slug, name, description, item_name) "
                "VALUES (?, 'switchgear', 'SwitchGear', ?, 'Panel')",
                (plant_id, "11 kV switchgear panels")).lastrowid
        F.save_fields(db, section_id, _specs(with_area, with_serial))
        fields = F.get_fields(db, section_id)
        rows = []
        for sheet in parse_workbook(SWITCHGEAR_FILE, fields):
            if sheet["name"] in sheet_areas:
                for r in sheet["rows"]:
                    r["area"] = sheet_areas[sheet["name"]] if with_area else ""
                rows += sheet["rows"]
        counts = insert_rows(db, section_id, rows, mode="add")
        summary = f"Loaded {counts['added']} panels into {plant_name} › SwitchGear from SwitchGear_Data.xlsx"
        db.execute("INSERT INTO history (username, action, section_id, summary) "
                   "VALUES ('(system)', 'import', ?, ?)", (section_id, summary))
        notes.append(f"{plant_name}: {counts['added']} panels")
    return "; ".join(notes)


SEEDS = [
    ("switchgear-2026-11", _seed_switchgear),
]


def run_seeds(db):
    db.executescript(SEEDS_SCHEMA)
    done = {r[0] for r in db.execute("SELECT name FROM seeds")}
    for name, func in SEEDS:
        if name in done:
            continue
        summary = func(db)
        db.execute("INSERT INTO seeds (name, summary) VALUES (?, ?)", (name, summary))
        db.commit()
