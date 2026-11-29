import os
import sqlite3

from flask import g, has_app_context

DB_PATH = os.environ.get("MOTOR_DB", os.path.join("instance", "motors.db"))

PLANTS = [
    # (slug, name, icon)
    ("sugar", "Sugar Plant", "🍬"),
    ("extraction", "Extraction Plant", "🌻"),
    ("flour-mill", "Flour Mill Plant", "🌾"),
    ("oil", "Oil Plant", "🛢️"),
    ("transport", "Transport Section", "🚚"),
    ("port", "Port Section", "⚓"),
]
# Where the original motor data (MOTOR_DATA_1.xlsx) lives.
DEFAULT_PLANT = "extraction"
DEFAULT_SECTION = ("motor-data", "Motor Data")

SCHEMA = """
CREATE TABLE IF NOT EXISTS plants (
    id    INTEGER PRIMARY KEY AUTOINCREMENT,
    slug  TEXT NOT NULL UNIQUE,
    name  TEXT NOT NULL,
    icon  TEXT,
    sort  INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS sections (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    plant_id    INTEGER NOT NULL REFERENCES plants(id) ON DELETE CASCADE,
    slug        TEXT NOT NULL,
    name        TEXT NOT NULL,
    description TEXT,
    created_at  TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    UNIQUE (plant_id, slug)
);

CREATE TABLE IF NOT EXISTS motors (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    section_id    INTEGER REFERENCES sections(id),
    tag           TEXT NOT NULL,
    area          TEXT NOT NULL,
    kw            REAL,
    amps          REAL,
    cable_size    TEXT,
    rpm           INTEGER,
    manufacturer  TEXT,
    motor_type    TEXT,
    serial_number TEXT,
    nameplate     TEXT,
    level         TEXT,
    qty           INTEGER,
    notes         TEXT,
    source        TEXT NOT NULL DEFAULT 'manual',
    created_at    TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at    TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS idx_motors_tag  ON motors(tag);
CREATE INDEX IF NOT EXISTS idx_motors_area ON motors(area);

CREATE TABLE IF NOT EXISTS users (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    username      TEXT NOT NULL UNIQUE COLLATE NOCASE,
    full_name     TEXT,
    password_hash TEXT NOT NULL,
    role          TEXT NOT NULL DEFAULT 'editor',   -- 'editor' or 'admin'
    active        INTEGER NOT NULL DEFAULT 1,
    created_at    TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    last_login    TEXT
);

-- Who changed what. Names are copied in so history survives deleted users/motors.
CREATE TABLE IF NOT EXISTS history (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    created_at  TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    user_id     INTEGER,
    username    TEXT,
    action      TEXT NOT NULL,
    motor_id    INTEGER,
    section_id  INTEGER,
    summary     TEXT NOT NULL,
    details     TEXT
);
CREATE INDEX IF NOT EXISTS idx_history_motor   ON history(motor_id);
CREATE INDEX IF NOT EXISTS idx_history_section ON history(section_id);

CREATE TABLE IF NOT EXISTS images (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    motor_id      INTEGER NOT NULL REFERENCES motors(id) ON DELETE CASCADE,
    filename      TEXT NOT NULL,
    original_name TEXT,
    caption       TEXT,
    uploaded_at   TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS idx_images_motor ON images(motor_id);
"""

_standalone = None


def _connect():
    os.makedirs(os.path.dirname(DB_PATH) or ".", exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def get_db():
    """One connection per request inside Flask, a shared one for scripts."""
    global _standalone
    if has_app_context():
        if "db" not in g:
            g.db = _connect()
        return g.db
    if _standalone is None:
        _standalone = _connect()
    return _standalone


def close_db(_exc=None):
    conn = g.pop("db", None)
    if conn is not None:
        conn.close()


def init_db():
    """Create tables, and upgrade databases made before plants/sections existed."""
    db = get_db()
    db.executescript(SCHEMA)
    cols = {r["name"] for r in db.execute("PRAGMA table_info(motors)")}
    if "section_id" not in cols:
        db.execute("ALTER TABLE motors ADD COLUMN section_id INTEGER REFERENCES sections(id)")
    db.execute("CREATE INDEX IF NOT EXISTS idx_motors_section ON motors(section_id)")
    for sort, (slug, name, icon) in enumerate(PLANTS):
        db.execute("INSERT OR IGNORE INTO plants (slug, name, icon, sort) VALUES (?, ?, ?, ?)",
                   (slug, name, icon, sort))
    section_id = default_section_id()
    # Motors from before the upgrade belong to Extraction Plant > Motor Data.
    db.execute("UPDATE motors SET section_id = ? WHERE section_id IS NULL", (section_id,))
    db.commit()


def default_section_id():
    db = get_db()
    plant_id = db.execute("SELECT id FROM plants WHERE slug = ?", (DEFAULT_PLANT,)).fetchone()[0]
    slug, name = DEFAULT_SECTION
    db.execute("INSERT OR IGNORE INTO sections (plant_id, slug, name) VALUES (?, ?, ?)",
               (plant_id, slug, name))
    return db.execute("SELECT id FROM sections WHERE plant_id = ? AND slug = ?",
                      (plant_id, slug)).fetchone()[0]
