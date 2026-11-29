import os
import sqlite3

from flask import g, has_app_context

DB_PATH = os.environ.get("MOTOR_DB", os.path.join("instance", "motors.db"))

SCHEMA = """
CREATE TABLE IF NOT EXISTS motors (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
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
    get_db().executescript(SCHEMA)
