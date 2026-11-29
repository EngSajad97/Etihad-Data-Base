"""Per-section headers ("fields").

Every section chooses its own headers. A header is either
  * built in: stored in its own column of the items table (tag, area, kw, ...),
    which keeps search, filters, kW totals and photo matching working; its
    label can be renamed, or
  * custom: any header you invent ("Pressure (bar)", "Install date", ...),
    stored in the item's `extra` JSON column under a key like "x_pressure_bar".

Removing a header from a section only hides it: the stored values stay, and
adding the header back shows them again.
"""
import datetime as dt
import json
import re

# key, default label, kind
BUILTIN = [
    ("tag", "Tag", "text"),
    ("area", "Area", "text"),
    ("kw", "kW", "number"),
    ("amps", "Amps", "number"),
    ("rpm", "RPM", "number"),
    ("cable_size", "Cable", "text"),
    ("manufacturer", "Manufacturer", "text"),
    ("motor_type", "Type", "text"),
    ("serial_number", "Serial number", "text"),
    ("nameplate", "Name plate", "text"),
    ("level", "Level", "text"),
    ("qty", "Quantity", "number"),
    ("notes", "Notes", "textarea"),
]
BUILTIN_KEYS = [k for k, _l, _k in BUILTIN]
BUILTIN_KIND = {k: kind for k, _l, kind in BUILTIN}
BUILTIN_LABEL = {k: label for k, label, _k in BUILTIN}
INT_KEYS = {"rpm", "qty"}

KINDS = {"text": "Text", "number": "Number", "textarea": "Long text", "date": "Date"}

# Headers shown in the list for motor sections (and ticked by default for new sections).
LIST_DEFAULT = ["tag", "area", "kw", "amps", "rpm", "cable_size", "manufacturer",
                "motor_type", "level"]

SCHEMA = """
CREATE TABLE IF NOT EXISTS section_fields (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    section_id  INTEGER NOT NULL REFERENCES sections(id) ON DELETE CASCADE,
    key         TEXT NOT NULL,
    label       TEXT NOT NULL,
    kind        TEXT NOT NULL DEFAULT 'text',
    in_list     INTEGER NOT NULL DEFAULT 1,
    sort        INTEGER NOT NULL DEFAULT 0,
    UNIQUE (section_id, key)
);
"""


def motor_field_specs():
    """The headers motor sections had before headers became configurable."""
    return [{"key": k, "label": label, "kind": kind, "in_list": k in LIST_DEFAULT}
            for k, label, kind in BUILTIN]


def ensure_default_fields(db):
    """Sections made before configurable headers get the motor headers."""
    for (sid,) in db.execute("SELECT id FROM sections WHERE id NOT IN "
                             "(SELECT section_id FROM section_fields)").fetchall():
        save_fields(db, sid, motor_field_specs())


def get_fields(db, section_id):
    rows = db.execute("SELECT * FROM section_fields WHERE section_id = ? ORDER BY sort, id",
                      (section_id,)).fetchall()
    return [{"id": r["id"], "key": r["key"], "label": r["label"], "kind": r["kind"],
             "in_list": bool(r["in_list"]), "builtin": r["key"] in BUILTIN_KIND} for r in rows]


def custom_key(label, taken):
    base = "x_" + (re.sub(r"[^a-z0-9]+", "_", label.lower()).strip("_") or "field")
    key, n = base, 2
    while key in taken:
        key, n = f"{base}_{n}", n + 1
    return key


def save_fields(db, section_id, specs):
    """Replace a section's headers with `specs` (list of dicts, in display order).

    Each spec: key (built-in key, existing custom key, or None for a new custom
    header), label, kind, in_list. "tag" is always kept, first.
    """
    # Keys kept by this save. A custom header that is removed and later added back
    # with the same name gets the same key again, so its old values reappear.
    taken = {spec.get("key") for spec in specs if spec.get("key")}
    clean, seen = [], set()
    for spec in specs:
        label = (spec.get("label") or "").strip()
        key = spec.get("key") or None
        if key in BUILTIN_KIND:
            kind = BUILTIN_KIND[key]
            label = label or BUILTIN_LABEL[key]
        else:
            if not label:
                continue
            kind = spec.get("kind") if spec.get("kind") in KINDS else "text"
            if not key or not key.startswith("x_"):
                key = custom_key(label, taken | seen)
        if key in seen:
            continue
        seen.add(key)
        clean.append((key, label[:60], kind, 1 if spec.get("in_list") else 0))
    if "tag" not in seen:
        clean.insert(0, ("tag", BUILTIN_LABEL["tag"], "text", 1))
    else:  # tag first and always listed
        tag = next(c for c in clean if c[0] == "tag")
        clean.remove(tag)
        clean.insert(0, (tag[0], tag[1], tag[2], 1))
    db.execute("DELETE FROM section_fields WHERE section_id = ?", (section_id,))
    for sort, (key, label, kind, in_list) in enumerate(clean):
        db.execute("INSERT INTO section_fields (section_id, key, label, kind, in_list, sort) "
                   "VALUES (?, ?, ?, ?, ?, ?)", (section_id, key, label, kind, in_list, sort))
    return clean


def specs_from_form(form):
    """Read the header editor: parallel lists f_key[], f_label[], f_kind[] plus
    checkboxes f_use_<n> / f_list_<n> where n is the row number."""
    keys = form.getlist("f_key")
    labels = form.getlist("f_label")
    kinds = form.getlist("f_kind")
    rows = form.getlist("f_row")
    specs = []
    for i, row in enumerate(rows):
        key = keys[i] if i < len(keys) else ""
        if key != "tag" and not form.get(f"f_use_{row}"):
            continue
        specs.append({"key": key or None, "label": labels[i] if i < len(labels) else "",
                      "kind": kinds[i] if i < len(kinds) else "text",
                      "in_list": key == "tag" or bool(form.get(f"f_list_{row}"))})
    return specs


# ---- values ---------------------------------------------------------------

def extra_of(item):
    raw = item["extra"] if item is not None and "extra" in item.keys() else None
    try:
        return json.loads(raw) if raw else {}
    except ValueError:
        return {}


def get_value(item, key, extra=None):
    if key in BUILTIN_KIND:
        try:
            return item[key]
        except (KeyError, IndexError):
            return None
    return (extra if extra is not None else extra_of(item)).get(key)


def format_value(value, kind):
    if value is None or value == "":
        return None
    if kind == "number" and isinstance(value, (int, float)):
        return f"{value:g}"
    return str(value)


def _number(raw, key, label):
    try:
        number = float(raw)
    except ValueError:
        raise ValueError(f"“{label}” must be a number") from None
    return int(round(number)) if key in INT_KEYS else number


def parse_form(form, fields):
    """Form -> ({built-in column: value}, {custom key: value}) for this section's headers."""
    columns, extra = {}, {}
    for f in fields:
        raw = (form.get(f["key"]) or "").strip()
        if f["kind"] == "number":
            value = _number(raw, f["key"], f["label"]) if raw else None
        elif f["kind"] == "date" and raw:
            try:
                value = dt.date.fromisoformat(raw).isoformat()
            except ValueError:
                raise ValueError(f"“{f['label']}” must be a date") from None
        else:
            value = raw or None
        (columns if f["builtin"] else extra)[f["key"]] = value
    if not columns.get("tag"):
        tag_label = next((f["label"] for f in fields if f["key"] == "tag"), "Tag")
        raise ValueError(f"“{tag_label}” is required")
    return columns, extra


def merged_extra(item, new_extra):
    """Keep values of hidden custom headers when saving the visible ones."""
    data = extra_of(item) if item is not None else {}
    for key, value in new_extra.items():
        if value is None or value == "":
            data.pop(key, None)
        else:
            data[key] = value
    return json.dumps(data, ensure_ascii=False) if data else None


def diff(item, columns, extra, fields):
    """[(label, old, new)] for this section's headers whose value changed."""
    old_extra = extra_of(item)
    changes = []
    for f in fields:
        before = get_value(item, f["key"], old_extra)
        after = (columns if f["builtin"] else extra).get(f["key"])
        if (before in (None, "") and after in (None, "")) or before == after:
            continue
        changes.append([f["label"], before, after])
    return changes
