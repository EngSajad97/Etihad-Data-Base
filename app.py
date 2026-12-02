"""Etihad equipment database: plants > sections > items (with photos).

Each section chooses its own headers (see fields.py), so a section can hold
motors, valves, pumps or anything else.
"""
import io
import json
import os
import re
import shutil
import time
import uuid
import zipfile

from flask import (Flask, abort, flash, g, redirect, render_template, request,
                   send_file, send_from_directory, url_for)
from openpyxl import Workbook
from werkzeug.utils import secure_filename

import accounts
import backups
import fields as F
import seeds
from accounts import editor_required, is_admin, log_action
from db import DB_PATH, close_db, find_default_section_id, get_db, init_db
from images import (best_match, build_targets, is_image_name, remove_if_unused,
                    store_image)
from import_excel import ExcelError, insert_rows, parse_workbook

UPLOAD_DIR = os.environ.get("MOTOR_UPLOADS", os.path.join("instance", "uploads"))
PENDING_DIR = os.path.join(UPLOAD_DIR, "_pending")
DOCS_DIR = os.path.join(UPLOAD_DIR, "docs")
DOC_MAX_BYTES = 60 * 1024 * 1024
DOC_IMAGE_EXT = {".jpg", ".jpeg", ".png", ".webp", ".gif"}
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
PLANT_ICONS = ["🏭", "🍬", "🌻", "🌾", "🛢️", "🚚", "⚓", "⚡", "💧", "🔥", "🧪", "📦", "🏗️", "⚙"]

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "change-me-in-production")
app.config["MAX_CONTENT_LENGTH"] = 500 * 1024 * 1024  # bulk photo uploads
app.config["MAX_FORM_PARTS"] = 5000
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_SECURE"] = os.environ.get("RENDER") is not None
app.teardown_appcontext(close_db)

accounts.init_app(app)


@app.before_request
def _daily_backup():
    """The automatic daily snapshot, taken by the first request after it's due."""
    try:
        if backups.daily_if_due(DB_PATH):
            backups.empty_old_trash(UPLOAD_DIR)
    except Exception:  # a backup problem must never take the site down
        app.logger.exception("Automatic backup failed")


def setup():
    os.makedirs(UPLOAD_DIR, exist_ok=True)
    first_run = not os.path.exists(DB_PATH)
    with app.app_context():
        init_db()
        accounts.bootstrap_admin()
        if first_run and os.path.exists("data/MOTOR_DATA_1.xlsx"):
            from import_excel import import_workbook
            import_workbook("data/MOTOR_DATA_1.xlsx")
        seeds.run_seeds(get_db())


# ---- helpers --------------------------------------------------------------

def slugify(text, fallback="section"):
    return re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-") or fallback


def unique_slug(table, name, scope_sql="", scope_args=(), fallback="section"):
    base = slug = slugify(name, fallback)
    n = 2
    while get_db().execute(f"SELECT 1 FROM {table} WHERE slug = ? {scope_sql}",
                           (slug, *scope_args)).fetchone():
        slug, n = f"{base}-{n}", n + 1
    return slug


def plural(n, word):
    word = (word or "item").lower()
    if n == 1:
        return f"{n} {word}"
    if word.endswith(("s", "x", "ch", "sh")):
        return f"{n} {word}es"
    if word.endswith("y") and word[-2:-1] not in "aeiou":
        return f"{n} {word[:-1]}ies"
    return f"{n} {word}s"


def item_word(_section=None):
    """What one row is called on the pages: always "Item" ("+ Add item", "6 Items")."""
    return "Item"


def section_fields(section_id):
    cache = g.setdefault("fields", {})
    if section_id not in cache:
        cache[section_id] = F.get_fields(get_db(), section_id)
    return cache[section_id]


def has_field(fields, key):
    return any(f["key"] == key for f in fields)


def distinct(column, section_id):
    rows = get_db().execute(
        f"SELECT DISTINCT {column} FROM motors WHERE section_id = ? AND {column} IS NOT NULL "
        f"AND {column} != '' ORDER BY {column}", (section_id,))
    return [r[0] for r in rows]


def get_plant(plant_slug):
    plant = get_db().execute("SELECT * FROM plants WHERE slug = ?", (plant_slug,)).fetchone()
    if plant is None:
        abort(404)
    return plant


def get_section(plant_slug, section_slug):
    plant = get_plant(plant_slug)
    section = get_db().execute(
        "SELECT s.*, ? AS plant_slug, ? AS plant_name FROM sections s "
        "WHERE s.plant_id = ? AND s.slug = ?",
        (plant["slug"], plant["name"], plant["id"], section_slug)).fetchone()
    if section is None:
        abort(404)
    return plant, section


def section_by_id(section_id):
    row = get_db().execute(
        "SELECT s.*, p.slug AS plant_slug, p.name AS plant_name FROM sections s "
        "JOIN plants p ON p.id = s.plant_id WHERE s.id = ?", (section_id,)).fetchone()
    if row is None:
        abort(404)
    return row


def section_url(section, **args):
    return url_for("section_page", plant_slug=section["plant_slug"],
                   section_slug=section["slug"], **args)


def get_motor(motor_id):
    motor = get_db().execute("SELECT * FROM motors WHERE id = ?", (motor_id,)).fetchone()
    if motor is None:
        abort(404)
    return motor


def cell_value(item, field):
    return F.format_value(F.get_value(item, field["key"]), field["kind"])


# Line icons (static/icons.svg). Plants keep their emoji in the database; the pages
# draw the matching line icon instead.
PLANT_ICON_NAMES = {"🏭": "factory", "🍬": "candy", "🌻": "flower", "🌾": "wheat", "🛢️": "fuel",
                    "🚚": "truck", "⚓": "anchor", "⚡": "zap", "💧": "droplet", "🔥": "flame",
                    "🧪": "flask-conical", "📦": "package", "🏗️": "construction", "⚙": "cog"}
ICON_VERSION = str(int(os.path.getmtime(os.path.join(app.static_folder, "icons.svg"))))


def icon(name, cls=""):
    from markupsafe import Markup
    href = url_for("static", filename="icons.svg") + f"?v={ICON_VERSION}#i-{name}"
    return Markup(f'<svg class="i {cls}" aria-hidden="true" focusable="false"><use href="{href}"/></svg>')


def plant_icon(emoji):
    return PLANT_ICON_NAMES.get(emoji or "", "factory")


def asset(filename):
    """A static file URL that changes when the file does, so browsers never keep an old style.css."""
    try:
        v = int(os.path.getmtime(os.path.join(app.static_folder, filename)))
    except OSError:
        v = 0
    return url_for("static", filename=filename) + f"?v={v}"


@app.context_processor
def inject_nav():
    """Plants and their sections for the side menu (one small query per page)."""
    def nav_tree():
        if "nav_tree" not in g:
            rows = get_db().execute(
                "SELECT p.id AS pid, p.slug AS pslug, p.name AS pname, p.icon AS picon, "
                "s.slug AS sslug, s.name AS sname FROM plants p LEFT JOIN sections s ON s.plant_id = p.id "
                "ORDER BY p.sort, p.id, s.name").fetchall()
            tree, by_id = [], {}
            for r in rows:
                if r["pid"] not in by_id:
                    by_id[r["pid"]] = {"slug": r["pslug"], "name": r["pname"], "icon": r["picon"],
                                       "sections": []}
                    tree.append(by_id[r["pid"]])
                if r["sslug"]:
                    by_id[r["pid"]]["sections"].append({"slug": r["sslug"], "name": r["sname"]})
            g.nav_tree = tree
        return g.nav_tree
    return {"nav_tree": nav_tree}


app.jinja_env.globals.update(section_url=section_url, plural=plural, item_word=item_word,
                             cell_value=cell_value, KINDS=F.KINDS, PLANT_ICONS=PLANT_ICONS,
                             icon=icon, plant_icon=plant_icon, asset=asset)

SEARCH_COLUMNS = ["tag", "area", "cable_size", "manufacturer", "motor_type",
                  "serial_number", "nameplate", "level", "notes", "extra"]


def search_items(section_id, args):
    fields = section_fields(section_id)
    sql = ["SELECT m.*, (SELECT filename FROM images i WHERE i.motor_id = m.id "
           "ORDER BY i.id LIMIT 1) AS thumb, (SELECT COUNT(*) FROM images i "
           "WHERE i.motor_id = m.id) AS image_count FROM motors m WHERE m.section_id = ?"]
    params = [section_id]
    q = args.get("q", "").strip()
    if q:
        sql.append("AND (" + " OR ".join(f"m.{c} LIKE ?" for c in SEARCH_COLUMNS) + ")")
        params += [f"%{q}%"] * len(SEARCH_COLUMNS)
    for col in ("area", "manufacturer"):
        if args.get(col) and has_field(fields, col):
            sql.append(f"AND m.{col} = ?")
            params.append(args[col])
    if has_field(fields, "kw"):
        for key, op in (("kw_min", ">="), ("kw_max", "<=")):
            try:
                value = float(args.get(key, ""))
            except ValueError:
                continue
            sql.append(f"AND m.kw {op} ?")
            params.append(value)
    if args.get("photos") == "with":
        sql.append("AND EXISTS (SELECT 1 FROM images i WHERE i.motor_id = m.id)")
    elif args.get("photos") == "without":
        sql.append("AND NOT EXISTS (SELECT 1 FROM images i WHERE i.motor_id = m.id)")
    sort = {"tag": "m.tag", "kw": "m.kw DESC", "area": "m.area, m.tag"}.get(
        args.get("sort"), "m.area, m.id")
    sql.append(f"ORDER BY {sort}")
    return get_db().execute(" ".join(sql), params).fetchall()


def delete_items(where_sql, args):
    """Delete items (and photos no longer used by anything). Returns item count."""
    db = get_db()
    ids = [r[0] for r in db.execute(f"SELECT id FROM motors WHERE {where_sql}", args)]
    if not ids:
        return 0
    marks = ",".join("?" * len(ids))
    files = {r[0] for r in db.execute(
        f"SELECT filename FROM images WHERE motor_id IN ({marks})", ids)}
    db.execute(f"DELETE FROM images WHERE motor_id IN ({marks})", ids)
    db.execute(f"DELETE FROM motors WHERE id IN ({marks})", ids)
    for filename in files:
        remove_if_unused(db, filename, UPLOAD_DIR)
    return len(ids)


def save_images(motor_id, files, log=True):
    saved = 0
    db = get_db()
    for f in files:
        if not f or not f.filename:
            continue
        if not is_image_name(f.filename):
            flash(f"Skipped {f.filename}: not an image", "error")
            continue
        name = store_image(f.stream, f.filename, UPLOAD_DIR)
        db.execute("INSERT INTO images (motor_id, filename, original_name) VALUES (?, ?, ?)",
                   (motor_id, name, secure_filename(f.filename)))
        saved += 1
    if saved and log:
        motor = get_motor(motor_id)
        log_action("photo", f"Added {saved} photo{'s' if saved != 1 else ''} to {motor['tag']}",
                   motor_id=motor_id, section_id=motor["section_id"])
    db.commit()
    return saved


def header_editor_rows(fields=None):
    """Rows for the header editor: the section's headers (or the defaults for a
    new section), followed by the built-in headers it doesn't use."""
    rows = []
    if fields is None:
        for key, label, kind in F.BUILTIN:
            on = key in F.LIST_DEFAULT
            rows.append({"key": key, "label": label, "kind": kind, "builtin": True,
                         "use": on, "in_list": on})
        return rows
    used = set()
    for f in fields:
        rows.append({**f, "use": True})
        used.add(f["key"])
    for key, label, kind in F.BUILTIN:
        if key not in used:
            rows.append({"key": key, "label": label, "kind": kind, "builtin": True,
                         "use": False, "in_list": True})
    return rows


def confirm_matches(expected):
    typed = request.form.get("confirm_name", "").strip().casefold()
    return typed == expected.strip().casefold()


# ---- home & plants --------------------------------------------------------

@app.route("/")
def index():
    if request.args:  # old links like /?area=BOILER pointed at the motor list
        sid = find_default_section_id()
        if sid:
            return redirect(section_url(section_by_id(sid), **request.args))
    db = get_db()
    plants = db.execute(
        "SELECT p.*, (SELECT COUNT(*) FROM sections s WHERE s.plant_id = p.id) AS sections, "
        "(SELECT COUNT(*) FROM motors m JOIN sections s ON s.id = m.section_id "
        " WHERE s.plant_id = p.id) AS items, "
        "(SELECT COUNT(*) FROM images i JOIN motors m ON m.id = i.motor_id JOIN sections s "
        " ON s.id = m.section_id WHERE s.plant_id = p.id) AS photos FROM plants p "
        "ORDER BY p.sort, p.id").fetchall()
    totals = {
        "items": db.execute("SELECT COUNT(*) FROM motors").fetchone()[0],
        "sections": db.execute("SELECT COUNT(*) FROM sections").fetchone()[0],
        "photos": db.execute("SELECT COUNT(*) FROM images").fetchone()[0],
        "drawings": db.execute("SELECT COUNT(*) FROM documents").fetchone()[0],
    }
    recent = []
    if accounts.can_edit():
        recent = db.execute(
            "SELECT h.*, s.name AS section_name, s.slug AS section_slug, p.slug AS plant_slug "
            "FROM history h LEFT JOIN sections s ON s.id = h.section_id "
            "LEFT JOIN plants p ON p.id = s.plant_id ORDER BY h.id DESC LIMIT 6").fetchall()
    return render_template("home.html", plants=plants, totals=totals, recent=recent)


@app.route("/plants", methods=["POST"])
@accounts.admin_required
def plant_new():
    name = request.form.get("name", "").strip()
    if not name:
        flash("Please enter a plant name", "error")
        return redirect(url_for("index"))
    db = get_db()
    slug = unique_slug("plants", name, fallback="plant")
    sort = db.execute("SELECT COALESCE(MAX(sort), 0) + 1 FROM plants").fetchone()[0]
    icon = request.form.get("icon") or "🏭"
    db.execute("INSERT INTO plants (slug, name, icon, sort) VALUES (?, ?, ?, ?)",
               (slug, name[:80], icon[:8], sort))
    log_action("plant", f"Added plant {name}")
    db.commit()
    flash(f"Plant “{name}” added", "ok")
    return redirect(url_for("plant_page", plant_slug=slug))


@app.route("/plant/<plant_slug>")
def plant_page(plant_slug):
    plant = get_plant(plant_slug)
    sections = get_db().execute(
        "SELECT s.*, (SELECT COUNT(*) FROM motors m WHERE m.section_id = s.id) AS items, "
        "(SELECT COUNT(*) FROM images i JOIN motors m ON m.id = i.motor_id "
        " WHERE m.section_id = s.id) AS photos, "
        "(SELECT COUNT(*) FROM documents d WHERE d.section_id = s.id) AS drawings "
        "FROM sections s WHERE s.plant_id = ? "
        "ORDER BY s.name", (plant["id"],)).fetchall()
    total = sum(s["items"] for s in sections)
    plants = get_db().execute("SELECT id, name FROM plants ORDER BY sort, id").fetchall()
    return render_template("plant.html", plant=plant, sections=sections, total_items=total,
                           header_rows=header_editor_rows(), plants=plants)


@app.route("/plant/<plant_slug>/edit", methods=["POST"])
@accounts.admin_required
def plant_edit(plant_slug):
    plant = get_plant(plant_slug)
    name = request.form.get("name", "").strip() or plant["name"]
    icon = (request.form.get("icon") or plant["icon"] or "🏭")[:8]
    db = get_db()
    try:
        position = int(request.form.get("position", ""))
    except ValueError:
        position = None
    db.execute("UPDATE plants SET name = ?, icon = ? WHERE id = ?", (name[:80], icon, plant["id"]))
    if position is not None:  # move to a 1-based position on the home page
        order = [r[0] for r in db.execute("SELECT id FROM plants ORDER BY sort, id")
                 if r[0] != plant["id"]]
        order.insert(max(0, min(position - 1, len(order))), plant["id"])
        for sort, pid in enumerate(order):
            db.execute("UPDATE plants SET sort = ? WHERE id = ?", (sort, pid))
    if name != plant["name"]:
        log_action("plant", f"Renamed plant {plant['name']} to {name}")
    db.commit()
    flash("Plant updated", "ok")
    return redirect(url_for("plant_page", plant_slug=plant_slug))


@app.route("/plant/<plant_slug>/delete", methods=["POST"])
@accounts.admin_required
def plant_delete(plant_slug):
    plant = get_plant(plant_slug)
    if not confirm_matches(plant["name"]):
        flash(f"To delete, type the plant name exactly: {plant['name']}", "error")
        return redirect(url_for("plant_page", plant_slug=plant_slug))
    db = get_db()
    n_items = delete_items("section_id IN (SELECT id FROM sections WHERE plant_id = ?)",
                           (plant["id"],))
    n_sections = db.execute("SELECT COUNT(*) FROM sections WHERE plant_id = ?",
                            (plant["id"],)).fetchone()[0]
    db.execute("DELETE FROM section_fields WHERE section_id IN "
               "(SELECT id FROM sections WHERE plant_id = ?)", (plant["id"],))
    _delete_documents("section_id IN (SELECT id FROM sections WHERE plant_id = ?)", (plant["id"],))
    db.execute("DELETE FROM sections WHERE plant_id = ?", (plant["id"],))
    db.execute("DELETE FROM plants WHERE id = ?", (plant["id"],))
    log_action("plant", f"Deleted plant {plant['name']} with {n_sections} section(s) "
               f"and {n_items} item(s)")
    db.commit()
    flash(f"Plant “{plant['name']}” deleted", "ok")
    return redirect(url_for("index"))


# ---- sections -------------------------------------------------------------

@app.route("/plant/<plant_slug>/sections", methods=["POST"])
@editor_required
def section_new(plant_slug):
    plant = get_plant(plant_slug)
    name = request.form.get("name", "").strip()
    if not name:
        flash("Please enter a section name", "error")
        return redirect(url_for("plant_page", plant_slug=plant_slug))
    db = get_db()
    slug = unique_slug("sections", name, "AND plant_id = ?", (plant["id"],))
    item_name = request.form.get("item_name", "").strip()[:40] or "Item"
    cur = db.execute(
        "INSERT INTO sections (plant_id, slug, name, description, item_name) VALUES (?, ?, ?, ?, ?)",
        (plant["id"], slug, name[:80], request.form.get("description", "").strip() or None,
         item_name))
    saved = F.save_fields(db, cur.lastrowid, F.specs_from_form(request.form))
    log_action("section", f"Added section {name} to {plant['name']} "
               f"({len(saved)} headers: {', '.join(s[1] for s in saved)})",
               section_id=cur.lastrowid)
    db.commit()
    flash(f"Section “{name}” added", "ok")
    return redirect(url_for("section_page", plant_slug=plant_slug, section_slug=slug))


@app.route("/plant/<plant_slug>/<section_slug>/rename", methods=["POST"])
@editor_required
def section_rename(plant_slug, section_slug):
    _plant, section = get_section(plant_slug, section_slug)
    name = request.form.get("name", "").strip() or section["name"]
    item_name = request.form.get("item_name", "").strip()[:40] or item_word(section)
    db = get_db()
    db.execute("UPDATE sections SET name = ?, description = ?, item_name = ? WHERE id = ?",
               (name[:80], request.form.get("description", "").strip() or None, item_name,
                section["id"]))
    try:
        new_plant = int(request.form.get("plant_id", ""))
    except ValueError:
        new_plant = section["plant_id"]
    target = db.execute("SELECT * FROM plants WHERE id = ?", (new_plant,)).fetchone()
    slug = section["slug"]
    if target and target["id"] != section["plant_id"]:
        slug = unique_slug("sections", section["slug"], "AND plant_id = ?", (target["id"],))
        db.execute("UPDATE sections SET plant_id = ?, slug = ? WHERE id = ?",
                   (target["id"], slug, section["id"]))
        log_action("section", f"Moved section {name} from {_plant['name']} to {target['name']}",
                   section_id=section["id"])
        plant_slug = target["slug"]
    if name != section["name"]:
        log_action("section", f"Renamed section {section['name']} to {name}",
                   section_id=section["id"])
    db.commit()
    flash("Section updated", "ok")
    return redirect(url_for("section_page", plant_slug=plant_slug, section_slug=slug))


@app.route("/plant/<plant_slug>/<section_slug>/headers", methods=["POST"])
@editor_required
def section_headers(plant_slug, section_slug):
    _plant, section = get_section(plant_slug, section_slug)
    db = get_db()
    before = [f["label"] for f in section_fields(section["id"])]
    saved = F.save_fields(db, section["id"], F.specs_from_form(request.form))
    after = [s[1] for s in saved]
    if before != after:
        log_action("section", f"Changed headers of {section['name']}",
                   section_id=section["id"], details=[["Headers", ", ".join(before), ", ".join(after)]])
    db.commit()
    flash("Headers saved", "ok")
    return redirect(url_for("section_page", plant_slug=plant_slug, section_slug=section_slug))


@app.route("/plant/<plant_slug>/<section_slug>/delete", methods=["POST"])
@editor_required
def section_delete(plant_slug, section_slug):
    plant, section = get_section(plant_slug, section_slug)
    db = get_db()
    count = db.execute("SELECT COUNT(*) FROM motors WHERE section_id = ?",
                       (section["id"],)).fetchone()[0]
    back = url_for("section_page", plant_slug=plant_slug, section_slug=section_slug)
    if count:
        if not is_admin():
            flash("Only an admin can delete a section that still has items.", "error")
            return redirect(back)
        if not confirm_matches(section["name"]):
            flash(f"To delete, type the section name exactly: {section['name']}", "error")
            return redirect(back)
        delete_items("section_id = ?", (section["id"],))
    db.execute("DELETE FROM section_fields WHERE section_id = ?", (section["id"],))
    _delete_documents("section_id = ?", (section["id"],))
    db.execute("DELETE FROM sections WHERE id = ?", (section["id"],))
    log_action("section", f"Deleted section {section['name']} from {plant['name']}"
               + (f" with {plural(count, item_word(section))}" if count else ""))
    db.commit()
    flash(f"Section “{section['name']}” deleted", "ok")
    return redirect(url_for("plant_page", plant_slug=plant_slug))


@app.route("/plant/<plant_slug>/<section_slug>/bulk-delete", methods=["POST"])
@editor_required
def section_bulk_delete(plant_slug, section_slug):
    _plant, section = get_section(plant_slug, section_slug)
    back = request.form.get("back", "")
    if not back.startswith("/") or back.startswith("//"):
        back = section_url(section)
    ids = sorted({int(i) for i in request.form.getlist("ids") if i.isdigit()})
    db = get_db()
    rows = db.execute(f"SELECT id, tag, area FROM motors WHERE section_id = ? AND id IN "
                      f"({','.join('?' * len(ids))})", [section["id"], *ids]).fetchall() if ids else []
    if not rows:
        flash("Nothing selected", "error")
        return redirect(back)
    snap = backups.snapshot(DB_PATH, "before-delete")
    count = delete_items(f"section_id = ? AND id IN ({','.join('?' * len(rows))})",
                         [section["id"], *[r["id"] for r in rows]])
    word = item_word(section)
    tags = [r["tag"] + (f" ({r['area']})" if r["area"] else "") for r in rows]
    log_action("motor", f"Deleted {plural(count, word)}: " + ", ".join(tags[:10])
               + (f" and {len(tags) - 10} more" if len(tags) > 10 else ""),
               section_id=section["id"], details=[[word, t, None] for t in tags])
    db.commit()
    when = f"{snap[3:7]}-{snap[7:9]}-{snap[9:11]} {snap[12:14]}:{snap[14:16]} UTC"
    flash(f"Deleted {plural(count, word)}. A snapshot was saved first ({when}), "
          "so an admin can undo this from Backups.", "ok")
    return redirect(back)


@app.route("/plant/<plant_slug>/<section_slug>")
def section_page(plant_slug, section_slug):
    plant, section = get_section(plant_slug, section_slug)
    sid = section["id"]
    fields = section_fields(sid)
    items = search_items(sid, request.args)
    db = get_db()
    stats = {
        "items": db.execute("SELECT COUNT(*) FROM motors WHERE section_id = ?", (sid,)).fetchone()[0],
        "photos": db.execute("SELECT COUNT(*) FROM images i JOIN motors m ON m.id = i.motor_id "
                             "WHERE m.section_id = ?", (sid,)).fetchone()[0],
    }
    if has_field(fields, "area"):
        stats["areas"] = db.execute("SELECT COUNT(DISTINCT area) FROM motors WHERE section_id = ? "
                                    "AND area != ''", (sid,)).fetchone()[0]
    if has_field(fields, "kw"):
        stats["kw"] = db.execute("SELECT COALESCE(SUM(kw), 0) FROM motors WHERE section_id = ?",
                                 (sid,)).fetchone()[0]
    plants = db.execute("SELECT id, name FROM plants ORDER BY sort, id").fetchall()
    documents = db.execute("SELECT * FROM documents WHERE section_id = ? ORDER BY sort, id",
                           (sid,)).fetchall()
    return render_template(
        "section.html", documents=documents, plant=plant, section=section, items=items, stats=stats,
        fields=fields, list_fields=[f for f in fields if f["in_list"]],
        has=lambda key: has_field(fields, key),
        areas=distinct("area", sid) if has_field(fields, "area") else [],
        manufacturers=distinct("manufacturer", sid) if has_field(fields, "manufacturer") else [],
        args=request.args, header_rows=header_editor_rows(fields), plants=plants)


# ---- items ----------------------------------------------------------------

@app.route("/motor/<int:motor_id>")
def motor_detail(motor_id):
    motor = get_motor(motor_id)
    db = get_db()
    images = db.execute("SELECT * FROM images WHERE motor_id = ? ORDER BY id", (motor_id,)).fetchall()
    changes = db.execute("SELECT * FROM history WHERE motor_id = ? ORDER BY id DESC LIMIT 10",
                         (motor_id,)).fetchall()
    return render_template("motor.html", motor=motor, images=images,
                           fields=section_fields(motor["section_id"]),
                           section=section_by_id(motor["section_id"]), changes=changes)


def _form_context(section):
    sid = section["id"]
    return {"fields": section_fields(sid), "section": section,
            "areas": distinct("area", sid), "manufacturers": distinct("manufacturer", sid)}


@app.route("/motor/new", methods=["GET", "POST"])
@editor_required
def motor_new():
    try:
        section = section_by_id(int(request.values.get("section", "")))
    except ValueError:
        abort(400)
    fields = section_fields(section["id"])
    values = {"area": request.args.get("area")}
    if request.method == "POST":
        try:
            columns, extra = F.parse_form(request.form, fields)
        except ValueError as e:
            flash(str(e), "error")
            values = request.form
        else:
            db = get_db()
            columns.setdefault("area", "")
            columns["area"] = columns["area"] or ""
            cols = list(columns)
            cur = db.execute(
                f"INSERT INTO motors (section_id, {', '.join(cols)}, extra) "
                f"VALUES (?, {', '.join('?' * len(cols))}, ?)",
                [section["id"]] + [columns[c] for c in cols] + [F.merged_extra(None, extra)])
            log_action("motor", f"Added {item_word(section).lower()} {columns['tag']}",
                       motor_id=cur.lastrowid, section_id=section["id"])
            db.commit()
            save_images(cur.lastrowid, request.files.getlist("images"), log=False)
            flash(f"{item_word(section)} {columns['tag']} added", "ok")
            return redirect(url_for("motor_detail", motor_id=cur.lastrowid))
    return render_template("form.html", values=values, is_new=True, get=_getter(values),
                           **_form_context(section))


def _getter(source):
    """Value lookup for the form: a stored item, a dict, or the submitted form."""
    if hasattr(source, "keys") and "extra" in source.keys():
        extra = F.extra_of(source)
        return lambda key: F.get_value(source, key, extra)
    return lambda key: source.get(key) if hasattr(source, "get") else None


@app.route("/motor/<int:motor_id>/edit", methods=["GET", "POST"])
@editor_required
def motor_edit(motor_id):
    motor = get_motor(motor_id)
    section = section_by_id(motor["section_id"])
    fields = section_fields(section["id"])
    source = motor
    if request.method == "POST":
        try:
            columns, extra = F.parse_form(request.form, fields)
        except ValueError as e:
            flash(str(e), "error")
            source = request.form
        else:
            db = get_db()
            if "area" in columns:
                columns["area"] = columns["area"] or ""
            changes = F.diff(motor, columns, extra, fields)
            cols = list(columns)
            db.execute(
                f"UPDATE motors SET {', '.join(c + ' = ?' for c in cols)}, extra = ?, "
                "updated_at = CURRENT_TIMESTAMP WHERE id = ?",
                [columns[c] for c in cols] + [F.merged_extra(motor, extra), motor_id])
            if changes:
                log_action("motor", f"Edited {item_word(section).lower()} {columns['tag']}: "
                           + ", ".join(ch[0] for ch in changes),
                           motor_id=motor_id, section_id=section["id"], details=changes)
            db.commit()
            flash("Changes saved" if changes else "No changes", "ok")
            return redirect(url_for("motor_detail", motor_id=motor_id))
    return render_template("form.html", values=source, motor=motor, motor_id=motor_id,
                           is_new=False, get=_getter(source), **_form_context(section))


@app.route("/motor/<int:motor_id>/delete", methods=["POST"])
@editor_required
def motor_delete(motor_id):
    motor = get_motor(motor_id)
    section = section_by_id(motor["section_id"])
    fields = section_fields(section["id"])
    extra = F.extra_of(motor)
    details = [[f["label"], F.get_value(motor, f["key"], extra), None] for f in fields
               if F.get_value(motor, f["key"], extra) not in (None, "")]
    delete_items("id = ?", (motor_id,))
    log_action("motor", f"Deleted {item_word(section).lower()} {motor['tag']}"
               + (f" ({motor['area']})" if motor["area"] else ""),
               section_id=section["id"], details=details)
    get_db().commit()
    flash(f"{item_word(section)} {motor['tag']} deleted", "ok")
    return redirect(section_url(section))


@app.route("/motor/<int:motor_id>/images", methods=["POST"])
@editor_required
def motor_upload(motor_id):
    get_motor(motor_id)
    n = save_images(motor_id, request.files.getlist("images"))
    if n:
        flash(f"{n} photo{'s' if n != 1 else ''} uploaded", "ok")
    return redirect(url_for("motor_detail", motor_id=motor_id))


@app.route("/image/<int:image_id>/delete", methods=["POST"])
@editor_required
def image_delete(image_id):
    db = get_db()
    img = db.execute("SELECT * FROM images WHERE id = ?", (image_id,)).fetchone()
    if img is None:
        abort(404)
    db.execute("DELETE FROM images WHERE id = ?", (image_id,))
    remove_if_unused(db, img["filename"], UPLOAD_DIR)
    motor = get_motor(img["motor_id"])
    log_action("photo", f"Deleted a photo of {motor['tag']}", motor_id=motor["id"],
               section_id=motor["section_id"])
    db.commit()
    flash("Photo deleted", "ok")
    return redirect(url_for("motor_detail", motor_id=img["motor_id"]))


@app.route("/uploads/<path:filename>")
def uploaded_file(filename):
    return send_from_directory(os.path.abspath(UPLOAD_DIR), filename)


# ---- section drawings & documents (e.g. 11 kV SLD) -------------------------

def _delete_documents(where_sql, args):
    db = get_db()
    for (filename,) in db.execute(f"SELECT filename FROM documents WHERE {where_sql}", args).fetchall():
        backups.trash_file(UPLOAD_DIR, "docs/" + filename)
    db.execute(f"DELETE FROM documents WHERE {where_sql}", args)


def _store_document(f):
    """Validate and save an uploaded PDF or image. Returns (filename, kind, size)."""
    name = f.filename or ""
    ext = os.path.splitext(name)[1].lower()
    data = f.read(DOC_MAX_BYTES + 1)
    if len(data) > DOC_MAX_BYTES:
        raise ValueError(f"{name} is larger than {DOC_MAX_BYTES // (1024 * 1024)} MB")
    if ext == ".pdf":
        if not data.startswith(b"%PDF"):
            raise ValueError(f"{name} is not a valid PDF file")
        kind = "pdf"
    elif ext in DOC_IMAGE_EXT:
        kind = "image"
    else:
        raise ValueError("Please upload a PDF, or an image (JPG, PNG)")
    os.makedirs(DOCS_DIR, exist_ok=True)
    stored = f"{uuid.uuid4().hex}{ext}"
    with open(os.path.join(DOCS_DIR, stored), "wb") as out:
        out.write(data)
    return stored, kind, len(data)


def get_document(doc_id):
    doc = get_db().execute("SELECT * FROM documents WHERE id = ?", (doc_id,)).fetchone()
    if doc is None:
        abort(404)
    return doc


def _uploader_name():
    user = accounts.current_user()
    return (user["full_name"] or user["username"]) if user else None


@app.route("/plant/<plant_slug>/<section_slug>/documents", methods=["POST"])
@editor_required
def document_upload(plant_slug, section_slug):
    _plant, section = get_section(plant_slug, section_slug)
    f = request.files.get("file")
    back = section_url(section) + "#documents"
    if not f or not f.filename:
        flash("Please choose a PDF or image to upload", "error")
        return redirect(back)
    try:
        stored, kind, size = _store_document(f)
    except ValueError as e:
        flash(str(e), "error")
        return redirect(back)
    db = get_db()
    title = (request.form.get("title", "").strip()
             or os.path.splitext(os.path.basename(f.filename))[0])[:120]
    sort = db.execute("SELECT COALESCE(MAX(sort), -1) + 1 FROM documents WHERE section_id = ?",
                      (section["id"],)).fetchone()[0]
    cur = db.execute("INSERT INTO documents (section_id, title, filename, original_name, kind, size, "
                     "sort, uploaded_by) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                     (section["id"], title, stored, secure_filename(f.filename), kind, size, sort,
                      _uploader_name()))
    log_action("document", f"Uploaded {title} to {section['name']}", section_id=section["id"])
    db.commit()
    flash(f"“{title}” uploaded", "ok")
    return redirect(section_url(section, doc=cur.lastrowid) + "#documents")


@app.route("/document/<int:doc_id>")
def document_view(doc_id):
    doc = get_document(doc_id)
    section = section_by_id(doc["section_id"])
    return render_template("document.html", doc=doc, section=section)


@app.route("/document/<int:doc_id>/file")
def document_file(doc_id):
    doc = get_document(doc_id)
    download = request.args.get("download") == "1"
    name = secure_filename(doc["title"]) or "document"
    ext = os.path.splitext(doc["filename"])[1]
    return send_from_directory(os.path.abspath(DOCS_DIR), doc["filename"],
                               as_attachment=download, download_name=f"{name}{ext}")


@app.route("/document/<int:doc_id>/edit", methods=["POST"])
@editor_required
def document_edit(doc_id):
    doc = get_document(doc_id)
    section = section_by_id(doc["section_id"])
    db = get_db()
    title = request.form.get("title", "").strip()[:120] or doc["title"]
    f = request.files.get("file")
    if f and f.filename:  # replace the file, keep the title and position
        try:
            stored, kind, size = _store_document(f)
        except ValueError as e:
            flash(str(e), "error")
            return redirect(section_url(section, doc=doc_id) + "#documents")
        db.execute("UPDATE documents SET filename = ?, original_name = ?, kind = ?, size = ?, "
                   "uploaded_by = ?, uploaded_at = CURRENT_TIMESTAMP WHERE id = ?",
                   (stored, secure_filename(f.filename), kind, size, _uploader_name(), doc_id))
        backups.trash_file(UPLOAD_DIR, "docs/" + doc["filename"])
        log_action("document", f"Replaced the file of {title} in {section['name']}",
                   section_id=section["id"])
    if title != doc["title"]:
        log_action("document", f"Renamed {doc['title']} to {title} in {section['name']}",
                   section_id=section["id"])
    db.execute("UPDATE documents SET title = ? WHERE id = ?", (title, doc_id))
    move = request.form.get("move")
    if move in ("first",):
        db.execute("UPDATE documents SET sort = sort + 1 WHERE section_id = ?", (section["id"],))
        db.execute("UPDATE documents SET sort = 0 WHERE id = ?", (doc_id,))
    db.commit()
    flash("Document updated", "ok")
    return redirect(section_url(section, doc=doc_id) + "#documents")


@app.route("/document/<int:doc_id>/delete", methods=["POST"])
@editor_required
def document_delete(doc_id):
    doc = get_document(doc_id)
    section = section_by_id(doc["section_id"])
    _delete_documents("id = ?", (doc_id,))
    log_action("document", f"Deleted {doc['title']} from {section['name']}", section_id=section["id"])
    get_db().commit()
    flash(f"“{doc['title']}” deleted", "ok")
    return redirect(section_url(section) + "#documents")


# ---- backups (admins) ------------------------------------------------------

@app.route("/admin/backups")
@accounts.admin_required
def backups_page():
    snaps = backups.list_snapshots(DB_PATH)
    info = {
        "db": os.path.getsize(DB_PATH) if os.path.exists(DB_PATH) else 0,
        "uploads": backups.folder_size(UPLOAD_DIR) - backups.folder_size(backups.trash_dir(UPLOAD_DIR))
                   - backups.folder_size(PENDING_DIR),
        "trash": backups.folder_size(backups.trash_dir(UPLOAD_DIR)),
        "snapshots": sum(s["size"] for s in snaps),
    }
    disk = shutil.disk_usage(os.path.dirname(os.path.abspath(DB_PATH)))
    return render_template("backups.html", snaps=snaps, info=info, disk=disk,
                           keep_auto=backups.AUTO_KEEP, trash_days=backups.TRASH_DAYS)


@app.route("/admin/backups/snapshot", methods=["POST"])
@accounts.admin_required
def backups_snapshot():
    name = backups.snapshot(DB_PATH, "manual")
    log_action("backup", f"Took a snapshot ({name})")
    get_db().commit()
    flash("Snapshot saved", "ok")
    return redirect(url_for("backups_page"))


@app.route("/admin/backups/full.zip")
@accounts.admin_required
def backups_full():
    from flask import Response, stream_with_context
    stamp = time.strftime("%Y-%m-%d_%H%M", time.gmtime())
    log_action("backup", "Downloaded a full backup")
    get_db().commit()
    readme = (f"Etihad Equipment Database: full backup, {stamp} UTC\n\n"
              "database/motors.db   the whole database (plants, sections, items, accounts, history)\n"
              "uploads/             all photos; uploads/docs/ holds the drawings\n\n"
              "To restore on a server: stop the site, put motors.db at MOTOR_DB\n"
              "(on Render /var/data/motors.db) and the uploads folder at MOTOR_UPLOADS\n"
              "(on Render /var/data/uploads), then start the site again.\n")
    gen = backups.stream_full_backup(DB_PATH, UPLOAD_DIR, readme)
    return Response(stream_with_context(gen), mimetype="application/zip", headers={
        "Content-Disposition": f'attachment; filename="etihad-backup_{stamp}.zip"'})


@app.route("/admin/backups/upload-restore", methods=["POST"])
@accounts.admin_required
def backups_upload_restore():
    f = request.files.get("file")
    if not f or not f.filename:
        flash("Choose the full backup .zip to restore", "error")
        return redirect(url_for("backups_page"))
    if request.form.get("confirm", "").strip().upper() != "RESTORE":
        flash("Type RESTORE to confirm", "error")
        return redirect(url_for("backups_page"))
    try:
        before, written, summary = backups.restore_full_zip(DB_PATH, UPLOAD_DIR, f.stream)
    except ValueError as e:
        flash(str(e), "error")
        return redirect(url_for("backups_page"))
    old = g.pop("db", None)
    if old is not None:
        old.close()
    # The accounts now come from the backup: everyone logs in with those.
    from flask import session
    session.clear()
    db = get_db()
    db.execute("INSERT INTO history (username, action, summary) VALUES ('(system)', 'backup', ?)",
               (f"Restored the full backup {secure_filename(f.filename)}: {summary['items']} items, "
                f"{summary['photos']} photos, {summary['documents']} drawings; {written} files written. "
                f"The state before was saved as {before}",))
    db.commit()
    flash(f"Backup restored: {summary['plants']} plants, {summary['sections']} sections, "
          f"{summary['items']} items, {summary['photos']} photos, {summary['documents']} drawings. "
          "Accounts now come from the backup: log in with your account from that site.", "ok")
    return redirect(url_for("login"))


@app.route("/admin/backups/<name>")
@accounts.admin_required
def backups_download(name):
    path = backups.snapshot_path(DB_PATH, name)
    if path is None:
        abort(404)
    return send_file(path, as_attachment=True, download_name=name.replace(".sqlite", ".db"))


@app.route("/admin/backups/<name>/restore", methods=["GET", "POST"])
@accounts.admin_required
def backups_restore(name):
    path = backups.snapshot_path(DB_PATH, name)
    if path is None:
        abort(404)
    snap = next(s for s in backups.list_snapshots(DB_PATH) if s["name"] == name)
    if request.method == "POST":
        if request.form.get("confirm", "").strip().upper() != "RESTORE":
            flash("Type RESTORE to confirm", "error")
            return redirect(request.path)
        before, recovered = backups.restore(DB_PATH, name, UPLOAD_DIR)
        old = g.pop("db", None)  # start a fresh connection on the restored database
        if old is not None:
            old.close()
        log_action("backup", f"Restored the snapshot of {snap['taken']:%Y-%m-%d %H:%M} UTC; "
                   f"the state before was saved as {before}"
                   + (f"; {recovered} file(s) recovered from the recycle bin" if recovered else ""))
        get_db().commit()
        flash(f"Restored the snapshot of {snap['taken']:%Y-%m-%d %H:%M} UTC. If this was a mistake, "
              "restore the “before restore” snapshot at the top of the list.", "ok")
        return redirect(url_for("backups_page"))
    current = backups.snapshot_summary(DB_PATH)
    return render_template("backup_restore.html", snap=snap, summary=backups.snapshot_summary(path),
                           current=current)


# ---- Excel export / template ---------------------------------------------

def _style_header(ws, n):
    from openpyxl.styles import Font, PatternFill
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="A8803A")
    for i in range(n):
        ws.column_dimensions[ws.cell(row=1, column=i + 1).column_letter].width = 18
    ws.freeze_panes = "A2"


def _send_workbook(wb, name):
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=name, mimetype=XLSX)


@app.route("/plant/<plant_slug>/<section_slug>/export.xlsx")
def export(plant_slug, section_slug):
    plant, section = get_section(plant_slug, section_slug)
    fields = section_fields(section["id"])
    by_area = has_field(fields, "area")
    sheet_fields = [f for f in fields if not (by_area and f["key"] == "area")]
    header = [f["label"] for f in sheet_fields] + ["Photos"]
    wb = Workbook()
    wb.remove(wb.active)
    sheets = {}
    for item in search_items(section["id"], request.args):
        name = (item["area"] if by_area and item["area"] else section["name"])[:31]
        ws = sheets.get(name)
        if ws is None:
            ws = sheets[name] = wb.create_sheet(re.sub(r"[\[\]:*?/\\]", "-", name))
            ws.append(header)
            _style_header(ws, len(header))
        extra = F.extra_of(item)
        ws.append([F.get_value(item, f["key"], extra) for f in sheet_fields] + [item["image_count"]])
    if not sheets:
        ws = wb.create_sheet(section["name"][:31])
        ws.append(header)
        _style_header(ws, len(header))
    return _send_workbook(wb, f"{plant['slug']}_{section['slug']}.xlsx")


@app.route("/plant/<plant_slug>/<section_slug>/template.xlsx")
def section_template(plant_slug, section_slug):
    plant, section = get_section(plant_slug, section_slug)
    fields = section_fields(section["id"])
    by_area = has_field(fields, "area")
    sheet_fields = [f for f in fields if not (by_area and f["key"] == "area")]
    wb = Workbook()
    ws = wb.active
    ws.title = "AREA NAME" if by_area else section["name"][:31]
    ws.append([f["label"] for f in sheet_fields])
    _style_header(ws, len(sheet_fields))
    help_ws = wb.create_sheet("HOW TO USE")
    tag = sheet_fields[0]["label"]
    lines = [f"Template for {plant['name']} › {section['name']}.",
             "Row 1 holds the column headers; keep their names. Fill one row per "
             f"{item_word(section).lower()}.",
             f"Only “{tag}” is required. Leave other cells empty if unknown."]
    if by_area:
        lines.insert(1, "One sheet per area: rename “AREA NAME” to the area (e.g. BOILER) "
                        "and copy the sheet for more areas.")
    lines.append("Upload it on the section page: Import Excel. This HOW TO USE sheet is ignored.")
    for line in lines:
        help_ws.append([line])
    help_ws.column_dimensions["A"].width = 100
    return _send_workbook(wb, f"{section['slug']}_template.xlsx")


@app.route("/excel-template.xlsx")
def excel_template():
    """Older link: a template with the motor headers."""
    wb = Workbook()
    ws = wb.active
    ws.title = "AREA NAME"
    header = [label for key, label, _k in F.BUILTIN if key != "area"]
    ws.append(header)
    _style_header(ws, len(header))
    return _send_workbook(wb, "motor_template.xlsx")


# ---- bulk photo import ----------------------------------------------------

def _batch_dir(batch):
    if not re.fullmatch(r"[0-9a-f]{32}", batch):
        abort(404)
    path = os.path.join(PENDING_DIR, batch)
    if not os.path.isdir(path):
        flash("That import has expired or was already finished", "error")
        abort(redirect(url_for("index")))
    return path


def _clean_old_batches(max_age=24 * 3600):
    if not os.path.isdir(PENDING_DIR):
        return
    for name in os.listdir(PENDING_DIR):
        path = os.path.join(PENDING_DIR, name)
        if time.time() - os.path.getmtime(path) > max_age:
            shutil.rmtree(path, ignore_errors=True)


def _section_items(section_id):
    return get_db().execute(
        "SELECT id, tag, area, nameplate FROM motors WHERE section_id = ? ORDER BY area, tag",
        (section_id,)).fetchall()


def _read_manifest(bdir):
    with open(os.path.join(bdir, "manifest.json")) as fh:
        data = json.load(fh)
    if isinstance(data, list):  # batches started before sections existed
        data = {"section_id": find_default_section_id(), "entries": data}
    return data


@app.route("/photos/import", methods=["GET", "POST"])
@editor_required
def photos_import():
    try:
        section = section_by_id(int(request.values.get("section", "")))
    except ValueError:
        abort(400)
    if request.method == "GET":
        return render_template("photos_import.html", step="upload", section=section)

    _clean_old_batches()
    batch = uuid.uuid4().hex
    bdir = os.path.join(PENDING_DIR, batch)
    os.makedirs(bdir)
    entries, skipped = [], []

    def add(stream, original):
        stored = store_image(stream, original, bdir)
        entries.append({"file": stored, "original": os.path.basename(original)})

    for f in request.files.getlist("files"):
        if not f or not f.filename:
            continue
        if f.filename.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(f.stream) as zf:
                    for info in zf.infolist():
                        if info.is_dir() or not is_image_name(info.filename):
                            continue
                        with zf.open(info) as member:
                            add(io.BytesIO(member.read()), info.filename)
            except zipfile.BadZipFile:
                skipped.append(f.filename)
        elif is_image_name(f.filename):
            add(f.stream, f.filename)
        elif not f.filename.lower().endswith((".ini", ".db", ".ds_store")):
            skipped.append(os.path.basename(f.filename))

    if skipped:
        flash("Skipped (not photos or .zip): " + ", ".join(skipped[:10])
              + ("…" if len(skipped) > 10 else ""), "error")
    if not entries:
        shutil.rmtree(bdir, ignore_errors=True)
        flash("No photos found. Choose image files, a folder, or a .zip file.", "error")
        return redirect(url_for("photos_import", section=section["id"]))
    with open(os.path.join(bdir, "manifest.json"), "w") as fh:
        json.dump({"section_id": section["id"], "entries": entries}, fh)
    return redirect(url_for("photos_review", batch=batch))


@app.route("/photos/import/<batch>", methods=["GET", "POST"])
@editor_required
def photos_review(batch):
    bdir = _batch_dir(batch)
    manifest = _read_manifest(bdir)
    entries = manifest["entries"]
    if not manifest.get("section_id"):
        abort(404)
    section = section_by_id(manifest["section_id"])
    items = _section_items(section["id"])

    if request.method == "POST":
        db = get_db()
        plates = {}
        for m in db.execute("SELECT id, nameplate FROM motors WHERE nameplate IS NOT NULL "
                            "AND section_id = ?", (section["id"],)):
            plates.setdefault(m["nameplate"], []).append(m["id"])
        valid_ids = {m["id"] for m in items}
        attached_photos = attached_links = 0
        for i, e in enumerate(entries):
            target = request.form.get(f"target_{i}", "")
            ids = []
            if target.startswith("m:") and target[2:].isdigit() and int(target[2:]) in valid_ids:
                ids = [int(target[2:])]
            elif target.startswith("p:"):
                ids = plates.get(target[2:], [])
            if not ids:
                continue
            os.replace(os.path.join(bdir, e["file"]), os.path.join(UPLOAD_DIR, e["file"]))
            for mid in ids:
                db.execute("INSERT INTO images (motor_id, filename, original_name) VALUES (?, ?, ?)",
                           (mid, e["file"], secure_filename(e["original"])))
            attached_photos += 1
            attached_links += len(ids)
        word = item_word(section)
        if attached_photos:
            log_action("import", f"Bulk photo import: {attached_photos} photo(s) onto "
                       f"{plural(attached_links, word)}", section_id=section["id"])
        db.commit()
        shutil.rmtree(bdir, ignore_errors=True)
        left = len(entries) - attached_photos
        flash(f"Imported {attached_photos} photo(s) onto {plural(attached_links, word)}"
              + (f"; {left} skipped" if left else ""), "ok")
        return redirect(section_url(section, photos="with"))

    targets = build_targets(items)
    rows = []
    for i, e in enumerate(entries):
        match, confidence = best_match(e["original"], targets)
        rows.append({"i": i, "file": e["file"], "original": e["original"],
                     "value": match["value"] if match else "", "confidence": confidence})
    order = {"exact": 2, "likely": 1, None: 0}
    rows.sort(key=lambda r: (order[r["confidence"]], r["original"]))
    options = [{"v": t["value"], "l": t["label"]} for t in
               sorted(targets, key=lambda t: (t["value"].startswith("m:"), t["label"]))]
    return render_template("photos_import.html", step="review", batch=batch, rows=rows,
                           options=options, section=section,
                           counts={k: sum(1 for r in rows if r["confidence"] == k)
                                   for k in ("exact", "likely", None)})


@app.route("/photos/import/<batch>/cancel", methods=["POST"])
@editor_required
def photos_cancel(batch):
    bdir = _batch_dir(batch)
    sid = _read_manifest(bdir).get("section_id")
    shutil.rmtree(bdir, ignore_errors=True)
    flash("Import cancelled", "ok")
    return redirect(section_url(section_by_id(sid)) if sid else url_for("index"))


# ---- Excel import ---------------------------------------------------------

@app.route("/plant/<plant_slug>/<section_slug>/import-excel", methods=["GET", "POST"])
@editor_required
def excel_import(plant_slug, section_slug):
    _plant, section = get_section(plant_slug, section_slug)
    fields = section_fields(section["id"])
    if request.method == "GET":
        return render_template("excel_import.html", step="upload", section=section, fields=fields)

    f = request.files.get("file")
    if not f or not f.filename:
        flash("Please choose an Excel file", "error")
        return redirect(request.path)
    if not f.filename.lower().endswith((".xlsx", ".xlsm")):
        flash("Please upload an .xlsx file. For an old .xls file, open it in Excel "
              "and “Save As” .xlsx first.", "error")
        return redirect(request.path)
    try:
        sheets = parse_workbook(io.BytesIO(f.read()), fields)
    except ExcelError as e:
        flash(str(e), "error")
        return redirect(request.path)
    _match_sheet_areas(sheets, section["id"])
    if not any(sh["rows"] for sh in sheets):
        flash(f"Nothing found. Each sheet needs a header row with a “{fields[0]['label']}” "
              "column.", "error")
        return redirect(request.path)

    _clean_old_batches()
    batch = uuid.uuid4().hex
    bdir = os.path.join(PENDING_DIR, batch)
    os.makedirs(bdir)
    with open(os.path.join(bdir, "excel.json"), "w") as fh:
        json.dump({"section_id": section["id"], "filename": secure_filename(f.filename),
                   "sheets": sheets}, fh, default=str)
    return redirect(url_for("excel_review", batch=batch))


def _match_sheet_areas(sheets, section_id):
    """A sheet name that is nearly an existing area ("NewPowerPalnt" vs
    "New Power Plant") imports into that area, so re-importing an updated file
    matches the items already there instead of duplicating them."""
    import difflib
    areas = distinct("area", section_id)
    norm = lambda t: re.sub(r"[^A-Z0-9]", "", (t or "").upper())
    for sh in sheets:
        if not sh["rows"] or not areas:
            continue
        name = norm(sh["name"])
        best = max(areas, key=lambda a: difflib.SequenceMatcher(None, name, norm(a)).ratio())
        if best != sh["name"] and difflib.SequenceMatcher(None, name, norm(best)).ratio() >= 0.85:
            for r in sh["rows"]:
                if r.get("area") == sh["name"]:
                    r["area"] = best
            sh["area_as"] = best


def _read_excel_batch(batch):
    bdir = _batch_dir(batch)
    path = os.path.join(bdir, "excel.json")
    if not os.path.exists(path):
        abort(404)
    with open(path) as fh:
        return bdir, json.load(fh)


@app.route("/excel-import/<batch>", methods=["GET", "POST"])
@editor_required
def excel_review(batch):
    bdir, data = _read_excel_batch(batch)
    section = section_by_id(data["section_id"])
    fields = section_fields(section["id"])
    sheets = data["sheets"]
    db = get_db()

    if request.method == "POST":
        mode = request.form.get("mode", "skip")
        if mode not in ("skip", "update", "add"):
            mode = "skip"
        chosen = set(request.form.getlist("sheet"))
        rows = [r for i, sh in enumerate(sheets) if str(i) in chosen for r in sh["rows"]]
        if not rows:
            flash("Tick at least one sheet to import", "error")
            return redirect(request.path)
        counts = insert_rows(db, section["id"], rows, mode=mode)
        log_action("import", f"Excel import of {data['filename']}: {counts['added']} added, "
                   f"{counts['updated']} updated, {counts['skipped']} skipped",
                   section_id=section["id"])
        db.commit()
        shutil.rmtree(bdir, ignore_errors=True)
        parts = [f"{counts['added']} added"]
        if counts["updated"]:
            parts.append(f"{counts['updated']} updated")
        if counts["skipped"]:
            parts.append(f"{counts['skipped']} skipped (already in this section)")
        flash("Excel import finished: " + ", ".join(parts), "ok")
        return redirect(section_url(section))

    existing = {(m["tag"].upper(), (m["area"] or "").upper()) for m in
                db.execute("SELECT tag, area FROM motors WHERE section_id = ?", (section["id"],))}
    preview_fields = [f for f in fields if f["in_list"]][:9]
    summary = []
    for i, sh in enumerate(sheets):
        already = sum(1 for r in sh["rows"]
                      if (r["tag"].upper(), (r.get("area") or "").upper()) in existing)
        sample = [[F.format_value(r["extra"].get(f["key"]) if not f["builtin"] else r.get(f["key"]),
                                  f["kind"]) for f in preview_fields] for r in sh["rows"][:5]]
        found = [f["label"] for f in fields if f["key"] in sh["columns"]]
        summary.append({
            "i": i, "name": sh["name"], "count": len(sh["rows"]), "existing": already,
            "new": len(sh["rows"]) - already, "duplicate_of": sh["duplicate_of"],
            "problem": sh["problem"], "found": found, "sample": sample,
            "area_as": sh.get("area_as"),
            "checked": bool(sh["rows"]) and not sh["duplicate_of"],
        })
    return render_template("excel_import.html", step="review", section=section, batch=batch,
                           filename=data["filename"], sheets=summary, fields=fields,
                           preview_fields=preview_fields,
                           total_existing=sum(s["existing"] for s in summary if s["checked"]))


@app.route("/excel-import/<batch>/cancel", methods=["POST"])
@editor_required
def excel_cancel(batch):
    bdir, data = _read_excel_batch(batch)
    section = section_by_id(data["section_id"])
    shutil.rmtree(bdir, ignore_errors=True)
    flash("Excel import cancelled", "ok")
    return redirect(section_url(section))


setup()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)),
            debug=os.environ.get("FLASK_DEBUG") == "1")
