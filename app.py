"""Etihad equipment database: plants > sections > motors, with photos."""
import io
import json
import os
import re
import shutil
import time
import uuid
import zipfile

from flask import (Flask, abort, flash, redirect, render_template, request,
                   send_file, send_from_directory, url_for)
from openpyxl import Workbook
from werkzeug.utils import secure_filename

import accounts
from accounts import describe_changes, editor_required, log_action
from db import DB_PATH, close_db, default_section_id, get_db, init_db
from import_excel import ExcelError, insert_rows, parse_workbook
from images import (best_match, build_targets, is_image_name, remove_if_unused,
                    store_image)

UPLOAD_DIR = os.environ.get("MOTOR_UPLOADS", os.path.join("instance", "uploads"))
PENDING_DIR = os.path.join(UPLOAD_DIR, "_pending")

FIELDS = [
    # (column, label, type)
    ("tag", "Motor tag", "text"),
    ("area", "Area", "text"),
    ("kw", "Power (kW)", "number"),
    ("amps", "Current (A)", "number"),
    ("rpm", "RPM", "number"),
    ("cable_size", "Cable size", "text"),
    ("manufacturer", "Manufacturer", "text"),
    ("motor_type", "Motor type", "text"),
    ("serial_number", "Serial number", "text"),
    ("nameplate", "Name plate", "text"),
    ("level", "Level / location", "text"),
    ("qty", "Quantity", "number"),
    ("notes", "Notes", "textarea"),
]
COLUMNS = [f[0] for f in FIELDS]

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "change-me-in-production")
app.config["MAX_CONTENT_LENGTH"] = 500 * 1024 * 1024  # bulk photo uploads
app.config["MAX_FORM_PARTS"] = 5000
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_SECURE"] = os.environ.get("RENDER") is not None
app.teardown_appcontext(close_db)

accounts.init_app(app)


def setup():
    os.makedirs(UPLOAD_DIR, exist_ok=True)
    first_run = not os.path.exists(DB_PATH)
    with app.app_context():
        init_db()
        accounts.bootstrap_admin()
        if first_run and os.path.exists("data/MOTOR_DATA_1.xlsx"):
            from import_excel import import_workbook
            import_workbook("data/MOTOR_DATA_1.xlsx")


def slugify(text):
    return re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-") or "section"


def distinct(column, section_id):
    rows = get_db().execute(
        f"SELECT DISTINCT {column} FROM motors WHERE section_id = ? AND {column} IS NOT NULL "
        f"ORDER BY {column}", (section_id,))
    return [r[0] for r in rows]


def get_plant(plant_slug):
    plant = get_db().execute("SELECT * FROM plants WHERE slug = ?", (plant_slug,)).fetchone()
    if plant is None:
        abort(404)
    return plant


def get_section(plant_slug, section_slug):
    plant = get_plant(plant_slug)
    section = get_db().execute("SELECT * FROM sections WHERE plant_id = ? AND slug = ?",
                               (plant["id"], section_slug)).fetchone()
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
    plant_slug = section["plant_slug"] if "plant_slug" in section.keys() else None
    if plant_slug is None:
        plant_slug = get_db().execute("SELECT slug FROM plants WHERE id = ?",
                                      (section["plant_id"],)).fetchone()[0]
    return url_for("section_page", plant_slug=plant_slug, section_slug=section["slug"], **args)


app.jinja_env.globals["section_url"] = section_url


def get_motor(motor_id):
    motor = get_db().execute("SELECT * FROM motors WHERE id = ?", (motor_id,)).fetchone()
    if motor is None:
        abort(404)
    return motor


def search_motors(section_id, args):
    sql = ["SELECT m.*, (SELECT filename FROM images i WHERE i.motor_id = m.id "
           "ORDER BY i.id LIMIT 1) AS thumb, (SELECT COUNT(*) FROM images i "
           "WHERE i.motor_id = m.id) AS image_count FROM motors m WHERE m.section_id = ?"]
    params = [section_id]
    q = args.get("q", "").strip()
    if q:
        like = f"%{q}%"
        sql.append("AND (m.tag LIKE ? OR m.motor_type LIKE ? OR m.serial_number LIKE ? "
                   "OR m.nameplate LIKE ? OR m.notes LIKE ? OR m.manufacturer LIKE ?)")
        params += [like] * 6
    for col in ("area", "manufacturer"):
        if args.get(col):
            sql.append(f"AND m.{col} = ?")
            params.append(args[col])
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


def form_values(form):
    values = {}
    for col, _label, kind in FIELDS:
        raw = form.get(col, "").strip()
        if kind == "number":
            try:
                values[col] = float(raw) if raw else None
                if col in ("rpm", "qty") and values[col] is not None:
                    values[col] = int(values[col])
            except ValueError:
                raise ValueError(f"{col} must be a number")
        else:
            values[col] = raw or None
    if not values["tag"] or not values["area"]:
        raise ValueError("Motor tag and area are required")
    return values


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


@app.route("/")
def index():
    if request.args:  # old links like /?area=BOILER pointed at the motor list
        return redirect(section_url(section_by_id(default_section_id()), **request.args))
    plants = get_db().execute(
        "SELECT p.*, (SELECT COUNT(*) FROM sections s WHERE s.plant_id = p.id) AS sections, "
        "(SELECT COUNT(*) FROM motors m JOIN sections s ON s.id = m.section_id "
        " WHERE s.plant_id = p.id) AS motors FROM plants p ORDER BY p.sort").fetchall()
    return render_template("home.html", plants=plants)


@app.route("/plant/<plant_slug>")
def plant_page(plant_slug):
    plant = get_plant(plant_slug)
    sections = get_db().execute(
        "SELECT s.*, (SELECT COUNT(*) FROM motors m WHERE m.section_id = s.id) AS motors, "
        "(SELECT COUNT(*) FROM images i JOIN motors m ON m.id = i.motor_id "
        " WHERE m.section_id = s.id) AS photos FROM sections s WHERE s.plant_id = ? "
        "ORDER BY s.name", (plant["id"],)).fetchall()
    return render_template("plant.html", plant=plant, sections=sections)


@app.route("/plant/<plant_slug>/sections", methods=["POST"])
@editor_required
def section_new(plant_slug):
    plant = get_plant(plant_slug)
    name = request.form.get("name", "").strip()
    if not name:
        flash("Please enter a section name", "error")
        return redirect(url_for("plant_page", plant_slug=plant_slug))
    db = get_db()
    base = slug = slugify(name)
    n = 2
    while db.execute("SELECT 1 FROM sections WHERE plant_id = ? AND slug = ?",
                     (plant["id"], slug)).fetchone():
        slug = f"{base}-{n}"
        n += 1
    cur = db.execute("INSERT INTO sections (plant_id, slug, name, description) VALUES (?, ?, ?, ?)",
                     (plant["id"], slug, name, request.form.get("description", "").strip() or None))
    log_action("section", f"Added section {name} to {plant['name']}", section_id=cur.lastrowid)
    db.commit()
    flash(f"Section “{name}” added", "ok")
    return redirect(url_for("section_page", plant_slug=plant_slug, section_slug=slug))


@app.route("/plant/<plant_slug>/<section_slug>/rename", methods=["POST"])
@editor_required
def section_rename(plant_slug, section_slug):
    _plant, section = get_section(plant_slug, section_slug)
    name = request.form.get("name", "").strip()
    if name:
        db = get_db()
        db.execute("UPDATE sections SET name = ?, description = ? WHERE id = ?",
                   (name, request.form.get("description", "").strip() or None, section["id"]))
        if name != section["name"]:
            log_action("section", f"Renamed section {section['name']} to {name}",
                       section_id=section["id"])
        db.commit()
        flash("Section updated", "ok")
    return redirect(url_for("section_page", plant_slug=plant_slug, section_slug=section_slug))


@app.route("/plant/<plant_slug>/<section_slug>/delete", methods=["POST"])
@editor_required
def section_delete(plant_slug, section_slug):
    _plant, section = get_section(plant_slug, section_slug)
    db = get_db()
    if db.execute("SELECT 1 FROM motors WHERE section_id = ? LIMIT 1", (section["id"],)).fetchone():
        flash("Only empty sections can be deleted. Delete or move its motors first.", "error")
        return redirect(url_for("section_page", plant_slug=plant_slug, section_slug=section_slug))
    db.execute("DELETE FROM sections WHERE id = ?", (section["id"],))
    log_action("section", f"Deleted section {section['name']} from {_plant['name']}")
    db.commit()
    flash(f"Section “{section['name']}” deleted", "ok")
    return redirect(url_for("plant_page", plant_slug=plant_slug))


@app.route("/plant/<plant_slug>/<section_slug>")
def section_page(plant_slug, section_slug):
    plant, section = get_section(plant_slug, section_slug)
    sid = section["id"]
    motors = search_motors(sid, request.args)
    db = get_db()
    stats = {
        "motors": db.execute("SELECT COUNT(*) FROM motors WHERE section_id = ?", (sid,)).fetchone()[0],
        "areas": db.execute("SELECT COUNT(DISTINCT area) FROM motors WHERE section_id = ?", (sid,)).fetchone()[0],
        "photos": db.execute("SELECT COUNT(*) FROM images i JOIN motors m ON m.id = i.motor_id "
                             "WHERE m.section_id = ?", (sid,)).fetchone()[0],
        "kw": db.execute("SELECT COALESCE(SUM(kw), 0) FROM motors WHERE section_id = ?", (sid,)).fetchone()[0],
    }
    return render_template("section.html", plant=plant, section=section, motors=motors,
                           stats=stats, areas=distinct("area", sid),
                           manufacturers=distinct("manufacturer", sid), args=request.args)


@app.route("/motor/<int:motor_id>")
def motor_detail(motor_id):
    motor = get_motor(motor_id)
    images = get_db().execute("SELECT * FROM images WHERE motor_id = ? ORDER BY id",
                              (motor_id,)).fetchall()
    changes = get_db().execute(
        "SELECT * FROM history WHERE motor_id = ? ORDER BY id DESC LIMIT 10",
        (motor_id,)).fetchall()
    return render_template("motor.html", motor=motor, images=images, fields=FIELDS,
                           section=section_by_id(motor["section_id"]), changes=changes)


@app.route("/motor/new", methods=["GET", "POST"])
@editor_required
def motor_new():
    try:
        section = section_by_id(int(request.values.get("section", "")))
    except ValueError:
        abort(400)
    motor = {"area": request.args.get("area")}
    if request.method == "POST":
        try:
            values = form_values(request.form)
        except ValueError as e:
            flash(str(e), "error")
            motor = request.form
        else:
            db = get_db()
            cur = db.execute(
                f"INSERT INTO motors (section_id, {', '.join(COLUMNS)}) "
                f"VALUES (?, {', '.join('?' * len(COLUMNS))})",
                [section["id"]] + [values[c] for c in COLUMNS])
            log_action("motor", f"Added motor {values['tag']}", motor_id=cur.lastrowid,
                       section_id=section["id"])
            db.commit()
            save_images(cur.lastrowid, request.files.getlist("images"), log=False)
            flash(f"Motor {values['tag']} added", "ok")
            return redirect(url_for("motor_detail", motor_id=cur.lastrowid))
    return render_template("form.html", motor=motor, fields=FIELDS, section=section,
                           areas=distinct("area", section["id"]),
                           manufacturers=distinct("manufacturer", section["id"]), is_new=True)


@app.route("/motor/<int:motor_id>/edit", methods=["GET", "POST"])
@editor_required
def motor_edit(motor_id):
    motor = get_motor(motor_id)
    section = section_by_id(motor["section_id"])
    if request.method == "POST":
        try:
            values = form_values(request.form)
        except ValueError as e:
            flash(str(e), "error")
            motor = request.form
        else:
            db = get_db()
            db.execute(
                f"UPDATE motors SET {', '.join(c + ' = ?' for c in COLUMNS)}, "
                "updated_at = CURRENT_TIMESTAMP WHERE id = ?",
                [values[c] for c in COLUMNS] + [motor_id])
            changes = describe_changes(motor, values, [(c, label) for c, label, _k in FIELDS])
            if changes:
                log_action("motor", f"Edited motor {values['tag']}: "
                           + ", ".join(ch[0] for ch in changes),
                           motor_id=motor_id, section_id=section["id"], details=changes)
            db.commit()
            flash("Changes saved" if changes else "No changes", "ok")
            return redirect(url_for("motor_detail", motor_id=motor_id))
    return render_template("form.html", motor=motor, motor_id=motor_id, fields=FIELDS,
                           section=section, areas=distinct("area", section["id"]),
                           manufacturers=distinct("manufacturer", section["id"]), is_new=False)


@app.route("/motor/<int:motor_id>/delete", methods=["POST"])
@editor_required
def motor_delete(motor_id):
    motor = get_motor(motor_id)
    db = get_db()
    files = [r["filename"] for r in
             db.execute("SELECT filename FROM images WHERE motor_id = ?", (motor_id,))]
    db.execute("DELETE FROM motors WHERE id = ?", (motor_id,))
    for filename in files:
        remove_if_unused(db, filename, UPLOAD_DIR)
    log_action("motor", f"Deleted motor {motor['tag']} ({motor['area']})",
               section_id=motor["section_id"],
               details=[[label, motor[c], None] for c, label, _k in FIELDS if motor[c] not in (None, "")])
    db.commit()
    flash(f"Motor {motor['tag']} deleted", "ok")
    return redirect(section_url(section_by_id(motor["section_id"])))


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


@app.route("/plant/<plant_slug>/<section_slug>/export.xlsx")
def export(plant_slug, section_slug):
    plant, section = get_section(plant_slug, section_slug)
    motors = search_motors(section["id"], request.args)
    wb = Workbook()
    wb.remove(wb.active)
    sheets = {}
    for m in motors:
        ws = sheets.get(m["area"])
        if ws is None:
            ws = wb.create_sheet(m["area"][:31])
            ws.append([label for _c, label, _k in FIELDS] + ["Photos"])
            sheets[m["area"]] = ws
        ws.append([m[c] for c in COLUMNS] + [m["image_count"]])
    if not sheets:
        wb.create_sheet("Motors").append([label for _c, label, _k in FIELDS])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"{plant['slug']}_{section['slug']}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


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


def _section_motors(section_id):
    return get_db().execute(
        "SELECT id, tag, area, nameplate FROM motors WHERE section_id = ? ORDER BY area, tag",
        (section_id,)).fetchall()


def _read_manifest(bdir):
    with open(os.path.join(bdir, "manifest.json")) as fh:
        data = json.load(fh)
    if isinstance(data, list):  # batches started before sections existed
        data = {"section_id": default_section_id(), "entries": data}
    return data


@app.route("/photos/import", methods=["GET", "POST"])
@editor_required
def photos_import():
    try:
        section = section_by_id(int(request.values.get("section", "")))
    except ValueError:
        section = section_by_id(default_section_id())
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
    section = section_by_id(manifest["section_id"])
    motors = _section_motors(section["id"])

    if request.method == "POST":
        db = get_db()
        plates = {}
        for m in db.execute("SELECT id, nameplate FROM motors WHERE nameplate IS NOT NULL "
                            "AND section_id = ?", (section["id"],)):
            plates.setdefault(m["nameplate"], []).append(m["id"])
        valid_ids = {m["id"] for m in motors}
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
        if attached_photos:
            log_action("import", f"Bulk photo import: {attached_photos} photo(s) onto "
                       f"{attached_links} motor(s)", section_id=section["id"])
        db.commit()
        shutil.rmtree(bdir, ignore_errors=True)
        left = len(entries) - attached_photos
        flash(f"Imported {attached_photos} photo(s) onto {attached_links} motor(s)"
              + (f"; {left} skipped" if left else ""), "ok")
        return redirect(section_url(section, photos="with"))

    targets = build_targets(motors)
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
    section = section_by_id(_read_manifest(bdir)["section_id"])
    shutil.rmtree(bdir, ignore_errors=True)
    flash("Import cancelled", "ok")
    return redirect(section_url(section))


# ---- Excel import ---------------------------------------------------------

EXCEL_TEMPLATE_HEADERS = ["MOTOR", "KW", "MOTOR AMPS", "CABLE SIZE", "RPM",
                          "MANUFACTURER COMPANY", "MOTOR TYPE", "MOTOR SERIAL NUMBER",
                          "MOTOR NAME PLATE", "LEVEL", "QTY", "NOTES"]


@app.route("/excel-template.xlsx")
def excel_template():
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "AREA NAME"
    ws.append(EXCEL_TEMPLATE_HEADERS)
    ws.append(["M10A", "45KW", "81A", "3 x 50 + G25", 1482, "SEW-EURODRIVE",
               "DRN225M4/EF/RS/TF", "", "M10A", 40, 1, "Example row: replace or delete"])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="A8803A")
    for col, width in zip("ABCDEFGHIJKL", (16, 9, 12, 16, 8, 24, 30, 22, 20, 10, 6, 30)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    help_ws = wb.create_sheet("HOW TO USE")
    for line in ["One sheet per area: name each sheet after the area (e.g. BOILER, DRYER).",
                 "Row 1 holds the column headers. Only MOTOR (the tag) is required.",
                 "Values like 45KW or 81A are fine; units are removed automatically.",
                 "Delete this HOW TO USE sheet or leave it; it has no MOTOR column so it is ignored.",
                 "Upload in the website: open a section, click Import Excel."]:
        help_ws.append([line])
    help_ws.column_dimensions["A"].width = 100
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="motor_template.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/plant/<plant_slug>/<section_slug>/import-excel", methods=["GET", "POST"])
@editor_required
def excel_import(plant_slug, section_slug):
    _plant, section_row = get_section(plant_slug, section_slug)
    section = section_by_id(section_row["id"])
    if request.method == "GET":
        return render_template("excel_import.html", step="upload", section=section)

    f = request.files.get("file")
    if not f or not f.filename:
        flash("Please choose an Excel file", "error")
        return redirect(request.path)
    if not f.filename.lower().endswith((".xlsx", ".xlsm")):
        flash("Please upload an .xlsx file. For an old .xls file, open it in Excel "
              "and “Save As” .xlsx first.", "error")
        return redirect(request.path)
    try:
        sheets = parse_workbook(io.BytesIO(f.read()))
    except ExcelError as e:
        flash(str(e), "error")
        return redirect(request.path)
    if not any(sh["rows"] for sh in sheets):
        flash("No motors found. Each sheet needs a header row with a MOTOR (tag) column.",
              "error")
        return redirect(request.path)

    _clean_old_batches()
    batch = uuid.uuid4().hex
    bdir = os.path.join(PENDING_DIR, batch)
    os.makedirs(bdir)
    with open(os.path.join(bdir, "excel.json"), "w") as fh:
        json.dump({"section_id": section["id"], "filename": secure_filename(f.filename),
                   "sheets": sheets}, fh)
    return redirect(url_for("excel_review", batch=batch))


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

    existing = {(m["tag"].upper(), m["area"].upper()) for m in
                db.execute("SELECT tag, area FROM motors WHERE section_id = ?", (section["id"],))}
    summary = []
    for i, sh in enumerate(sheets):
        already = sum(1 for r in sh["rows"] if (r["tag"].upper(), r["area"].upper()) in existing)
        summary.append({
            "i": i, "name": sh["name"], "count": len(sh["rows"]), "existing": already,
            "new": len(sh["rows"]) - already, "duplicate_of": sh["duplicate_of"],
            "problem": sh["problem"], "columns": sh["columns"], "sample": sh["rows"][:5],
            "checked": bool(sh["rows"]) and not sh["duplicate_of"],
        })
    return render_template("excel_import.html", step="review", section=section, batch=batch,
                           filename=data["filename"], sheets=summary,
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
