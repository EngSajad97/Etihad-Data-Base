"""Etihad motor database: a small web app to search, edit and photograph motors."""
import functools
import hmac
import io
import json
import os
import re
import shutil
import time
import uuid
import zipfile

from flask import (Flask, abort, flash, redirect, render_template, request,
                   send_file, send_from_directory, session, url_for)
from openpyxl import Workbook
from werkzeug.utils import secure_filename

from db import DB_PATH, close_db, get_db, init_db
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

# Editing needs this password. When it is not set (local use), editing is open.
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD")


def can_edit():
    return not ADMIN_PASSWORD or session.get("editor") is True


def editor_required(view):
    @functools.wraps(view)
    def wrapped(*args, **kwargs):
        if not can_edit():
            flash("Please log in to make changes", "error")
            return redirect(url_for("login", next=request.full_path))
        return view(*args, **kwargs)
    return wrapped


@app.context_processor
def inject_auth():
    return {"can_edit": can_edit(), "login_enabled": bool(ADMIN_PASSWORD)}


@app.route("/login", methods=["GET", "POST"])
def login():
    nxt = request.values.get("next", "")
    if not nxt.startswith("/") or nxt.startswith("//"):
        nxt = url_for("index")
    if request.method == "POST":
        given = request.form.get("password", "")
        if ADMIN_PASSWORD and hmac.compare_digest(given.encode(), ADMIN_PASSWORD.encode()):
            session.clear()
            session["editor"] = True
            session.permanent = True
            flash("Logged in. You can now edit.", "ok")
            return redirect(nxt)
        flash("Wrong password", "error")
    return render_template("login.html", next=nxt)


@app.route("/logout", methods=["POST"])
def logout():
    session.clear()
    flash("Logged out", "ok")
    return redirect(url_for("index"))


def setup():
    os.makedirs(UPLOAD_DIR, exist_ok=True)
    first_run = not os.path.exists(DB_PATH)
    with app.app_context():
        init_db()
        if first_run and os.path.exists("data/MOTOR_DATA_1.xlsx"):
            from import_excel import import_workbook
            import_workbook("data/MOTOR_DATA_1.xlsx")


def distinct(column):
    rows = get_db().execute(
        f"SELECT DISTINCT {column} FROM motors WHERE {column} IS NOT NULL ORDER BY {column}")
    return [r[0] for r in rows]


def get_motor(motor_id):
    motor = get_db().execute("SELECT * FROM motors WHERE id = ?", (motor_id,)).fetchone()
    if motor is None:
        abort(404)
    return motor


def search_motors(args):
    sql = ["SELECT m.*, (SELECT filename FROM images i WHERE i.motor_id = m.id "
           "ORDER BY i.id LIMIT 1) AS thumb, (SELECT COUNT(*) FROM images i "
           "WHERE i.motor_id = m.id) AS image_count FROM motors m WHERE 1=1"]
    params = []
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


def save_images(motor_id, files):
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
    db.commit()
    return saved


@app.route("/")
def index():
    motors = search_motors(request.args)
    db = get_db()
    stats = {
        "motors": db.execute("SELECT COUNT(*) FROM motors").fetchone()[0],
        "areas": db.execute("SELECT COUNT(DISTINCT area) FROM motors").fetchone()[0],
        "photos": db.execute("SELECT COUNT(*) FROM images").fetchone()[0],
        "kw": db.execute("SELECT COALESCE(SUM(kw), 0) FROM motors").fetchone()[0],
    }
    return render_template("index.html", motors=motors, stats=stats,
                           areas=distinct("area"), manufacturers=distinct("manufacturer"),
                           args=request.args)


@app.route("/motor/<int:motor_id>")
def motor_detail(motor_id):
    motor = get_motor(motor_id)
    images = get_db().execute("SELECT * FROM images WHERE motor_id = ? ORDER BY id",
                              (motor_id,)).fetchall()
    return render_template("motor.html", motor=motor, images=images, fields=FIELDS)


@app.route("/motor/new", methods=["GET", "POST"])
@editor_required
def motor_new():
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
                f"INSERT INTO motors ({', '.join(COLUMNS)}) VALUES ({', '.join('?' * len(COLUMNS))})",
                [values[c] for c in COLUMNS])
            db.commit()
            save_images(cur.lastrowid, request.files.getlist("images"))
            flash(f"Motor {values['tag']} added", "ok")
            return redirect(url_for("motor_detail", motor_id=cur.lastrowid))
    return render_template("form.html", motor=motor, fields=FIELDS, areas=distinct("area"),
                           manufacturers=distinct("manufacturer"), is_new=True)


@app.route("/motor/<int:motor_id>/edit", methods=["GET", "POST"])
@editor_required
def motor_edit(motor_id):
    motor = get_motor(motor_id)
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
            db.commit()
            flash("Changes saved", "ok")
            return redirect(url_for("motor_detail", motor_id=motor_id))
    return render_template("form.html", motor=motor, motor_id=motor_id, fields=FIELDS,
                           areas=distinct("area"), manufacturers=distinct("manufacturer"),
                           is_new=False)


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
    db.commit()
    flash(f"Motor {motor['tag']} deleted", "ok")
    return redirect(url_for("index"))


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
    db.commit()
    flash("Photo deleted", "ok")
    return redirect(url_for("motor_detail", motor_id=img["motor_id"]))


@app.route("/uploads/<path:filename>")
def uploaded_file(filename):
    return send_from_directory(os.path.abspath(UPLOAD_DIR), filename)


@app.route("/export.xlsx")
def export():
    motors = search_motors(request.args)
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
    return send_file(buf, as_attachment=True, download_name="motors_export.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---- bulk photo import ----------------------------------------------------

def _batch_dir(batch):
    if not re.fullmatch(r"[0-9a-f]{32}", batch):
        abort(404)
    path = os.path.join(PENDING_DIR, batch)
    if not os.path.isdir(path):
        flash("That import has expired or was already finished", "error")
        abort(redirect(url_for("photos_import")))
    return path


def _clean_old_batches(max_age=24 * 3600):
    if not os.path.isdir(PENDING_DIR):
        return
    for name in os.listdir(PENDING_DIR):
        path = os.path.join(PENDING_DIR, name)
        if time.time() - os.path.getmtime(path) > max_age:
            shutil.rmtree(path, ignore_errors=True)


def _all_motors():
    return get_db().execute(
        "SELECT id, tag, area, nameplate FROM motors ORDER BY area, tag").fetchall()


@app.route("/photos/import", methods=["GET", "POST"])
@editor_required
def photos_import():
    if request.method == "GET":
        return render_template("photos_import.html", step="upload")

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
        return redirect(url_for("photos_import"))
    with open(os.path.join(bdir, "manifest.json"), "w") as fh:
        json.dump(entries, fh)
    return redirect(url_for("photos_review", batch=batch))


@app.route("/photos/import/<batch>", methods=["GET", "POST"])
@editor_required
def photos_review(batch):
    bdir = _batch_dir(batch)
    with open(os.path.join(bdir, "manifest.json")) as fh:
        entries = json.load(fh)
    motors = _all_motors()

    if request.method == "POST":
        db = get_db()
        plates = {}
        for m in db.execute("SELECT id, nameplate FROM motors WHERE nameplate IS NOT NULL"):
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
        db.commit()
        shutil.rmtree(bdir, ignore_errors=True)
        left = len(entries) - attached_photos
        flash(f"Imported {attached_photos} photo(s) onto {attached_links} motor(s)"
              + (f"; {left} skipped" if left else ""), "ok")
        return redirect(url_for("index", photos="with"))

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
                           options=options,
                           counts={k: sum(1 for r in rows if r["confidence"] == k)
                                   for k in ("exact", "likely", None)})


@app.route("/photos/import/<batch>/cancel", methods=["POST"])
@editor_required
def photos_cancel(batch):
    shutil.rmtree(_batch_dir(batch), ignore_errors=True)
    flash("Import cancelled", "ok")
    return redirect(url_for("index"))


setup()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)),
            debug=os.environ.get("FLASK_DEBUG") == "1")
