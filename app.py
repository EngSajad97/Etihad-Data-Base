"""Etihad motor database: a small web app to search, edit and photograph motors."""
import functools
import hmac
import io
import os
import uuid

from flask import (Flask, abort, flash, redirect, render_template, request,
                   send_file, send_from_directory, session, url_for)
from openpyxl import Workbook
from werkzeug.utils import secure_filename

from db import DB_PATH, close_db, get_db, init_db

UPLOAD_DIR = os.environ.get("MOTOR_UPLOADS", os.path.join("instance", "uploads"))
ALLOWED_EXT = {".jpg", ".jpeg", ".png", ".gif", ".webp", ".heic", ".bmp"}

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
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB per request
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
        ext = os.path.splitext(f.filename)[1].lower()
        if ext not in ALLOWED_EXT:
            flash(f"Skipped {f.filename}: not an image", "error")
            continue
        name = f"{uuid.uuid4().hex}{ext}"
        f.save(os.path.join(UPLOAD_DIR, name))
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
    for img in db.execute("SELECT filename FROM images WHERE motor_id = ?", (motor_id,)):
        _remove_file(img["filename"])
    db.execute("DELETE FROM motors WHERE id = ?", (motor_id,))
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
    _remove_file(img["filename"])
    db.execute("DELETE FROM images WHERE id = ?", (image_id,))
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


def _remove_file(filename):
    try:
        os.remove(os.path.join(UPLOAD_DIR, filename))
    except FileNotFoundError:
        pass


setup()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)),
            debug=os.environ.get("FLASK_DEBUG") == "1")
