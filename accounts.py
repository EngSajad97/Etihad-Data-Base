"""Personal login accounts, roles and the change history.

Roles:
  editor  can add, edit and delete motors, photos, sections and imports
  admin   everything an editor can do, plus managing user accounts

Viewing and searching need no account.

First start: when there are no accounts yet and the ADMIN_PASSWORD environment
variable is set, an "admin" account is created with that password, so the
previous shared editor password keeps working as the admin login. With no
accounts and no ADMIN_PASSWORD (local use), editing is open to everyone.
"""
import functools
import json
import os
import time

from flask import (abort, flash, g, redirect, render_template, request, session,
                   url_for)
from werkzeug.security import check_password_hash, generate_password_hash

from db import get_db

ROLES = {"editor": "Editor", "admin": "Admin"}
MIN_PASSWORD = 8
LOGIN_LIMIT = 8                # failed attempts per username+IP ...
LOGIN_WINDOW = 15 * 60         # ... within this many seconds
_failed = {}


# ---- current user ---------------------------------------------------------

def _any_users():
    return get_db().execute("SELECT 1 FROM users LIMIT 1").fetchone() is not None


def current_user():
    if "user" not in g:
        g.user = None
        uid = session.get("uid")
        if uid:
            row = get_db().execute("SELECT * FROM users WHERE id = ? AND active = 1",
                                   (uid,)).fetchone()
            # A changed password or role signs the user out of old sessions.
            if row and session.get("ver") == _session_version(row):
                g.user = row
            else:
                session.clear()
    return g.user


def _session_version(user):
    return f"{user['password_hash'][-12:]}:{user['role']}"


def open_mode():
    """No accounts exist: local use, editing needs no login."""
    if "open_mode" not in g:
        g.open_mode = not _any_users()
    return g.open_mode


def can_edit():
    return current_user() is not None or open_mode()


def is_admin():
    user = current_user()
    return (user is not None and user["role"] == "admin") or open_mode()


def editor_required(view):
    @functools.wraps(view)
    def wrapped(*args, **kwargs):
        if not can_edit():
            flash("Please log in to make changes", "error")
            return redirect(url_for("login", next=request.full_path))
        return view(*args, **kwargs)
    return wrapped


def admin_required(view):
    @functools.wraps(view)
    def wrapped(*args, **kwargs):
        if not can_edit():
            return redirect(url_for("login", next=request.full_path))
        if not is_admin():
            abort(403)
        return view(*args, **kwargs)
    return wrapped


# ---- history --------------------------------------------------------------

def log_action(action, summary, motor_id=None, section_id=None, details=None):
    """Record a change. Call before db.commit() so it's saved with the change."""
    user = current_user()
    get_db().execute(
        "INSERT INTO history (user_id, username, action, motor_id, section_id, summary, details) "
        "VALUES (?, ?, ?, ?, ?, ?, ?)",
        (user["id"] if user else None,
         (user["full_name"] or user["username"]) if user else "(no login)",
         action, motor_id, section_id, summary,
         json.dumps(details, ensure_ascii=False) if details else None))


def describe_changes(old, new, labels):
    """[(label, old, new)] for fields whose value changed."""
    changes = []
    for col, label in labels:
        before, after = old[col], new[col]
        if (before in (None, "") and after in (None, "")) or before == after:
            continue
        changes.append([label, before, after])
    return changes


# ---- setup ----------------------------------------------------------------

def bootstrap_admin():
    db = get_db()
    password = os.environ.get("ADMIN_PASSWORD")
    if password and not _any_users():
        db.execute("INSERT INTO users (username, full_name, password_hash, role) "
                   "VALUES ('admin', 'Administrator', ?, 'admin')",
                   (generate_password_hash(password),))
        db.commit()


def _active_admins(db, excluding=None):
    return db.execute("SELECT COUNT(*) FROM users WHERE role = 'admin' AND active = 1 "
                      "AND id != ?", (excluding or 0,)).fetchone()[0]


def _validate_password(pw, confirm):
    if len(pw) < MIN_PASSWORD:
        return f"Password must be at least {MIN_PASSWORD} characters"
    if pw != confirm:
        return "The two passwords don't match"
    return None


# ---- routes ---------------------------------------------------------------

def init_app(app):
    @app.context_processor
    def inject_auth():
        return {"can_edit": can_edit(), "is_admin": is_admin(),
                "current_user": current_user(), "open_mode": open_mode(), "ROLES": ROLES}

    @app.route("/login", methods=["GET", "POST"])
    def login():
        nxt = request.values.get("next", "")
        if not nxt.startswith("/") or nxt.startswith("//"):
            nxt = url_for("index")
        if current_user():
            return redirect(nxt)
        if request.method == "POST":
            username = request.form.get("username", "").strip()
            password = request.form.get("password", "")
            key = (username.lower(), request.remote_addr)
            now = time.time()
            attempts = [t for t in _failed.get(key, []) if now - t < LOGIN_WINDOW]
            if len(attempts) >= LOGIN_LIMIT:
                flash("Too many failed attempts. Please wait 15 minutes and try again.", "error")
                return render_template("login.html", next=nxt, username=username), 429
            db = get_db()
            user = db.execute("SELECT * FROM users WHERE username = ?", (username,)).fetchone()
            if user and user["active"] and check_password_hash(user["password_hash"], password):
                _failed.pop(key, None)
                session.clear()
                session["uid"] = user["id"]
                session["ver"] = _session_version(user)
                session.permanent = True
                db.execute("UPDATE users SET last_login = CURRENT_TIMESTAMP WHERE id = ?",
                           (user["id"],))
                db.commit()
                flash(f"Welcome, {user['full_name'] or user['username']}", "ok")
                return redirect(nxt)
            attempts.append(now)
            _failed[key] = attempts
            flash("Wrong username or password" if not (user and not user["active"])
                  else "This account is disabled. Ask an admin.", "error")
            return render_template("login.html", next=nxt, username=username), 401
        return render_template("login.html", next=nxt, username="")

    @app.route("/logout", methods=["POST"])
    def logout():
        session.clear()
        flash("Logged out", "ok")
        return redirect(url_for("index"))

    @app.route("/account", methods=["GET", "POST"])
    @editor_required
    def account():
        user = current_user()
        if user is None:  # open mode has no account to change
            return redirect(url_for("users_admin"))
        if request.method == "POST":
            db = get_db()
            if not check_password_hash(user["password_hash"], request.form.get("current", "")):
                flash("Your current password is wrong", "error")
            elif err := _validate_password(request.form.get("password", ""),
                                           request.form.get("confirm", "")):
                flash(err, "error")
            else:
                new_hash = generate_password_hash(request.form["password"])
                db.execute("UPDATE users SET password_hash = ? WHERE id = ?", (new_hash, user["id"]))
                db.commit()
                session["ver"] = f"{new_hash[-12:]}:{user['role']}"
                flash("Password changed", "ok")
                return redirect(url_for("account"))
        return render_template("account.html", user=user)

    @app.route("/admin/users", methods=["GET", "POST"])
    @admin_required
    def users_admin():
        db = get_db()
        if request.method == "POST":
            username = request.form.get("username", "").strip()
            role = request.form.get("role", "editor")
            err = None
            if not username or not username.replace(".", "").replace("_", "").replace("-", "").isalnum():
                err = "Username can use letters, numbers, dots, dashes and underscores"
            elif role not in ROLES:
                err = "Pick a role"
            elif db.execute("SELECT 1 FROM users WHERE username = ?", (username,)).fetchone():
                err = f"The username “{username}” is already taken"
            else:
                err = _validate_password(request.form.get("password", ""),
                                         request.form.get("confirm", ""))
            if err:
                flash(err, "error")
            else:
                db.execute("INSERT INTO users (username, full_name, password_hash, role) "
                           "VALUES (?, ?, ?, ?)",
                           (username, request.form.get("full_name", "").strip() or None,
                            generate_password_hash(request.form["password"]), role))
                log_action("user", f"Added account {username} ({ROLES[role]})")
                db.commit()
                flash(f"Account “{username}” created. Give them the username and password.", "ok")
                return redirect(url_for("users_admin"))
        users = db.execute("SELECT u.*, (SELECT COUNT(*) FROM history h WHERE h.user_id = u.id) "
                           "AS changes FROM users u ORDER BY u.active DESC, u.username").fetchall()
        return render_template("users.html", users=users, form=request.form)

    @app.route("/admin/users/<int:user_id>", methods=["POST"])
    @admin_required
    def user_update(user_id):
        db = get_db()
        user = db.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
        if user is None:
            abort(404)
        me = current_user()
        action = request.form.get("action")
        if action == "password":
            err = _validate_password(request.form.get("password", ""),
                                     request.form.get("confirm", ""))
            if err:
                flash(err, "error")
            else:
                new_hash = generate_password_hash(request.form["password"])
                db.execute("UPDATE users SET password_hash = ? WHERE id = ?", (new_hash, user_id))
                log_action("user", f"Reset password for {user['username']}")
                db.commit()
                if me and me["id"] == user_id:
                    session["ver"] = f"{new_hash[-12:]}:{user['role']}"
                flash(f"Password for {user['username']} changed", "ok")
        elif action in ("role", "disable", "enable"):
            role = request.form.get("role", user["role"]) if action == "role" else user["role"]
            active = {"disable": 0, "enable": 1}.get(action, user["active"])
            if role not in ROLES:
                abort(400)
            losing_admin = user["role"] == "admin" and user["active"] and (role != "admin" or not active)
            if losing_admin and _active_admins(db, excluding=user_id) == 0:
                flash("There must always be at least one active admin", "error")
            elif me and me["id"] == user_id and losing_admin:
                flash("You can't remove your own admin access. Ask another admin.", "error")
            else:
                db.execute("UPDATE users SET role = ?, active = ?, full_name = ? WHERE id = ?",
                           (role, active, request.form.get("full_name", user["full_name"] or "").strip()
                            or None, user_id))
                what = {"role": f"set {user['username']} to {ROLES[role]}",
                        "disable": f"Disabled account {user['username']}",
                        "enable": f"Enabled account {user['username']}"}[action]
                log_action("user", what[0].upper() + what[1:])
                db.commit()
                flash("Account updated", "ok")
        else:
            abort(400)
        return redirect(url_for("users_admin"))

    @app.route("/history")
    @editor_required
    def history():
        db = get_db()
        params, where = [], []
        if request.args.get("user"):
            where.append("h.username = ?")
            params.append(request.args["user"])
        if request.args.get("section", "").isdigit():
            where.append("h.section_id = ?")
            params.append(int(request.args["section"]))
        page = max(int(request.args.get("page", "1")) if request.args.get("page", "1").isdigit() else 1, 1)
        rows = db.execute(
            "SELECT h.*, s.name AS section_name, p.name AS plant_name, m.tag AS motor_tag "
            "FROM history h LEFT JOIN sections s ON s.id = h.section_id "
            "LEFT JOIN plants p ON p.id = s.plant_id LEFT JOIN motors m ON m.id = h.motor_id "
            + (("WHERE " + " AND ".join(where)) if where else "")
            + " ORDER BY h.id DESC LIMIT 101 OFFSET ?", params + [(page - 1) * 100]).fetchall()
        names = [r[0] for r in db.execute(
            "SELECT DISTINCT username FROM history WHERE username IS NOT NULL ORDER BY 1")]
        return render_template("history.html", rows=rows[:100], more=len(rows) > 100,
                               page=page, names=names, args=request.args, parse=_parse_details)


def _parse_details(raw):
    try:
        return json.loads(raw) if raw else None
    except ValueError:
        return None
