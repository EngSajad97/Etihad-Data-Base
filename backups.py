"""Backups: daily database snapshots, a recycle bin for deleted files, and a
full download.

* Snapshots are consistent copies of the SQLite database (sqlite's backup API,
  safe while the site is running), stored next to the database in `backups/`.
  One is taken automatically each day; the newest 14 automatic ones are kept.
  Admins can also take one by hand, and one is taken before every restore.
* Deleted photos and drawings go to `uploads/_trash/` for 30 days instead of
  being removed, so restoring an older snapshot can bring its files back.
* The full backup is a .zip with a fresh snapshot plus every photo and drawing,
  streamed to the browser so it needs no extra disk space.
"""
import datetime as dt
import fcntl
import os
import re
import sqlite3
import time
import zipfile

AUTO_KEEP = 14            # automatic daily snapshots kept
OTHER_KEEP = 20           # manual / before-restore snapshots kept
TRASH_DAYS = 30
DAILY_SECONDS = 24 * 3600
NAME_RE = re.compile(r"^db-(\d{8}-\d{6})-(auto|manual|before-restore|before-delete)\.sqlite$")

_last_check = 0.0


def _utcnow():
    return dt.datetime.now(dt.timezone.utc).replace(tzinfo=None)


def backup_dir(db_path):
    path = os.path.join(os.path.dirname(os.path.abspath(db_path)), "backups")
    os.makedirs(path, exist_ok=True)
    return path


class _Lock:
    """File lock so several web workers don't snapshot at the same moment."""
    def __init__(self, folder):
        self.path = os.path.join(folder, ".lock")

    def __enter__(self):
        self.fh = open(self.path, "w")
        fcntl.flock(self.fh, fcntl.LOCK_EX)
        return self

    def __exit__(self, *exc):
        fcntl.flock(self.fh, fcntl.LOCK_UN)
        self.fh.close()


def _copy_db(src_path, dest_path):
    src = sqlite3.connect(src_path)
    dest = sqlite3.connect(dest_path)
    try:
        src.backup(dest)
    finally:
        dest.close()
        src.close()


def snapshot(db_path, kind="manual"):
    """Take a snapshot. Returns its file name."""
    folder = backup_dir(db_path)
    with _Lock(folder):
        name = f"db-{_utcnow():%Y%m%d-%H%M%S}-{kind}.sqlite"
        while os.path.exists(os.path.join(folder, name)):  # two in one second
            time.sleep(1)
            name = f"db-{_utcnow():%Y%m%d-%H%M%S}-{kind}.sqlite"
        tmp = os.path.join(folder, name + ".part")
        _copy_db(db_path, tmp)
        os.replace(tmp, os.path.join(folder, name))
        _prune(folder)
    return name


def _prune(folder):
    snaps = list_snapshots_in(folder)
    autos = [s for s in snaps if s["kind"] == "auto"]
    others = [s for s in snaps if s["kind"] != "auto"]
    for s in autos[AUTO_KEEP:] + others[OTHER_KEEP:]:
        try:
            os.remove(os.path.join(folder, s["name"]))
        except FileNotFoundError:
            pass


def list_snapshots_in(folder):
    out = []
    for name in os.listdir(folder):
        m = NAME_RE.match(name)
        if not m:
            continue
        path = os.path.join(folder, name)
        out.append({"name": name, "kind": m.group(2), "size": os.path.getsize(path),
                    "taken": dt.datetime.strptime(m.group(1), "%Y%m%d-%H%M%S")})
    return sorted(out, key=lambda s: s["taken"], reverse=True)


def list_snapshots(db_path):
    return list_snapshots_in(backup_dir(db_path))


def snapshot_path(db_path, name):
    if not NAME_RE.match(name or ""):
        return None
    path = os.path.join(backup_dir(db_path), name)
    return path if os.path.exists(path) else None


def snapshot_summary(path):
    """Counts inside a snapshot, to show before restoring it."""
    conn = sqlite3.connect(f"file:{path}?mode=ro", uri=True)
    try:
        def count(table):
            try:
                return conn.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0]
            except sqlite3.Error:
                return 0
        return {"plants": count("plants"), "sections": count("sections"),
                "items": count("motors"), "photos": count("images"),
                "documents": count("documents"), "users": count("users")}
    finally:
        conn.close()


def daily_if_due(db_path):
    """Take the automatic daily snapshot if the last one is a day old.
    Cheap to call on every request: it checks at most every 10 minutes."""
    global _last_check
    now = time.time()
    if now - _last_check < 600 or not os.path.exists(db_path):
        return None
    _last_check = now
    autos = [s for s in list_snapshots(db_path) if s["kind"] == "auto"]
    if autos and (_utcnow() - autos[0]["taken"]).total_seconds() < DAILY_SECONDS:
        return None
    return snapshot(db_path, "auto")


def restore(db_path, name, upload_dir):
    """Replace the live database with a snapshot (after snapshotting the current
    state), and bring back photos/drawings it needs from the recycle bin."""
    src = snapshot_path(db_path, name)
    if src is None:
        raise ValueError("That snapshot no longer exists")
    before = snapshot(db_path, "before-restore")
    folder = backup_dir(db_path)
    with _Lock(folder):
        source = sqlite3.connect(src)
        live = sqlite3.connect(db_path)
        try:
            source.backup(live)
        finally:
            live.close()
            source.close()
    recovered = recover_files(db_path, upload_dir)
    return before, recovered


# ---- recycle bin ----------------------------------------------------------

def trash_dir(upload_dir):
    return os.path.join(upload_dir, "_trash")


def trash_file(upload_dir, relative):
    """Move uploads/<relative> into the recycle bin instead of deleting it."""
    src = os.path.join(upload_dir, relative)
    if not os.path.exists(src):
        return
    dest = os.path.join(trash_dir(upload_dir), relative)
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    os.replace(src, dest)
    os.utime(dest)  # the 30 days count from deletion


def empty_old_trash(upload_dir):
    root = trash_dir(upload_dir)
    if not os.path.isdir(root):
        return
    cutoff = time.time() - TRASH_DAYS * 86400
    for folder, _dirs, files in os.walk(root):
        for f in files:
            path = os.path.join(folder, f)
            if os.path.getmtime(path) < cutoff:
                os.remove(path)


def recover_files(db_path, upload_dir):
    """Move files the database refers to back out of the recycle bin."""
    conn = sqlite3.connect(db_path)
    try:
        wanted = [r[0] for r in conn.execute("SELECT filename FROM images")]
        try:
            wanted += ["docs/" + r[0] for r in conn.execute("SELECT filename FROM documents")]
        except sqlite3.Error:
            pass
    finally:
        conn.close()
    recovered = 0
    for rel in set(wanted):
        live = os.path.join(upload_dir, rel)
        trashed = os.path.join(trash_dir(upload_dir), rel)
        if not os.path.exists(live) and os.path.exists(trashed):
            os.makedirs(os.path.dirname(live), exist_ok=True)
            os.replace(trashed, live)
            recovered += 1
    return recovered


def folder_size(path):
    total = 0
    for folder, _dirs, files in os.walk(path):
        for f in files:
            try:
                total += os.path.getsize(os.path.join(folder, f))
            except OSError:
                pass
    return total


# ---- full download --------------------------------------------------------

class _Chunks:
    """A write-only file for zipfile that hands written bytes to a generator."""
    def __init__(self):
        self.parts, self.pos = [], 0

    def write(self, data):
        self.parts.append(bytes(data))
        self.pos += len(data)
        return len(data)

    def tell(self):
        return self.pos

    def flush(self):
        pass

    def take(self):
        data, self.parts = b"".join(self.parts), []
        return data


def stream_full_backup(db_path, upload_dir, readme):
    """Yield a .zip (database snapshot + all photos and drawings) piece by piece."""
    folder = backup_dir(db_path)
    tmp = os.path.join(folder, f"download-{os.getpid()}-{time.time_ns()}.sqlite")
    _copy_db(db_path, tmp)
    out = _Chunks()
    try:
        with zipfile.ZipFile(out, "w") as zf:
            zf.writestr("README.txt", readme)
            zf.write(tmp, "database/motors.db", compress_type=zipfile.ZIP_DEFLATED)
            yield out.take()
            for root, dirs, files in os.walk(upload_dir):
                dirs[:] = [d for d in dirs if d not in ("_pending", "_trash")]
                for f in sorted(files):
                    path = os.path.join(root, f)
                    rel = os.path.relpath(path, upload_dir)
                    # photos and PDFs are already compressed; store them as-is
                    zf.write(path, "uploads/" + rel, compress_type=zipfile.ZIP_STORED)
                    yield out.take()
        yield out.take()
    finally:
        try:
            os.remove(tmp)
        except FileNotFoundError:
            pass


# ---- restore a full backup (.zip) -----------------------------------------

def restore_full_zip(db_path, upload_dir, zip_file):
    """Replace everything with a full backup downloaded from this or another
    copy of the site (e.g. when moving to a new Render service).

    The current state is snapshotted first. Photos and drawings in the zip are
    added to the uploads folder (existing files are kept). Returns
    (before-snapshot name, number of files written, summary of the restored data).
    """
    try:
        zf = zipfile.ZipFile(zip_file)
    except zipfile.BadZipFile:
        raise ValueError("This is not a .zip file") from None
    with zf:
        if "database/motors.db" not in zf.namelist():
            raise ValueError("This .zip is not a full backup from this site "
                             "(database/motors.db is missing)")
        folder = backup_dir(db_path)
        tmp = os.path.join(folder, f"upload-{os.getpid()}-{time.time_ns()}.sqlite")
        try:
            with zf.open("database/motors.db") as src, open(tmp, "wb") as out:
                while chunk := src.read(1 << 20):
                    out.write(chunk)
            try:
                conn = sqlite3.connect(f"file:{tmp}?mode=ro", uri=True)
                ok = conn.execute("PRAGMA integrity_check").fetchone()[0] == "ok"
                has_tables = conn.execute("SELECT COUNT(*) FROM sqlite_master WHERE type = 'table' "
                                          "AND name IN ('plants', 'motors')").fetchone()[0] == 2
                conn.close()
            except sqlite3.Error:
                ok = has_tables = False
            if not (ok and has_tables):
                raise ValueError("The database inside this backup is damaged or not from this site")
            summary = snapshot_summary(tmp)
            before = snapshot(db_path, "before-restore")
            with _Lock(folder):
                source = sqlite3.connect(tmp)
                live = sqlite3.connect(db_path)
                try:
                    source.backup(live)
                finally:
                    live.close()
                    source.close()
        finally:
            try:
                os.remove(tmp)
            except FileNotFoundError:
                pass

        written = 0
        root = os.path.realpath(upload_dir)
        for info in zf.infolist():
            if info.is_dir() or not info.filename.startswith("uploads/"):
                continue
            rel = os.path.normpath(info.filename[len("uploads/"):])
            dest = os.path.realpath(os.path.join(root, rel))
            # never write outside the uploads folder, or into the work folders
            if not dest.startswith(root + os.sep) or rel.split(os.sep)[0] in ("_trash", "_pending"):
                continue
            if os.path.exists(dest) and os.path.getsize(dest) == info.file_size:
                continue
            os.makedirs(os.path.dirname(dest), exist_ok=True)
            with zf.open(info) as src, open(dest + ".part", "wb") as out:
                while chunk := src.read(1 << 20):
                    out.write(chunk)
            os.replace(dest + ".part", dest)
            written += 1
    recover_files(db_path, upload_dir)
    return before, written, summary
