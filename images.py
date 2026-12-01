"""Photo storage helpers and filename-to-motor matching for bulk imports."""
import difflib
import os
import re
import uuid

try:
    from PIL import Image, ImageOps
except ImportError:  # Pillow is optional; photos are then stored as uploaded.
    Image = None

ALLOWED_EXT = {".jpg", ".jpeg", ".png", ".gif", ".webp", ".heic", ".bmp"}
MAX_SIDE = 2000      # px; phone photos are shrunk to save disk space
JPEG_QUALITY = 85


def is_image_name(name):
    base = os.path.basename(name)
    return (not base.startswith(".") and not base.startswith("__")
            and os.path.splitext(base)[1].lower() in ALLOWED_EXT)


def store_image(stream, original_name, upload_dir):
    """Save an uploaded photo, rotated upright and resized. Returns the stored filename."""
    os.makedirs(upload_dir, exist_ok=True)
    ext = os.path.splitext(original_name)[1].lower()
    if Image is not None and ext in {".jpg", ".jpeg", ".png", ".webp", ".bmp"}:
        try:
            img = Image.open(stream)
            img = ImageOps.exif_transpose(img)
            img.thumbnail((MAX_SIDE, MAX_SIDE))
            name = f"{uuid.uuid4().hex}.jpg"
            img.convert("RGB").save(os.path.join(upload_dir, name), "JPEG",
                                    quality=JPEG_QUALITY, optimize=True)
            return name
        except Exception:
            stream.seek(0)
    name = f"{uuid.uuid4().hex}{ext}"
    with open(os.path.join(upload_dir, name), "wb") as out:
        out.write(stream.read())
    return name


def remove_if_unused(db, filename, upload_dir):
    """Delete a stored file once no image row references it any more."""
    still_used = db.execute("SELECT 1 FROM images WHERE filename = ? LIMIT 1",
                            (filename,)).fetchone()
    if not still_used:  # to the recycle bin for 30 days, see backups.py
        from backups import trash_file
        trash_file(upload_dir, filename)


# ---- matching -------------------------------------------------------------

def normalize(text):
    """'B-1050 (2).jpg' -> 'B1050', 'BOILER 1,2,3 PUMPS' -> 'BOILER123PUMPS'."""
    text = os.path.splitext(os.path.basename(text))[0].upper()
    text = re.sub(r"\s*\(\d+\)$", "", text)          # "name (2)" = second photo
    return re.sub(r"[^A-Z0-9]", "", text)


def build_targets(motors):
    """Match targets: every motor tag, plus every nameplate shared by motors."""
    targets = []
    by_plate = {}
    for m in motors:
        targets.append({"value": f"m:{m['id']}", "label": f"{m['tag']}  ({m['area']})" if m["area"] else m["tag"],
                        "keys": [normalize(m["tag"])], "words": [words(m["tag"])], "count": 1})
        if m["nameplate"]:
            by_plate.setdefault(m["nameplate"], []).append(m)
    for plate, group in by_plate.items():
        tags = ", ".join(g["tag"] for g in group[:4]) + ("…" if len(group) > 4 else "")
        label = (f"Name plate “{plate}” → {tags}" if len(group) > 1
                 else f"Name plate “{plate}” → {group[0]['tag']}")
        targets.append({"value": f"p:{plate}", "label": label,
                        "keys": [normalize(plate)], "words": [words(plate)], "count": len(group)})
    return targets


def words(text):
    text = os.path.splitext(os.path.basename(text))[0].upper()
    text = re.sub(r"\s*\(\d+\)$", "", text)
    return set(re.findall(r"[A-Z0-9]+", text))


def similarity(name, key, name_words, key_words):
    """Blend of shared whole words and character similarity, 0..1."""
    score = difflib.SequenceMatcher(None, name, key).ratio() * 0.9
    if name_words and key_words:
        shared = len(name_words & key_words)
        score = max(score, 2 * shared / (len(name_words) + len(key_words)))
    if len(key) >= 6 and (key in name or name in key):
        score = max(score, 0.8)
    return score


def best_match(filename, targets):
    """Return (target, confidence) where confidence is 'exact', 'likely' or None."""
    key = normalize(filename)
    if not key:
        return None, None
    exact = [t for t in targets if key in t["keys"]]
    if exact:
        # Prefer the nameplate group when it covers several motors.
        exact.sort(key=lambda t: (-t["count"], t["value"].startswith("m:")))
        return exact[0], "exact"
    name_words = words(filename)
    best, score = None, 0.0
    for t in targets:
        for k, kw in zip(t["keys"], t["words"]):
            s = similarity(key, k, name_words, kw)
            if s > score:
                best, score = t, s
    return (best, "likely") if score >= 0.72 else (None, None)
