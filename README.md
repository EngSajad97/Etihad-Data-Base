# Etihad Equipment Database

A web app for Etihad's equipment data, organized as **plants → sections → items**.
The home page lists the plants (Sugar Plant, Extraction Plant, Flour Mill Plant,
Oil Plant, Transport Section, Port Section at first start). Each plant has
sections, and **each section chooses its own headers**, so a section can hold
motors, valves, pumps, trucks or anything else. Every item can have photos.

The **Extraction Plant → Motor Data** section was imported from
`data/MOTOR_DATA_1.xlsx`: about **500 motors** across 8 areas.

**SwitchGear** sections (11 kV panels, from `data/SwitchGear_Data.xlsx`):
**Sugar Plant** (New Power Plant and Old Power Plant as areas, 19 panels),
**Extraction Plant** (6) and **Flour Mill Plant** (5). These are loaded once,
automatically, when the site starts (see `seeds.py`); after that they're normal
sections that can be edited, re-imported or deleted.

## Look and feel

A side menu lists every plant with its sections (a slide-in menu on phones). Tables are
dense, with tags and numbers in a monospace face; on phones each row becomes a card that
shows only the filled-in fields, and the extra filters fold behind a **Filters** button.
Light and dark mode follow the device. The palette is warm stone with blueprint blue;
red, amber and green are kept for danger, attention and done. Fonts (SUSE, JetBrains
Mono, SIL Open Font License) and line icons (Lucide, ISC) are bundled in `static/`, so
the site needs no outside servers.

## Plants and sections

- **Plants** (admins): add, rename, change icon, reorder on the home page, delete.
  Deleting a plant deletes its sections, items and photos; you must type the plant
  name to confirm.
- **Sections** (editors): add with a name, what one item is called (Motor, Valve,
  Truck…) and the headers. Rename, move to another plant, change headers, delete.
  An empty section can be deleted by an editor. A section that still has items can
  only be deleted by an admin, who must type its name.

### Drawings & documents

Each section has a **📐 Drawings & documents** card, e.g. for the **11 kV SLD** in the
SwitchGear sections. Editors upload a PDF (multi-page is fine) or an image, up to
60 MB, with a title; they can rename it, replace the file, show it first, or delete
it. A section with several drawings shows them as tabs. Everyone can view them on
the page with zoom, open them full screen, or download them. PDFs are drawn with
PDF.js (bundled in `static/pdfjs`, Apache 2.0), so they display on phones too and
need no internet access beyond the site itself. Files are stored in
`instance/uploads/docs/` (on Render: `/var/data/uploads/docs/`).

### Headers

When adding a section (or later in **Section settings → Headers**) you choose:

- **Built-in headers:** Tag, Area, kW, Amps, RPM, Cable, Manufacturer, Type,
  Serial number, Name plate, Level, Quantity, Notes. Tick the ones you need and
  rename any of them (e.g. "Tag" → "Valve No."). Using Area gives area filters and
  one Excel sheet per area; kW gives kW filters and totals; Name plate lets one
  photo attach to all items sharing it.
- **Your own headers** with a type: text, number, long text or date
  (e.g. "Pressure (bar)", "Next service").
- **In list:** whether a header is a column in the section's table. Every used
  header appears on the item page, in the form and in Excel.
- Order with ↑ ↓. The first header (Tag) is always used and required.

Removing a header only hides it: the values are kept and come back if the header
is added again with the same name.

## Features

- **Search** by tag, motor type, serial number, name plate, notes or manufacturer
- **Filter** by area, manufacturer, kW range, and whether the motor has photos
- **Motor page** with all its specs and a photo gallery. On a phone, tap to take a photo with the camera
- **Add / edit / delete** motors; editors can also tick several rows (or select all,
  also on a filtered list; shift-click selects a range) and delete them together.
  A snapshot is saved before every bulk delete so it can be undone from Backups
- **Export to Excel**: the current search results, one sheet per area
- **Import Excel** (📥 on a section page): upload a file with the section's headers
  in the first row (one sheet per area if the section uses Area). Each section has
  its own downloadable template. Motor sections also accept the `MOTOR_DATA_1.xlsx`
  layout (MOTOR, MOTOR AMPS…). Two-row headers work too: a merged "I CT Rating"
  over "Primary | Secondary" is read as "I CT Rating Primary" and "I CT Rating
  Secondary". A sheet name that is nearly an existing area ("NewPowerPalnt" →
  "New Power Plant") imports into that area. A preview shows each sheet, how many motors are new or already
  in the section, and flags copied sheets (like EXTRACTION3). Choose to skip, update
  or re-add motors that already exist (matched by tag and area). 
- **Bulk photo import** (📷 Bulk photos): choose a whole folder, many photos or a
  `.zip`. Each photo is matched to a motor by its file name, either the motor
  **tag** (`M10A.jpg`) or the **name plate** (`BIG 5 PUMPS.jpeg`). A name plate
  photo is attached to every motor sharing that name plate. You check and adjust
  each match before importing. Add `(2)`, `(3)`… to the name for extra photos of
  the same motor. Photos are rotated upright and shrunk to max 2000 px to save
  disk space.

## Run it

```bash
python -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python app.py
```

Then open http://localhost:5000. Other devices on the same network can use
`http://<this-computer's-IP>:5000`.

On first start the database (`instance/motors.db`) is created and filled from
the Excel file automatically. A database from an older version is upgraded on
start: plants are added and all existing motors (with their photos) move into
Extraction Plant → Motor Data. Uploaded photos are saved in `instance/uploads/`.
**Back up the `instance/` folder.** It holds all edits and photos, and it is
not stored in git.

For production, use gunicorn and set a secret key and the first admin password:

```bash
SECRET_KEY=some-long-random-string ADMIN_PASSWORD=your-password \
  .venv/bin/gunicorn --preload -w 2 -b 0.0.0.0:8000 app:app
```

## Accounts

Everyone with the link can **view, search and export**. Changing anything needs a
personal account:

| Role | Can do |
|---|---|
| **Editor** | add, edit and delete motors, photos and sections; Excel and bulk photo imports |
| **Admin** | everything an editor can do, plus add accounts, reset passwords, change roles, disable accounts (👥 Users) |

- **First login:** on first start an `admin` account is created with the
  `ADMIN_PASSWORD` environment variable as its password (on Render, the old shared
  editor password). Log in as `admin`, create accounts for each person, and change
  the admin password under 👤 → Change password.
- There is always at least one active admin, and admins can't remove their own
  admin access. Accounts are disabled rather than deleted so history stays complete.
- Changing a password or role signs that account out on its other devices.
  Disabling an account signs it out immediately.
- 8 wrong passwords within 15 minutes block that username from that address for 15 minutes.
- **🕘 History** lists every change with who made it and when. Motor edits keep the old
  and new value of each field, and each motor page shows its recent changes.
- Running locally with no accounts and no `ADMIN_PASSWORD`, editing is open until the
  first account is created.

## Backups (💾 Backups, admins)

- **Daily snapshots:** a consistent copy of the database is taken automatically
  once a day (by the first visit after it's due); the newest 14 are kept in
  `backups/` next to the database (on Render `/var/data/backups/`). Admins can
  also take one by hand, e.g. before a big Excel import.
- **Restore:** puts all data back as it was in a snapshot (type RESTORE to
  confirm). The current state is saved first as a "Before restore" snapshot, so a
  restore can be undone.
- **Recycle bin:** deleted photos and drawings are moved to `uploads/_trash/` and
  kept for 30 days, so restoring an older snapshot brings its files back too.
- **Full backup (.zip):** the whole database plus every photo and drawing, streamed
  to the browser. Download one regularly and keep it off the server: snapshots
  live on the same disk as the site. The zip's README explains how to restore it.
- **Restore from a full backup (.zip):** upload a full backup on the Backups page
  to replace all data with it (photos and drawings included). Use it to recover,
  or to move the site to a new Render service: download a full backup from the old
  service, then restore it on the new one and log in with your old account.

## Hosting on Render

`render.yaml` sets up everything: a web service plus a 1 GB persistent disk at
`/var/data` for the database and photos.

1. Sign in at https://dashboard.render.com with GitHub and allow Render to access
   this repository.
2. **New → Blueprint**, pick `Etihad-Data-Base`, then **Apply**.
3. When asked for `ADMIN_PASSWORD`, type the password for the first `admin` account.
4. Wait for the deploy to finish. The site is at
   `https://etihad-motor-database.onrender.com` (or similar).

Every push to `main` redeploys automatically. Data and photos on the disk are
kept between deploys. Use Render's disk snapshots, or download the
`/var/data` folder through the Render shell, as a backup.

Cost: a persistent disk needs the **Starter** plan (about $7/month) plus
about $0.25/GB/month for the disk.

## Re-importing the Excel file

```bash
.venv/bin/python import_excel.py data/MOTOR_DATA_1.xlsx --replace
```

`--replace` removes the motors that came from Excel before importing again.
Motors added by hand in the website are kept. Photos are attached to motor
records, so re-importing drops photos of the replaced Excel motors.

### Cleaning done during import

- Columns are matched by header name, because the sheets have different layouts.
- `"45KW "`, `"81A"` etc. are stored as numbers.
- On the **FEEDMILL** sheet, kW and amps were typed in each other's columns. They are
  detected by their unit and swapped back.
- **EXTRACTION3** is a copy of EXTRACTION (its only difference is a typo, `990A` RPM),
  so it is skipped.
- Manufacturer names are normalized (`SIEMINS` → `SIEMENS`, `SEW EURODRIVE` → `SEW-EURODRIVE`).
- Extra text in unlabeled columns (e.g. "SILOFARM TO PREP") goes into **Notes**.
- SBMH and PREMIX sheets are empty ("COMMING SOON") for now.

## Files

| File | Purpose |
|---|---|
| `app.py` | Flask web app (routes, upload, export) |
| `db.py` | SQLite schema, connection and upgrades |
| `fields.py` | Per-section headers: built-in and custom |
| `seeds.py` | One-time data loads at start-up (SwitchGear) |
| `backups.py` | Daily snapshots, restore, recycle bin, full download |
| `accounts.py` | Login accounts, roles and change history |
| `import_excel.py` | Excel → database import and cleaning |
| `templates/`, `static/` | Pages and styling |
| `data/` | Original Excel source |
| `render.yaml` | Render hosting configuration |
