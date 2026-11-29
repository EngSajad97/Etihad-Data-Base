# Etihad Equipment Database

A web app for Etihad's equipment data. The home page lists the plants:
**Sugar Plant, Extraction Plant, Flour Mill Plant, Oil Plant, Transport Section,
Port Section**. Each plant has sections, and each section holds a motor list with
photos (name plates, motors, cabling) for each motor. Editors can add, rename and
delete sections from the plant page; a section can only be deleted when it's empty.

The **Extraction Plant → Motor Data** section was imported from `data/MOTOR_DATA_1.xlsx`: about **500 motors** across
8 areas (PREPRATION, EXTRACTION, SILO FORM, MEAL & HULLS, BOILER,
COOLING TOWER, DRYER, FEEDMILL).

## Features

- **Search** by tag, motor type, serial number, name plate, notes or manufacturer
- **Filter** by area, manufacturer, kW range, and whether the motor has photos
- **Motor page** with all its specs and a photo gallery. On a phone, tap to take a photo with the camera
- **Add / edit / delete** motors
- **Export to Excel**: the current search results, one sheet per area
- **Import Excel** (📥 on a section page): upload a motor list in the same layout as
  `MOTOR_DATA_1.xlsx` (one sheet per area, headers in the first row; only the MOTOR
  column is required). A preview shows each sheet, how many motors are new or already
  in the section, and flags copied sheets (like EXTRACTION3). Choose to skip, update
  or re-add motors that already exist (matched by tag and area). A blank template is
  available at `/excel-template.xlsx`.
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
| `accounts.py` | Login accounts, roles and change history |
| `import_excel.py` | Excel → database import and cleaning |
| `templates/`, `static/` | Pages and styling |
| `data/` | Original Excel source |
| `render.yaml` | Render hosting configuration |
