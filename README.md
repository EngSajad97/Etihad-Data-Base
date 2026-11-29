# Etihad Motor Database

A web app for the plant's electric motor inventory. Search motors, edit their
details and store photos (name plates, motors, cabling) for each one.

The data was imported from `data/MOTOR_DATA_1.xlsx`: about **500 motors** across
8 areas (PREPRATION, EXTRACTION, SILO FORM, MEAL & HULLS, BOILER,
COOLING TOWER, DRYER, FEEDMILL).

## Features

- **Search** by tag, motor type, serial number, name plate, notes or manufacturer
- **Filter** by area, manufacturer, kW range, and whether the motor has photos
- **Motor page** with all its specs and a photo gallery. On a phone, tap to take a photo with the camera
- **Add / edit / delete** motors
- **Export to Excel**: the current search results, one sheet per area

## Run it

```bash
python -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python app.py
```

Then open http://localhost:5000. Other devices on the same network can use
`http://<this-computer's-IP>:5000`.

On first start the database (`instance/motors.db`) is created and filled from
the Excel file automatically. Uploaded photos are saved in `instance/uploads/`.
**Back up the `instance/` folder.** It holds all edits and photos, and it is
not stored in git.

For production, use gunicorn and set a secret key:

```bash
SECRET_KEY=some-long-random-string .venv/bin/gunicorn -w 2 -b 0.0.0.0:8000 app:app
```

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
| `db.py` | SQLite schema and connection |
| `import_excel.py` | Excel → database import and cleaning |
| `templates/`, `static/` | Pages and styling |
| `data/` | Original Excel source |
