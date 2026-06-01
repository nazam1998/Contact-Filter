# Android Contact Location Filter

A Windows desktop app that parses a `.vcf` (vCard) contact export from an Android phone and filters contacts whose names contain specified location keywords (e.g. city names).

Built with Python and tkinter — no external runtime dependencies.

---

## Features

- Load any `.vcf` file exported from an Android device
- Filter contacts by one or more location keywords (one per line)
- **AND / OR** match modes
- Optional case-sensitive search
- Click any column heading to sort results
- Export filtered results to **CSV** or **Excel (.xlsx)**

---

## Running from source

Requires Python 3.8+ (tkinter is included in the standard Windows Python installer).

```bash
python contact_location_filter.py
```

No `pip install` needed — the app uses only the Python standard library.

---

## Building a standalone `.exe`

To produce a single `ContactLocationFilter.exe` that runs on any Windows PC without Python:

1. Make sure Python is installed and on your PATH.
2. Double-click `BUILD_EXE.bat` (or run it from a terminal).
3. The finished executable will appear in the `dist\` folder.

The build script installs [PyInstaller](https://pyinstaller.org/) automatically via pip.

---

## How to use

### 1. Export contacts from your Android phone

Open the Contacts app:
> Menu → Settings / Manage contacts → Export → Export to .vcf file

Copy the `.vcf` file to your PC (email, USB cable, Google Drive, etc.).

### 2. Load the file

Click **Browse…**, select the `.vcf` file, then click **Load Contacts**.

### 3. Enter location keywords

Type location names in the box, one per line:

```
Islamabad
Rawalpindi
Lahore
```

### 4. Filter

Click **Filter & Sort**. Matching contacts appear in the table, grouped by keyword and sorted A–Z within each group.

### 5. Export (optional)

- **Export CSV** — saves a `.csv` spreadsheet you can open in Excel.
- **Export Excel** — saves a `.xlsx` file directly.
- **Show All** — clears the filter and shows all loaded contacts.

---

## First-run note (Windows SmartScreen)

Because the `.exe` is not code-signed, Windows may show a blue *"Windows protected your PC"* prompt the first time it's opened. Click **More info → Run anyway**. This is normal for unsigned apps and only appears once.

---

## Project files

| File | Purpose |
|---|---|
| `contact_location_filter.py` | Main application (source) |
| `BUILD_EXE.bat` | One-click build script (produces the `.exe`) |
| `ContactLocationFilter.spec` | PyInstaller build spec (reproducible builds) |
| `INSTRUCTIONS.txt` | Plain-text instructions for non-technical users |
