# WellPlate Studio

Interactive microplate layout editor for **6, 12, 24, 48, 96, and custom rows × columns** plates with editable well labels & concentrations, Excel/CSV import (sheet & cell-range selection), direct Excel copy-paste, blank marking, automatic blank subtraction, and PDF report export.

Available in two forms in this repository:
1. **[`chrome-extension/`](chrome-extension/)** — Offline **Google Chrome Extension (Manifest V3)** for Windows, macOS, and Linux (no backend or Python required).
2. **[`web-app/`](web-app/)** — Local **Python / Flask** web application with ReportLab vector PDF generation and automated `pytest` suite.

## Features
- **Flexible Plate Layouts**: 6 (`2×3`), 12 (`3×4`), 24 (`4×6`), 48 (`6×8`), 96 (`8×12`), and custom `rows × cols` (e.g., `2×13` for 26 wells).
- **Interactive Well Selection & Batch Editing**: Click, drag-select, `Shift+Click` range, `Ctrl/Cmd+Click` toggle, or click row/column headers (`A–H`, `1–12`).
- **Labels, Concentrations & Serial Dilutions**: Edit sample labels, numeric concentrations + units (`µM`, `nM`, `mM`, `µg/mL`, etc.), well roles (`Sample`, `Blank`, `Control`, `Standard`, `Empty`), and generate serial dilutions across selected wells.
- **Excel Import & Copy-Paste**:
  - Import `.xlsx`, `.xlsm`, `.xls`, `.csv`, or `.tsv` files, select the worksheet, and drag-select (or auto-detect) the exact cell range to import into Raw Values, Labels, or Concentrations.
  - Paste copied Excel/Google Sheets ranges directly onto the plate with `Ctrl+V` (or via the **Paste Excel** modal).
- **Blank Marking & Automatic Blank Subtraction**:
  - Mark any well(s) as Blank (`B` shortcut or **Mark as Blank**).
  - Select target wells and click **Subtract Blank on Selected** (or **Subtract Blank on All Samples**) to automatically compute `Raw Value - Mean Blank` (preserving exact values, including negative results).
- **Export Reports**: Download publication-ready landscape **PDF** reports (visual plate map, blank summary, replicate mean/SD table, and well-by-well data table), **CSV**, or **JSON** project backups.

---

## Option 1: Google Chrome Extension (`chrome-extension/`)

Works completely offline with bundled libraries (`SheetJS` and `jsPDF`).

### Load in Chrome (Windows / macOS / Linux)
1. Open `chrome://extensions` in Google Chrome.
2. Enable **Developer mode** (top-right toggle).
3. Click **Load unpacked** and choose the `chrome-extension/` folder.
4. Click the **WellPlate Studio** toolbar icon to open the workbench in a full tab.

### Package for Chrome Web Store
Zip the contents of `chrome-extension/` (with `manifest.json` at the root of the zip):
```bash
cd chrome-extension
zip -r ../wellplate-studio-chrome-ext.zip .
```

---

## Option 2: Local Python Web App (`web-app/`)

### Windows
Double-click `web-app\run_windows.bat` (requires Python 3.10+). It automatically creates `.venv`, installs dependencies from `requirements.txt`, starts Flask, and opens your browser.

### macOS / Linux
```bash
cd web-app
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
./run.sh
```
Then open `http://127.0.0.1:5050`.

### Run Tests
```bash
cd web-app
.venv/bin/pytest -v tests/test_app.py
```
