# Seguimiento Legislativo — Automated Legislative Tracker

A desktop application that automates legislative bill tracking for a chamber of commerce in Chile. Public affairs teams traditionally track bills by hand: opening the Senate website, looking up each bill (*boletín*) one by one, and copying its stage, committee, and urgency status into a shared Excel spreadsheet — a slow, error-prone weekly routine. This tool replaces that routine with one click: it reads every boletín from the spreadsheet, queries the Chilean Senate's public XML API for the live status of each bill, and writes the updated stage, chamber, committee, and urgency back into the spreadsheet — with automatic backups, structural validation, and a per-bill change summary so the team sees exactly what moved since the last update.

> **Note:** Built for AmCham Chile (shown with permission, internal data removed). The spreadsheet included here (`sample_tracker.xlsx`) contains sample public bills only.

## Demo

<!-- DEMO GIF PLACEHOLDER — record: select sample_tracker.xlsx → Actualizar Planilla → change summary scrolls in log -->
*Demo GIF coming soon.*

## Architecture

```
┌─────────────────┐     ┌──────────────────┐     ┌─────────────────┐
│   gui_app.py    │────▶│ excel_handler.py │────▶│ senado_core.py  │
│  CustomTkinter  │     │  read/validate/  │     │  Senate XML API │
│  one-click UI   │◀────│  backup/write    │◀────│  fetch + parse  │
└─────────────────┘     └──────────────────┘     └─────────────────┘
        │
        ▼
┌──────────────────────────────────────────┐
│  .github/workflows/build.yml             │
│  GitHub Actions → PyInstaller → .exe     │
└──────────────────────────────────────────┘
```

- **`src/senado_core.py` — API engine.** Queries `tramitacion.senado.cl/wspublico/tramitacion.php`, parses the XML response, and returns a uniform result dict per bill (title, stage, sub-stage, urgency, last procedural action). Network errors, timeouts, and unknown bills degrade gracefully into per-bill error messages instead of crashing the batch.
- **`src/excel_handler.py` — Excel layer.** Validates the spreadsheet structure (sheet name + header row) before touching anything, creates a timestamped backup, reads boletines from the `Boletines` sheet, writes updates to the status columns, applies conditional formatting (red fill for *Suma urgencia*), and computes a before/after diff per bill. Failed lookups leave the row untouched — last good data is never overwritten by an error.
- **`src/gui_app.py` — GUI.** A CustomTkinter window designed for non-technical staff: pick the file, press one button, watch a live log with a change summary. The update runs on a worker thread so the UI never freezes.
- **`.github/workflows/build.yml` — CI build.** Every push to `main` builds a standalone Windows `.exe` on a GitHub Actions Windows runner; staff download it from the Actions tab. No Python installation required on the user's machine.

## Key technical challenges

**1. The Senate API's undocumented boletín format.** Bills are universally referenced with a check-digit suffix (`16552-12`, `13828-19-S`), but the API silently fails unless you pass only the bare numeric prefix (`16552`). The fix is a regex normalizer (`extract_numeric_boletin`) that strips any suffix — including multi-part ones like `-19-S` — before every request, while the original formatted ID is preserved for display and spreadsheet matching.

**2. Bundled asset paths under PyInstaller.** Asset paths that work in development break inside a one-file `.exe`, because PyInstaller extracts bundled files to a temporary directory at runtime. The `resource_path()` helper resolves paths against `sys._MEIPASS` when running frozen and against the project root in development, so the same code works in both contexts.

**3. Developing on macOS, delivering to Windows.** The app was built on a Mac, but every end user runs Windows — and `.exe` files can only be built on Windows. Rather than maintaining a Windows machine or VM, the build is delegated to GitHub Actions: a `windows-latest` runner installs pinned dependencies, converts the PNG icon to a multi-resolution `.ico` with Pillow, runs PyInstaller, and uploads the `.exe` as a downloadable artifact. Cross-platform polish included using plain ASCII separators in the log output (Windows default fonts render Unicode box characters inconsistently) and pre-flight detection of files locked by an open Excel instance — a Windows-only failure mode that doesn't exist on macOS.

## Running it

**From source (macOS / Windows / Linux):**

```bash
git clone https://github.com/npalombus/seguimiento-legislativo-showcase.git
cd seguimiento-legislativo-showcase
pip install -r requirements.txt
python src/gui_app.py
```

Select `sample_tracker.xlsx`, press **Actualizar Planilla**, and watch the live status of four real public bills get written into the sheet.

**Command line (no GUI):**

```bash
python src/senado_core.py      # API engine diagnostic — queries 4 sample bills
python src/excel_handler.py    # full pipeline against sample_tracker.xlsx
```

**Windows executable:** push to `main` (or trigger the workflow manually) and download the `.exe` artifact from the repository's Actions tab.

## Project structure

```
├── src/
│   ├── senado_core.py      # Senate API client + XML parsing
│   ├── excel_handler.py    # spreadsheet validation, backup, read/write, diff
│   └── gui_app.py          # CustomTkinter desktop UI
├── .github/workflows/
│   └── build.yml           # Windows .exe build on GitHub Actions
├── assets/
│   └── app_icon.png        # placeholder icon (converted to .ico at build time)
├── sample_tracker.xlsx     # sample spreadsheet with 4 public bills
├── requirements.txt
└── LICENSE                 # MIT
```

## License

MIT — see [LICENSE](LICENSE).
