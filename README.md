# Seguimiento Legislativo — Automated Legislative Tracker

A desktop application that automates legislative bill tracking for a chamber of commerce in Chile. Public affairs teams traditionally track bills by hand: opening the Senate website, looking up each bill (*boletín*) one by one, and copying its stage, committee, and urgency status into a shared Excel spreadsheet — a slow, error-prone weekly routine. This tool replaces that routine with one click: it reads every boletín from the spreadsheet, queries the Chilean Senate's public XML API for the live status of each bill, and writes the updated stage, chamber, committee, and urgency back into the spreadsheet — with automatic backups, structural validation, and a per-bill change summary so the team sees exactly what moved since the last update.

The interface is a lightweight glass UI (HTML/CSS/JS) running inside a native desktop window, packaged into a single Windows `.exe` that non-technical staff download and run with no Python installation.

> **Note:** Built for AmCham Chile (shown with permission, internal data removed). The spreadsheet included here (`sample_tracker.xlsx`) contains sample public bills only.

## Demo

![Demo](assets/demo/demo.gif)

## Design principle: recovery over features

This app was built to run **unmaintained**, operated by non-technical staff, after its author moved on. That single constraint shaped every decision: it is always safer to do nothing than to do something unrecoverable. Concretely —

- **Validate before writing.** The sheet's name and header row are checked before a single cell is touched. A modified or wrong file stops the run with a plain-language message instead of writing data into the wrong columns.
- **Back up before every write.** Every write path takes a timestamped backup (second-resolution, so two runs in the same minute never overwrite each other) *before* modifying the file.
- **Restore undoes the last write.** One button copies the most recent backup back over the sheet — after validating that backup too, so a corrupt file can't silently replace a good one.
- **Backups prune themselves.** The 20 most recent backups are kept automatically; older ones are removed, so the folder never grows without bound on a machine no one is watching.
- **Failed lookups never destroy good data.** If the API errors on a bill, that row is left exactly as it was — last known-good data is never overwritten by an error.

A single concurrency guard ensures two write operations (an update and a restore, say) can never run at once. The invariant across all three write paths is the same: *validate → back up → write under a lock*.

## Architecture

```
┌────────────────────┐   ┌─────────────┐   ┌──────────────────┐   ┌─────────────────┐
│  web/ — glass UI   │◀─▶│  bridge.py  │◀─▶│ excel_handler.py │◀─▶│  senado_core.py │
│  HTML/CSS/JS in a  │js │  Api class  │   │  validate/backup │   │  Senate XML API │
│  native window     │api│  worker     │   │  /prune/read/    │   │  fetch + parse  │
│  (pywebview)       │   │  threads    │   │  write/diff      │   │                 │
└────────────────────┘   └─────────────┘   └──────────────────┘   └─────────────────┘
         ▲                                          │
         │ app.py (entry point: window + bridge)    │
         └──────────────────────────────────────────┘
                              │
         ┌────────────────────┴─────────────────────────┐
         │  .github/workflows/build.yml                  │
         │  GitHub Actions → PyInstaller → Windows .exe  │
         │  (bundles a fixed-version WebView2 runtime)   │
         └───────────────────────────────────────────────┘
```

- **`src/senado_core.py` — API engine.** Queries `tramitacion.senado.cl/wspublico/tramitacion.php`, parses the XML response, and returns a uniform result dict per bill (title, stage, sub-stage, urgency, last procedural action). Network errors, timeouts, and unknown bills degrade gracefully into per-bill error messages instead of crashing the batch.
- **`src/excel_handler.py` — Excel + safety layer.** Validates structure, takes the timestamped backup, reads boletines from the `Boletines` sheet, writes updates to the status columns (with conditional formatting — red fill for *Suma urgencia*), fills static fields only when blank so it never clobbers manual edits, computes a before/after diff per bill, and prunes old backups. This and `senado_core.py` are the engine — treated as sacred; new behavior is added as isolated functions, never by editing existing logic.
- **`src/bridge.py` — the bridge.** An `Api` class exposed to the UI as `js_api`. It runs the engine on worker threads so the window never freezes, pushes events back to the UI as they happen, and owns the concurrency guard and the restore flow. The UI renders entirely from the dicts this returns — it never scrapes logs.
- **`src/app.py` — entry point.** Creates the native window, injects the bridge, and points the WebView2 backend at the bundled fixed-version runtime. Startup is hardened: a packaged `.exe` that fails to launch shows a native error box and writes a log next to itself, instead of vanishing silently with no way to report the problem.
- **`src/web/` — glass UI.** `index.html`, `styles.css`, `app.js`. A splash screen, a one-click dashboard, a per-bill change summary, light/dark/system themes, and Spanish/English chrome — all designed for someone who has never seen a terminal.
- **`.github/workflows/build.yml` — CI build.** A `windows-latest` runner installs pinned dependencies, converts the PNG icon to a multi-resolution `.ico`, bundles a fixed-version WebView2 runtime, and builds two `.exe`s (the app, plus a console build for diagnostics) — published to a rolling GitHub Release. No Python needed on the user's machine.

## Key technical challenges

**1. The Senate API's undocumented boletín format.** Bills are universally referenced with a check-digit suffix (`16552-12`, `13828-19-S`), but the API silently fails unless you pass only the bare numeric prefix (`16552`). The fix is a regex normalizer (`extract_numeric_boletin`) that strips any suffix — including multi-part ones like `-19-S` — before every request, while the original formatted ID is preserved for display and spreadsheet matching.

**2. Debugging motion by measurement, not theory.** A UI animation bug (a panel that snapped shut instead of collapsing smoothly) resisted several rounds of reasoning from the code. It was finally pinned down by building a headless Playwright/Chromium harness that loads the *real* CSS, markup, and JS and measures element geometry (`getBoundingClientRect`) frame by frame through the animation. The root cause — setting `display:none` in the same frame as the animating class, so the collapse never rendered — was invisible in the source but obvious in the measurements. The rule that came out of it: for a stubborn motion bug, measure pixels early instead of theorizing.

**3. Software that has to survive its own dependencies.** On a machine no one maintains, the two biggest threats are silent auto-updates and stale caches. WebView2's Evergreen runtime auto-updates itself — a background update could break a working install — so the build bundles a *fixed-version* runtime and points the app at it, freezing that variable. And WebView2 aggressively caches front-end assets, so a shipped fix could appear not to take effect; asset tags carry a `?v=N` cache-buster that's bumped each release to guarantee the live version is the one running.

**4. Developing on macOS, delivering to Windows.** The app was built on a Mac (where pywebview uses system WebKit) but every end user runs Windows (WebView2) — and `.exe`s can only be built on Windows. Rather than maintaining a Windows machine, the build is delegated to GitHub Actions. Bundled asset paths added a second wrinkle: paths that work in development break inside a one-file `.exe`, because PyInstaller extracts to a temp directory at runtime. A `resource_path()` helper resolves against `sys._MEIPASS` when frozen and the project root in development, so the same code works in both contexts.

## Running it

**From source (macOS / Windows / Linux):**

```bash
git clone https://github.com/npalombus/seguimiento-legislativo-showcase.git
cd seguimiento-legislativo-showcase
pip install -r requirements.txt
python -m src.app
```

On macOS/Linux the UI renders in system WebKit; on Windows, in WebView2. Select `sample_tracker.xlsx`, press **Actualizar Planilla**, and watch the live status of four real public bills get written into the sheet.

**Command-line API diagnostic (no GUI):**

```bash
python -m src.senado_core      # queries 4 sample public bills and prints their live status
```

**Windows executable:** trigger the workflow from the repository's **Actions** tab (Run workflow) and download the `.exe` from the resulting Release.

## Project structure

```
├── src/
│   ├── senado_core.py      # Senate API client + XML parsing (engine)
│   ├── excel_handler.py    # validation, backup, pruning, read/write, diff (engine)
│   ├── app.py              # entry point: native window + bridge
│   ├── bridge.py           # Api class — engine ↔ UI bridge, worker threads
│   └── web/
│       ├── index.html      # structure + splash
│       ├── styles.css      # glass theme + motion
│       └── app.js          # render-from-dict UI logic
├── .github/workflows/
│   └── build.yml           # Windows .exe build on GitHub Actions
├── assets/
│   ├── app_icon.png        # app icon (converted to .ico at build time)
│   └── app_icon.ico
├── sample_tracker.xlsx     # sample spreadsheet with public bills only
├── requirements.txt
└── LICENSE                 # MIT
```

## License

MIT — see [LICENSE](LICENSE).
