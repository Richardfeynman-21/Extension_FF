# Crizac Portal to Google Sheets Sync (Local App)

A local-only, cross-platform (**Windows, macOS, and Linux**) desktop app and CLI tool that:
1. Logs into the Crizac portal (`https://www.crizac.com/authentication/login`) using Playwright (supporting Crizac's interactive `Security check` prompt and local session reuse).
2. Navigates to **Applications** and downloads the Excel/CSV export locally.
3. Applies fixed, visual filters (**Intakes**, **Primary Status**, **Duplicate Entries**, and optional **Date Range**).
4. Incrementally syncs changes to your Google Sheet using a local Google Service Account key—skipping unchanged rows, updating only modified rows in-place (by `CAMS ID`), and adding new rows at the **top** or **bottom** without wiping your sheet.

All credentials stay strictly on your machine (`.env`, `credentials/service_account.json`, `.crizac_session.json`, and `downloads/` are excluded via `.gitignore`, and `.env` / session files use owner-only `0600` permissions on POSIX systems).

---

## Key Features

- **Pure-Python Google Sheets v4 Client (`rsa` + `requests`):** Authenticates with your Service Account JSON without `cryptography` / `_rust.pyd` native DLL dependencies (avoids Windows PyInstaller DLL load errors).
- **Incremental Smart Sync (No Full-Wipe):**
  - `smart_bottom`: Updates modified rows in-place and appends new rows at the bottom.
  - `smart_top`: Updates modified rows in-place and inserts new rows right below row 1 (the header) in portal order.
  - Uses `RAW` cell input mode so phone numbers starting with `+` (e.g. `+91 ...`) never trigger Google Sheets `#ERROR!` formula parsing.
- **Dynamic, Auto-Updating Filters:**
  - Load available **Intakes** and **Primary Statuses** directly from your Excel export or live Google Sheet.
  - Uses an intake exclusion list (`FILTER_EXCLUDE_INTAKES`), so newly appearing future intakes (e.g. `August 2027`, `May 2027`) are automatically included and appear checked in the UI.
  - Optional **From → To** date range filter on `Last Updated` or `Date Added`.
- **Browser Fallback:** Uses Playwright's Chromium if installed, or automatically falls back to system **Google Chrome** or **Microsoft Edge** (ideal for standalone Windows builds).

---

## Project Structure

- `main.py` — Entry point for the desktop GUI and CLI commands.
- `src/config.py` — Local `.env` loader/saver, URL/Sheet ID parsing, and PyInstaller bundle path handling.
- `src/portal_client.py` — Playwright automation (`login` -> `Security check` wait -> `Applications` -> `Download data`) and local session caching.
- `src/excel_parser.py` — Excel/CSV parser and Google Sheets-safe cell normalizer.
- `src/filters.py` — Intake, Primary Status, Duplicate Entry, and Date Range filter engine.
- `src/sheets_updater.py` — Pure-Python RS256 Service Account auth and incremental Google Sheets v4 sync (`smart_bottom` / `smart_top`).
- `src/sync_runner.py` — End-to-end sync orchestration and filter preview helper.
- `src/gui.py` — Cross-platform PySide6 desktop application.
- `CrizacSheetSync.spec` — Cross-platform PyInstaller `--onedir` build specification.
- `build_windows.bat`, `build_macos.sh`, `build_linux.sh` — OS-specific PyInstaller build scripts.
- `.env.example` — Safe configuration template (never put real secrets in `.env.example`).

---

## Running from Source

### 1. Create a Virtual Environment & Install Dependencies
```bash
# Linux / macOS
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
playwright install chromium   # optional if Chrome or Edge is already installed
```

```bat
:: Windows
python -m venv .venv-win
.venv-win\Scripts\python.exe -m pip install -r requirements.txt
```
*(If your organization's Windows Device Guard blocks `.venv-win\Scripts\pip.exe`, run `python -m pip install -r requirements.txt` with your allowed system `python.exe`.)*

### 2. Configure Credentials
1. Place your Google Service Account JSON key at `credentials/service_account.json` (or pick any local `.json` path in Tab **2. Google Sheets & Sync**).
2. Open your target Google Sheet, click **Share**, and grant **Editor** access to your service account's `client_email`.
3. Launch the app and enter your Crizac login in Tab **1. Portal & Download**, paste your Google Sheet ID/URL in Tab **2**, and click **Save Config (.env)** (or copy `.env.example` to `.env`).

### 3. Launch GUI or CLI
```bash
# Desktop GUI
python main.py

# Verify Google Service Account & target Google Sheet access
python main.py --test-sheets

# Test portal login & Excel download only
python main.py --download-only

# Preview filter counts on a local Excel/CSV file without modifying Google Sheets
python main.py --local-file downloads/student.xlsx --dry-run

# Sync a local Excel/CSV file directly to Google Sheets
python main.py --local-file downloads/student.xlsx

# Run full end-to-end sync in CLI mode
python main.py --cli
```

---

## Building Standalone Executables (PyInstaller)

PyInstaller builds for the OS it runs on. If `credentials/service_account.json` is present during the build, `CrizacSheetSync.spec` embeds it inside the output bundle so the app works on fresh machines without copying the JSON separately.

- **Windows (`dist\CrizacSheetSync\CrizacSheetSync.exe`):**
  Run `build_windows.bat` on a Windows machine (uses `python -m pip` and `python -m PyInstaller` for compatibility with Device Guard).
- **macOS (`dist/CrizacSheetSync.app`):**
  Run `./build_macos.sh` on a Mac.
- **Linux (`dist/CrizacSheetSync/CrizacSheetSync`):**
  Run `./build_linux.sh`.

> [!WARNING]
> **Sharing built executables:** If you build with `credentials/service_account.json` present, that key is packaged inside `dist\CrizacSheetSync\_internal\credentials\service_account.json`. Zip and share the entire `dist\CrizacSheetSync\` folder only with trusted teammates who are authorized to edit your target Google Sheet.

---

## Running Tests

```bash
python -m unittest discover -s tests -v
```
