# Crizac Portal to Google Sheets Sync (Local App)

A local-only, cross-platform (Linux & macOS) Python desktop app and CLI tool that:
1. Logs into the Crizac portal (`https://www.crizac.com/authentication/login`) using Playwright.
2. Downloads the Excel/CSV export locally.
3. Updates a Google Sheet using your local Google Service Account JSON key.

All credentials stay strictly on your machine (`.env` and `credentials/service_account.json` are excluded via `.gitignore` and saved with owner-only `0600` permissions).

---

## Project Structure

- `main.py` — Entry point for both the desktop GUI and CLI test commands.
- `src/config.py` — Local `.env` loader/saver, path resolution, and URL/Sheet ID parsing.
- `src/portal_client.py` — Playwright Chromium login & Excel download automation.
- `src/excel_parser.py` — Excel/CSV parser and Google Sheets cell normalizer.
- `src/sheets_updater.py` — Local Google Service Account auth and `replace` / `append` / `upsert` sync.
- `src/sync_runner.py` — End-to-end sync orchestration.
- `src/gui.py` — Cross-platform PySide6 desktop app.
- `.env.example` — Template for local configuration (never put real secrets in `.env.example`).

---

## Setup (Local Virtual Environment)

```bash
# Activate the virtual environment (Linux / macOS)
source .venv/bin/activate

# If setting up on a fresh machine (e.g. macOS):
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
playwright install chromium
```

### 1. Prepare Local Credentials
1. Copy `.env.example` to `.env` (or launch the GUI and click **Save Config (.env)**).
2. Place your Google Service Account JSON key at `credentials/service_account.json` (or pick any local path in the GUI).
3. **Important:** Open your target Google Sheet and click **Share**, then add the `client_email` from your service account JSON as an **Editor**.

---

## Testing Before Compiling

### Option A: Desktop GUI
```bash
.venv/bin/python main.py
```
From the GUI you can test each step individually:
- **Test Sheets** — Verifies your Service Account JSON and Google Sheet access.
- **Test Portal Download** — Opens the browser (when headless is unchecked), logs in, and downloads the Excel file.
- **Sync Local File...** — Uploads a local `.xlsx`/`.csv` file to verify Sheet formatting & sync mode.
- **Run Full Sync** — Runs the complete end-to-end flow.

### Option B: CLI Commands
```bash
# 1. Verify Google Service Account & target sheet access
.venv/bin/python main.py --test-sheets

# 2. Test portal login + Excel download only
.venv/bin/python main.py --download-only

# 3. Test updating Google Sheet from a local Excel file
.venv/bin/python main.py --local-file downloads/sample.xlsx

# 4. Run full end-to-end sync
.venv/bin/python main.py --cli
```

---

## Compiling Later (PyInstaller)

Once you have tested and verified everything, we can build a standalone executable (or a `.app` bundle when built on macOS) with PyInstaller.
