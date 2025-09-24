# Aldur MVP

A minimal Streamlit app with:
- Abacus RAG chat (AldurSL)
- Two Google Drive–connected jobs: Devueltos and Bajas

Designed for simplicity for operational users: each job runs with a single button. All paths, file names, and dated copies are auto-detected from Google Drive.

## Features
- Chat: Uses Abacus.AI (requires ABACUS_API_KEY and AldurSL project/deployment IDs via Credentials files)
- Devueltos job: Downloads previous monthly summary and the latest liquidación, generates the new summary, and uploads it back
- Bajas job: Merges the latest weekly report into Bajas.xlsx, writes a removed backup, and creates dated copies in a subfolder
- Logs: Saved to `logs/` and also uploaded to Drive after each job

## Quick Start
1) Install dependencies
```bash
pip install -r requirements.txt
```

2) Add credentials (not committed to Git)
- Place your Google OAuth Desktop client as `Credentials/credentials.json` (or authenticate the first run to generate `Credentials/token.json`).
- Place Abacus and Supabase metadata in `Credentials/`:
  - `abacus_API.md` with your `ABACUS_API_KEY` (or export the env var)
  - `abacus_snapshot_*.md` containing AldurSL project/deployment IDs
  - `supabase_ids.md` if you later enable RAG (optional)

3) Run the app
```bash
streamlit run Aldur_MVP.py
```

## Default Drive folders
- Devueltos: `Test Datos/Test/Devueltos`
- Bajas: `Test Datos/Test/Bajas`

The app auto-detects the files needed:
- Devueltos: `Devueltos_Liquidacion*.xlsx` (previous summary) and the latest `*LIQUIDACIÓN*` file (prefers .xls)
- Bajas: `Bajas.xlsx` and the latest weekly `YYYY-MM-DD BAJAS.xlsx`

## Project Structure
```
Aldur_MVP/
├─ Aldur_MVP.py         # Streamlit app entrypoint
├─ chat.py              # Minimal Abacus chat (no source metadata)
├─ drive_utils.py       # Drive auth + list/find/download/upload helpers
├─ logging_utils.py     # Logging to local logs/
├─ credentials.py       # Reads from Credentials/ and generates credentials.md (local)
├─ jobs/
│  ├─ devueltos.py      # Devueltos processing
│  └─ bajas.py          # Bajas processing
├─ requirements.txt
└─ .gitignore
```

## Security
- Secrets are never hardcoded; the app reads from `Credentials/` files and environment variables.
- `.gitignore` excludes `Credentials/`, `credentials.json`, `token.json`, and `credentials.md`.

## Notes
- Tested with Google Drive API v3 and latest `google-api-python-client`.
- If a Drive file is missing, the app shows a clear message and stops the run safely.


