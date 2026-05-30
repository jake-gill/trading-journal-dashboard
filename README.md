# Day Trading Dashboard

Local NQ/MNQ trading journal dashboard and process-review surface.

## Run

Requirements:

- Python 3.10+.
- No `pip install` step is needed for the live dashboard server.

Start the local dashboard:

```powershell
python "[C] journal_server.py"
```

Open:

```text
http://127.0.0.1:8765
```

## Smoke Test

With the server running:

```powershell
.\[C] smoke-test-dashboard.ps1
```

## Local-Only Files

The repo intentionally ignores secrets, logs, workbook binaries, and live journal data:

- `.env`
- `[C] journal_entries.json`
- `[C] journal_entries.backup-*.json`
- `attachments/`
- `*.xlsx`
- `*.log`

That means a fresh GitHub download starts with a blank local ledger unless the user adds their own workbook or saved `[C] journal_entries.json`.

OpenAI reviews are optional. To enable them, copy `.env.example` to `.env` and add a local `OPENAI_API_KEY`.
