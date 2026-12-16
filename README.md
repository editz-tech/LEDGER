# V-CORE

Offline-first Windows desktop hiring and recruitment ledger.

## Run the application

1. Install Python 3.10 or newer on Windows.
2. Open Command Prompt in the repository.
3. Run:

```bat
py -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
py main.py
```

The existing local database and private files remain under `%LOCALAPPDATA%\HiringLedgerPro` so existing worker records, photos and resumes are preserved during the rebrand. These files must never be committed to GitHub.

## Dashboard changes

- V-CORE logo and application branding.
- White global search field with black text.
- A clean DASHBOARD landing page, with worker records accessible from WORKERS.
- Password-protected Payment Details, prompting for the administrator password every time it is opened.
- Worker payment and compensation amounts display with a dollar sign.

## Existing functionality retained

- Local SQLite worker database with add, edit, archive and search.
- Standard worker fields and admin-created custom fields.
- Agent-specific worker ledgers.
- Six-calendar-month anniversary, days remaining and total days in company.
- PDF Resume Library with search, upload, open, export, replace and archive.
- Worker detail copy as readable text or tab-delimited text.
- Local worker photo attachment and Windows image clipboard support.
- Excel XLSX import and CSV export.
- First-run administrator password setup using PBKDF2-HMAC-SHA256, admin field/agent customization and audit entries.

## Important implementation notes

This is source code, not a packaged or tested Windows release. Run it on a Windows test machine before entering real worker data. Image clipboard requires Pillow and pywin32. Resume data and the SQLite database remain local.
