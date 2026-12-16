# V-CORE

Offline-first Windows desktop hiring and recruitment ledger.

## Run the initial application

1. Install Python 3.10 or newer on Windows.
2. Open Command Prompt in this repository.
3. Run:

```bat
py -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
py main.py
```

The local database and private files are created under `%LOCALAPPDATA%\HiringLedgerPro`. Worker records, photos, and resume PDFs are stored locally and must never be committed to GitHub.

## Implemented in the initial application source

- V-CORE branded Tkinter desktop shell with a clean Dashboard, searchable worker directory, and agent-specific ledgers.
- Header logo, white search input with black text, and uncluttered Dashboard landing area.
- Password-protected Payment Details view using the administrator password; worker payment and compensation values display with a `# V-CORE

Offline-first Windows desktop hiring and recruitment ledger.

## Run the initial application

1. Install Python 3.10 or newer on Windows.
2. Open Command Prompt in this repository.
3. Run:

```bat
py -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
py main.py
```

The local database and private files are created under `%LOCALAPPDATA%\HiringLedgerPro`. Worker records, photos, and resume PDFs are stored locally and must never be committed to GitHub.

## Implemented in the initial application source

 prefix.
- Local SQLite worker database with add, edit, archive and search.
- Standard worker fields and admin-created custom fields.
- Six-calendar-month anniversary, days remaining and total days in company.
- PDF Resume Library with search by passport, name, badge, nationality and filename; upload, open, export, replace and archive.
- Worker detail copy as readable text or tab-delimited text.
- Local worker photo attachment and Windows image clipboard support.
- Excel XLSX import and CSV export.
- First-run administrator password setup using PBKDF2-HMAC-SHA256; admin field/agent customization and audit entries.

## Important implementation notes

This is the first functional source-code milestone, not a packaged or tested Windows release. Run it on a Windows test machine before entering real worker data. Image clipboard requires Pillow and pywin32. The first version imports the active worksheet from XLSX and exports CSV; full styled multi-sheet Excel round-tripping is not yet implemented. Resume search supports the specified identifiers. Resume data and the SQLite database remain local.

## Project requirements and design notes

- [Worker clipboard feature](docs/WORKER_CLIPBOARD_FEATURE.md)
- [Resume Library and Admin Customization](docs/RESUME_LIBRARY_AND_ADMIN_CUSTOMIZATION.md)

## Service date rules

The six-month anniversary is the joining date plus six calendar months; if the target month is shorter, its final calendar day is used. Days remaining is floored at zero. Total days is the elapsed calendar-day difference. Invalid or missing dates are left blank; never guess a date.

## Development principles

- Preserve the source workbook during import.
- Keep personal worker data, passports, photos, resumes, database files and credentials out of GitHub.
- Do not claim a build is tested until it has actually been run.
