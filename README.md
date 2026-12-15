# HIRING LEDGER PRO

Windows desktop hiring and recruitment ledger application.

## Project goals
Replace the current multi-sheet Excel hiring ledger with a reliable desktop application while preserving the existing workflow and terminology.

## Planned modules
- ALL workers ledger and agent-specific views (RAMEES, BASIL, MOHSIN, KALAMUDHEEN, HAROON, UPENDRA, EG, ASAD BHAI DOCS, and additional agents).
- Worker records: NO, BADGE, NAME, PASSPORT, NAT, AGENT, COMPANY, E-VISA STATUS, STATUS, PAYMENT, COMP, WORK STATUS, and JOINING DATE.
- Six-month service countdown calculated from each worker's joining date, using six calendar months.
- Total days in company calculated from the joining date and updated automatically.
- Search, filtering, add/edit/archive, and colour-coded statuses.
- Excel import/export, backups, and reporting.
- Offline-first local database.

## Service date rules
- The six-month anniversary is the joining date plus six calendar months. If the target month has fewer days, use its final calendar day.
- Days remaining is the calendar-day difference between today and the six-month anniversary, floored at zero.
- Total days in company is the elapsed calendar-day difference between today and the joining date.
- Missing or invalid joining dates must be visibly flagged; do not guess dates.

## Development principles
- Preserve source workbook data during import; never modify the original workbook.
- Validate imports and provide a preview before committing records.
- Keep database backups and provide a restore workflow.
- Do not claim a build is tested until it has actually been run.
- Never commit real worker personal data, passports, credentials, or database files.

## Current status
Repository initialized for development. The initial runnable prototype was prepared separately; this repository is the sole source of truth for future development.


## Worker clipboard tools
- From the main ALL ledger or any agent-specific ledger, copy a selected worker's details without opening the edit form.
- Support readable plain text and tab-delimited text for direct pasting into notes/chat and Excel.
- Include the worker's joining date, six-month completion date, days remaining, and total days in company; calculate counters at copy time.
- Support an optional locally stored worker image, with add/replace/preview/remove and a Windows clipboard action that copies actual image data (not only a path).
- Clipboard actions are explicit, protect worker privacy, and must report success or errors.
- Full behavior and acceptance checks: [Worker clipboard feature](docs/WORKER_CLIPBOARD_FEATURE.md).


## Resume Library
- Dedicated local PDF resume library searchable by passport number, worker name, badge number, and nationality.
- Link PDFs to worker records; support unlinked resumes, viewing, replacing, version history, and safe removal.
- Keep resume PDFs in local application storage and include them in backup/restore; never commit personal resumes or worker data to GitHub.
- Full requirements and acceptance checks: [Resume Library and Admin Customization](docs/RESUME_LIBRARY_AND_ADMIN_CUSTOMIZATION.md).

## Admin customization
- Protected administrator-only settings for adding, renaming, reordering, hiding/showing, and safely archiving ledger headings and columns.
- Admin-defined custom fields and dropdown choices must flow through worker forms, ALL and agent views, search, clipboard copy, and Excel import/export.
- Preserve existing data through schema changes; require confirmation and backup before destructive actions.
- Role-based access, secure first-run admin setup, password hashing, and an audit log for administrative changes.
