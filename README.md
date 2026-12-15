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
