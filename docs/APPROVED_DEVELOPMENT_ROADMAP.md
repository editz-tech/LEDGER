# LEDGER / V-CORE — Approved Development Roadmap

This roadmap is the approved scope for the LEDGER desktop application. Work is delivered in small, testable stages on the `feature/ledger-complete-roadmap` branch and tracked in [Issue #1](https://github.com/editz-tech/LEDGER/issues/1).

## Non-negotiable data and privacy rules

- Never automatically reset, clear, or delete existing worker records, field values, resumes, photos, agents, audit entries, or settings during application startup or upgrade.
- Keep worker data, database files, photos, and resumes local to the user's computer by default. Never commit personal records or attachments to GitHub.
- Make destructive operations explicit, confirmed, audited, and recoverable where practical.
- Preserve offline-first operation.
- Do not claim a Windows portable build is ready until the artifact exists and the build and launch checks have passed.

## Approved scope and acceptance checklist

- [ ] **1. Protect existing database and worker information.** Remove destructive startup behavior; preserve all existing records and private files; add regression coverage proving upgrades do not clear data.
- [ ] **2. Fix database migration and backup/restore.** Introduce versioned, repeatable migrations; make consistent SQLite backups; include database, resumes, and photos; validate restore before replacing live data; provide clear success/failure reporting.
- [ ] **3. Complete worker registration, editing and deletion.** Validate required/duplicate identifiers; preserve linked files and values during edits; distinguish archive, restore, and permanent deletion; require confirmation and audit destructive actions.
- [ ] **4. Fix CORE, ALL and agent synchronization.** Use one consistent worker-to-view membership rule; refresh all affected views after worker/agent changes; ensure counts, filters, search, and selected records agree.
- [ ] **5. Complete worker photo and clipboard functionality.** Add/replace/preview/remove local photos; copy actual image bytes to the Windows clipboard; copy readable and tab-delimited worker details from ALL and agent views; handle missing files and clipboard errors.
- [ ] **6. Improve PDF resume management.** Search by name, badge, passport, and nationality; support linked and unlinked resumes; validate PDFs; open/export/replace/archive; retain version history; include resumes in backup/restore.
- [ ] **7. Strengthen administrator security.** Protect all administrative operations, use secure password verification and safe first-run setup/change/reset, audit administrative changes, and avoid exposing payment/resume data to unauthorized users.
- [ ] **8. Improve dashboard design and usability.** Make navigation, worker actions, status/count summaries, empty states, progress, and error feedback clear and consistent without hiding essential workflows.
- [ ] **9. Test Excel import/export and undo.** Validate XLSX mapping, custom fields, duplicate handling, malformed input, export fidelity, and undo/redo behavior including linked metadata and file operations.
- [ ] **10. Verify the portable Windows application.** Build on Windows CI; verify launch, offline operation, local data paths, dependencies, clipboard, PDF handling, backup/restore, upgrade safety, and artifact download.

## Delivery gates

1. Data safety and migration tests pass before feature expansion.
2. Each feature area receives focused automated/manual regression tests.
3. A clean Windows environment is used to verify the portable build.
4. Existing user data is tested using a copy of a representative database, never the only live copy.
5. Keep the roadmap checkboxes honest: mark an item complete only after its acceptance checks pass.
