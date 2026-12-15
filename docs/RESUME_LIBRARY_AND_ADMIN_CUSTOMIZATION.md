# Worker Resume Library and Admin Customization

## 1. Worker resume library (PDF)
Add a dedicated **RESUME LIBRARY** section accessible from the main navigation.

### Resume records and search
- Store worker resumes as PDF files in the application's local storage, not in the GitHub repository.
- Each resume must be linked to a worker record when a match exists.
- Search the library by any of these identifiers, independently or together:
  - Passport number
  - Worker name
  - Badge number
  - Nationality
- Search should be case-insensitive where appropriate, ignore harmless leading/trailing spaces, and return matching records in a clear results list.
- Display useful result details: worker name, badge number, passport number, nationality, agent, company, resume filename, and upload date.
- Provide actions to open/view the PDF, download/export a copy, replace the PDF, and remove it (with confirmation).
- Support multiple resume versions per worker if needed; show upload dates and identify the current/latest version.
- Allow adding a resume from a worker profile and from the Resume Library. If no worker match exists, allow saving it as an unlinked resume with its searchable metadata, then linking it later.
- Validate that uploaded files are PDFs, handle large files gracefully, and show a clear message for invalid or unreadable files.
- Search results must never expose the PDF publicly or upload it to a cloud service. The application is offline-first and files stay on the local computer unless the administrator deliberately configures a shared private storage location.

### Privacy and data safety
- Resumes contain sensitive personal information. Store them locally with access controlled by the application; do not commit resumes, worker data, database files, or attachments to GitHub.
- Include the resume storage folder in the application's backup and restore process.
- Confirm before permanently deleting a resume. Prefer a recoverable archive/trash state if practical.

## 2. Admin-only layout and ledger customization
Add an **ADMIN SETTINGS / CUSTOMIZE LEDGER** section. Only an authenticated administrator may access editing controls.

### Customization capabilities
- Admin can add, rename, reorder, hide/show, and (when safe) remove ledger headings/columns.
- Admin can create custom fields with appropriate types: text, number, date, dropdown, checkbox, and multiline text.
- Admin can configure dropdown choices, default values, required/optional status, and display order.
- Admin can add and edit agent categories/tabs and status/payment/work-status choices.
- Admin can manage table rows through normal record operations (add, edit, archive, restore, delete with confirmation), and can control which fields appear in each ledger view.
- Custom headings and fields must appear consistently in worker registration/edit forms, ALL ledger, agent views, search/filter, copy-to-clipboard, and Excel import/export where applicable.
- Existing standard fields and existing worker data must be preserved when the layout changes.
- Do not silently delete data when a column is hidden or removed. Hiding a field must preserve its values. Removing a field must require a clear warning, export/backup opportunity, and explicit confirmation; prefer archiving the field definition over destructive deletion.
- Changes should apply consistently without requiring manual edits to each agent tab.

### Administrator security
- Provide a protected administrator sign-in and role-based permissions.
- Ordinary users may view and use permitted worker workflows but cannot change the application schema, headings, columns, or global settings.
- Do not hardcode a default production password. Provide a secure first-run admin setup and password-change/reset workflow.
- Store password verifiers securely using a modern password hashing method; never store plaintext passwords.
- Provide an audit log for administrative changes (who, when, what changed) without recording sensitive resume contents or passwords.
- If the application is deployed on one computer, explain that local Windows account security also protects the database and resume folder. For shared multi-user use, enforce permissions at the data-storage layer, not only by hiding buttons.

## 3. Acceptance checks
1. Upload a PDF resume and find it by passport number.
2. Find the same resume by worker name, badge number, and nationality.
3. Open the PDF and replace it; verify the previous version remains recoverable if version history is enabled.
4. Upload an unlinked PDF, then link it to a worker record.
5. Confirm invalid non-PDF files are rejected with a useful message.
6. Confirm resume files are included in backup/restore and are never committed to GitHub.
7. Sign in as admin and add a custom column; verify it appears in the form, ALL view, agent views, and export.
8. Rename and reorder a column; verify existing values remain attached to the correct field.
9. Hide a column and verify its data remains stored and can be shown again.
10. Sign in as a non-admin and verify customization controls are unavailable and protected at the application/data layer.
11. Confirm destructive changes require backup and explicit confirmation and are recorded in the admin audit log.
