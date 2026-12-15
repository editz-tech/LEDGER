# Worker copy and clipboard feature

## User requirement
From the main ALL ledger and each agent ledger, the user must be able to copy an individual worker's details and worker image for pasting into other applications.

## Main dashboard interaction
- Add a row context menu and/or toolbar actions for the selected worker:
  - **Copy Details (Plain Text)**
  - **Copy Worker Image**
  - **Copy Details + Image** (where the target platform supports both clipboard formats together; otherwise provide two clear separate actions).
- The actions must work from both ALL and agent-specific views.
- Do not require opening the worker edit form just to copy information.

## Plain-text details
- Copy the selected worker's visible record fields in a predictable, readable order, including the joining date, six-month completion date, days remaining, and total days in company.
- Provide a tab-delimited row suitable for pasting into Excel and a readable label/value text format suitable for email, chat, or notes. A simple UI choice or two clipboard actions is acceptable.
- Do not include internal database IDs or hidden fields.
- Empty fields should remain empty; do not fabricate values.
- Date-derived counters must be calculated at copy time so the copied values are current.

## Worker image
- Add an optional worker photograph/image attachment to each worker record, stored locally in the offline application.
- Provide a way to add, replace, preview, and remove the image from the worker form/profile.
- **Copy Worker Image** must place the actual image data on the operating-system clipboard (not merely copy its file path) so it can be pasted into applications that accept clipboard images.
- Use a supported native clipboard image format on Windows. If clipboard image support is unavailable in the chosen UI framework, implement and test a Windows-specific clipboard adapter; do not claim support until verified.
- Preserve the original image file; avoid destructive resizing or recompression for clipboard copy.
- If no image is attached, show a clear message and do not copy a blank/placeholder image.

## Privacy and data safety
- Worker details and images remain local in the offline database/storage.
- Never log or commit actual worker details, passport numbers, or worker images to GitHub.
- Clipboard operations must be explicit user actions; never copy sensitive worker data automatically.
- Show a clear confirmation or status message after a successful copy, and an actionable error if clipboard access fails.

## Acceptance checks
1. Select a worker in ALL and copy details; paste into Notepad and confirm readable content.
2. Copy the tab-delimited details and paste into Excel; fields land in separate columns.
3. Select a worker in an agent tab and verify the same actions work.
4. Attach an image, copy it, and paste into a Windows app that accepts image clipboard data; verify actual image content is pasted.
5. Verify missing image and clipboard errors are handled without crashing.
6. Verify copied countdown and total service days reflect the current date.
