# SharePoint Kunstkammer Auditor

Clean-room, 100% browser-local visual auditor for messy SharePoint and Shared Drive folders. Zero bytes leave the user's machine and zero npm dependencies are required.

## What it does

- Drop any local folder export via drag-and-drop or the folder picker to inspect files in either **Stable cabinet** or **Chaotic board** mode.
- Highlights duplicate filenames across nested directories, stale files older than 365 days, empty files, and oversized bloat (`audit-engine.js`).
- Previews images, Markdown, text, and PDF specimens locally and exports a deterministic Markdown **SharePoint Triage Brief**.

## Quick start

```bash
# Run unit and 5,000-file audit performance tests
npm test

# Serve locally on http://127.0.0.1:4173
npm run serve
```
