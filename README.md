# SharePoint Kunstkammer Auditor

100% browser-local visual auditor for messy SharePoint and Shared Drive folders. Zero bytes leave the user's machine (enforced by a Content-Security-Policy) and zero npm dependencies are required.

## What it does

- Drop one or more local folders via drag-and-drop or the folder picker to inspect files in either **Stable cabinet** or **Chaotic board** mode. Large folders render 300 cards at a time with a "show more" control.
- Duplicates come in two tiers (`audit-engine.js`):
  - **Identical content**: files with the same byte size are hashed locally with SHA-256 (Web Crypto). Only these count as redundant copies in the score and brief. Files over 200 MB are not hashed and are listed separately.
  - **Same name**: case-insensitive, Unicode-normalised filename matches. Content may differ, so these are informational.
- Flags stale files (default 365 days), empty files, oversized files (>= 10 MB), version-naming sprawl (`_final`, `_v2`, `copy`, `(1)`), and SharePoint path issues (paths over 400 characters, `" * : < > ? \ |`, leading/trailing spaces, trailing periods).
- Ignores `desktop.ini`, `Thumbs.db`, `.DS_Store`, `~$*` Office lock files and `.~lock.*` files for duplicates, score and stale, and reports them as system/lock files.
- Previews images, PDFs (via the browser's built-in viewer from a local blob URL), and the first 6 KB of `.md`, `.txt`, `.csv`, `.json` and `.log` files as escaped raw text. Other formats show metadata only.
- Exports a deterministic Markdown **SharePoint Triage Brief**.

### Date caveat

Stale detection uses each file's last-modified time. In a downloaded or copied export this can be the download time rather than the last real edit. If most files were modified within the same 10 minutes, the app shows a warning banner and the brief notes that stale detection is unreliable. Missing dates are reported as unknown and never counted as stale; future dates are clamped and flagged.

## Quick start

```bash
# Run unit tests (including a 5,000-file audit timing check)
npm test

# Serve locally on http://127.0.0.1:4173 (zero-dependency Node server)
npm run serve
```

Content hashing needs a secure context, so open the app via `npm run serve` (http://127.0.0.1) rather than `file://`.

## License

MIT
