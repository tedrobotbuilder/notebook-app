# Notebook — stand-alone OneNote-style editor

A desktop notebook app (Electron) with sections, pages and rich-text editing, plus a safe importer for OneNote `.one` / `.onepkg` files.

## Run it (Windows)

1. Install Node.js (LTS) from https://nodejs.org
2. In this folder:
   ```
   npm install
   npm start
   ```

## Build an installer / portable .exe

```
npm run dist
```
Output appears in `dist/` (NSIS installer + portable exe).

## Using it

- **Sections** are the tabs on top (right-click: rename, colour, reorder, delete). **Pages** are listed on the right (drag to reorder, right-click for more).
- Rich text: headings, bold/italic/underline/strike, colours, highlight, lists, to-do checkboxes, links (Ctrl+click opens), tables, pictures (paste, drop or insert).
- **File > Open…** opens a `.nbk` notebook or imports a OneNote `.one` / `.onepkg`.
- **File > Import OneNote file(s) into this notebook…** adds imported sections to the current notebook.
- **Ctrl+S** saves as `.nbk` (JSON). After the first save, edits autosave and a `.bak` of the pre-session file is kept.
- Export a page, section or the whole notebook from the File menu (see below).
- Ctrl+F searches every page in the notebook.

## What the OneNote import does — and does not — do

OneNote's `.one` format is a proprietary binary object store. This importer is **best-effort**:

- Each OneNote page becomes its own page, **in OneNote's order, with its real title**; sub-pages are indented. Both desktop (2010+) and OneDrive/OneNote-app section files are read.
- Kept: text formatting, lists, checkboxes, tables, hyperlinks, pictures. Ink (handwriting and drawings) is drawn as pictures, so it is no longer editable as strokes. Not kept: file attachments (a placeholder with the name is left), and exact page layout (content is placed top to bottom).
- Large files: imports run in the background with a progress overlay; big pictures are shrunk and, if a notebook still carries more than ~160 MB of pictures, the largest are left out (with a note). Import errors are logged to import-errors.log in the app data folder.
- Not supported: OneNote 2007 files and password-protected sections. If a file cannot be parsed, the old text-recovery fallback puts its content on one page and an import note says so.
- File menu: Open recent (last 10 files), Close notebook (Ctrl+W).
- Export (File > Export page / section / notebook as): Word (.docx), PDF, Excel (.xlsx), plain text (.txt), HTML, Markdown. Word/Excel/text keep headings, formatting, lists, tables, links and pictures; Excel puts each page on its own sheet, with a Contents sheet for sections and notebooks.
- Indent or outdent a page: right-click it in the page list (Indent / Outdent) or press Alt+Shift+Right / Left.
- Tests against real files: `ONENOTE_SAMPLES=<folder of .one files> npm test`.
- `.onepkg` files are unpacked with Windows' built-in `expand` (or `cabextract` elsewhere).
- Your original files are only ever read, never modified. Edits are saved to `.nbk` files, **not** back into `.one` files.
- It has been tested against synthetic data only; results on real notebooks will vary. Password-protected sections are not supported.

## Tests

```
npm test
```
Runs the importer test (synthetic file).

## Security notes

The window runs with context isolation and sandboxing, a strict Content-Security-Policy, and a whitelist HTML sanitizer for all note content. Save paths must come from a file dialog.
