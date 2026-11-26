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
- Export a page or the whole notebook to HTML or Markdown from the File menu.
- Ctrl+F searches every page in the notebook.

## What the OneNote import does — and does not — do

OneNote's `.one` format is a proprietary binary object store. This importer is **best-effort**:

- It recovers **text** (by locating length-prefixed strings) and **embedded PNG/JPEG images**.
- It does **not** recover page boundaries/titles, layout, ink, tags, tables, or formatting. Everything from one file lands on a single "Recovered content" page, in approximate file order. Earlier revisions of edited text can show up; exact duplicates are removed.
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
