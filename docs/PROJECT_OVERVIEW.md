# Project Overview

## Vision

A spreadsheet editor inside VS Code that **never damages the workbook it
edits** and feels familiar to Google Sheets users. It aims to grow from a fast
viewer with light editing into a dependable editor for everyday workbook
tasks: editing values and formulas, merges, grouping, freezing and filtering.
It is not a full Excel replacement.

## Fork relationship

| | |
|---|---|
| Based on | Excel Lite 2.1.3 (Apache-2.0); see `NOTICE` |
| Status | Independently maintained as **SheetCraft** (`NoTeNo.sheetcraft`), version 1.2.3 (1.0.0 first released 2026-12-16; D-01, D-02). Repository: https://github.com/thanhnhan0974/SheetCraft-vs-ext. 1.2.1 and 1.2.2 were published by the user; 1.2.3 is packaged, not yet published; not on Open VSX |
| License | Apache-2.0, kept. Upstream attribution is in `README.md` (Credits), `NOTICE` and `CHANGELOG.md`; modified upstream source files carry a first-line change notice (Apache-2.0 §4(b)) |

## Target users

- Developers and data engineers who keep `.xlsx`/`.csv` files in
  repositories and want to inspect or tweak them without leaving VS Code.
- Analysts on lightweight machines or remote/WSL/SSH environments with no
  Excel available.
- Users of VS Code forks (Cursor, VSCodium, Windsurf, and others) through
  Open VSX.

## Supported file formats

| Format | Read | Write | Notes |
|---|---|---|---|
| `.xlsx` | Yes | Yes | Through ExcelJS. See the integrity caveats in [FEATURE_AUDIT.md](FEATURE_AUDIT.md) F1–F5 |
| `.xlsm` | Yes | **Unsafe today** | Macros are dropped on save (F2) |
| `.csv` | Yes | Yes | Dialect and first line preserved (INT-02). Any text encoding `TextDecoder` knows (UTF-8/16, Shift JIS, EUC-JP, Windows 1258, GBK, Big5, EUC-KR, Windows/ISO code pages); written back in the same encoding (1.1.0) |
| `.tsv` | Yes | Yes | Same as CSV |
| `.xls` (BIFF) | Refused with a message | – | Out of scope |
| `.ods`, `.xlsb`, `.numbers` | No | No | Out of scope |

## Current capabilities (verified, 1.2.3)

- Virtualised grid (vertical only) with multi-sheet tabs; sheets can be added,
  renamed, duplicated, deleted, moved, hidden and coloured.
- Row 1 is data; columns are lettered (D-06).
- Typed cell editing, a formula bar showing formula text, type-over and
  `Ctrl+Enter` to fill the selection.
- Column widths and row heights, merged cells, frozen panes, row and column
  groups, and hidden rows and columns: read, drawn, edited and saved.
- Number formats, fonts and sizes, bold/italic/underline, colours, alignment,
  wrap/overflow/clip, borders, notes and links.
- Conditional formatting (common kinds drawn, rules added or cleared) and list
  data-validation dropdowns (read-only).
- Sort; filters by value, condition or colour inside a filter range (the range
  is saved, criteria are view-only).
- Find and replace on one or all sheets, with replace-all as one undo step.
- Insert/delete rows and columns with formula references rewritten on every
  sheet, blocked while sorted or filtered.
- Rows and columns moved by dragging their headers; refused when the move would
  cut through a merged cell.
- Copy, cut and paste as TSV (plus an HTML table for Sheets and Excel); inside
  the editor, copy keeps formulas and formats. Fill handle, `Ctrl+D`/`Ctrl+R`.
- CSV/TSV in any common text encoding, detected on open, written back in the
  same encoding, with *Reopen with Encoding* remembered per file.
- Status bar aggregates (SUM, AVG, MIN, MAX, COUNT).
- Native dirty state, undo/redo, hot-exit backup, revert, and
  external-change detection.
- CSP-locked webview with sanitised colours.
- Formula results calculated for display (fast-formula-parser), with a hover
  explanation on error values.
- A multi-line cell editor and formula bar (`Alt+Enter`).
- Embedded PNG/JPEG/GIF pictures, view-only, openable in a tab; they follow their
  cell when rows and columns change.

Not available yet: a patch-based `.xlsx` save that keeps VBA, charts and
unknown parts (D-03, D-12), and horizontal virtualisation.

## Product boundaries

In scope:

- Faithful display of common workbook structure: values, formulas, styles
  already modelled, dimensions, merges, freeze and outline.
- Safe editing of values, formulas and that structure.
- Google Sheets-like interaction, adapted to VS Code.

Out of scope until a decision says otherwise:

- A full Excel-compatible calculation engine ([DECISIONS.md](DECISIONS.md) D-04).
- Charts, pivot tables and macros. These must be **preserved**, not edited.
- Collaboration and cloud sync.
- Legacy binary formats.
- Printing and page setup.
- Conditional-formatting authoring.

## Document index

See [docs/README.md](README.md).
