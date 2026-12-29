# SheetCraft

**Open, read and edit Excel and CSV files without leaving VS Code, in a grid
that works like Google Sheets.**

SheetCraft is a custom editor for `.xlsx`, `.xlsm`, `.csv` and `.tsv`. It reads
the whole workbook (values, formulas, formats, merges, frozen panes, groups,
filters, notes, links, data validation and conditional formatting), lets you
edit it with familiar spreadsheet keys, and writes your changes back into the
file.

---

## Why SheetCraft

- **A real spreadsheet grid.** Row 1 is ordinary data and columns are
  labelled A, B, C… as in Google Sheets. Merged cells, frozen rows and columns,
  grouped rows, hidden rows and columns, column widths and row heights all
  show as they do in Excel.
- **Edits you can trust.** Every change is one step on VS Code's undo stack,
  and what you undo is exactly what gets saved. Formulas stay formulas: they
  are never turned into values except through an explicit
  *Paste values only*.
- **CSV stays CSV.** CSV and TSV files keep their encoding, delimiter, line
  endings, BOM, blank lines, first line and the quoting of every line you
  don't edit, so editing one cell shows up in `git diff` as one changed line
  rather than the whole file.

---

## Features

### Read any sheet, fast

The grid is virtualised: only the rows on screen exist in the page, and the
extension streams a window of rows at a time. Large files open quickly and
scroll smoothly.

- `.xlsx`, `.xlsm`, `.csv` and `.tsv`, with tabs for multi-sheet workbooks.
- **Any text encoding** for CSV and TSV: UTF-8, UTF-16, Shift JIS, EUC-JP,
  Windows 1258 (Vietnamese), GBK, Big5, EUC-KR, Windows 1252 and more. A file
  that isn't UTF-8 is detected and says so; **⋯ → Reopen with encoding…**
  (or *SheetCraft: Reopen with Encoding*) picks another, and the choice is
  remembered for that file. Saving writes the same encoding back.
- Values keep their type: numbers stay numeric, and formulas show their result,
  recalculated for display when a cell they read changes.
- **Pictures** in an `.xlsx` sheet are shown in place; right-click >
  **View Image** opens one in a tab.
- Double-click a cell for an editor that grows with its text; `Alt+Enter`
  starts a new line.
- **Number formats** render as in Excel: currency, percent, thousands
  separators, decimals and dates.
- **Merged cells, frozen panes, row and column groups, hidden rows and
  columns, column widths and row heights** are read from the file and drawn.
- **Text overflow:** long text runs over empty neighbouring cells, as in
  Google Sheets and Excel. Wrap and clip are one click away.
- **Conditional formatting** from the file is drawn: "greater than", "less
  than", "between" and "equal to" rules, text rules ("contains", "begins
  with"…) and colour scales.
- **Dropdowns:** cells with a list data validation show a ▾ arrow. Pick a value
  from the list with the mouse or `Alt+↓`.
- **Notes and links** are shown on the cell; `Ctrl`+click opens a link.
- The status bar shows **SUM, AVG, MIN, MAX and COUNT** for the selection.

### Format like Google Sheets

The toolbar follows the Google Sheets layout:

- Undo and redo; currency, percent, decimal places ±, and more number formats.
- **Font and font size** from the toolbar: type or pick a font, and set the
  size with the box or its −/+ buttons. Rows grow to fit bigger text.
- Bold, italic, underline, text colour and fill colour.
- Horizontal and vertical alignment; **text wrapping** (Overflow, Wrap or
  Clip); **borders** (all, inner, horizontal, vertical, outer, left, top, right, bottom, or clear).
- **Merge cells** (merge all, horizontally or vertically, and unmerge).
- **Freeze** rows and columns; **group** rows and columns with collapse and
  expand buttons.
- **Create a filter** over a range, then filter each column **by value**,
  **by condition** (contains, starts with, is empty, `>`, `<`, between, and
  their negations) or **by fill colour**.
- **Conditional formatting…** from the cell's right-click menu: add a
  "greater than", "less than", "equal to", "between" or "text contains" rule
  with a preset style, or a red → yellow → green colour scale, or clear the
  rules on the selection.
- Clear formatting keeps the cell's value and note.

Everything above is saved into the `.xlsx` file and is one undo step.

### Edit with real spreadsheet ergonomics

- **Insert and delete rows and columns** from the right-click menu on a row
  number or column header. Formulas on every sheet follow the change, as in
  Excel.
- **Sheets:** add, rename, duplicate, delete and reorder sheets from the sheet
  tabs. Renaming a sheet updates the formulas that point at it. Right-click a
  tab to **colour** it or **hide** it; *Unhide sheets…* brings hidden sheets
  back. Both are saved in the file, as Excel and Google Sheets read them.
- **Resize** columns and rows by dragging the header edge; double-click (or
  *Fit to data*) to fit the content. **Hide and unhide** rows and columns.
- **Sort** a column A → Z or Z → A from the column menu. Sorting is
  type-aware: numbers sort numerically, dates chronologically, and blanks
  always sort last.
- A **formula bar** shows the selected cell's reference and true contents.
- **Copy, cut and paste** interoperate with Excel and Google Sheets, including
  multi-line quoted cells. Copying into Google Sheets or Excel also carries
  **merged cells**, font and size, bold/italic/underline, colours, alignment, wrap, borders,
  column widths and row heights. Inside the editor, copy keeps formulas (with
  their references moved) and formats; `Ctrl+Shift+V` pastes values only.
  Pasting over a selection that is a multiple of the copied block repeats it.
- **Fill handle**: drag the small square at the corner of the selection to
  copy cells down or across; `Ctrl+D` and `Ctrl+R` fill down and right.
- `Ctrl+Enter` writes what you typed into every selected cell.
- **Insert a note** (`Shift+F2`) or **a link** (`Ctrl+K`) on a cell.

### Find and replace

`Ctrl+F` opens find and replace, with match-case, whole-cell matching, `F3` to
step through hits, and replace-all as a **single undo step**. The **All
sheets** switch searches and replaces across every sheet; a match on another
sheet opens that sheet.

Matching runs against the text the cell editor shows, so a formula matches on
its expression rather than its cached result, and a replacement round-trips
back into a formula instead of freezing it to a value.

### Saves

- The tab shows a **dirty indicator**; `Ctrl+S` saves; closing with unsaved
  changes prompts you, and unsaved work survives a restart.
- `Ctrl+Z` / `Ctrl+Y` use VS Code's own undo stack.
- If the file changed on disk since you opened it, saving **asks before
  overwriting**. A clean file that changes on disk reloads automatically.
- Optional **Auto Save**.

### Follows your theme

The grid inherits your VS Code theme by default, with an explicit light/dark
override in the toolbar's ⋯ menu.

---

## Keyboard shortcuts

| Shortcut | Action |
| --- | --- |
| `F2` / `Enter` / any character | Edit the selected cell |
| `Ctrl+Enter` (while editing) | Write the value into every selected cell |
| `Arrows`, `Tab`, `Page Up/Down`, `Home`/`End` | Move the cursor |
| `Shift` + movement | Extend the selection |
| `Ctrl`/`Cmd` + click | Add a separate range to the selection |
| `Ctrl+A` | Select all |
| `Ctrl`/`Shift`+click on a row number or column letter | Select several rows or columns |
| Drag across row numbers or column letters | Select several rows or columns |
| Drag a selected row number or column letter | Move those rows or columns |
| `Ctrl+Space` / `Shift+Space` | Select the column / the row |
| `Ctrl+C` / `Ctrl+X` / `Ctrl+V` | Copy / cut / paste |
| `Ctrl+Shift+V` | Paste values only |
| `Alt+Enter` | New line while editing a cell |
| `Ctrl+D` / `Ctrl+R` | Fill down / fill right |
| `Delete` / `Backspace` | Clear the selected cells |
| `Ctrl+B` / `Ctrl+I` / `Ctrl+U` | Bold / italic / underline |
| `Ctrl+Shift+4` / `Ctrl+Shift+5` | Currency / percent format |
| `Ctrl+\` | Clear formatting |
| `Ctrl+Alt+9` / `Ctrl+Alt+0` | Hide rows / columns |
| `Ctrl+Shift+9` / `Ctrl+Shift+0` | Unhide rows / columns |
| `Alt+Shift+→` / `Alt+Shift+←` | Group / ungroup |
| `Alt+↓` | Open the cell's dropdown list |
| `Shift+F2` | Insert or edit a note |
| `Ctrl+K` | Insert a link |
| `Ctrl+F` | Find and replace |
| `F3` / `Shift+F3` | Next / previous match |
| `Ctrl+1` … `Ctrl+9` | Go to sheet 1 … 9 |
| `Ctrl+PageUp` / `Ctrl+PageDown` | Previous / next sheet |
| `Ctrl+Z` / `Ctrl+Y` | Undo / redo |
| `Ctrl+S` | Save |
| `Escape` | Close the find panel, or clear the selection |

On macOS, use `Cmd` for `Ctrl`.

---

## Getting started

1. Install SheetCraft from the Extensions view: search for **SheetCraft** (or
   `NoTeNo.sheetcraft`), or run `code --install-extension NoTeNo.sheetcraft`.
   To install a `.vsix` file instead, choose **⋯ → Install from VSIX…**.
2. Open any `.xlsx`, `.xlsm`, `.csv` or `.tsv` file. SheetCraft is the default
   editor for those types.
3. Edit, format, sort and filter, then `Ctrl+S`.

To open a file as raw text instead, right-click it and choose
**Open With… → Text Editor**.

---

## Known limitations

- **Saving an `.xlsx` rewrites the whole file** through ExcelJS rather than
  patching it. Parts ExcelJS does not understand can be lost on save: **VBA
  macros in `.xlsm`, charts, pivot tables, slicers** and other unknown parts.
  Keep a copy of such workbooks, or use **Save As**.
- **Legacy `.xls`** (the pre-2007 binary format) is not supported. Open it in
  Excel or LibreOffice and re-save as `.xlsx`.
- Formula results are calculated **for display only**; the file keeps the
  result Excel cached. Unsupported functions and defined names keep that
  cached result (which may be out of date after an edit), or show `#NAME?`.
- Pictures are view-only. They follow the cell under their top-left corner
  when rows and columns are moved, inserted or deleted, but aren't resized.
  Charts and shapes aren't shown.
- Inserting or deleting rows and columns rewrites formulas and moves
  conditional formats, but **not defined names, data-validation ranges or
  charts**. It is unavailable while a sort or filter is active.
- Filter conditions are view-only: the filter range is saved, the conditions
  are not.
- Dropdown lists are read-only and not enforced when you type; lists that
  come from a named range are not resolved.
- Conditional-format kinds other than those listed above stay in the file but
  are not drawn.
- Encoding detection only tells UTF-8 apart from the rest; beyond that it
  uses VS Code's `files.encoding`, recognises Japanese, and otherwise assumes
  Windows 1252. Pick the right one with *Reopen with encoding…*. Characters
  outside the file's encoding can't be saved; to use them, convert the file
  to UTF-8 first (*Reopen Editor With… → Text Editor*, then *Save with
  Encoding*).
- Saving re-encodes the whole CSV, so a character that a legacy encoding
  lists twice (NEC and IBM duplicates in Shift JIS, a few in Big5 and GBK)
  is written at the code Windows uses. The text is the same; those bytes
  may differ.
- A CSV that mixes line endings is saved with the one most of its lines use.
  An edited line is written with quotes only where they are needed.
- **Clip** exists only in the editor: `.xlsx` has no such setting, so a
  clipped cell reopens as overflow.

---

## Release notes

See the CHANGELOG for the full history.

## Development

```bash
npm ci
npm run watch      # rebuilds the extension and webview bundles
npm run pretest && node --test out/test/*.test.js   # 322 tests
npm run release:package                              # builds sheetcraft.vsix
```

Press `F5` in VS Code to launch the Extension Development Host.
See BUILD.md for the architecture and packaging notes.

## License

Apache-2.0. See the LICENSE and NOTICE files.

## Source and issues

https://github.com/thanhnhan0974/SheetCraft-vs-ext ([report a problem](https://github.com/thanhnhan0974/SheetCraft-vs-ext/issues)).

## Credits

Based on Excel Lite 2.1.3 by Rahul Raghunath Bodanki (Apache-2.0); see [NOTICE](NOTICE).
