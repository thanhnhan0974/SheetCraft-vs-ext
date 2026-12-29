# Changelog

All notable changes to SheetCraft are documented here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and
this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## 1.2.3 — 2026-12-29

### Added

- Drag the selected row numbers or column letters to move one or several
  adjacent rows or columns. Formulas, dropdown lists, merged cells and pictures
  follow. A move that would cut through a merged cell is refused.
- Drag across unselected row numbers or column letters to select several.

### Fixed

- Pictures now move with inserted and deleted rows and columns.
- Saving after inserting or deleting rows or columns, or changing the layout,
  could remove borders inside merged cells.
- Workbooks written by openpyxl and similar tools failed to open
  (`Cannot read properties of undefined (reading 'comments')`), could not be
  saved (`Invalid time value`), and read their notes as empty.

## 1.2.2 — 2026-12-29

### Fixed

- Ctrl+click and Shift+click on row numbers and column letters now select
  several rows or columns. Delete acts on exactly those, as one undo step, and
  copying them leaves out the gaps.
- Right-clicking inside a selection no longer replaces it.
- A copy could reach Google Sheets or Excel without formatting when the
  clipboard refused the HTML or VS Code's own copy followed it. A copy too
  large to carry formatting now says so.

## 1.2.1 — 2026-12-28

### Changed

- CSV and TSV files no longer offer formatting, merge, group, note, link or
  conditional-formatting tools, which saving would lose. Formatting shortcuts
  do nothing there. Freeze, filter and sort stay.

## 1.2.0 — 2026-12-28

### Added

- Formulas show their result. A formula with no saved result, or one that
  reads a cell you changed, is calculated for display (fast-formula-parser,
  plus MAX, MIN, COUNTA, COUNTIFS, SUMIFS, MATCH, TEXTJOIN). Unsupported
  functions and defined names keep the saved result, or show a short tag
  (`#NAME?`, `#REF!` for cycles and missing sheets, `#ERROR!`) if there is
  none. Files keep the formula; `.xlsx` saves ask the next app to recalculate.
- Double-clicking a cell opens an editor over the grid that grows with its
  text; the formula bar expands while focused, and Alt+Enter adds a line in
  both.
- Pictures embedded in an `.xlsx` sheet (PNG, JPEG, GIF) are shown in place.
  They are view-only and don't move with inserted or deleted rows and columns.
  Right-click > View Image opens one in a VS Code tab; its temporary copy
  is deleted when the tab closes.
- Hovering a cell that shows an error (`#DIV/0!`, `#REF!`, …) explains it.
- Pasting a copied block over a selection that is an exact multiple of it
  repeats the block (A1:D1 over A2:A5 fills A2:D5).

### Fixed

- A hyperlink with formatted text broke the grid
  (`TypeError: e.replace is not a function`).
- Editing a multi-line cell removed its line breaks.
- A note containing a double quote was cut off in its tooltip.

## 1.1.1 — 2026-12-23

### Fixed

- Opening a cell and leaving it without typing could change it: text such as
  `1.10`, `true`, ` 12` or `'s-Hertogenbosch` was read back as if typed, so
  it became `1.1`, `TRUE`, `12` or lost its apostrophe. The editor now opens
  such text with a leading `'`, as Excel does, and leaving it changes nothing.
- A CSV mixing line endings (CRLF and LF, or CR) lost rows: lines ending
  differently from the first were merged into one cell, and saving wrote
  that. Every line ending now starts a new row; a mixed file is saved with
  the ending most of its lines use.
- CSV files with CR line endings were saved with LF.
- Saving a CSV rewrote lines that hadn't changed: quotes that weren't needed
  (`"a","b"`, common in database and R exports) were dropped, and deleting
  short or blank lines then undoing brought them back padded (`1,,`). Lines
  you didn't change are now written exactly as they were read.
- In a workbook, editing a cell then undoing it and saving turned rich text
  into plain text, an error such as `#N/A` into text, and a shared formula
  into a plain one. Cells whose value is unchanged are now left as they are.
- A file restored after hot exit counted as saved, though it held unsaved
  edits: a change on disk reloaded over them without asking, *Reopen with
  Encoding* and *Rename file* didn't warn, and the first save claimed the
  file had changed on disk.
- *Reopen with Encoding* on a CSV with unsaved changes, started from the
  notification while another file was active, could revert that other file
  and lose its changes. It now only reverts the CSV's own editor.
- Windows 1258 files read each tone mark as its own character, so find and
  filters didn't match Vietnamese typed in the editor. Tone marks are now
  joined on reading and split again on saving.
- Hot-exit bookkeeping kept one entry per backup in the workspace storage
  forever; entries now go with their backups.

## 1.1.0 — 2026-12-23

### Fixed

- CSV and TSV files that aren't UTF-8 (Shift JIS, Windows 1252, Windows
  1258, UTF-16 and others) now open with their text intact. They used to be
  read as UTF-8, so every non-ASCII character showed as `�`, and saving
  wrote those `�` back over the original text. A file that isn't valid UTF-8
  is read with VS Code's `files.encoding` if set, as Japanese if it reads as
  kana, or as Windows 1252, and a notice says which.
- Saving keeps the file's own encoding (and BOM). A character the encoding
  can't hold fails the save with a message instead of being dropped, and a
  file read in an encoding that doesn't fit its bytes can't be saved over.
- **Hot exit works.** VS Code names backups without a file extension, so
  every backup failed with "Unsupported save format" (a bug inherited from
  Excel Lite). Unsaved edits now survive closing VS Code, and a CSV backup
  reopens in the encoding it was written in.

### Added

- **Reopen with Encoding…** for CSV and TSV, in the toolbar's ⋯ menu and as
  *SheetCraft: Reopen with Encoding* in the Command Palette. It rereads the
  file in the chosen encoding (or *Auto-detect*), after confirming if there
  are unsaved changes, and remembers the choice for that file.

## 1.0.1 — 2026-12-16

### Added

- **Sheet tab colour:** right-click a tab → *Change colour…* or *Reset
  colour*. Saved as the sheet's tab colour.
- **Hide and unhide sheets:** right-click a tab → *Hide sheet*, and
  *Unhide sheets…* to pick hidden sheets back. Hidden sheets read from a file
  no longer get a tab, and the file is never saved opening on a hidden sheet.
  The last visible sheet cannot be hidden or deleted.
- **Font and font size:** toolbar boxes for the font and its size, with −/+
  buttons, as in Google Sheets. Saved as the cell's font; rows grow on screen
  to fit bigger text. Copying to Sheets or Excel carries them too.

### Fixed

- Formatting a cell in an .xlsx file could also reformat other cells that
  shared its style in the file (for example, bolding A1 bolded C1 too). Only
  the cells you format change now.
- Copying cells into Google Sheets or Excel now carries merged cells and
  formatting (bold, italic, underline, text and fill colour, alignment, wrap,
  borders, column widths and row heights). The clipboard gets an HTML table
  beside the tab-separated text. Copies over 100,000 cells stay text-only.

## 1.0.0 — 2026-12-16

First release of SheetCraft, forked from
[Excel Lite](https://github.com/rahulraghunathb/excel-lite-vscode-extension)
2.1.3. The history before the fork is in the Excel Lite changelog.

### Changed

- New identity: the extension is `NoTeNo.sheetcraft`, the editor is
  `sheetcraft.viewer`, and the commands are `sheetcraft.*`. It installs
  beside Excel Lite rather than replacing it; disable one of them, because
  both claim to be the default editor for the same file types.
- **Row 1 is ordinary data.** The grid no longer treats the first row as a
  header; columns are labelled A, B, C… as in Google Sheets, and row numbers
  match the sheet's.
- Filters work on an explicit range made with **Create a filter**, which is
  saved as the sheet's auto-filter range.
- Long unwrapped text overflows into empty neighbouring cells, and the
  grid lines under it are hidden. The wrap menu offers Overflow, Wrap and
  Clip.

### Added

- **Layout:** merged cells (merge all, horizontally, vertically, unmerge),
  frozen rows and columns, row and column groups with collapse and expand,
  hide and unhide rows and columns, and column widths and row heights
  (drag to resize, double-click or *Fit to data* to fit). All are read from
  and saved to the file.
- **Formatting:** number formats rendered and editable (currency, percent,
  decimals, more formats), vertical alignment, wrapping and borders.
- **Formulas follow structural edits:** inserting or deleting rows and
  columns rewrites references on every sheet; renaming a sheet renames
  references to it; deleting a sheet turns them into `#REF!`.
- **Sheets:** add, delete (with confirmation), duplicate and move sheets.
- **Clipboard:** copy inside the editor keeps formulas (translated) and
  formats; cut moves cells exactly; *Paste values only* and `Ctrl+Shift+V`.
- **Fill handle**, `Ctrl+D` and `Ctrl+R`; `Ctrl+Enter` fills the selection
  with the typed value.
- **Notes** (`Shift+F2`) and **links** (`Ctrl+K`; `Ctrl`+click opens http,
  https and mailto links only).
- **Find and replace across all sheets** with the *All sheets* switch.
- **Dropdowns** for list data validation (▾ or `Alt+↓`).
- **Conditional formatting:** rules from the file are drawn (value rules
  with constants, text rules, colour scales); new rules and colour scales can
  be added from the cell menu, and rules can be cleared. Rules move with
  inserted and deleted rows and columns.
- Google Sheets shortcuts: `Ctrl+B/I/U`, `Ctrl+\`, `Ctrl+Space`,
  `Shift+Space`, `Alt+Shift+→/←`, `Ctrl+Shift+4/5`, `Ctrl+Alt+9/0` and
  `Ctrl+Shift+9/0`.
- Selection styling as in Google Sheets: selection border, highlighted
  headers and a marquee around copied cells.

### Fixed

- CSV files no longer get a synthetic header line on save; the original
  first line is kept exactly.
- Shared formulas are read through their translated text, so a clone no
  longer saves its master's address as a formula.
- Writes to a covered cell of a merge (typing, clearing, pasting, cutting,
  replacing) never change the merge's top-left cell. Row or column
  operations that would split a merge are refused, and merges are rebuilt
  correctly after structural saves.
- The row number in the gutter agrees with the formula bar.
- Long text in a frozen column no longer shifts over the next column.

### Known limitations

- Saving an `.xlsx` rewrites the file through ExcelJS; VBA macros, charts,
  pivot tables and other unknown parts can be lost.
- Formulas are not recalculated.
