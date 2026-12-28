# Product Requirements

Status: **Draft for approval.** IDs are stable. Developers must not change
requirements; if one turns out to be wrong, raise it with the Product Analyst
(see [AGENTS.md](../AGENTS.md)). UX follows Google Sheets behaviour adapted to
VS Code (§UX).

Priority: **P0** = data integrity, must ship before any new feature; **P1** =
requested; **P2** = follow-up.

---

## 1. Non-functional requirements

| ID | Requirement | Acceptance criteria |
|---|---|---|
| NFR-1 (P0) | **No silent data loss.** Saving never removes or alters content the user did not change | The round-trip suite (TEST_STRATEGY §4) passes for every fixture. Unmodified parts compare equal at XML level; modified parts differ only in the intended cells or attributes |
| NFR-2 (P0) | Formulas are never converted to static values by any operation except an explicit "paste values" | Tests cover edit, copy, cut, paste, fill, replace, insert/delete, undo/redo and save |
| NFR-3 (P0) | `.xlsm` stays macro-enabled and keeps `vbaProject.bin` byte-identical | Fixture test |
| NFR-4 (P0) | If the editor cannot guarantee NFR-1 for a file, it says so **before** the user edits (read-only banner or warning) and never saves silently | Fixture with an unsupported part: a warning appears and save requires explicit confirmation |
| NFR-5 | CSV/TSV keep **text encoding**, delimiter, EOL, BOM, quoting style, trailing newline, blank lines **and the original header line**. A file that isn't UTF-8 opens readably, and the user can reopen it in another encoding (added 2026-12-23 at the user's request) | Byte-identical round trip when nothing changed, in any supported encoding; one-line diff per edited line; a character the encoding can't hold fails the save rather than being dropped |
| NFR-6 | Performance: 100k rows × 30 cols opens in under 3 s and scrolls at 60 fps on a mid-range laptop; 1,000+ columns stay usable | Benchmark fixture, measured |
| NFR-7 | Undo/redo restores model, view and file output exactly. Every new edit type is one undo step | Tests per edit type |
| NFR-8 | Clipboard interoperability with Excel and Google Sheets (TSV in and out) is kept | Existing tests still pass, plus new ones |
| NFR-9 | Security: untrusted workbook content never reaches HTML unescaped; the CSP stays nonce-locked | `webviewCsp` tests; no new `innerHTML` built from unescaped data |
| NFR-10 | Accessibility: keyboard-only operation for every new feature, visible focus, and no reliance on colour alone (for example, the copy marquee is also dashed) | Manual checklist |

## 2. Existing feature improvements

### FR-A1 Dimensions (P1)

- FR-A1.1: Column widths from the file are rendered, with Excel character
  widths converted to px. Columns without a width use the sheet default.
- FR-A1.2: Row heights from the file are rendered, including custom heights
  per row.
- FR-A1.3: Hidden rows and columns are not displayed. The gutter or header
  shows a marker where they are hidden.
- FR-A1.4: Resizing a column or row is a document edit: undoable, dirty, and
  written to the file. Widths are per sheet.
- **AC:** open a fixture with widths 5/20/60 and heights 15/40. Rendered px
  are within ±2 px of the expected conversion. Resizing and saving changes
  only `<col>`/`<row ht>`.
- Edge cases: `customWidth` without a width, `defaultColWidth`,
  `defaultRowHeight`, zero width (hidden), very tall rows inside the virtual
  window, sorted/filtered views.

### FR-A2 Grid editing (P1)

- FR-A2.1: Every sheet row, including row 1, is editable once headers are
  decoupled (FR-A7).
- FR-A2.2: The editor supports multi-line text: `Alt+Enter` inserts a newline
  and `Enter` commits.
- FR-A2.3: The formula bar edits the **active cell** (the cursor), not the
  top-left of the first range.
- FR-A2.4: The in-cell editor stays aligned with its cell while scrolling, or
  commits on scroll.
- FR-A2.5: Editing a covered cell of a merge edits the merge's master.
- **AC:** each item has an integration test. Sheet references shown in the UI
  always equal Excel's A1 address.

### FR-A3 Merged cells display (P0 for integrity, P1 for display)

- FR-A3.1: Merges render as one cell spanning the range, with the master's
  content and style.
- FR-A3.2: Covered cells are never shown as having their own value, and
  writes to them never clear the master (P0).
- FR-A3.3: Selection snaps to cover whole merges, as in Sheets. Arrow keys
  move across a merge as one cell.
- FR-A3.4: A merge that crosses the virtual window edge or a frozen boundary
  renders correctly.
- **AC:** fixture with horizontal, vertical and block merges, including one in
  row 1. Clearing any covered cell leaves the master unchanged.

### FR-A4 Selection highlighting (P1)

- FR-A4.1: The selected range gets a light fill and a 2 px accent border
  around its outer edge. The active cell has an accent border and no fill.
- FR-A4.2: Row and column headers intersecting any selection are highlighted;
  whole-row or whole-column selections get a stronger highlight.
- FR-A4.3: The gutter shows true sheet row numbers (fixes F6).
- **AC:** visual test (screenshot) for single cell, range, multi-range,
  full row, full column, and merge-expanded range.

### FR-A5 Copy indicator (P1)

- FR-A5.1: After copy or cut, a dashed animated border marks the source range.
- FR-A5.2: The marquee clears on `Escape`, on any edit, after a cut is pasted,
  or when another copy happens. It survives scrolling and re-windowing.
- **AC:** integration test of the copy state, and a screenshot.

### FR-A6 Formulas (P0 / P1)

- FR-A6.1 (P0): Shared-formula clones are read as their translated formula
  and are never saved as a bare master address.
- FR-A6.2 (P0): Copy then paste **inside the editor** keeps formulas and
  adjusts relative references (`A1` vs `$A$1`), as Excel and Sheets do. The
  system clipboard still gets display values as TSV, for external targets.
- FR-A6.3 (P0): Row/column insert and delete rewrite every affected reference
  in formulas on all sheets, defined names, merges, conditional-formatting and
  data-validation ranges, and autoFilter. Until that exists, structural edits
  on sheets with formulas are **blocked with an explanation** (see D-07).
- FR-A6.4 (P1): Entering formulas with the `&` operator, text literals
  containing `"`, `&`, `<` and `>`, and mixed references round-trips exactly
  (XML-escaped correctly, no re-quoting).
- FR-A6.5 (P1): A cell whose formula was edited and has no cached result is
  shown clearly as "not calculated" (for example, its formula text in
  italics, with a tooltip). On save, the workbook asks Excel to recalculate
  on load (`fullCalcOnLoad`). Evaluation itself is decided in D-04.
  *Since 1.2.0 the result is calculated instead; a formula that can't be
  shows `#NAME?`, `#REF!` or `#ERROR!` with a tooltip.*
- FR-A6.6 (P2): If an evaluation engine is approved, `&`, `CONCAT`,
  `CONCATENATE`, `TEXTJOIN`, arithmetic, comparisons and common functions are
  evaluated live.
- Edge cases: array/dynamic-array formulas (`shareType: array`, spill),
  cross-sheet references (`'My Sheet'!A1`), structured table references,
  external links, error results (`#N/A`), and formulas in header rows.

### FR-A7 Header and filter range (P0 / P1)

- FR-A7.1 (P0): Saving a CSV never writes synthetic column letters into the
  file.
- FR-A7.2 (P1): The grid shows every sheet row, starting at row 1, with
  letter column headings as in Sheets. Row 1 is ordinary data.
- FR-A7.3 (P1): A filter is a **range** with an explicit header row. If the
  file has an `autoFilter`, that range is used. Otherwise there is no filter
  until the user creates one ("Create filter" on a selection, as in Sheets).
- FR-A7.4 (P1): The user can move or resize the filter range and remove it.
  Header cells stay editable.
- FR-A7.5 (P1): Sort and filter apply only to rows inside the filter range.
  Rows outside it don't move.
- FR-A7.6 (P2): Whether the filter range and its criteria are written to the
  file's `autoFilter` is decided in D-05.
- **AC:** a sheet with a merged title in row 1 and headers in row 3 opens
  with no filter. Creating a filter on `A3:D50` sorts only rows 4–50.

## 3. New features

### FR-B1 Merge / unmerge (P1)

- Merge all / horizontally / vertically / unmerge, from the context menu and
  toolbar.
- Merging a range with more than one non-empty cell warns that only the
  top-left value is kept (Sheets behaviour), and the edit is undoable with
  every value restored.
- Merging is not allowed across a filter-range boundary, a frozen boundary
  (Sheets allows this, Excel warns; see D-09) or a partial merge (the range
  expands to include it).
- **AC:** the written `<mergeCells>` is correct; undo restores values and
  styles; Excel opens the file without repair.

### FR-B2 Group / ungroup (P1)

- Group selected rows or columns (outline level +1, max 7) and ungroup (−1).
- Expand and collapse controls appear in the gutter and header area; collapse
  hides rows or columns in the view and in the file (`hidden` +
  `collapsed`).
- Existing outlines from the file are displayed.
- Shortcuts follow Sheets/Excel (`Alt+Shift+→` / `←`), subject to
  keybinding-conflict review (D-08).
- **AC:** outline levels round-trip; collapse state round-trips; virtual
  scrolling with hidden rows stays exact.

### FR-B3 Freeze / unfreeze (P1)

- Freeze up to the current row, column, or both; also preset 1–2 rows/cols
  and unfreeze. Existing frozen panes from the file are shown.
- Frozen rows and columns stay visible while scrolling. A visible freeze line
  can be dragged to move the freeze (P2).
- Written as `<pane state="frozen">` in the sheet view.
- **AC:** freeze state round-trips; works with merges, grouping, sort and
  filter.

## 4. UX behaviour (Google Sheets reference, adapted)

| Area | Behaviour | VS Code adaptation |
|---|---|---|
| Selection | Click, Shift+click/arrows, drag, Ctrl/Cmd+click for extra ranges, header click for a full row or column, corner for all | Keep the current key handling; let VS Code's own shortcuts pass through (`isVsCodeShortcut`) |
| Editing | Type to replace, `Enter`/`F2` to edit, `Esc` to cancel, `Tab`/`Enter` to commit and move, `Alt+Enter` for a newline | `Ctrl+Enter` reserved for fill-selection (P2) |
| Formula bar | Shows the active cell's address and raw content; editable | A name box for jumping to an address is P2 |
| Copy | Dashed marquee; `Esc` clears it | Theme accent colour |
| Merges | Toolbar split button with merge options; warning before data loss | Native VS Code modal for the warning |
| Grouping | +/− buttons and level numbers 1..n in the gutter | Context menu items in addition to the shortcuts |
| Freeze | View menu → Freeze → 1 row / 2 rows / up to row N; a draggable thick border | Under the toolbar's ⋯ menu and the context menu |
| Filter | Create filter on a selection; filter icons in the header row of that range; a coloured header band | Existing filter popup reused |
| Context menus | Cell, row header and column header menus | Extend the existing `contextMenu.ts` |

## 5. Open questions

All open questions are tracked in [DECISIONS.md](DECISIONS.md) (section
"Unresolved").
