# Backlog

**Not to be implemented during Phase 0.** Each task can be implemented and
reviewed on its own. Complexity: **S** ≤ 1 day · **M** 2–4 days · **L** 1–2
weeks · **XL** > 2 weeks or needs a spike first. "Req" points to
[PRODUCT_REQUIREMENTS.md](PRODUCT_REQUIREMENTS.md); findings (A1–A7, F1–F13)
point to [FEATURE_AUDIT.md](FEATURE_AUDIT.md).

## Phase 1: Integrity hardening (P0)

| ID | Task | Pri | Deps | Modules | Cx |
|---|---|---|---|---|---|
| INT-01 | Build a fixture corpus from **Excel-authored** and **Sheets-exported** files: chart, pivot, `.xlsm` with VBA, merges (incl. row 1), shared and array formulas, `&` formulas, CF, DV, comments, images, defined names, outline, freeze, autoFilter, hidden rows/cols, rich text, a 100k-row file. Re-verify F4 and the other [INFER] items | P0 | – | `src/test/fixtures/` (new), `roundtrip.test.ts` | M |
| INT-02 | CSV: never write synthetic headers; keep the original first line exactly | P0 | – | `fileParser.ts`, `fileWriter.ts` | S |
| INT-03 | Read shared-formula clones through the translated `cell.formula`; never save a master address as a formula | P0 | – | `fileParser.ts` | S |
| INT-04 | Detect parts ExcelJS can't round-trip (VBA, charts, pivots, slicers, customXml, unknown rels). Warn on open and require confirmation, or offer Save As only, for in-place save (D-12) | P0 | INT-01, D-12 | `fileParser.ts`, `ExcelDocument.ts`, `ExcelPanel.ts`, client banner | M |
| INT-05 | Block row/column insert/delete when it would invalidate formulas, defined names or merges, with an explanation (D-07) | P0 | D-07 | `ExcelPanel.ts`, `fileParser.ts` (detection) | S |
| INT-06 | Read merge ranges into the model. Show covered cells blank. Redirect or refuse writes to covered cells (clear, paste, cut, replace, type) so the master is never cleared by accident | P0 | – | `fileParser.ts`, `ExcelPanel.ts`, `model.ts` | M |
| INT-07 | Regression tests: `&` formulas and text literals with `"`, `&`, `<`, `>` round-trip exactly (FR-A6.4) | P0 | INT-01 | `roundtrip.test.ts` | S |
| INT-08 | Fix the row gutter number (F6) and add a test that the gutter and formula bar agree | P1 | – | `render.ts` | S |
| INT-09 | Make `npm test` work on the supported Node versions (expand the glob without relying on Node 21); sync the test counts and Node version in README and BUILD (D-11) | P1 | D-11 | `package.json`, `README.md`, `BUILD.md` | S |

Progress (2026-12-15, later): at the user's request, D-06 (row 1 is data,
letter-only column headers) and the Sheets-style toolbar features were
implemented ahead of their phases: Create/Remove filter (filter range saved
as `autoFilter`), Freeze rows/columns, Merge (all/horizontal/vertical/unmerge)
and Group/ungroup rows and columns with collapse/expand. Each is one undo step
and round-trips through save (`src/test/layout.test.ts`). Merge and group are
refused for CSV; freeze on CSV is view-only. 205 tests pass.

Progress (2026-12-15, Sheets-feature batch, at the user's request "bổ sung tất
cả"): done, each undoable and round-tripped through save where the file can
hold it. Verified by tests (251 pass) and in a browser harness:
- **FMT-01** number formats rendered (`numberFormat.ts`); toolbar $, %,
  decimals ±, format menu; Ctrl+Shift+4/5. Fractions show the raw number.
- Wrap, vertical align, borders (10 modes) written to the file.
- **GRID-01/FEAT-04** column widths and row heights read, resized (drag,
  double-click to fit) and saved; **GRID-03** hide/unhide rows and columns
  with unhide arrows; Ctrl+Alt+9/0, Ctrl+Shift+9/0.
- **UX-01/UX-02** selection border, header highlight, copy marquee.
- **REF-01** references follow insert/delete on every sheet; sheet rename
  renames them; sheet delete turns them into #REF!. Defined names,
  conditional formats, validation and charts are not rewritten (INT-05/D-07
  still open for those).
- **CLIP-01** in-editor copy keeps formulas (translated) and formats; cut
  moves exactly; "Paste values only" / Ctrl+Shift+V.
- Fill handle and Ctrl+D / Ctrl+R (`fill.ts`).
- **SHEET-01** add, delete (confirmed), duplicate, move left/right; defined
  names pointing into a deleted sheet are dropped on save.
- Notes (Shift+F2, one-line input) and links (Ctrl+K, Ctrl+click opens
  http/https/mailto only).
- Shortcuts: Ctrl+B/I/U, Ctrl+\, Ctrl+Space, Shift+Space, Alt+Shift+→/←.
- Ctrl+Enter writes the typed value into the whole selection (formulas
  translated per cell).
- Find/replace over all sheets ("All sheets" chip); a match on another sheet
  switches to it.
- List data-validation dropdowns (▾ or Alt+↓ opens a quick pick); rules are
  read-only and not enforced on typing; named-range sources aren't resolved.
- Font family and size (2026-12-16): toolbar controls; `CellStyle.fontName`/
  `fontSize` only where they differ from the workbook default font.
- Sheet tab colour and hide/unhide sheets (2026-12-16), from the tab menu;
  stored in `SheetLayout.tabColor`/`visibility`, saved as tabColor/state.
- Copy to other apps (2026-12-16): the clipboard also gets an HTML table, so
  Google Sheets and Excel keep merges and formats (`clipboardHtml.ts`).
- Conditional formatting: file rules drawn (cellIs with constants, text
  rules, colour scales), added via "Conditional formatting…" (cell menu) or
  cleared; undoable, shifted with rows/columns, saved.
- Text overflow (decided 2026-12-16): unwrapped text runs over empty
  neighbours as in Sheets and Excel, and the grid lines under it go; the
  wrap menu offers Overflow / Wrap / Clip. Clip is editor-only (.xlsx has no
  such setting) and reopens as overflow. Numbers never overflow.
- CSV encodings (2026-12-23, user report "không thể mở file có encoding
  khác UTF8"): non-UTF-8 CSV/TSV used to be decoded as UTF-8 and saved over
  with U+FFFD. Now decoded and re-encoded in their own encoding
  (`encoding.ts`), with *Reopen with Encoding…* remembered per file in
  `workspaceState`. Tests in `src/test/encoding.test.ts`. The same check
  found hot-exit backups failing in real VS Code (F15), fixed too.
Not done: patch-based save (D-03) and charts need decisions. (Formula
evaluation, D-04, was approved and added in 1.2.0.)

Progress (2026-12-15): **INT-02, INT-03, INT-06, INT-07 and INT-08 are done**,
each with regression tests in `src/test/integrity.test.ts` (verified to fail
on the original source, except the INT-07 guards and the label check, which
already held). INT-06 also needed two pieces of INT-05: row/column ops that
would split a merge are refused, and merges are rebuilt after structural
saves (ExcelJS's splice did not move them; see audit A3). The formula and
defined-name half of INT-05 still waits on D-07. The INT-08 gutter fix is in
client DOM code the test harness can't render; it uses the same
`sheetRowNumber` helper as the formula bar, which is tested.

Acceptance criteria:

- **INT-01:** each fixture has a manifest listing the parts it contains. Each
  [INFER] item in the audit becomes [PROBE] or is corrected.
- **INT-02:** `",b\n1,2"`, a blank first line, and ragged first rows all
  round-trip byte-identically when untouched; editing one body cell changes
  one line.
- **INT-03:** a clone shows its translated formula in the editor; undo of a
  cut on a clone saves the translated formula.
- **INT-04:** saving the VBA fixture in place never silently drops
  `vbaProject.bin`.
- **INT-05:** inserting a row on the formula fixture is refused with a message,
  and the file is unchanged.
- **INT-06:** clearing, pasting or typing on a covered cell never changes the
  master; the probe scenario in the audit passes.

## Phase 2: Fork identity (done 2026-12-16)

| ID | Task | Pri | Deps | Modules | Cx |
|---|---|---|---|---|---|
| FORK-01 | Apply the new name, displayName, publisher, viewType and command IDs, icon, and repository/bugs/homepage URLs | P1 | D-01, U-01 | `package.json`, `extension.ts`, tests, `media/` | S |
| FORK-02 | Attribution: README "Based on Excel Lite by Rahul Raghunath Bodanki", a NOTICE file, a CHANGELOG fork entry, a change notice on modified files (Apache-2.0 §4) | P1 | D-02 | `README.md`, `NOTICE`, `CHANGELOG.md` | S |
| FORK-03 | Update BUILD.md publishing for the new accounts. **Do not publish** | P2 | FORK-01 | `BUILD.md` | S |

Acceptance criteria: no `rahulraghunathb` publisher or upstream Marketplace
link remains except in attribution; `activation.test.ts` passes with the new
IDs; the vsix builds locally.

Progress (2026-12-16): FORK-01, FORK-02 and FORK-03 are done for name
"SheetCraft", publisher `NoTeNo`, version 1.0.0. `repository`/`bugs`/`homepage`
were added in 1.2.1. The README no longer embeds the upstream
screenshots, which showed the old header-row UI.

Release (2026-12-16): the user published 1.0.0 to the VS Code Marketplace.
1.0.1 is packaged (tab colour, hide sheets, font and size, copy formats to
other apps, and the shared-style fix); publishing it is the user's step.
1.1.0 (2026-12-23, version chosen by the user) adds CSV/TSV encodings and
Reopen with Encoding; packaged, publishing is the user's step.
1.1.1 (2026-12-23, version chosen by the user) fixes what a review of 1.1.0
found: restored backups counted as saved (F16), Reopen could revert another
editor, Windows 1258 find/filter mismatches, and backup keys piling up, plus
what a data-preservation review found (F17–F20: editor re-typing text, mixed
line endings, CSV quoting and short lines, XLSX undo). Not yet published.
1.2.0 (2026-12-28) adds formula results for display (D-04), the multi-line
editor (UX-03), tiled paste, and view-only pictures with View Image; published
by the user (verification pending on 2026-12-28).
1.2.1 (2026-12-28) hides the tools CSV and TSV files can't store; published by
the user.
1.2.2 (2026-12-29) fixes Ctrl/Shift selection of rows and columns and makes a
copy keep its formatting more reliably (not reproduced in real VS Code; to be
confirmed by the user). Published by the user.
1.2.3 (2026-12-29) adds moving rows and columns by dragging, opens openpyxl
workbooks, keeps borders inside merged cells and moves pictures with their
cells; checked on a copy of a real file, not yet in real VS Code. Not yet
published.

## Phase 3: Save engine

| ID | Task | Pri | Deps | Modules | Cx |
|---|---|---|---|---|---|
| SAVE-01 | **Spike:** OOXML part patcher. Prove that cell value, shared-string, style and sheet-rename patches leave every other zip entry byte-identical on all INT-01 fixtures. Pick DOM or streaming XML. Write up the findings | P0 | INT-01, D-03 | new `src/ooxml/` | XL |
| SAVE-02 | Patcher for values, formulas, styles and renames; ExcelJS stays the reader. Feature flag with fallback | P0 | SAVE-01 | `fileWriter.ts`, `src/ooxml/` | L |
| SAVE-03 | `calcPr fullCalcOnLoad` and calcChain handling after formula edits | P1 | SAVE-02 | `src/ooxml/` | S |
| SAVE-04 | Metadata writes: `<cols>`, `<row ht hidden outlineLevel collapsed>`, `<mergeCells>`, `<sheetViews><pane>`, `<autoFilter ref>` | P1 | SAVE-02, MODEL-02 | `src/ooxml/` | M |
| SAVE-05 | Structural ops in the patcher: shift rows/cols, merges, ranges and references (with REF-01). Lifts the INT-05 block | P1 | SAVE-02, REF-01 | `src/ooxml/`, `structural.ts` | L |

Acceptance criteria: every fixture passes the XML-diff round trip
(TEST_STRATEGY §4); the LibreOffice open check passes (D-10); Excel opens the
saved fixtures with no repair prompt (manual sign-off).

## Phase 4: Faithful sheet model and rendering

| ID | Task | Pri | Deps | Modules | Cx |
|---|---|---|---|---|---|
| MODEL-01 | Header decoupling: rows start at sheet row 1; remove `headers` and the `+2` offsets; letter column headings (D-06) | P1 | D-06, INT-02 | parser, writer, `ExcelDocument`, `ExcelPanel`, `structural`, client | L |
| MODEL-02 | Read widths, heights, hidden, merges, freeze, outline and autoFilter into `SheetModel`; extend `init`/`window` payloads | P1 | MODEL-01 | `fileParser.ts`, `protocol.ts`, `ExcelPanel.ts` | M |
| FILT-01 | Filter as an explicit range: from `autoFilter`, or "Create filter" on a selection; move, resize or remove it; sort and filter only inside the range | P1 | MODEL-01, MODEL-02 | `grid.ts`, `ExcelPanel.ts`, `filterPopup.ts`, `render.ts` | M |
| GRID-01 | Render column widths from the file; persist widths per sheet in the view | P1 | MODEL-02 | `render.ts`, `state.ts` | S |
| GRID-02 | **Spike + implement** variable row heights with prefix-sum virtualisation (U-05) | P1 | MODEL-02 | `render.ts`, `selection.ts`, `main.ts` | L |
| GRID-03 | Hidden rows/cols excluded from the view, with markers | P1 | GRID-02 | `grid.ts`, `render.ts` | M |
| GRID-04 | **Spike + implement** merged-cell rendering (colspan/rowspan vs overlay), including merges crossing the window edge | P1 | INT-06, MODEL-02 | `render.ts`, `selection.ts` | L |
| GRID-05 | **Spike + implement** frozen panes (sticky rows and cols with virtual spacers) | P1 | MODEL-02 | `render.ts`, `styles.ts` | L |
| GRID-06 | Outline display: level buttons and expand/collapse (view-only at first) | P1 | GRID-03 | `render.ts`, `main.ts` | M |

Acceptance criteria are as in Req FR-A1, FR-A3, FR-A7 and FR-B2/B3 (display
parts), plus screenshot tests (TEST_STRATEGY §3).

## Phase 5: Selection, editing, clipboard, formulas

| ID | Task | Pri | Deps | Modules | Cx |
|---|---|---|---|---|---|
| UX-01 | Selection overlay: outer border, distinct active cell, header highlight for any intersecting selection | P1 | GRID-04 | `render.ts`, `styles.ts` | M |
| UX-02 | Copy marquee with its clearing rules (FR-A5) | P1 | UX-01 | client `state.ts`, `render.ts`, `main.ts` | S |
| UX-03 | **Done in 1.2.0** (the editor still doesn't follow scrolling). Formula bar edits the active cell; multi-line editor (`Alt+Enter`); the editor follows scrolling | P1 | – | `main.ts`, `ExcelPanel.ts` | M |
| REF-01 | A1 reference tokenizer and shifter: relative/absolute, ranges, sheet-qualified, whole row/col; leaves strings and structured references alone | P0 | – | new `src/formulaRefs.ts` | M |
| CLIP-01 | Internal clipboard keeping formulas and styles; relative adjustment on paste; cut-move; TSV for external paste unchanged (FR-A6.2) | P1 | REF-01 | `ExcelPanel.ts` | M |
| FORM-01 | **Superseded in 1.2.0** by calculated results and error tags. "Not calculated" marker for formulas without a cached result (FR-A6.5) | P1 | – | `model.ts`, `render.ts` | S |

## Phase 6: Authoring features

| ID | Task | Pri | Deps | Modules | Cx |
|---|---|---|---|---|---|
| FEAT-01 | Merge all / horizontally / vertically and unmerge, with a data-loss warning and undo (FR-B1) | P1 | GRID-04, SAVE-04 | `ExcelPanel.ts`, `ExcelDocument.ts`, `contextMenu.ts`, toolbar | M |
| FEAT-02 | Group/ungroup rows and cols, collapse/expand written to the file (FR-B2) | P1 | GRID-06, SAVE-04, D-08 | same + `render.ts` | M |
| FEAT-03 | Freeze/unfreeze (presets, up to the current cell) (FR-B3) | P1 | GRID-05, SAVE-04 | same | S |
| FEAT-04 | Column/row resize as undoable document edits written to the file (FR-A1.4) | P1 | GRID-01, GRID-02, SAVE-04 | `main.ts`, `ExcelPanel.ts`, `ExcelDocument.ts` | M |

Acceptance criteria per Req FR-B1–B3 and FR-A1.4, each with a round-trip
fixture test and undo/redo tests.

## Later / unscheduled

| ID | Task | Notes |
|---|---|---|
| FMT-01 | Number-format rendering (percent, currency, dates, custom) | U-03 |
| PERF-01 | 100k × 30 and 1k-column benchmarks; horizontal virtualisation if needed | NFR-6, U-04 |
| EVAL-01 | Formula evaluation: **done in 1.2.0** for display | D-04 |
| SHEET-01 | Add, delete and reorder sheets | README limitation |
