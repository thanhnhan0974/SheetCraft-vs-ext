# Feature Audit

Audit of every requested improvement and new feature against upstream
`excel-lite` v2.1.3 (commit `af77b55`), done on 2026-12-15.

**Evidence levels**

- **[SRC]**: read directly in source (file:line given).
- **[PROBE]**: reproduced by running the real `parseFile`/`writeFile` against
  generated workbooks (see [Probe method](#probe-method)).
- **[TEST]**: covered by an existing passing test.
- **[INFER]**: strong inference, not yet reproduced. Each one has a
  verification task in the [backlog](BACKLOG.md).

Status values: **Working**, **Partial**, **Defective**, **Not implemented**,
**Investigate**.

---

## Summary

| ID | Requirement | Status | Severity of gap |
|---|---|---|---|
| A1 | Preserve column widths / row heights on open | **Not implemented** (in UI); preserved on save | High |
| A2 | Edit cell values in the grid | **Partial** | Medium |
| A3 | Display merged cells | **Not implemented** (display); data loss fixed in Phase 1 | High |
| A4 | Selection highlighting | **Partial** | Low |
| A5 | Show copied range | **Not implemented** | Low |
| A6 | Formula handling (`&`, text, preservation) | **Defective** | **Critical** |
| A7 | Header/filter detection | **Defective** (CSV data loss) | **Critical** |
| B1 | Merge / unmerge | **Not implemented** | – |
| B2 | Group / ungroup rows & columns | **Not implemented** | – |
| B3 | Freeze / unfreeze panes | **Not implemented** | – |

Defects found outside the requested list are under
[Additional findings](#additional-findings). They include the three most
serious ones: **.xlsm macros destroyed on save**, **all parts ExcelJS does not
model are dropped on save**, and **row/column insert silently breaks
formulas**.

---

## A1. Column widths and row heights

**Status: Not implemented in the UI. Preserved in the file only because nothing writes them.**

| Evidence | |
|---|---|
| [SRC] | The parser never reads `worksheet.getColumn(n).width` or `row.height`. `SheetModel` has no dimension fields (`src/fileParser.ts:16-25`). |
| [SRC] | Every column renders at `DEFAULT_COL_WIDTH = 120` px and rows at 28 px (`src/webview/client/state.ts:9-10`). |
| [SRC] | Row height is **uniform**: a single global value, because the virtualiser computes offsets as `row * uniformRowHeight` (`render.ts:24`, `render.ts:235-245`, `main.ts:366-371`). |
| [SRC] | User-resized widths go to `vscode.setState`, keyed **by column index only**. They are not per sheet and never written to the file (`state.ts:28-31, 78-83, 94-97`). Switching sheets keeps the previous sheet's widths. |
| [SRC] | `state.rowHeights` and `rowHeight()` are dead code (`state.ts:64, 89-92`). |
| [PROBE] | A workbook with column A width 40 and row 3 height 50 keeps both after a save. |
| [SRC] | Hidden rows and columns (`row.hidden`, `column.hidden`) are not read, so they are displayed. |

**Limitations:** variable row heights need a different virtualisation strategy
(prefix sums of heights) because scroll offsets are currently computed as
`index × height`.

## A2. Editing cell values in the grid

**Status: Partial.**

Working:

- Editing by double-click, `F2`, `Enter`, typing over a cell, or the formula
  bar (`main.ts:212-320`). [SRC]
- Values are typed (numbers, booleans, dates, `=` formulas, leading `'`,
  leading zeros) (`model.ts:211-266`). [TEST] `grid.test.ts` "typed input…"
- An edit lands on the correct underlying row while sorted or filtered. [TEST]
  `integration.test.ts:165,184`

Gaps:

- **Sheet row 1 cannot be edited.** It is rendered as `<th>` header cells
  with sort and filter controls (`render.ts:36-63`), and no edit path exists.
  [SRC]
- *(Fixed in 1.2.0: the editor and formula bar are multi-line.)*
- The editor is a single-line `<input>` (`main.ts:270`), so newlines can't be
  entered (no `Alt+Enter`). Multi-line values from the file display as one
  line. [SRC]
- The editor is positioned once at the cell's rectangle (`main.ts:269-276`)
  and does not follow scrolling. [SRC] Not yet verified visually.
- The formula bar edits the **top-left of the first range**
  (`ExcelPanel.ts:207-214`), not the active cursor cell. After a `Shift`
  selection made upward or leftward, the bar and the cursor disagree. [SRC]

## A3. Merged cells

**Status: Not implemented (display), and Defective (data integrity).**

| Evidence | |
|---|---|
| [SRC] | Merges are not part of the model. The renderer emits one `<td>` per cell with no `colspan`/`rowspan` (`render.ts:106-171`). |
| [PROBE] | Every covered cell is shown with the master's value: a merge over `A2:B2` reads as `["merged","merged"]`. A title merged across `A1:C1` becomes three identical column headers. Cause: ExcelJS `MergeValue.get value()` returns the master's value (`node_modules/exceljs/lib/doc/cell.js:681-683`). |
| [PROBE] | **Data loss:** clearing the covered cell `B2` and saving also cleared the master `A2`. ExcelJS `MergeValue.set value()` writes through to the master (`cell.js:685-694`). Clear, cut, paste, replace-all and typing all reach this path. |
| [PROBE] | Merges survive a save when untouched. **Correction (Phase 1):** `spliceRows` moves the cells' merge proxies but not the worksheet's merge list, so after an insert or delete the saved file has the merge in the old place or drops it. The Phase 0 probe checked the in-memory cells, not the saved file. |
| [INFER] | A row/column delete that partially overlaps a merge has undefined ExcelJS behaviour. Needs investigation. |

**Phase 1 fix (INT-06):** merges are read into `SheetModel.merges`; covered
cells read as empty; every write to a covered cell is dropped in
`ExcelDocument.pushEdit` (typing is refused with a pointer to the master) and
skipped again in the writer. Row/column ops that would split a merge are
refused, merges shift with the ops in the model, and the writer rebuilds the
merges of any reshaped sheet from the model. Display (colspan) is still
GRID-04.

## A4. Selected-cell and range highlighting

**Status: Partial.**

- [SRC] Selected cells get a background fill and the cursor gets a 2 px inset
  ring (`styles.ts:276-277`). Multi-range selection with `Ctrl`+click, and
  extending with `Shift` or by dragging, both work (`selection.ts:36-101`).
- Gap: no outer border around the selected range.
- Gap: row and column headers light up only for **whole** row or column
  selections (`render.ts:174-210`). Google Sheets highlights the headers of
  any selected range.
- Gap: the active cell inside a range is not visually distinct from the rest
  of the range (it gets the fill plus the ring).
- Gap: the row gutter shows the wrong numbers (see F6 under Additional
  findings).

## A5. Copied-range indicator

**Status: Not implemented.**

[SRC] Copying posts `{action:"copy"}`, and the host writes TSV text to the
system clipboard (`ExcelPanel.ts:839-895`). The webview keeps no copy state,
draws no marquee, and `Escape` has nothing to clear.

## A6. Formula handling

*Update, 1.2.0 (2026-12-28): formulas are now calculated for display
(`calc.ts`), saves set `fullCalcOnLoad`, and cells are edited in a multi-line
editor. The findings below describe the code as audited.*

**Status: Defective.** Formulas are preserved as text in the simple case but
**never evaluated**, and several paths corrupt them.

| Aspect | Status | Evidence |
|---|---|---|
| Read formula + cached result | Working | [SRC] `fileParser.ts:84-96`; [TEST] `roundtrip.test.ts:99` |
| Display | Cached result; `=expr` text when no result | [SRC] `model.ts:183-189` |
| Type `="a"&B2` | Stored as formula `"a"&B2`; saved without a cached result | [SRC] `model.ts:214-216`, `fileWriter.ts:52-58` |
| **Evaluate** `&`, text concat, any formula | **Not implemented**. A new or edited formula shows its source text until reopened in Excel | [SRC]; README "Known limitations" |
| Find/replace on formula text | Working | [TEST] `grid.test.ts:389,421` |
| **Shared formulas** | **Fixed in Phase 1 (INT-03)**; was **Defective**. A clone cell reads as the master's *address* (`=C3`) instead of its translated formula. If the clone is re-written (undo of a cut or clear, undo of a row delete, replace), it is saved as `=C3` and the formula is lost | [PROBE]; cause `fileParser.ts:87` uses `sharedFormula`, while ExcelJS exposes the translated text via `cell.formula` (`cell.js:862-866`) |
| **Copy / cut** | **Defective**. Copies display values (`formatCellDisplay`), so copy-then-paste inside the editor freezes formulas into values. No relative-reference adjustment | [SRC] `ExcelPanel.ts:867-868`, `_paste` → `coerceInput` |
| **Insert/delete rows/cols** | **Defective**. References are not rewritten: after inserting a row above, `B6` still holds `=A5*2`, and `SUM(A3:A5)` is unchanged | [PROBE] |
| Cached result after edit | Dropped. Whether Excel/LibreOffice recalculate on open is **Investigate** (no `fullCalcOnLoad` is set) | [SRC] `fileWriter.ts:52-58` |
| Array / dynamic-array formulas | **Investigate**. `shareType: "array"` is not handled | [SRC] |
| Formula in header row | Shows the cached result as plain text; not editable | [SRC] `fileParser.ts:163-169` |

## A7. Automatic header / filter detection

**Status: Defective.**

| Evidence | |
|---|---|
| [SRC] | Sheet row 1 is **always** the header, with no detection or choice (`fileParser.ts:161-171`, CSV `:340-343`). The model treats row 0 as sheet row 2 throughout (`fileWriter.ts:134,137,215,223`, `ExcelPanel.ts:226`). |
| [SRC] | Blank header cells are replaced with column letters (`fileParser.ts:170`, `:342`). **Fixed in Phase 1 (INT-02):** headers keep their stored text; the letter is added only in the panel's `init` payload. Inserted columns no longer re-letter headers that look like column letters. |
| [PROBE] | **CSV data loss (fixed, INT-02):** `writeCsv` writes the synthetic headers back (`fileWriter.ts:275`). `",b\n1,2"` saves as `"A,b\n1,3"`, and a CSV with a blank first line saves as `"A,B\nx,y"`. |
| [SRC] | Sort and filter controls are always attached to row 1 (`render.ts:47-62`). A title row (often merged) becomes the "header". |
| [SRC] | Filters are view-only and never written to the file's `autoFilter`. The file's own `autoFilter` range is ignored for display (preserved on save, per [PROBE]). |
| [SRC] | There is no UI to choose or change the header row, and the header row can't be edited (A2). |

## B1–B3. Merge/unmerge, group/ungroup, freeze/unfreeze

**Status: Not implemented.** There are no model fields, messages, menu items
or writer support for any of the three.

| Metadata | Read into model | Rendered | Preserved on untouched save |
|---|---|---|---|
| Merges | No | No (and data is duplicated, A3) | Yes [PROBE] |
| Outline levels / collapsed | No | No; collapsed rows still shown | Yes [PROBE] |
| Frozen panes (`views`) | No | No. Only the 2-row `<thead>` and gutter are sticky (`styles.ts:216,284`) | Yes [PROBE] |

---

## Additional findings

These are outside the requested list but fall under the data-integrity
constraints. Severity is the impact on user files.

| # | Finding | Severity | Evidence |
|---|---|---|---|
| F1 | **"Patch-based save" is a full re-serialisation.** `writeExcel` loads the whole workbook into ExcelJS, sets the dirty cells, then writes a **new** package from ExcelJS's model (`fileWriter.ts:183-239`). Anything ExcelJS doesn't model is dropped on every save. | **Critical** | [SRC], [PROBE] |
| F2 | **.xlsm macros destroyed.** After a save, `xl/vbaProject.bin` is gone and the content type changes from `macroEnabled` to standard. Excel will likely refuse the file as `.xlsm`. | **Critical** | [PROBE] |
| F3 | **Unknown package parts dropped**, e.g. `customXml`. | High | [PROBE] |
| F4 | **Charts are probably dropped.** ExcelJS 4.4.0 has no chart xform (`lib/xlsx/xform/` has no chart handling), yet the README claims charts survive. Pivot tables, slicers, sparklines, threaded comments and form controls are expected to be dropped as well. | **Critical** | [INFER]: verify with Excel-authored fixtures (backlog **INT-01**) |
| F5 | **Structural edits break formulas.** References are not adjusted by row/column insert or delete (A6). The same goes for defined names, conditional-formatting and data-validation ranges, and `autoFilter` [INFER]. | **Critical** | [PROBE] |
| F6 | **Fixed in Phase 1 (INT-08).** **Row gutter numbers are off by one.** The gutter shows `originalRow + 1` (`render.ts:124`) while the sheet row is `originalRow + 2`, and the formula bar uses `+ 2` (`ExcelPanel.ts:226`). | Medium | [SRC] |
| F7 | `npm test` fails on Node < 21: the quoted glob `"out/test/*.test.js"` is not expanded. BUILD.md says Node 16+. Tests pass (159/159) when the shell expands the glob. | Medium | Verified on Node 18.20.8 |
| F8 | The docs disagree on the test count (README 153, BUILD 151; the actual count is 159). | Low | [SRC] |
| F9 | No horizontal virtualisation: every column of every windowed row is rendered and sent (`render.ts:129`, `ExcelPanel.ts:181-189`). Wide sheets are a performance risk. | Medium | [SRC] |
| F10 | Number formats are ignored: `0.15` formatted as `15%` shows `0.15`, and currency, thousands separators and custom formats are lost in display only. | Medium (UX) | [SRC] `model.ts:177-192` |
| F11 | Header cells that hold dates are rendered with `String(Date)` (`"Mon Jan 01 2024 …"`), and header styles are not read. | Low | [SRC] `fileParser.ts:164-169` |
| F12 | Rich text is flattened to plain text for display. Formatting is lost only if the cell is edited. | Low | [SRC] `fileParser.ts:81-83` |
| F13 | Loading reads the whole workbook into memory, and every save re-reads the source file from disk. | Medium (perf) | [SRC] `fileParser.ts:152`, `fileWriter.ts:199` |
| F14 | **Fixed in 1.1.0 (found 2026-12-23 from a user report).** **CSV/TSV that aren't UTF-8 are corrupted.** `parseCsv` decodes with `raw.toString("utf-8")` and `writeCsv` writes UTF-8, so Shift JIS, Windows 125x or BOM-less UTF-16 text shows as `�` and a save writes the `�` over the original bytes. | **Critical** | [SRC] upstream `fileParser.ts`, `fileWriter.ts`; regression tests in `encoding.test.ts` |
| F17 | **Fixed in 1.1.1 (review 2026-12-23).** Committing a cell's editor text untouched re-typed it: `formatCellEdit("1.10")` is `1.10`, which `coerceInput` reads as 1.1, so a double-click and click-away turned text `1.10` into a number, `true` into TRUE, ` 12` into 12 and stripped a leading `'`. Saved CSV text changed with it. | High | [SRC] `ExcelPanel._sendEditValue`; `editText` in `model.ts`; tests in `grid`, `integration` |
| F18 | **Fixed in 1.1.1 (review 2026-12-23).** A CSV mixing line endings lost rows: Papa picks one kind of break, so in `a,b\r\n1,2\n3,4\r\n` the LF line merged into the cell `"2\n3"`, and saving wrote that. CR-only files saved as LF, and LF inside quoted cells could make a CRLF file save as LF. | High | [SRC] `splitCsvRecords`, `detectCsvDialect`; tests in `roundtrip` |
| F19 | **Fixed in 1.1.1 (review 2026-12-23).** `writeCsv` rewrote every line: quotes it didn't need (`"a","b"`) were dropped on any save, and `fieldCounts` lost deleted rows' counts, so deleting short or blank lines and undoing saved them padded (`1,,`). Unchanged lines now come from `CsvDialect.rawRows`. | Medium | [SRC] `parseCsv`, `writeCsv`; tests in `roundtrip`, `integration` |
| F20 | **Fixed in 1.1.1 (review 2026-12-23).** An XLSX edit undone left the cell dirty, and saving wrote the model value back: rich text became plain, an error value became text, a shared-formula master lost its share. `writeExcel` now skips a cell that already holds its value, except on a spliced sheet. | Medium | [SRC] `fileWriter.ts` dirty-cell loop; test in `integration` |
| F16 | **Fixed in 1.1.1 (review 2026-12-23).** Latent until F15 was fixed: a document restored from a backup reported no unsaved changes, so the watcher reloaded over it on any change on disk, *Reopen with Encoding* and *Rename file* skipped their warnings, and its `mtimeMs` was the backup's, so the first save warned of a change on disk. | High | [SRC] `ExcelDocument.create`; test in `encoding.test.ts` |
| F15 | **Fixed in 1.1.0 (found 2026-12-23).** **Hot-exit backups always fail.** VS Code's backup destination is `<storage>/<hash><n>` with no extension (verified in the installed VS Code's `extHostCustomEditors`), but `backup` saved through `writeFile`, which picks the format by extension, so it threw "Unsupported save format". Tests passed because they chose a `.xlsx` path. | High | [SRC] upstream `ExcelDocument.backup`; test in `encoding.test.ts` |

## Where data-integrity constraints are enforced today

| Constraint | Enforced? | Where |
|---|---|---|
| Write only changed cells | Partly: only dirty cells are mutated, but the package is still regenerated (F1) | `fileWriter.ts:209-233` |
| Preserve untouched sheets | Yes [TEST] | `roundtrip.test.ts:34` |
| Preserve formulas | Simple formulas yes; shared, copied and structurally-shifted ones no | A6 |
| Preserve styles, widths, merges, freeze | Yes when ExcelJS models them [TEST]/[PROBE] | `roundtrip.test.ts:151` |
| Preserve charts, images, VBA, unknown parts | Images: ExcelJS supports them; **VBA and unknown parts no** [PROBE]; charts unlikely | F2–F4 |
| CSV byte shape | Delimiter, EOL (CR too; a mixed file saves with its commonest), BOM, blank lines, first line (INT-02), encoding (1.1.0), and the exact text of unchanged lines (F19) yes [TEST] | A7, `roundtrip.test.ts` |
| Undo/redo consistency | Patch-based and tested | `ExcelDocument.ts:306-350` |
| External-change protection | Yes [TEST] | `ExcelDocument.ts:359-378` |
| Untrusted content in webview | Hex-validated colours, CSP with nonce [TEST] | `model.ts:82-89`, `webview/index.ts` |

## Probe method

The probes were TypeScript scripts bundled with the repo's own esbuild and run
outside the repository (in a scratchpad). They used the project's
`parseFile`/`writeFile` and the locked ExcelJS 4.4.0. Workbooks were generated
with ExcelJS, and the `.xlsm` case was assembled with JSZip. **Excel-authored
fixtures were not available.** Every [INFER] item, and every "preserved"
claim for features ExcelJS generated itself, should be re-verified against
real Excel and Google Sheets exports (**INT-01**).
