# Technical Design (proposed direction)

Status: **Proposal.** Nothing here is approved; see
[DECISIONS.md](DECISIONS.md). Where the evidence is incomplete, the design
names a spike instead of fixing details.

## 1. Guiding approach

1. **Integrity first.** Fix or guard every confirmed data-loss path (Phase 1)
   before adding features that write more metadata.
2. **Model the sheet as it is.** Stop removing row 1 from the data. Model
   rows map 1:1 to sheet rows.
3. **Read-only rendering before writing.** Render merges, dimensions, freeze
   and outline from the file first; add authoring afterwards.
4. **Surgical saves.** Move from "ExcelJS re-serialises the whole package" to
   "patch only the parts that changed" (spike **SAVE-01**).

## 2. Save engine

### Problem

`writeExcel` regenerates the package from ExcelJS's model
([FEATURE_AUDIT.md](FEATURE_AUDIT.md) F1). This drops VBA and unknown parts
(confirmed) and probably charts and pivots.

### Options

| Option | Description | Pros | Cons |
|---|---|---|---|
| **A. OOXML part patcher (recommended for spike)** | Open the source zip; for each touched sheet, edit `xl/worksheets/sheetN.xml` (cells, `<cols>`, `<row ht>`, `<mergeCells>`, `<sheetViews>`, outline attributes), plus `sharedStrings.xml`/`styles.xml` when needed and `workbook.xml` for renames. Copy every other part byte for byte | True preservation; smaller diffs; xlsm safe | Must own the XML editing of sheet, shared-strings and styles parts; more code; needs a careful XML approach (streaming or DOM) |
| B. Keep ExcelJS, re-inject lost parts | After the ExcelJS write, copy back missing parts (`vbaProject.bin`, `customXml`, charts and drawings) and fix content types and rels | Less new code | Fragile: ExcelJS renumbers rIds and drawings, and chart anchors are lost from drawings. Partial fix at best |
| C. Guard only | Detect unsupported parts and refuse in-place save (offer Save As / read-only) | Very small; immediate safety | Not a solution for users with such files |

**Proposal:** ship **C** in Phase 1 (INT-04) and run spike **SAVE-01** on
**A**, using `jszip`. `jszip` is already installed transitively through
ExcelJS, but adopting it **directly** means adding a dependency, which needs
approval (D-03). ExcelJS stays the **reader**. The writer moves to A once the
spike shows that the needed operations (cell values, inline/shared strings,
styles, cols, rows, merges, views, outline) can be patched reliably.

### Compatibility rules for the patcher

- Never re-order or re-number untouched parts or relationships.
- Keep `[Content_Types].xml` unchanged unless a part is added.
- After formula edits, set `<calcPr fullCalcOnLoad="1"/>` and remove
  `xl/calcChain.xml` entries for edited cells (or the whole calc chain) to
  avoid Excel's repair prompt. To be verified in the spike.
- Write strings as shared strings, matching what Excel does, unless the cell
  was already inline.

## 3. Grid model changes

### 3.1 Header decoupling (FR-A7, FR-A2.1)

- `SheetModel.rows` holds **all** sheet rows starting at row 1. `headers` is
  removed. Column headings are letters; the filter's header row supplies the
  filter labels.
- Replace every `+2`/`-2` offset (`fileWriter.ts:134,137,215,223`,
  `ExcelPanel.ts:226`, `render.ts:124`) with one helper, `toSheetRow(modelRow)
  = modelRow + 1`, or use 1-based rows throughout.
- CSV: row 0 is the first line. `writeCsv` writes rows only and never
  synthesises headers.
- Compatibility: the change is internal. Upstream users see row 1 move from
  the header area into the grid; this is a deliberate behaviour change
  (D-06).

### 3.2 Sheet metadata in the model

```ts
SheetModel += {
  colWidths: Map<number, number>   // px, from <col width>
  rowHeights: Map<number, number>  // px, custom only
  hiddenRows: Set<number>; hiddenCols: Set<number>
  merges: Range[]                  // normalised, 0-based
  freeze: { rows: number; cols: number } | null
  outline: { rows: Map<number, level>; cols: Map<number, level>; collapsed… }
  filterRange: Range | null        // from autoFilter
}
```

The window payload gains the per-window merges, row heights and hidden
markers. `init` gains column widths, freeze, outline and the filter range.

### 3.3 Edits

`DocumentEdit` gains `meta: MetaPatch[]`, each with before/after values for
`colWidth | rowHeight | merge | unmerge | freeze | outline | hidden |
filterRange`. `DirtyState` gains a per-sheet `meta` flag set so the patcher
rewrites only the affected XML elements.

### 3.4 Structural edits and references

Insert/delete must shift formula references, merges, the filter range,
freeze, outline, widths and heights, defined names, and conditional-
formatting and data-validation ranges. Formula rewriting needs an A1
reference tokenizer (strings, sheet-qualified references, `$` anchors,
ranges, whole rows and columns, structured references left untouched). Until
then, **block structural edits on sheets whose workbook contains any formula,
defined name or merge that would be affected** (INT-05).

## 4. Rendering and virtualisation

- **Variable row heights:** keep a prefix-sum array of row tops (rebuilt on
  height change or filter). Map `scrollTop` to a row by binary search. Spacer
  heights come from the prefix sums. Uniform height stays the fast path when
  no custom heights exist.
- **Hidden rows:** treated as height 0 and excluded from the processed view.
- **Merges:** the master `<td>` gets `colspan`/`rowspan`; covered `<td>`s are
  skipped. For merges crossing the window top, render the master in the first
  visible row with an adjusted rowspan, or as an absolutely positioned
  overlay. Spike **GRID-04** decides which.
- **Frozen panes:** sticky `top` for the first N body rows (stacked offsets)
  and sticky `left` for the first N columns, with z-index layering for the
  corner. Spike **GRID-05** checks `position: sticky` on table rows with
  virtual spacers.
- **Horizontal virtualisation** (F9) is deferred unless the NFR-6 benchmark
  fails.
- **Selection overlay:** draw range borders and the copy marquee as absolutely
  positioned divs over the table, computed from cell rects, instead of
  per-cell classes. This scales better and gives a clean outer border.

## 5. Clipboard

- On copy, the host keeps an **internal clipboard** (`{sourceSheet, range,
  values incl. formulas, styles}`) along with the TSV text written to the
  system clipboard.
- On paste, if the system clipboard text equals the TSV last written by this
  editor, use the internal copy (formulas adjusted by offset). Otherwise
  parse TSV as today.
- Cut-paste moves (no adjustment) and clears the source in one undo step.

## 6. Formulas

- The reader uses `cell.formula` (translated) for shared-formula clones and
  keeps `shareType`/`ref` so masters stay intact when unedited.
- **Since 1.2.0** results are calculated for display by `calc.ts` with
  fast-formula-parser (MIT), approved 2026-12-28 (D-04). Other candidate
  engines must be checked for licence compatibility: HyperFormula, for
  example, is GPLv3 or commercial, which is incompatible with distributing an
  Apache-2.0 extension unless a commercial licence is bought. A small in-house
  evaluator for `&`, arithmetic and a few text functions is an alternative,
  but risks diverging from Excel.

## 7. Performance

- Keep display strings host-side, windowed (≤400 rows).
- Merges and outline in the window payload: index merges by start row for
  O(log n) lookup per window.
- Prefix sums: O(n) rebuild and O(log n) lookup; a 1M-row sheet costs about
  8 MB.
- The patcher should stream large sheet XML. Choosing between a DOM parse
  and streaming is part of SAVE-01.

## 8. Risks

| Risk | Impact | Mitigation |
|---|---|---|
| Patcher bugs corrupt files | Critical | Fixture corpus, XML-level diff assertions, open-in-LibreOffice check in CI (D-10), feature flag with fallback |
| ExcelJS reader quirks (merges, shared formulas) | High | Read raw sheet XML for metadata ExcelJS mangles |
| Sticky positioning with virtual spacers | Medium | GRID-05 spike before committing |
| Keybinding conflicts with VS Code (`Alt+Shift+→` is "Expand Selection") | Medium | Webview keydown handling; document the choice (D-08) |
| Header decoupling changes long-standing behaviour | Medium | Release note; a setting to keep "row 1 as header" view if asked (D-06) |
| Display calculation differs from Excel, or an unsupported formula keeps a stale result | Medium | Never write computed results; `fullCalcOnLoad` |
| Renaming the extension or viewType breaks users' editor associations | Medium | Decide once (D-01) before the first publish |
