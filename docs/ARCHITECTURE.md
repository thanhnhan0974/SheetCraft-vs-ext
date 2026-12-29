# Architecture

This describes the architecture **as found in the source** at upstream v2.1.3
(`af77b55`). Proposed changes are in [TECHNICAL_DESIGN.md](TECHNICAL_DESIGN.md).

## Runtime layout

Two bundles are built by esbuild (`package.json` scripts) and type-checked
separately:

| Bundle | Entry | Runtime | tsconfig |
|---|---|---|---|
| `dist/extension.js` | `src/extension.ts` | Node, extension host | `tsconfig.json` (excludes the client) |
| `dist/webview.js` | `src/webview/client/main.ts` | Browser, webview (IIFE, ES2020) | `src/webview/client/tsconfig.json` (DOM lib; also includes `model.ts`, `grid.ts`) |

Runtime dependencies: `exceljs` ^4.4.0 (locked 4.4.0) and `papaparse` ^5.5.3.
Activation is contribution-driven (`activationEvents: []`). The custom editor
`sheetcraft.viewer` is the **default** editor for `*.xlsx`, `*.xlsm`, `*.csv`
and `*.tsv`.

## Modules

```mermaid
graph TD
  ext[extension.ts<br/>provider + commands] --> doc[ExcelDocument.ts<br/>CustomDocument, undo, save, backup, watcher]
  ext --> panel[ExcelPanel.ts<br/>one webview per document, view state, message router]
  panel --> doc
  panel --> grid[grid.ts<br/>filter, sort, aggregates — pure]
  panel --> search[search.ts<br/>find/replace — pure]
  panel --> model[model.ts<br/>CellValue, display, coercion, colours — pure]
  panel --> shell[webview/index.ts + template.ts + styles.ts<br/>HTML shell, CSP, CSS]
  doc --> parser[fileParser.ts<br/>ExcelJS / Papa → TableModel]
  doc --> writer[fileWriter.ts<br/>DirtyState → ExcelJS / CSV]
  doc --> struct[structural.ts<br/>insert/delete/move rows+cols, key shifting — pure]
  doc --> refs[references.ts<br/>A1 reference shift/translate — pure]
  panel --> refs
  panel --> fill[fill.ts<br/>fill series — pure]
  panel --> cf[conditionalFormat.ts<br/>rule display + shift — pure]
  panel --> cliphtml[clipboardHtml.ts<br/>HTML flavour of a copy — pure]
  parser --> val[validation.ts<br/>list dropdown rules — pure]
  parser --> enc[encoding.ts<br/>CSV text encodings — pure]
  model --> numfmt[numberFormat.ts<br/>Excel number formats — pure]
  writer --> struct
  parser --> model
  writer --> model
  grid --> model
  search --> model
  client[webview/client/*<br/>main, state, render, selection,<br/>filterPopup, contextMenu, findPanel, protocol] -. postMessage .-> panel
  client --> model
  client -. types .-> grid
```

| Module | Responsibility | Notes |
|---|---|---|
| `extension.ts` | Registers the `CustomEditorProvider` and commands `openViewer`, `reopenWithEncoding`, `saveChanges`, `saveAs`; keeps open documents by URI for commands; stores a picked CSV encoding per file in `workspaceState` and reports guessed or lossy encodings after open | `retainContextWhenHidden: false`, `supportsMultipleEditorsPerDocument: false` |
| `ExcelDocument.ts` | Owns `TableModel`, `DirtyState` and the structural log; applies `DocumentEdit`s; save, saveAs, backup, revert; file watcher with external-change prompt | Edits are before/after patches, not snapshots |
| `ExcelPanel.ts` | View state (sort, filters, selection, auto-save); serves row windows; handles every webview message; builds `DocumentEdit`s; clipboard | View row → original row via `getProcessedRows().originalIndices` |
| `fileParser.ts` | XLSX/XLSM through ExcelJS; CSV/TSV decoded by `encoding.ts`, split into records at CRLF, LF or CR outside quotes (`splitCsvRecords`; Papa alone reads one kind of break), then parsed by Papa with delimiter and dialect sniffing (the dialect keeps the encoding, and in `rawRows` the text of lines the writer wouldn't reproduce). Reads values, styles (incl. number format, wrap, borders, notes) and layout (incl. widths, heights) | **Row 1 is data (D-06): model row `i` = sheet row `i+1`**. `TableModel.sheetOrder` lists the shown sheets once any is added, deleted or moved |
| `fileWriter.ts` | `writeExcel` reloads the source in ExcelJS, replays the structural log, sets dirty cells (skipping one that already holds its value, unless its sheet was spliced) and styles, removes, renames, adds and orders sheets, and writes a new file; `writeCsv` regenerates the whole text with the original dialect, writing an unchanged row's original line from `rawRows`, and encodes it in the file's encoding; it refuses a lossy read | See [Save pipeline](#save-pipeline) |
| `structural.ts` | Pure row/column insert, delete and move on the model, plus style, layout and dirty-key shifting and undo restore | Formula references are rewritten by `ExcelDocument` with `references.ts` |
| `references.ts` | Finds A1 references in formula text and shifts them (insert/delete), translates them (copy/fill), renames or breaks them (sheet rename/delete) | Leaves strings and structured references alone |
| `numberFormat.ts` | Renders Excel number-format codes (number, percent, currency, scientific, dates, times); fractions fall back to the raw number | Used by `formatCellDisplay` |
| `readXlsx.ts` | Loads `.xlsx` for parser and writer, first renaming comment, VML and table parts that sit where ExcelJS won't look, wrapping plain notes in a run and dropping unreadable document dates | In memory only; uses jszip |
| `webview/client/drag.ts` | Header drag: selects a range, or moves the selected block (`structural` with `moveRows`/`moveCols`, `at`, `count`, `to`; the host answers `selectLines`) | |
| `calc.ts` | Computes formulas with fast-formula-parser for those with no cached result or reading a changed cell, in dependency order; results live in `computedResults` (read through `resultOf`) | Display only. Adds MAX, MIN, COUNTA, COUNTIFS, SUMIFS, MATCH, TEXTJOIN; unresolvable ones keep the cached result or show `#NAME?`, `#REF!`, `#ERROR!` |
| `images.ts` | Reads a sheet's embedded PNG/JPEG/GIF with their anchors, as data URLs | Anchors follow moved, inserted and deleted rows/columns; undo restores them; `writeExcel` writes the model's positions |
| `tempImages.ts` | Temporary copies for View Image: removed when the tab closes, on deactivate, and (if a day old) on the next start | |
| `fill.ts` | Fill series: two or more numbers continue their step, anything else repeats | Used by the fill handle, Ctrl+D, Ctrl+R |
| `encoding.ts` | Decodes CSV/TSV bytes (BOM, valid UTF-8, then `files.encoding`, Japanese by kana, Windows 1252) with `TextDecoder` (Windows 1258 then NFC-composed), and encodes them back through a table inverted from the decoder, splitting letter-plus-marks clusters the table lacks | No dependency. Unencodable characters throw rather than vanish. Characters a legacy encoding lists twice are written at the code WHATWG and Windows use, so a file using the other copy (NEC row 13 in Shift JIS, for example) changes those bytes, not the text |
| `validation.ts` | Collapses ExcelJS's per-cell list rules into column runs; resolves a list's items (`"a,b"` or a range) | Read-only: rules are neither edited nor shifted |
| `clipboardHtml.ts` | Builds the `text/html` table of a copy: merges as colspan/rowspan, fonts, colours, alignment, wrap, borders, sizes | The host API writes text only, so the panel posts `clipboardWrite` and the webview writes text + HTML with `navigator.clipboard.write`; skipped above 100,000 cells. The webview keeps the last copy and fills it in on any later `copy` event, which is also the fallback when the async write is refused |
| `conditionalFormat.ts` | Display style of conditional-format rules (cellIs with constants, text rules, colour scales); shifts rule ranges and formulas on insert/delete | Rules live in `SheetLayout.conditionalFormats` in ExcelJS's shape; expression/top-10/data bars/icon sets are kept but not drawn |
| `grid.ts` | Pure filtering (values, condition, colour), stable type-aware sort, aggregates | Shared by host and tests |
| `model.ts` | `CellValue` union, `formatCellDisplay` / `formatCellEdit`, `coerceInput`, colour sanitising | Single source of truth for display text |
| `search.ts` | Find and replace on `formatCellEdit` text | Formulas match on their expression |
| `webview/client/*` | Virtualised table rendering, selection, keyboard, editor overlay, formula bar, filter popup, context menus, find panel | Cell values arrive as **display strings only**; pictures arrive as data URLs |

## Data model

```ts
TableModel {
  headers, rows, styles, sheetName   // aliases of the active sheet
  sheetIndex, sheets: SheetModel[], filePath, mtimeMs, csvDialect?
}
SheetModel { name, originalName, headers: string[], rows: CellValue[][], styles: Map<"r,c", CellStyle> }
CellValue  = string | number | boolean | Date | null | {formula, result?} | {text, hyperlink}
CellStyle  = { bold?, italic?, underline?, bgColor?, fontColor?, align? }
DirtyState = { cells: Set<"sheet:r,c">, styles: Set<"sheet:r,c">, sheetNames: boolean }
StructuralOp = { sheetIndex, kind: insert|delete Rows|Cols, at, count, removed* }
```

The model does **not** carry merges, column widths, row heights, hidden
state, outline levels, frozen panes, number formats, autoFilter, rich text or
cell comments. Coordinates are 0-based with the header row excluded, so
sheet cell `(r, c)` = model `(r-2, c-1)`.

## Open → render → edit → save

```mermaid
sequenceDiagram
  participant VS as VS Code
  participant Doc as ExcelDocument
  participant P as ExcelPanel
  participant W as Webview client
  VS->>Doc: openCustomDocument(uri, backupId?)
  Doc->>Doc: parseFile(backup ?? path, {picked encoding, files.encoding}) → TableModel
  VS->>P: resolveCustomEditor → new ExcelPanel
  P->>W: HTML shell (CSP + nonce)
  W->>P: ready
  P->>W: init {headers, totalRows, sheets, sort, filters…}
  W->>P: requestWindow {start, count}
  P->>W: window {rows: string[][], styles, originalIndices, rowVersion} (≤400 rows)
  W->>P: requestEditValue → editValue (formatCellEdit)
  W->>P: edit {row(view), col, value}
  P->>Doc: pushEdit(DocumentEdit) — coerceInput, before/after
  Doc->>VS: onDidChangeCustomDocument (undo/redo closures)
  Doc->>P: onDidChangeContent → rowVersion++ → init + window
  VS->>Doc: saveCustomDocument
  Doc->>Doc: mtime check → writeFile(target, model, dirty, patchSource, structuralLog)
```

### Webview protocol

The host receives `ready`, `requestWindow`, `selection`, `requestEditValue`,
`edit`, `sort`, `filter`, `requestFilterOptions`, `style`, `find`, `replace`,
`structural`, `switchSheet`, `renameFile`, `renameSheet`, `openImage`, `reopenWithEncoding`, `clipboard`
(`copy|cut|paste|clear`), `undo`, `redo`, `save`, `autoSaveToggle` and
`error`.

The webview receives `init`, `window`, `aggregates`, `filterOptions`,
`editValue`, `activeCell`, `findResults`, `imageData` (each picture once; `init`
places them) and `replaceDone`. Types are in
`src/webview/client/protocol.ts`; host payloads are typed `any` at
`ExcelPanel.ts:29-32`.

Rows travel in **view coordinates**. Sort and filter are computed in the host
(`grid.getProcessedRows`) and cached per `rowVersion`. Stale windows are
dropped by `rowVersion` (`main.ts:134-144`).

### Rendering and virtualisation

- A `<table>` with a sticky two-row `<thead>`: column letters, then the
  header row with sort and filter icons. The row-number gutter is also sticky.
- Vertical virtualisation: spacer rows above and below a window of visible
  rows plus 12 overscan rows, at a **uniform** row height
  (`render.ts:24,106-171,235-272`).
- No horizontal virtualisation: every column is rendered.
- Selection is client-side state (`state.ranges`, anchor, cursor). It is
  repainted by toggling classes and posted to the host for aggregates and the
  formula bar.
- Theme: VS Code CSS variables, with a persisted light/dark override.

### Save pipeline

```mermaid
flowchart LR
  A[save / saveAs / backup] --> B{ext}
  B -- xlsx/xlsm --> C{source is xlsx/xlsm and exists?}
  C -- yes --> D[ExcelJS readFile source] --> E[replay structuralLog via spliceRows/spliceColumns] --> F[set dirty cell values] --> G[apply dirty styles] --> R[remove deleted sheets] --> H[rename sheets] --> N[add new sheets, set tab order] --> I[ExcelJS writeFile target]
  C -- no --> J[buildWorkbookFromModel: new workbook, bold header, auto widths] --> I
  B -- csv/tsv --> K[regenerate full text: unchanged rows as read, edited rows with original delimiter/EOL/BOM]
```

Important properties, verified in [FEATURE_AUDIT.md](FEATURE_AUDIT.md):

- **The XLSX output is a fresh package generated by ExcelJS**, not a byte
  patch of the source zip. Parts ExcelJS doesn't model (VBA, custom XML, and
  probably charts and pivots) are lost.
- The patch source is the original file, or the hot-exit backup after a
  restore (`ExcelDocument._patchSource`).
- Backups go to VS Code's destination plus the file's extension, since the
  writer and parser pick the format by extension and VS Code gives none
  (`<storage>/<hash><n>`). The provider stores each backup's CSV encoding in
  `workspaceState` (`backupEncoding:<id>`) for the restore, and drops it
  when VS Code deletes the backup. A restored document counts as unsaved
  (`_restored`) and measures changes on disk from the file as found then.
- After an in-place save, dirty state and the structural log are cleared and
  `mtimeMs` is refreshed. The watcher ignores events for 1.5 s after the
  document's own writes.
- Backups use the same `saveAs` path to a VS Code-provided location.

### Undo and redo

`DocumentEdit = {cells, styles, sheetNames, structural}`. `pushEdit` applies
the edit once and hands VS Code `undo`/`redo` closures. Redo runs structural
ops first; undo applies the patches and then inverted structural ops in
reverse. Deletes capture their removed content for undo. Re-applied cells are
marked dirty, so undoing back to the original state still leaves the document
"dirty".

## Tests

`node:test` with esbuild bundles. `vscode` is aliased to
`src/test/vscodeStub.ts`, and `fakePanel.ts` simulates a webview. There are
322 tests across `activation`, `calc`, `clipboardHtml`, `conditionalFormat`, `encoding`, `fill`, `grid`, `integration`, `integrity`, `layout`,
`move`, `numberFormat`, `paste`, `readXlsx`, `references`, `roundtrip`, `structural`, `tempImages`, `validation` and `webviewCsp`. There is **no** real-VS-Code or browser test of
the webview client (rendering, keyboard, mouse).

## Dependency notes

- fast-formula-parser 1.0.19 (MIT), bundled. Its SUM and similar skip error
  values, so `calc.ts` passes the error on itself.
- ExcelJS 4.4.0 is used for both reading and writing. Known gaps confirmed
  here: no VBA, no unknown-part passthrough, no chart xform, shared formulas
  exposed as the master address in `value`, and merged covered cells proxying
  to the master.
- `jszip` is already installed as a transitive dependency of ExcelJS (not a
  direct dependency).
