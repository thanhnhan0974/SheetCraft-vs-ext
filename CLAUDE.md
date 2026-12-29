# CLAUDE.md

Instructions for Claude Code sessions in this repository.

## Project

**SheetCraft** (`NoTeNo.sheetcraft`, version 1.2.3), based on
Excel Lite 2.1.3 (Apache-2.0, see `NOTICE`). It is a VS Code custom editor for
`.xlsx`, `.xlsm`, `.csv` and `.tsv`, evolving toward a fuller spreadsheet
editor with Google Sheets as the UX reference. Scope and boundaries:
[docs/PROJECT_OVERVIEW.md](docs/PROJECT_OVERVIEW.md).

**Current phase: Phase 1 (integrity hardening), approved 2026-12-15.**
INT-02/03/06/07/08 are done; INT-04, INT-05 (formula part) and INT-09 wait on
decisions D-12, D-07 and D-11. Do not start later phases, add dependencies or
change versions without explicit approval
([docs/ROADMAP.md](docs/ROADMAP.md)).

## Stack

TypeScript (strict) · VS Code API `^1.75.0` (`CustomEditorProvider`) ·
ExcelJS 4.4.0 (XLSX read and write) · PapaParse (CSV) · esbuild (two bundles)
· `node:test` with a `vscode` stub · ESLint.

## Architecture in one paragraph

`extension.ts` registers the provider. `ExcelDocument` owns the parsed
`TableModel`, dirty sets, patch-based undo, save, backup and the watcher.
`ExcelPanel` drives one webview: view state, row windows of display strings
only, and message handling. The pure modules (`model`, `grid`, `search`,
`structural`, `calc`) are shared with tests and the client. `fileParser` and
`fileWriter` do I/O. The client in `src/webview/client/` renders a vertically
virtualised table. Full detail: [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md).

## Facts that are easy to get wrong

- IDs are `sheetcraft.viewer` and `sheetcraft.*` (D-01). Upstream files
  changed by the fork start with a one-line change notice; keep it, and add
  it to any other upstream file you change (Apache-2.0 §4(b), `NOTICE`).

- **Sheet row 1 is ordinary data** (D-06, decided 2026-12-15): model row `i`
  = sheet row `i + 1` (`sheetRowNumber`). There is no `headers` array; the
  grid labels columns by letter only, like Google Sheets.
- Layout lives in `SheetModel.layout` (`SheetLayout`): merges, frozen
  rows/cols, row/col outline levels, hidden rows/cols, the filter range, and
  column widths / row heights in px (`colWidths`, `rowHeights`).
  Layout edits are undoable `LayoutPatch`es; structural ops shift the layout
  and keep `layoutBefore` for exact undo. Column filters only act inside
  `layout.filter`, which the toolbar creates.
- Covered cells of a merge read as `null` and are never written.
- ExcelJS writes no `<row>` for a row without cells or height: an outline
  level or hidden flag on a blank row is lost unless a cell is touched
  (`applyLayout` does this).
- **XLSX saves are not byte patches.** `writeExcel` re-serialises the whole
  package through ExcelJS, which drops VBA, unknown parts and probably charts.
  Don't repeat the README's "survives byte for byte" claim.
- Always load `.xlsx` through `readXlsx`: ExcelJS finds comments and tables
  only by Excel's own relative paths and reads plain `<t>` notes as empty
  (openpyxl files), so they are normalised in memory first.
- ExcelJS merged covered cells proxy to the master: reads duplicate the value,
  and writes overwrite the master.
- ExcelJS shared-formula clones expose the master's **address** in
  `value.sharedFormula`; the translated text is `cell.formula`.
- Structural ops rewrite formula references on every sheet (REF-01,
  `references.ts`) and keep `formulasBefore` for exact undo. They do **not**
  rewrite defined names, validation ranges or charts (conditional formats do move).
- `moveRows`/`moveCols` are a permutation (`moveSpans`): a range that can't
  stay together behaves as cut then insert, and dropdown lists move too.
  ExcelJS has no move, so `moveOnWorksheet` re-places cell models. Unmerging
  must restore covered cells' styles (`unmergeAll`), or borders are lost.
- Sheets are never removed from `model.sheets`: delete/add/move change
  `model.sheetOrder`, so sheet indices in history and dirty keys stay valid.
  `originalName` is the name on disk ("" when the file lacks the sheet) and
  is refreshed after each in-place save.
- Tab colour and sheet visibility live in `SheetLayout` (`tabColor`,
  `visibility`), so they undo as layout patches. Hidden sheets stay in
  `sheetOrder` but get no tab, are skipped by find and move, and can't be
  active; a theme tab colour reads as null and saving leaves it alone.
- ExcelJS shares one style object between cells read with the same style
  index: `applyCellStyle` copies it first, or formatting one cell formats all.
- `CellStyle.fontName`/`fontSize` hold only what differs from
  `TableModel.defaultFont`, which is guessed from the commonest cell font
  (ExcelJS doesn't expose styles.xml's default). Bigger fonts grow the row on
  screen only; nothing is saved for that.
- A cell note lives in `CellStyle.note`, so it shifts, undoes and copies with
  the format; "clear formatting" keeps it.
- Copy inside the editor keeps formulas and styles (CLIP-01) when the system
  clipboard still holds our text; Ctrl+Shift+V pastes values only. For other
  apps, the webview adds a `text/html` table (`clipboardHtml.ts`) so Sheets
  and Excel get merges and formats; formulas leave as display values.
- Conditional formats live in `SheetLayout.conditionalFormats` in ExcelJS's
  own shape (so undrawn kinds still save); they shift with structural ops and
  only colour the row window, never the cell's own style. List validations
  (`SheetModel.validations`) are read-only and are not shifted.
- Unwrapped text overflows into empty neighbours (the client measures it);
  `CellStyle.clip` is editor-only and never written, since .xlsx has no clip.
- CSV/TSV keep their own encoding (`CsvDialect.encoding`, absent = UTF-8):
  `encoding.ts` decodes with `TextDecoder` and encodes through a table built
  from the decoder. A lossy read (bytes invalid in the encoding) refuses to
  save, and an unencodable character fails the save. A picked encoding is
  stored per file in `workspaceState` (`encoding:<uri>`).
- CSV records split at CRLF, LF or CR outside quotes (`splitCsvRecords`),
  since Papa reads only one kind; a mixed file saves with the commonest.
  Lines the writer wouldn't reproduce live in `CsvDialect.rawRows`, keyed by
  the writer's text for the padded row, so unchanged rows save as read even
  after moves and delete-undo.
- The cell editor opens with `editText`: text that typing would retype gets
  a leading `'`. Find still matches `formatCellEdit`.
- `writeExcel` skips a dirty cell that already holds its value (not on a
  spliced sheet), so an undone edit keeps rich text, errors, shared formulas.
- VS Code's backup destination has no extension (`<storage>/<hash><n>`):
  `backup` appends the file's own, since reading and writing pick the format
  by extension. Tests must use such a path, not a made-up `.xlsx` one.
  A document restored from a backup is unsaved (`_restored`) although no
  edit is logged.
- `workbench.action.files.revert` acts on the active editor, not on a given
  URI: bring the document's editor forward and check before running it.
- Windows 1258 text is NFC-composed on read; `encodeText` splits clusters
  (a letter with its marks) back into what the table holds.
- `calc.ts` computes results for display only (D-04): formulas with no cached
  result or reading a changed cell. They live in `computedResults`
  (`resultOf`), never in the model or the file. fast-formula-parser lacks some
  functions (added in `extraFunctions`) and its SUM skips error values.

The evidence for each is in [docs/FEATURE_AUDIT.md](docs/FEATURE_AUDIT.md).

## Engineering constraints (non-negotiable)

This extension edits real user files. Data integrity comes first.

1. Never rebuild a workbook unnecessarily; preserve untouched data and
   metadata.
2. Never turn formulas into static values, except through an explicit
   "paste values".
3. Preserve styles, dimensions, merges, frozen panes, outline, charts,
   images, VBA and unknown parts.
4. Keep `.xlsm` macro-enabled; keep the CSV/TSV byte shape (delimiter, EOL,
   BOM, blank lines, header line).
5. Respect virtualisation: the webview never holds the whole sheet, and only
   display strings (and picture data URLs) cross the bridge.
6. Every edit is one undo step, and undo/redo matches the saved output.
7. Keep TSV clipboard interop with Excel and Google Sheets.
8. Untrusted workbook content is escaped or validated before it reaches HTML;
   the CSP stays nonce-locked.

## Conventions

- Keep pure logic in `vscode`-free modules so it can be unit tested.
- Host-side payloads are validated (`Number(...)`, whitelists); keep that.
- Comments explain *why*. Existing code style: no semicolons, double quotes,
  2-space indent.
- Webview CSS goes in `src/webview/styles.ts`; markup in `template.ts`.
- Modified upstream files need a change notice when the fork is branded
  (Apache-2.0 §4(b)).

## Validation before declaring work done

```bash
npm ci
npm run typecheck
npm run lint
npm run pretest && node --test out/test/*.test.js   # `npm test` needs Node ≥ 21 (F7)
```

Plus the round-trip expectations in
[docs/TEST_STRATEGY.md](docs/TEST_STRATEGY.md). Report failures with their
output; never weaken a test to pass.

## Rules for future sessions

- Read [AGENTS.md](AGENTS.md) and the relevant docs before changing anything.
- Work from [docs/BACKLOG.md](docs/BACKLOG.md) task IDs; one task per change.
- Don't act on **Proposed** or **Unresolved** items in
  [docs/DECISIONS.md](docs/DECISIONS.md) without user approval.
- When code behaviour contradicts the docs, verify against the source, fix
  the docs, and tell the user.
- Mark claims as verified fact, inference or proposal.
- Don't publish, package for release, or push without explicit instruction.
  Don't run destructive git operations.
- Put probe scripts and scratch files outside the repo.

## Documents

[docs/README.md](docs/README.md) is the index: overview, architecture,
audit, requirements, design, roadmap, backlog, test strategy, decisions.
