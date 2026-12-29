# Test Strategy

## 1. Current state

- Runner: `node:test`. `npm run pretest` bundles `src/test/*.test.ts` with
  esbuild and aliases `vscode` to `src/test/vscodeStub.ts`. `fakePanel.ts`
  plays the webview.
- 315 tests (159 at the fork point, plus Phase 1 regressions, `layout`, and the
  Sheets-feature batches: `numberFormat`, `references`, `fill`, `validation`,
  `conditionalFormat`, `encoding`, `calc`, `tempImages` and integration round
  trips), all passing on 2026-12-29 (run as `node --test
  out/test/*.test.js` on Node 18; `npm test` itself needs Node ≥ 21 because of
  the quoted glob, finding F7).
- Coverage: pure logic (`grid`, `model`, `search`, `structural`), host/panel
  end-to-end through the fake panel, XLSX/CSV round trips with
  ExcelJS-generated files, CSP, and manifest/activation.
- **Gaps:** no Excel-authored fixtures; no webview DOM tests (rendering,
  keyboard, mouse, selection, editor overlay); no real VS Code host tests; no
  XML-level save diff; no performance benchmarks; no `.xlsm` test.

## 2. Levels

| Level | Scope | Tooling |
|---|---|---|
| Unit | Pure modules: `model`, `grid`, `search`, `structural`, the future `formulaRefs`, the OOXML patch functions | `node:test` (existing) |
| Integration | `ExcelDocument` + `ExcelPanel` through `fakePanel`: message in → edit → model → save → re-parse | `node:test` + stub (existing) |
| Webview DOM | `render`/`selection`/`main` against a DOM: merge spans, freeze stickiness, selection overlay, marquee, editor | Proposed: Playwright on a static harness page that loads `dist/webview.js` with a mocked `acquireVsCodeApi`. Adding it needs approval (dependency) |
| End-to-end | Real VS Code: open, edit, save, hot exit, undo | Proposed: `@vscode/test-electron` (dependency, needs approval). Smoke tests only |
| Visual | Screenshots of selection, merges, freeze, outline in light and dark themes | Playwright snapshots (same approval) |
| External validation | Saved fixtures open cleanly | Headless LibreOffice `--convert-to` in CI (D-10) + manual Excel sign-off per release |

## 3. Fixture corpus (INT-01)

Store fixtures in `src/test/fixtures/` with a `manifest.json` that lists, for
each file, its origin (Excel version, Google Sheets export, LibreOffice) and
its contents. At minimum:

charts · pivot table · `.xlsm` with VBA · merges (horizontal, vertical,
block, in row 1, across a freeze line) · shared formulas · array and
dynamic-array formulas · `&` and text formulas · cross-sheet references ·
defined names · CF · DV · comments and notes · images · outline (collapsed and
expanded) · frozen rows/cols/both · autoFilter not in row 1 · hidden
rows/cols · custom widths and heights · rich text · number formats · a
100k × 30 sheet · a 2,000-column sheet · CSV variants (blank header cells,
blank first line, ragged rows, BOM/CRLF, semicolon, Shift JIS, Windows 1252,
Windows 1258, UTF-16 with BOM).

## 4. Workbook round-trip testing

For every fixture and every edit scenario:

1. **No-op save:** load, mark nothing dirty, save. Every zip entry is
   byte-identical (after Phase 3). Before Phase 3, record and assert the known
   ExcelJS losses explicitly, so that any **new** loss fails the test.
2. **Single-cell edit:** only the target sheet XML (and `sharedStrings.xml`
   if needed) changes. An XML diff contains only the intended `<c>`.
3. **Metadata edit** (width, merge, freeze, outline): only the expected
   elements change.
4. **Re-parse:** the model after reload equals the expected model.
5. **External open:** the LibreOffice conversion succeeds without errors.

Assertions compare unzipped XML, normalised only for attribute order and
whitespace, never for content.

## 5. Regression policy

- Every bug fixed gets a test named after the defect (the existing style is
  `"… (was: …)"`).
- Every [PROBE] finding in [FEATURE_AUDIT.md](FEATURE_AUDIT.md) becomes a
  failing test **before** its fix.
- Tests may not be deleted or weakened to make a change pass. The Tester
  reports that to the user instead.

## 6. Test cases by area

### Formulas

- `="a"&B2`, `=A1&" - "&B1`, `="x""y"&A1`, `=A1&"<b>&</b>"` survive edit →
  save → reload byte-exact.
- A shared-formula clone shows its translated formula; undo of a cut, a
  replace, and undo of a delete keep it translated.
- Copy `=A1*2` from B1 and paste at B5 gives `=A5*2`; `$A$1` stays; pasting
  externally gives values.
- Insert a row above a referenced range: references shift, or the operation
  is blocked (INT-05). The probe case `=A5*2` / `SUM(A3:A5)`.
- Array formula untouched by an unrelated edit.
- Error results (`#DIV/0!`) display and round-trip as errors, not strings.

### Merged cells

- Display spans and the master value; covered cells are empty.
- Clear, paste, type or replace on a covered cell never alters the master.
- Merge with several values: warning; undo restores all.
- Unmerge restores independent cells; the master keeps its value.
- A merge crossing the virtual window edge or a freeze line renders
  correctly.
- Insert/delete rows through or above a merge.

### Dimensions

- File widths and heights are rendered within ±2 px; hidden rows/cols are not
  rendered.
- Resize → save changes only `<col>`/`<row ht>`; undo works.
- Per-sheet widths: switching sheets doesn't leak widths.
- Variable heights: scroll to row N lands exactly (prefix-sum correctness),
  including under filter and sort.

### Grouping

- Outline levels 1–7 display; collapse hides the rows and writes `hidden` and
  `collapsed`; expand restores them.
- Group and ungroup are undoable; nested groups; group combined with filter.

### Freezing

- Frozen rows/cols stay visible while scrolling horizontally and vertically;
  the corner layering is correct.
- Freeze/unfreeze round-trips `<pane>`; works with merges and outline.

### Filtering and headers

- CSV header bytes are never altered (INT-02).
- A sheet with a title in row 1 opens with no filter; `autoFilter A3:D50` is
  honoured.
- Create, move and remove a filter range; sort only reorders rows inside it.
- Header cells inside a filter range are editable.

### CSV encodings

- BOM, valid UTF-8, `files.encoding`, kana and Windows 1252 are tried in that
  order; a forced encoding wins.
- Unedited save is byte-identical in Shift JIS, Windows 1252 and UTF-16; an
  edit changes only its line.
- Windows 1258 writes tone marks as combining marks.
- A lossy read and an unencodable character both fail the save and leave
  the file untouched.
- *Reopen with Encoding* rereads the file and is remembered for the next open.
- Big5 writes 十 and 卅 at their usual codes; EUC-JP three-byte and GB 18030
  four-byte characters round-trip.
- A hot-exit backup at a VS Code-shaped path (no extension, no folder) is
  written, reads back in the document's encoding and as unsaved, saves
  without a false "changed on disk", and its stored encoding goes with it.
- Reopen with Encoding reverts only its own editor, whichever is active.
- Windows 1258 reads tone marks composed, and marks that normalising moves
  across letters still encode.

### Saving what wasn't changed

- Opening each cell's editor and committing its text untouched changes
  nothing, for text like `1.10`, `true`, `'x` and ` 12`.
- A file mixing CRLF, LF and CR reads one row per line; CR-only files and
  CRLF files with LF inside quotes save byte-identical.
- Editing one line of a fully quoted CSV leaves the other lines quoted,
  including a row moved elsewhere; deleting short and blank lines and
  undoing saves byte-identical.
- In a workbook, an edit undone keeps rich text, an error value and a
  shared formula and its clone.

### Clipboard

- Existing TSV interop tests still pass (multi-line quoted cells, growth,
  single-value fill, filtered paste).
- Marquee appears on copy and clears on Esc, edit, paste-after-cut and
  re-copy.
- Internal paste keeps formulas and styles; external paste equals today's
  behaviour.
- Cut-paste is a single undo step.

### Selection and editing

- Gutter numbers equal sheet rows; the formula bar address equals the active
  cell.
- Alt+Enter newline round-trips; the editor stays aligned while scrolling.

## 7. Quality gates (every change)

`npm run typecheck` · `npm run lint` · the full test suite · new tests for the
change · round-trip suite green · Reviewer sign-off. See
[AGENTS.md](../AGENTS.md).
