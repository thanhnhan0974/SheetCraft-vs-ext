# Decisions

Format: **ID · status · decision · rationale · alternatives.** Status is one
of **Confirmed**, **Proposed** (needs user approval) or **Unresolved**.
Agents must not act on Proposed or Unresolved items.

## Confirmed

| ID | Decision | Rationale |
|---|---|---|
| C-01 | Phase 0 is documentation only. No feature work until the user approves the docs and the plan | User instruction |
| C-02 | Keep the Apache-2.0 licence and upstream attribution; document the fork relationship | Licence obligation, user instruction |
| C-03 | Data integrity outranks features. P0 integrity items come before any new feature | User instruction §6; audit found critical data-loss paths |
| C-04 | Google Sheets is a UX reference, adapted to VS Code, not copied | User instruction |
| C-05 | No publishing or distribution of the fork until branding is decided. Branding was decided 2026-12-16 (D-01); building a local `.vsix` is allowed, publishing still needs explicit approval | User instruction §7 |
| C-06 | Keep CSV/TSV byte-shape preservation | Existing feature and user constraint |
| C-07 | **2026-12-23, from a user report.** CSV/TSV keep their own text encoding, decoded and encoded with the platform `TextDecoder` (no new dependency). Detection guesses only past UTF-8; the user can reopen in another encoding, remembered per file. A save never replaces characters: it fails instead. Released as 1.1.0 (version chosen by the user) | Non-UTF-8 files were corrupted on save (F14); extends C-06 |

## Proposed (need approval)

| ID | Proposal | Rationale | Alternatives |
|---|---|---|---|
| D-01 | **Fork identity.** New `name`, `displayName`, `publisher`, extension ID, `viewType` (`excel-lite.viewer`) and command IDs (`excel-lite.*`); new icon; `repository`/`bugs`/`homepage` URLs; Open VSX namespace. **Decided by the user 2026-12-16 and implemented:** name `sheetcraft`, displayName "SheetCraft" (the first choice, "Open Excel", was already taken), publisher `NoTeNo`, viewType `sheetcraft.viewer`, commands `sheetcraft.*`, new icon `media/icon.png`. No repository URL yet | Two extensions both claiming the default editor for `*.xlsx` would conflict, and the Marketplace requires a unique ID | Keep the IDs (only valid if never published alongside upstream) |
| D-02 | **Decided by the user 2026-12-16 and implemented:** the fork starts at `1.0.0`; the CHANGELOG starts there and points to Excel Lite 2.1.3 for earlier history. (Originally proposed: start at `3.0.0`) | Signals the behaviour changes (header decoupling) and is distinct from upstream | `0.1.0`, or continue `2.x` |
| D-03 | Adopt `jszip` as a **direct** dependency for the OOXML patcher (it is already transitive through ExcelJS) | Needed by save-engine option A | Write a minimal zip reader/writer (not advised); stay on ExcelJS with guards only |
| D-04 | **Changed by the user 2026-12-28:** results are calculated for display with fast-formula-parser (MIT). Was: no formula evaluation engine in the next phases. Mark uncalculated cells and set `fullCalcOnLoad` | Large scope; licence risk (HyperFormula GPLv3); integrity first | Small in-house evaluator for `&`, arithmetic and text functions; licensed engine |
| D-05 | Filter criteria stay view-only; only the filter **range** is written to `autoFilter` (P2) | Writing Excel filter criteria and hidden rows is complex and easy to get wrong | Fully persist criteria; never write `autoFilter` |
| D-06 | **Decided by the user 2026-12-15 and implemented.** **Header decoupling:** the grid shows sheet row 1 as data; filters are explicit ranges (Sheets model) | Fixes A7 at the root and makes row 1 editable | Keep "row 1 = header" with a header-row picker (smaller change, but keeps the offset arithmetic) |
| D-07 | Until reference rewriting exists, **block** row/column insert/delete on workbooks with formulas, defined names or merges that would be affected, with an explanation | Prevents silent formula corruption (F5) | Allow with a warning; allow freely (status quo, unsafe) |
| D-08 | Shortcuts for group/ungroup and freeze: use the Sheets/Excel keys inside the webview only when the grid has focus, and document any conflicts | Familiar to users | VS Code-contributed keybindings with a `when` clause |
| D-09 | Disallow merges that cross a frozen boundary or a filter-range edge | Avoids render and filter ambiguity | Allow, as Sheets does |
| D-10 | Add a CI check that opens saved fixtures in headless LibreOffice to catch corrupt output | An independent validator for the patcher | Manual Excel checks only |
| D-11 | Raise the minimum Node for development to 20 LTS and fix the test glob so it works on all supported versions | `npm test` is broken on Node < 21 (F7) | Require Node 22 |
| D-12 | Until SAVE-01 lands, an in-place save of `.xlsm`, or of a workbook containing parts ExcelJS cannot round-trip, requires explicit confirmation or is refused (Save As only) | Prevents F2–F4 data loss now | Silent status quo (unsafe) |

## Unresolved

| ID | Question | Notes |
|---|---|---|
| U-01 | ~~Fork product name, publisher ID~~ (resolved 2026-12-16: SheetCraft, `NoTeNo`). Repository resolved 2026-12-28: https://github.com/thanhnhan0974/SheetCraft-vs-ext. Still open: the Open VSX namespace | Blocks publishing only |
| U-02 | Should upstream fixes be pulled regularly, or is the fork diverging fully? | Affects how much upstream structure to keep |
| U-03 | Number-format rendering (F10): in scope for the next phases? | Not requested, but visible in every workbook with % or currency |
| U-04 | Is horizontal virtualisation needed (F9)? | Decide after the NFR-6 benchmark |
| U-05 | Variable-height rendering vs. "approximate uniform height + exact file write-back" for FR-A1.2 | GRID-02 spike |
| U-06 | Supported VS Code engine floor (`^1.75.0` today) | Affects which APIs are available |
| U-07 | Should the fork keep a "treat row 1 as header" view option for upstream users (see D-06)? | – |
