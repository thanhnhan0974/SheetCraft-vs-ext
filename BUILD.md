# Build Instructions - SheetCraft

This document explains how to set up, build, test and package the SheetCraft
VS Code extension.

## Prerequisites

- [Node.js](https://nodejs.org/) (v16.x or later)
- [npm](https://www.npmjs.com/) (usually comes with Node.js)

## Getting Started

1.  **Open the project folder.**

2.  **Install dependencies** exactly as locked:
    ```bash
    npm ci
    ```

## Development

The extension uses `esbuild` for fast bundling and `eslint` for code quality.

The project produces **two** bundles:

| Bundle              | Source                        | Runs in            |
| ------------------- | ----------------------------- | ------------------ |
| `dist/extension.js` | `src/extension.ts`            | Node (extension host) |
| `dist/webview.js`   | `src/webview/client/main.ts`  | Browser (webview)  |

They are type-checked separately, because only the webview may touch the DOM:
`tsconfig.json` covers the host and `src/webview/client/tsconfig.json` the client.

### Build Scripts

- **One-time build** — builds both bundles:

  ```bash
  npm run build
  ```

- **Watch mode** — rebuilds both on change:

  ```bash
  npm run watch
  ```

- **Tests** — 313 unit, round-trip and end-to-end tests:

  ```bash
  npm run pretest && node --test out/test/*.test.js
  ```

  `npm test` does the same on Node 21 and later; older Node versions do not
  expand the glob (backlog INT-09).

  `src/test/vscodeStub.ts` is aliased over the real `vscode` module at build
  time, so the document and panel run under `node --test` without an Extension
  Development Host.

- **Type checking** (both projects):

  ```bash
  npm run typecheck
  ```

- **Linting**:

  ```bash
  npm run lint
  ```

## Debugging

1.  Open this project in VS Code.
2.  Press `F5` or go to the **Run and Debug** view and select **Run Extension**.
3.  A new **Extension Development Host** window will open with the SheetCraft extension loaded.

## Packaging

Build the installer with the project's own script (it fetches `@vscode/vsce`
through `npx`, builds both bundles and writes `sheetcraft.vsix` in the project
root):

```bash
npm run release:package
```

Current `@vscode/vsce` needs **Node 20 or later**; on Node 18 it fails with
`ReferenceError: File is not defined`.

`package.json` has no `repository` field yet, so the script passes
`--allow-missing-repository`. Add the repository URL once the fork has one.

## Publishing a release

1.0.0 is on the Visual Studio Marketplace (published 2026-12-16); Open VSX
not yet. Publishing needs explicit approval. Every release is meant for both
stores from the same `.vsix`, under publisher `NoTeNo`:

- Visual Studio Marketplace, for VS Code.
- Open VSX, for Cursor, VSCodium, Windsurf and other VS Code forks. Open VSX
  needs a `NoTeNo` namespace created there first.

Store search matches `displayName`, `description` and `keywords` in
`package.json`. The display name carries the generic terms ("Excel, CSV &
Spreadsheet Editor") so people find the extension without knowing its name;
`keywords` is capped at 30 by vsce. Don't add other extensions' names as
keywords.

Each store needs its own access token, read from an environment variable:

| Store       | Variable    | Where to create it |
| ----------- | ----------- | ------------------ |
| Marketplace | `VSCE_PAT`  | Azure DevOps → User settings → Personal access tokens. Organization: *All accessible*; scope: *Marketplace → Manage*. |
| Open VSX    | `OVSX_PAT`  | [open-vsx.org/user-settings/tokens](https://open-vsx.org/user-settings/tokens). |

To release:

1.  Bump `version` in `package.json` and `package-lock.json`, and add a
    `CHANGELOG.md` entry.
2.  Set both tokens for this shell only.
3.  Run `npm run release`. It runs `release:package`, `release:marketplace`
    and `release:openvsx` in order. If one store fails, fix it and rerun only
    that step; the packaged `sheetcraft.vsix` is still there.

## How to Install in VS Code

1.  Open VS Code.
2.  Press `Ctrl+Shift+P` (or `Cmd+Shift+P` on macOS) to open the **Command Palette**.
3.  Type `Extensions: Install from VSIX...` and select it.
4.  Select `sheetcraft.vsix`.
5.  Click **Reload Now** if prompted.
6.  SheetCraft is registered as the default editor for `.xlsx`, `.xlsm`, `.csv`
    and `.tsv`. If Excel Lite is also installed, disable one of them. To open
    a file as raw text instead, right-click it and choose
    **Open With… → Text Editor**.

## Architecture

- `src/model.ts` — cell value union, display formatting, input coercion, colour
  validation. Pure, no VS Code dependency.
- `src/grid.ts` — filtering, sorting and aggregates. Pure, and unit tested directly.
- `src/structural.ts` — row/column insertion and removal, including the index
  shifting that keeps style keys and dirty-cell keys valid afterwards. Pure.
- `src/search.ts` — find and replace, matching on the text the editor shows.
- `src/calc.ts` — formula results for display, never written to a file. Pure.
- `src/images.ts`, `src/tempImages.ts` — embedded pictures, and the temporary
  copies View Image opens.
- `src/fileParser.ts` / `src/fileWriter.ts` — parsing and saving. CSV saves keep
  the original byte shape; `.xlsx` saves re-serialise the workbook through
  ExcelJS, which can drop parts it does not model (VBA, charts, pivots).
- `src/ExcelDocument.ts` — the `CustomDocument`: dirty tracking, undo/redo patches,
  backup for hot exit, conflict detection.
- `src/ExcelPanel.ts` — one webview per document; owns view state only.
- `src/webview/client/` — the browser-side grid (virtualised rendering, selection,
  keyboard handling, filter popup).

The webview receives **display strings only**, one window of rows at a time; raw
values never leave the extension host. Both sides therefore agree on what a cell
says, which is what makes filtering by date or by `0` behave correctly.

The full module map, including `references.ts`, `fill.ts`, `numberFormat.ts`,
`validation.ts` and `conditionalFormat.ts`, is in `docs/ARCHITECTURE.md`.
