// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import * as fs from "fs"
import * as path from "path"
import * as vscode from "vscode"

import { CsvReadOptions, SheetModel, TableModel, parseFile, sheetOrder } from "./fileParser"
import { fromVscodeEncoding } from "./encoding"
import {
  CellStyle,
  CellValue,
  SheetLayout,
  cloneLayout,
  coveringMerge,
  isEmptyStyle,
  isFormula,
} from "./model"
import { recalculate } from "./calc"
import { renameSheetInFormula, shiftFormula, moveFormula, moveSpans, movedIndex, movedStart } from "./references"
import { DirtyState, dirtyKey, emptyDirtyState, writeFile } from "./fileWriter"
import {
  StructuralOp,
  applyStructural,
  invertStructural,
  restoreRemoved,
  shiftDirtyKeys,
  moveDirtyKeys,
  moveOf,
} from "./structural"
import { shiftImages } from "./images"

export interface CellPatch {
  sheetIndex: number
  row: number
  col: number
  before: CellValue
  after: CellValue
}

export interface StylePatch {
  sheetIndex: number
  row: number
  col: number
  before?: CellStyle
  after?: CellStyle
}

export interface SheetNamePatch {
  sheetIndex: number
  before: string
  after: string
}

/** Merges, freeze, groups or the filter range: whole layouts, before and after. */
export interface LayoutPatch {
  sheetIndex: number
  before: SheetLayout
  after: SheetLayout
}

/** Sheets added, deleted or moved: the tab order and active sheet, before and after. */
export interface SheetOrderPatch {
  before: number[]
  after: number[]
  activeBefore: number
  activeAfter: number
}

/**
 * One undoable change.
 *
 * Stored as before/after patches rather than whole-table snapshots: undo used
 * to deep-clone every row 50 times over, which is gigabytes on a large sheet.
 */
export interface DocumentEdit {
  label: string
  cells: CellPatch[]
  styles: StylePatch[]
  sheetNames: SheetNamePatch[]
  layouts: LayoutPatch[]
  /** Row/column insertions and removals, applied before the cell patches. */
  structural: StructuralOp[]
  sheetOrder: SheetOrderPatch[]
}

export function emptyEdit(label: string): DocumentEdit {
  return { label, cells: [], styles: [], sheetNames: [], layouts: [], structural: [], sheetOrder: [] }
}

export function isEmptyEdit(edit: DocumentEdit): boolean {
  return (
    edit.cells.length === 0 &&
    edit.styles.length === 0 &&
    edit.sheetNames.length === 0 &&
    edit.layouts.length === 0 &&
    edit.structural.length === 0 &&
    edit.sheetOrder.length === 0
  )
}

/** VS Code's files.encoding for the file is only a hint: valid UTF-8 still reads as UTF-8. */
function csvReadOptions(uri: vscode.Uri, encoding: string | undefined): CsvReadOptions {
  const configured = vscode.workspace.getConfiguration("files", uri).get<string>("encoding")
  return { encoding, fallbackEncoding: fromVscodeEncoding(configured) }
}

/**
 * Backing document for the custom editor.
 *
 * Owns the parsed model, tracks precisely which cells changed so saves can
 * patch the original file, and exposes edits to VS Code so the tab shows a
 * dirty indicator and Ctrl+S / Ctrl+Z / hot exit all behave natively.
 */
export class ExcelDocument implements vscode.CustomDocument {
  private readonly _onDidChangeContent = new vscode.EventEmitter<void>()
  /** Fired when the model changed and the webview should re-render. */
  public readonly onDidChangeContent = this._onDidChangeContent.event

  private readonly _onDidChangeDocument =
    new vscode.EventEmitter<vscode.CustomDocumentEditEvent<ExcelDocument>>()
  public readonly onDidChangeDocument = this._onDidChangeDocument.event

  private readonly _onDidRevert = new vscode.EventEmitter<void>()
  public readonly onDidRevert = this._onDidRevert.event

  private readonly _onDidDispose = new vscode.EventEmitter<void>()
  public readonly onDidDispose = this._onDidDispose.event

  private _dirty: DirtyState = emptyDirtyState()
  /** Structural changes still to be replayed onto the file on the next save. */
  private _structuralLog: StructuralOp[] = []
  private _disposables: vscode.Disposable[] = []
  private _watcher: vscode.FileSystemWatcher | undefined
  private _savingUntil = 0
  /** Restored from a hot-exit backup: unsaved, though no edit is logged. */
  private _restored = false
  /** Cells changed since the file was read, for recalculation; kept across saves. */
  private _touched: Set<string> | "all" = new Set()

  private constructor(
    public readonly uri: vscode.Uri,
    private _model: TableModel,
    /** File the next Excel save patches; the backup file after a hot-exit restore. */
    private _patchSource: string,
    /** CSV encoding the user chose; undefined means detect it. */
    private _encoding: string | undefined,
  ) {
    this._registerWatcher()
  }

  public static async create(
    uri: vscode.Uri,
    backupId: string | undefined,
    encoding?: string,
  ): Promise<ExcelDocument> {
    // A backup is a complete file containing the unsaved edits, so restoring is
    // just parsing it while keeping the real path for display and saving.
    // Backups are written in the document's encoding, so they read back alike.
    const readFrom = backupId ?? uri.fsPath
    const model = await parseFile(readFrom, csvReadOptions(uri, encoding))
    model.filePath = uri.fsPath
    const document = new ExcelDocument(uri, model, readFrom, encoding)
    // A backup's cached results may predate its edits.
    if (backupId) document._touched = "all"
    document._recalculate()
    if (backupId) {
      document._restored = true
      // Changes on disk count from the file as it is now, not from the
      // backup's own write, as VS Code does for text files.
      try {
        model.mtimeMs = fs.statSync(uri.fsPath).mtimeMs
      } catch {
        /* the file is gone; saving recreates it */
      }
    }
    return document
  }

  /** The CSV encoding in use, or undefined for a workbook. */
  public get encoding(): string | undefined {
    const dialect = this._model.csvDialect
    return dialect ? (dialect.encoding ?? "utf-8") : undefined
  }

  /** The CSV encoding the next revert reads with (undefined: detect it). */
  public chooseEncoding(encoding: string | undefined): void {
    this._encoding = encoding
  }

  public get model(): TableModel {
    return this._model
  }

  public get dirtyState(): DirtyState {
    return this._dirty
  }

  public get hasUnsavedChanges(): boolean {
    return (
      this._restored ||
      this._dirty.cells.size > 0 ||
      this._dirty.styles.size > 0 ||
      this._dirty.sheetNames ||
      this._dirty.layouts.size > 0 ||
      this._dirty.sheetOrder ||
      this._structuralLog.length > 0
    )
  }

  public get structuralLog(): readonly StructuralOp[] {
    return this._structuralLog
  }

  public get activeSheet(): SheetModel | undefined {
    return this._model.sheets[this._model.sheetIndex]
  }

  /** Reload from disk, discarding in-memory edits. */
  public async revert(): Promise<void> {
    const model = await parseFile(this.uri.fsPath, csvReadOptions(this.uri, this._encoding))
    model.sheetIndex = Math.min(
      this._model.sheetIndex,
      Math.max(model.sheets.length - 1, 0),
    )
    const sheet = model.sheets[model.sheetIndex]
    if (sheet) {
      model.rows = sheet.rows
      model.styles = sheet.styles
      model.sheetName = sheet.name
    }
    this._model = model
    this._patchSource = this.uri.fsPath
    this._restored = false
    this._dirty = emptyDirtyState()
    this._structuralLog = []
    this._touched = new Set()
    this._recalculate()
    this._onDidRevert.fire()
    this._onDidChangeContent.fire()
  }

  private _recalculate(): void {
    recalculate(this._model, this._touched)
  }

  // ---------------------------------------------------------------- mutations

  public getCell(sheetIndex: number, row: number, col: number): CellValue {
    return this._model.sheets[sheetIndex]?.rows[row]?.[col] ?? null
  }

  public getStyle(
    sheetIndex: number,
    row: number,
    col: number,
  ): CellStyle | undefined {
    return this._model.sheets[sheetIndex]?.styles.get(`${row},${col}`)
  }

  /**
   * Grow a sheet so `row`/`col` exist. Pasting used to be clamped to the
   * current bounds and silently truncated.
   */
  public ensureSize(sheetIndex: number, rows: number, cols: number): void {
    const sheet = this._model.sheets[sheetIndex]
    if (!sheet) return

    sheet.colCount = Math.max(sheet.colCount, cols)
    const width = sheet.colCount
    while (sheet.rows.length < rows) {
      sheet.rows.push(new Array(width).fill(null))
    }
    sheet.rows.forEach((row) => {
      while (row.length < width) row.push(null)
    })

    if (sheetIndex === this._model.sheetIndex) this._model.rows = sheet.rows
  }

  private _applyCell(patch: CellPatch, value: CellValue): void {
    const sheet = this._model.sheets[patch.sheetIndex]
    if (!sheet) return
    if (!sheet.rows[patch.row]) return
    sheet.rows[patch.row][patch.col] = value
    this._dirty.cells.add(dirtyKey(patch.sheetIndex, patch.row, patch.col))
  }

  private _applyStyle(patch: StylePatch, style: CellStyle | undefined): void {
    const sheet = this._model.sheets[patch.sheetIndex]
    if (!sheet) return
    const key = `${patch.row},${patch.col}`
    if (!isEmptyStyle(style)) sheet.styles.set(key, { ...style })
    else sheet.styles.delete(key)
    this._dirty.styles.add(dirtyKey(patch.sheetIndex, patch.row, patch.col))
    if (patch.sheetIndex === this._model.sheetIndex) {
      this._model.styles = sheet.styles
    }
  }

  private _applySheetName(patch: SheetNamePatch, name: string): void {
    const sheet = this._model.sheets[patch.sheetIndex]
    if (!sheet) return
    const previous = sheet.name
    if (previous !== name) {
      // References to the sheet follow it to its new name, as in Sheets.
      this._rewriteFormulas((formula) => renameSheetInFormula(formula, previous, name))
    }
    sheet.name = name
    this._dirty.sheetNames = true
    if (patch.sheetIndex === this._model.sheetIndex) {
      this._model.sheetName = name
    }
  }

  private _applyLayout(patch: LayoutPatch, layout: SheetLayout): void {
    const sheet = this._model.sheets[patch.sheetIndex]
    if (!sheet) return
    sheet.layout = cloneLayout(layout)
    this._dirty.layouts.add(patch.sheetIndex)
  }

  /**
   * Apply one structural operation and keep every outstanding coordinate valid.
   *
   * Style keys and dirty-cell keys shift by the same amount as the data, and
   * the operation is appended to the replay log so the save performs the
   * matching splice on the real worksheet.
   */
  /**
   * Run `rewrite` over every formula in the workbook, storing and marking dirty
   * the cells it changes. Returns each changed cell's value before.
   */
  private _rewriteFormulas(rewrite: (formula: string, sheetName: string) => string) {
    const changed: NonNullable<StructuralOp["formulasBefore"]> = []
    this._model.sheets.forEach((sheet, sheetIndex) => {
      sheet.rows.forEach((row, r) => {
        row.forEach((value, c) => {
          if (!isFormula(value)) return
          const formula = rewrite(value.formula, sheet.name)
          if (formula === value.formula) return
          changed.push({ sheetIndex, row: r, col: c, before: value })
          row[c] = { ...value, formula }
          this._dirty.cells.add(dirtyKey(sheetIndex, r, c))
        })
      })
    })
    return changed
  }

  private _applyStructural(op: StructuralOp, restoreLayout?: SheetLayout): void {
    const sheet = this._model.sheets[op.sheetIndex]
    if (!sheet) return

    if (!restoreLayout && !op.layoutBefore) op.layoutBefore = cloneLayout(sheet.layout)

    const target = {
      colCount: sheet.colCount,
      rows: sheet.rows,
      styles: sheet.styles,
      layout: sheet.layout,
    }
    const applied = applyStructural(target, op)
    sheet.colCount = target.colCount
    sheet.styles = target.styles
    // Undo puts the exact earlier layout back: shifting it back cannot revive
    // a merge or group that sat inside a deleted band.
    sheet.layout = restoreLayout ? cloneLayout(restoreLayout) : (target.layout ?? sheet.layout)

    const move = op.kind === "moveRows" || op.kind === "moveCols" ? moveOf(op) : undefined
    const axis =
      op.kind === "insertRows" || op.kind === "deleteRows" || op.kind === "moveRows" ? "row" : "col"
    const delta =
      op.kind === "insertRows" || op.kind === "insertCols" ? op.count : -op.count

    // Undo restores the pictures for the same reason as the layout.
    if (restoreLayout) sheet.images = op.imagesBefore
    else if (sheet.images) {
      op.imagesBefore ??= sheet.images
      const last = Math.max((axis === "row" ? sheet.rows.length : sheet.colCount) - 1, 0)
      sheet.images = shiftImages(sheet.images, axis, (line) => {
        if (move) return movedIndex(line, move)
        // One anchored in a deleted band stays at the cut, inside the grid.
        return line < op.at ? line : Math.min(Math.max(op.at, line + delta), last)
      })
    }

    // CSV lines keep their original field counts alongside their rows.
    const counts = this._model.csvDialect?.fieldCounts
    if (counts && axis === "row") {
      if (move) counts.splice(movedStart(move), 0, ...counts.splice(move.at, move.count))
      else if (delta > 0) counts.splice(op.at, 0, ...new Array<undefined>(delta).fill(undefined))
      else counts.splice(op.at, -delta)
    }

    const follow = (keys: Set<string>) =>
      move
        ? moveDirtyKeys(keys, op.sheetIndex, axis, move)
        : shiftDirtyKeys(keys, op.sheetIndex, axis, op.at, delta)
    this._dirty.cells = follow(this._dirty.cells)
    this._dirty.styles = follow(this._dirty.styles)

    // Dropdowns travel with their cells on a move. Inserts and deletes leave them.
    if (move) {
      sheet.validations = sheet.validations?.flatMap((rule) =>
        axis === "col"
          ? [{ ...rule, col: movedIndex(rule.col, move) }]
          : moveSpans(rule.top, rule.bottom, move).map(([top, bottom]) => ({ ...rule, top, bottom })),
      )
    }

    // Undoing a delete re-opens a blank band, so the restored values have to be
    // written back explicitly or the file keeps empty rows there.
    if (op.removedRows || op.removedStyles) {
      const restored = restoreRemoved(target, op)
      for (const cell of restored.cells) {
        this._dirty.cells.add(dirtyKey(op.sheetIndex, cell.row, cell.col))
      }
      for (const cell of restored.styles) {
        this._dirty.styles.add(dirtyKey(op.sheetIndex, cell.row, cell.col))
      }
    }

    this._structuralLog.push({
      sheetIndex: op.sheetIndex,
      kind: op.kind,
      at: op.at,
      count: op.count,
      to: op.to,
    })

    // A delete only discovers what it removed when it runs, so hand that back
    // to the edit for the eventual undo.
    if (applied.removedRows) op.removedRows = applied.removedRows
    if (applied.removedStyles) op.removedStyles = applied.removedStyles

    // References follow the moved cells. On undo the caller puts the old
    // text back instead: a deleted reference became #REF! and can't be
    // shifted back.
    if (!restoreLayout) {
      op.formulasBefore = this._rewriteFormulas((formula, own) =>
        move
          ? moveFormula(formula, own, sheet.name, axis, move)
          : shiftFormula(formula, own, sheet.name, axis, op.at, delta),
      )
    }
    // ExcelJS moves a shared formula's clones without their master address,
    // so every formula on the sheet is written out as plain text.
    sheet.rows.forEach((row, r) =>
      row.forEach((value, c) => {
        if (isFormula(value)) this._dirty.cells.add(dirtyKey(op.sheetIndex, r, c))
      }),
    )

    this._syncActiveSheet()
  }

  /**
   * Add a sheet to the model, not yet shown: an edit with a SheetOrderPatch
   * shows it. Returns its index.
   */
  public addSheet(sheet: SheetModel): number {
    this._model.sheets.push(sheet)
    return this._model.sheets.length - 1
  }

  private _applySheetOrder(order: number[], active: number): void {
    this._model.sheetOrder = [...order]
    this._dirty.sheetOrder = true
    const sheet = this._model.sheets[active]
    if (!sheet) return
    this._model.sheetIndex = active
    this._model.sheetName = sheet.name
    this._syncActiveSheet()
  }

  /** Keep the model's convenience aliases pointing at the active sheet. */
  private _syncActiveSheet(): void {
    const sheet = this._model.sheets[this._model.sheetIndex]
    if (!sheet) return
    this._model.rows = sheet.rows
    this._model.styles = sheet.styles
  }

  private _applyEdit(edit: DocumentEdit, direction: "redo" | "undo"): void {
    const useAfter = direction === "redo"

    // Redo lays out the structure first; undo unwinds it last, inverted.
    if (useAfter) {
      for (const op of edit.structural) this._applyStructural(op)
    }

    for (const patch of edit.cells) {
      this._applyCell(patch, useAfter ? patch.after : patch.before)
    }
    for (const patch of edit.styles) {
      this._applyStyle(patch, useAfter ? patch.after : patch.before)
    }
    for (const patch of edit.sheetNames) {
      this._applySheetName(patch, useAfter ? patch.after : patch.before)
    }
    for (const patch of edit.layouts) {
      this._applyLayout(patch, useAfter ? patch.after : patch.before)
    }
    for (const patch of edit.sheetOrder) {
      this._applySheetOrder(
        useAfter ? patch.after : patch.before,
        useAfter ? patch.activeAfter : patch.activeBefore,
      )
    }

    if (!useAfter) {
      for (let i = edit.structural.length - 1; i >= 0; i--) {
        const op = edit.structural[i]
        for (const patch of op.formulasBefore ?? []) {
          const row = this._model.sheets[patch.sheetIndex]?.rows[patch.row]
          if (row) row[patch.col] = patch.before
          this._dirty.cells.add(dirtyKey(patch.sheetIndex, patch.row, patch.col))
        }
        this._applyStructural(invertStructural(op), op.layoutBefore)
      }
    }

    if (edit.structural.length || edit.sheetNames.length || edit.sheetOrder.length) {
      this._touched = "all"
    } else if (this._touched !== "all") {
      for (const p of edit.cells) this._touched.add(`${p.sheetIndex},${p.row},${p.col}`)
    }
    if (edit.cells.length || this._touched === "all") this._recalculate()

    this._onDidChangeContent.fire()
  }

  /**
   * Apply an edit and hand it to VS Code's undo stack.
   *
   * The edit is applied here exactly once; VS Code calls back into
   * `undo`/`redo` afterwards.
   */
  public pushEdit(edit: DocumentEdit): void {
    // Covered cells of a merge have no value of their own; writing one would
    // overwrite the merge's master when saved.
    edit.cells = edit.cells.filter((patch) => {
      const merges = this._model.sheets[patch.sheetIndex]?.layout.merges ?? []
      return !coveringMerge(merges, patch.row, patch.col)
    })
    if (isEmptyEdit(edit)) return

    this._applyEdit(edit, "redo")

    this._onDidChangeDocument.fire({
      document: this,
      label: edit.label,
      undo: () => this._applyEdit(edit, "undo"),
      redo: () => this._applyEdit(edit, "redo"),
    })
  }

  // -------------------------------------------------------------------- saving

  /**
   * Refuse to clobber a file that changed underneath us.
   *
   * Returns true when it is safe to continue.
   */
  private async _checkForExternalChange(target: string): Promise<boolean> {
    if (target !== this.uri.fsPath) return true
    let current = 0
    try {
      current = fs.statSync(target).mtimeMs
    } catch {
      return true
    }
    // Tolerate sub-millisecond clock jitter between stat calls.
    if (Math.abs(current - this._model.mtimeMs) < 1) return true

    const overwrite = "Overwrite"
    const choice = await vscode.window.showWarningMessage(
      `${path.basename(target)} has changed on disk since it was opened. ` +
        `Overwriting will discard those external changes.`,
      { modal: true },
      overwrite,
    )
    return choice === overwrite
  }

  public async save(cancellation?: vscode.CancellationToken): Promise<void> {
    await this.saveAs(this.uri, cancellation)
  }

  public async saveAs(
    target: vscode.Uri,
    cancellation?: vscode.CancellationToken,
  ): Promise<void> {
    if (cancellation?.isCancellationRequested) return

    const isInPlace = target.fsPath === this.uri.fsPath
    if (isInPlace && !(await this._checkForExternalChange(target.fsPath))) {
      throw new vscode.CancellationError()
    }

    // Suppress the watcher event our own write is about to produce.
    this._savingUntil = Date.now() + 1500

    await writeFile(
      target.fsPath,
      this._model,
      this._dirty,
      this._patchSource,
      this._structuralLog,
    )

    if (isInPlace) {
      // The file now holds the shown sheets under their current names, and
      // no others.
      const shown = new Set(sheetOrder(this._model))
      this._model.sheets.forEach((sheet, index) => {
        sheet.originalName = shown.has(index) ? sheet.name : ""
      })
      this._dirty = emptyDirtyState()
      this._structuralLog = []
      this._restored = false
      this._patchSource = target.fsPath
      try {
        this._model.mtimeMs = fs.statSync(target.fsPath).mtimeMs
      } catch {
        /* best effort */
      }
    }
  }

  public async backup(
    destination: vscode.Uri,
    cancellation: vscode.CancellationToken,
  ): Promise<vscode.CustomDocumentBackup> {
    // VS Code's destination is "<storage>/<hash><n>": no extension, which the
    // writer and parser pick the format by, and maybe no folder yet.
    const target = vscode.Uri.file(destination.fsPath + path.extname(this.uri.fsPath))
    await fs.promises.mkdir(path.dirname(target.fsPath), { recursive: true })
    await this.saveAs(target, cancellation)
    return {
      id: target.fsPath,
      delete: async () => {
        try {
          await vscode.workspace.fs.delete(target)
        } catch {
          /* already gone */
        }
      },
    }
  }

  // ------------------------------------------------------------------ watching

  private _registerWatcher(): void {
    this._watcher = vscode.workspace.createFileSystemWatcher(
      new vscode.RelativePattern(
        vscode.Uri.file(path.dirname(this.uri.fsPath)),
        path.basename(this.uri.fsPath),
      ),
    )

    this._watcher.onDidChange(
      () => void this._handleExternalChange(),
      null,
      this._disposables,
    )
    this._disposables.push(this._watcher)
  }

  /** Silently reload a clean document; warn instead when there are edits. */
  private async _handleExternalChange(): Promise<void> {
    if (Date.now() < this._savingUntil) return

    let current = 0
    try {
      current = fs.statSync(this.uri.fsPath).mtimeMs
    } catch {
      return
    }
    if (Math.abs(current - this._model.mtimeMs) < 1) return

    if (!this.hasUnsavedChanges) {
      try {
        await this.revert()
      } catch {
        /* the file may be mid-write; the next event will catch it */
      }
      return
    }

    const reload = "Reload from disk"
    const choice = await vscode.window.showWarningMessage(
      `${path.basename(this.uri.fsPath)} changed on disk but has unsaved changes here.`,
      reload,
      "Keep my version",
    )
    if (choice === reload) await this.revert()
    else this._model.mtimeMs = current
  }

  public dispose(): void {
    this._onDidDispose.fire()
    this._onDidDispose.dispose()
    this._onDidChangeContent.dispose()
    this._onDidChangeDocument.dispose()
    this._onDidRevert.dispose()
    while (this._disposables.length) this._disposables.pop()?.dispose()
  }
}
