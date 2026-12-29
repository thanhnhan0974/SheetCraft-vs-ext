// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import * as path from "path"
import * as vscode from "vscode"

import { ExcelDocument, CellPatch, DocumentEdit, LayoutPatch, emptyEdit } from "./ExcelDocument"
import { StructuralKind, splitsMerge } from "./structural"
import { openTempImage } from "./tempImages"
import { clipboardHtml, HTML_CELL_LIMIT, HtmlCell } from "./clipboardHtml"
import { MATCH_LIMIT, SearchOptions, findMatches, replaceInCell } from "./search"
import { listSource, validationAt } from "./validation"
import { conditionalStyle, rangeStats, refBoxes } from "./conditionalFormat"
import {
  ColumnFilter,
  SelectionRange,
  SortState,
  computeAggregates,
  cycleSort,
  getColumnColors,
  getColumnValues,
  getProcessedRows,
} from "./grid"
import {
  BorderEdges,
  CellStyle,
  CfRule,
  ConditionalFormat,
  CellValue,
  MAX_OUTLINE_LEVEL,
  MergeRange,
  SheetLayout,
  cloneLayout,
  coerceInput,
  emptyLayout,
  coveringMerge,
  formatCellDisplay,
  formatCellEdit,
  editText,
  getColumnLetter,
  isBlank,
  isCollapsed,
  isDate,
  isEmptyStyle,
  isFormula,
  resultOf,
  isHyperlink,
  outlineGroups,
  rangesIntersect,
  sanitizeHexColor,
  DEFAULT_FONT,
  autoRowHeight,
  isSafeFontName,
  sheetRowNumber,
} from "./model"
import { getHtmlShell } from "./webview"
import { adjustDecimals } from "./numberFormat"
import { dropSheetInFormula, translateFormula } from "./references"
import { SheetModel, sheetOrder } from "./fileParser"
import { fillValue } from "./fill"
import { encodingLabel } from "./encoding"

/** A formula's cached result, or the value itself. */
/** Links the editor creates or opens: web and mail only, never file: or command:. */
const SAFE_LINK = /^(https?:\/\/|mailto:)/i

/** One copied cell, with the sheet position it came from. */
interface ClipCell {
  value: CellValue
  style?: CellStyle
  row: number
  col: number
}

/**
 * The editor's last copy. Shared by every open editor, so a copy in one file
 * pastes formulas and formats into another. Matched against the system
 * clipboard text on paste: anything copied elsewhere since wins.
 */
/** Excel's preset highlight styles. In a rule's fill the colour is bgColor. */
const CF_PRESETS: Record<string, CfRule["style"]> = {
  "Light red fill with dark red text": {
    fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFFC7CE" } },
    font: { color: { argb: "FF9C0006" } },
  },
  "Green fill with dark green text": {
    fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFC6EFCE" } },
    font: { color: { argb: "FF006100" } },
  },
  "Yellow fill with dark yellow text": {
    fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFFEB9C" } },
    font: { color: { argb: "FF9C5700" } },
  },
  "Bold text": { font: { bold: true } },
}

let internalClip: { text: string; cells: ClipCell[][]; cut: boolean } | undefined

/** A copied value at a new place: relative references move with it. */
function pastedValue(from: ClipCell, rows: number, cols: number): CellValue {
  if (!isFormula(from.value) || (rows === 0 && cols === 0)) return from.value
  // The cached result belongs to the old position.
  return { formula: translateFormula(from.value.formula, rows, cols) }
}

function resolvedValue(value: CellValue): unknown {
  return isFormula(value) ? resultOf(value) : value
}

/**
 * The edges one cell gets from a Sheets border command, by where it sits in
 * the selected range. Commands add edges; only "clear" removes them.
 */
export function bordersFor(
  mode: string,
  current: BorderEdges | undefined,
  row: number,
  col: number,
  range: MergeRange,
): BorderEdges | undefined {
  if (mode === "clear") return undefined
  const top = row === range.top
  const bottom = row === range.bottom
  const left = col === range.left
  const right = col === range.right
  const add: BorderEdges = ({
    all: { top: true, bottom: true, left: true, right: true },
    outer: { top, bottom, left, right },
    inner: { top: !top, bottom: !bottom, left: !left, right: !right },
    horizontal: { top: !top, bottom: !bottom },
    vertical: { left: !left, right: !right },
    top: { top },
    bottom: { bottom },
    left: { left },
    right: { right },
  } as Record<string, BorderEdges>)[mode] ?? {}
  const next: BorderEdges = { ...(current ?? {}) }
  for (const edge of ["top", "right", "bottom", "left"] as const) if (add[edge]) next[edge] = true
  return next
}

interface WebviewMessage {
  type: string
  payload?: any
}

/** Rows sent to the webview per request. */
const WINDOW_LIMIT = 400

/**
 * Drives one webview for one document.
 *
 * The panel owns only view state (sort, filters, selection); all data lives in
 * the ExcelDocument, so several tabs never fight over a single static instance
 * the way the old `currentPanel` singleton did.
 */
export class ExcelPanel {
  private readonly _disposables: vscode.Disposable[] = []

  private _sort: SortState | null = null
  private _filters = new Map<number, ColumnFilter>()
  private _selection: SelectionRange[] = []
  /** The sheet the view state (filters, sort, selection) belongs to. */
  private _shownSheet = -1
  private _isAutoSaveEnabled = false
  private _disposed = false

  /** Bumped whenever the visible row set changes, so stale windows are ignored. */
  private _rowVersion = 0
  /** Last window the webview asked for, re-served whenever the data changes. */
  private _lastWindow: { start: number; count: number } | null = null
  private readonly _sentImages = new Set<string>()
  private _processedCache: {
    version: number
    rows: CellValue[][]
    originalIndices: number[]
    /** Original row -> view row, or -1 when the row is not in the view. */
    viewOf: Int32Array
    /** View rows 0..frozen-1 are the frozen rows still visible. */
    frozen: number
  } | null = null

  constructor(
    private readonly _document: ExcelDocument,
    private readonly _panel: vscode.WebviewPanel,
    private readonly _extensionUri: vscode.Uri,
  ) {
    this._panel.webview.options = {
      enableScripts: true,
      localResourceRoots: [vscode.Uri.joinPath(_extensionUri, "dist")],
    }

    // Attached before the HTML is set so the webview's "ready" cannot be missed.
    this._panel.webview.onDidReceiveMessage(
      (message: WebviewMessage) => void this._handleMessage(message),
      null,
      this._disposables,
    )

    this._shownSheet = this._document.model.sheetIndex
    this._document.onDidChangeContent(
      () => {
        // Undoing a sheet add or delete can change the active sheet; the
        // view state belonged to the old one.
        if (this._document.model.sheetIndex !== this._shownSheet) {
          this._shownSheet = this._document.model.sheetIndex
          this._filters.clear()
          this._sort = null
          this._selection = []
        }
        this._invalidateAndRefresh()
      },
      null,
      this._disposables,
    )

    this._document.onDidRevert(
      () => {
        this._filters.clear()
        this._sort = null
        this._selection = []
        this._sentImages.clear()
      },
      null,
      this._disposables,
    )

    this._panel.onDidDispose(() => this.dispose(), null, this._disposables)

    this._panel.webview.html = getHtmlShell(this._panel.webview, this._extensionUri)
  }

  // ------------------------------------------------------------------ plumbing

  private get _sheetIndex(): number {
    return this._document.model.sheetIndex
  }

  private get _allRows(): CellValue[][] {
    return this._document.activeSheet?.rows ?? []
  }

  private _styleLookup = (row: number, col: number): CellStyle | undefined =>
    this._document.getStyle(this._sheetIndex, row, col)

  private get _layout(): SheetLayout | undefined {
    return this._document.activeSheet?.layout
  }

  private get _isCsv(): boolean {
    return !!this._document.model.csvDialect
  }

  /** Rows that keep their place: frozen rows, and the filter header and above. */
  private _pinnedRows(): number {
    const layout = this._layout
    if (!layout) return 0
    return Math.max(layout.frozenRows, layout.filter ? layout.filter.top + 1 : 0)
  }

  /** Column filters only count inside the sheet's filter range. */
  private _activeFilters(): Map<number, ColumnFilter> {
    const range = this._layout?.filter
    const active = new Map<number, ColumnFilter>()
    if (!range) return active
    this._filters.forEach((filter, col) => {
      if (col >= range.left && col <= range.right) active.set(col, filter)
    })
    return active
  }

  private _processed() {
    if (this._processedCache?.version === this._rowVersion) {
      return this._processedCache
    }
    const layout = this._layout
    const hidden = layout?.hiddenRows ?? new Set<number>()
    const result = getProcessedRows(
      this._allRows,
      this._activeFilters(),
      this._sort,
      this._styleLookup,
      { pinned: this._pinnedRows(), hidden },
    )
    const viewOf = new Int32Array(this._allRows.length).fill(-1)
    result.originalIndices.forEach((original, view) => (viewOf[original] = view))
    let frozen = 0
    const frozenRows = layout?.frozenRows ?? 0
    while (frozen < result.originalIndices.length && result.originalIndices[frozen] < frozenRows) {
      frozen++
    }
    this._processedCache = { version: this._rowVersion, ...result, viewOf, frozen }
    return this._processedCache
  }

  private _cfStatsCache: { version: number; stats: Map<number, { min: number; max: number } | undefined> } | null = null

  /** Min/max per conditional format, for colour scales; cached per row version. */
  private _cfStats = (index: number) => {
    if (this._cfStatsCache?.version !== this._rowVersion) {
      this._cfStatsCache = { version: this._rowVersion, stats: new Map() }
    }
    const cache = this._cfStatsCache.stats
    if (!cache.has(index)) {
      const format = this._layout?.conditionalFormats[index]
      const rows = this._allRows
      cache.set(index, format && rangeStats(format, (row, col) => resolvedValue(rows[row]?.[col] ?? null)))
    }
    return cache.get(index)
  }

  private _invalidateAndRefresh() {
    this._rowVersion++
    this._processedCache = null
    this._postInit()
    // Push the refreshed rows straight away rather than waiting for the
    // webview to notice the new version and ask again.
    if (this._lastWindow) {
      this._postWindow(this._lastWindow.start, this._lastWindow.count)
    }
    this._postAggregates()
    this._postActiveCell()
  }

  private _post(type: string, payload?: unknown) {
    if (this._disposed) return
    void this._panel.webview.postMessage({ type, payload })
  }

  // ------------------------------------------------------------------ outgoing

  private _postInit() {
    const model = this._document.model
    const sheet = this._document.activeSheet
    const layout = this._layout
    const { rows, frozen } = this._processed()

    const activeFilters: number[] = []
    this._activeFilters().forEach((_, col) => activeFilters.push(col))

    const colLevels: Record<number, number> = {}
    layout?.colLevels.forEach((level, col) => (colLevels[col] = level))
    const hiddenCols = [...(layout?.hiddenCols ?? [])]
    const colWidths: Record<number, number> = {}
    layout?.colWidths.forEach((width, col) => (colWidths[col] = width))
    // Heights by view row; most rows have none, so this stays small.
    const rowHeights: Record<number, number> = {}
    const { viewOf } = this._processed()
    layout?.rowHeights.forEach((height, row) => {
      const view = viewOf[row] ?? -1
      if (view >= 0) rowHeights[view] = height
    })
    // Rows without a height of their own grow to fit a bigger font, as Excel
    // and Sheets autofit them.
    const defaults = model.defaultFont ?? DEFAULT_FONT
    const biggest = new Map<number, number>()
    sheet?.styles.forEach((style, key) => {
      if (!style.fontSize || style.fontSize <= defaults.size) return
      const row = Number(key.slice(0, key.indexOf(",")))
      if (style.fontSize > (biggest.get(row) ?? 0)) biggest.set(row, style.fontSize)
    })
    biggest.forEach((size, row) => {
      const view = viewOf[row] ?? -1
      const height = autoRowHeight(size, defaults.size)
      if (view >= 0 && height && !layout?.rowHeights.has(row)) rowHeights[view] = height
    })

    // Picture bytes go once; every init after that only places them.
    const images: unknown[] = []
    const sources: Record<string, string> = {}
    sheet?.images?.forEach(({ src, from, to, width, height }, i) => {
      const id = `${model.sheetIndex}:${i}`
      const row = viewOf[from.row] ?? -1
      if (row < 0) return
      images.push({ id, from: { ...from, row }, to: to && { ...to, row: row + to.row - from.row }, width, height })
      if (!this._sentImages.has(id)) sources[id] = src
      this._sentImages.add(id)
    })

    this._post("init", {
      images,
      colCount: sheet?.colCount ?? 0,
      totalRows: rows.length,
      unfilteredRows: this._allRows.length,
      rowVersion: this._rowVersion,
      sheets: sheetOrder(model)
        .filter((index) => model.sheets[index].layout.visibility === "visible")
        .map((index) => ({ name: model.sheets[index].name, index, color: model.sheets[index].layout.tabColor })),
      hiddenSheets: sheetOrder(model).filter((index) => model.sheets[index].layout.visibility !== "visible").length,
      canEditSheets: !this._isCsv,
      defaultFont: model.defaultFont ?? DEFAULT_FONT,
      sheetIndex: model.sheetIndex,
      sheetName: model.sheetName,
      fileName: path.basename(model.filePath),
      isAutoSaveEnabled: this._isAutoSaveEnabled,
      sort: this._sort,
      activeFilters,
      canEditStructure: this._filters.size === 0 && !this._sort,
      isCsv: this._isCsv,
      encoding: this._document.encoding && encodingLabel(this._document.encoding),
      frozenRows: frozen,
      frozenRowCount: layout?.frozenRows ?? 0,
      frozenCols: layout?.frozenCols ?? 0,
      filter: layout?.filter ?? null,
      colLevels,
      colToggles: layout ? this._groupToggles(layout, "col", sheet?.colCount ?? 0) : [],
      hiddenCols,
      colWidths,
      rowHeights,
    })
    if (Object.keys(sources).length > 0) this._post("imageData", sources)
  }

  /**
   * Where each outermost group's +/- button goes: on the line after the group,
   * as Excel draws it, or the line before when the group runs to the end.
   */
  private _groupToggles(layout: SheetLayout, axis: "row" | "col", length: number) {
    const levels = axis === "row" ? layout.rowLevels : layout.colLevels
    const hidden = axis === "row" ? layout.hiddenRows : layout.hiddenCols
    const toggles: { at: number; start: number; end: number; collapsed: boolean }[] = []
    for (const group of outlineGroups(levels)) {
      const at = group.end + 1 < length ? group.end + 1 : group.start - 1
      if (at < 0) continue
      let collapsed = true
      for (let i = group.start; i <= group.end && collapsed; i++) collapsed = hidden.has(i)
      toggles.push({ at, ...group, collapsed })
    }
    return toggles
  }

  /** Serve one window of rows; the webview never holds the whole sheet. */
  private _postWindow(start: number, count: number) {
    this._lastWindow = { start, count }
    const { rows, originalIndices, frozen, viewOf } = this._processed()
    const from = Math.max(frozen, Math.min(start, rows.length))
    const to = Math.min(rows.length, from + Math.min(count, WINDOW_LIMIT))

    const styles: Record<string, CellStyle> = {}
    // Numbers and dates align right, as in Sheets; their formatted text
    // ("$1.50", "02 Jan 2024") no longer looks numeric to the webview.
    const numeric: string[] = []
    const links: string[] = []
    const dropdowns: string[] = []
    const rules = this._document.activeSheet?.validations
    const formats = this._layout?.conditionalFormats ?? []
    const serve = (index: number) => {
      const originalRow = originalIndices[index]
      for (let col = 0; col < rows[index].length; col++) {
        const own = this._styleLookup(originalRow, col)
        const conditional = formats.length
          ? conditionalStyle(formats, originalRow, col, resolvedValue(rows[index][col]), this._cfStats)
          : undefined
        // Display only: copy, the toolbar and saving see the cell's own format.
        const style = conditional ? { ...own, ...conditional } : own
        // Keyed by view row so the webview needs no index arithmetic.
        if (style) styles[`${index},${col}`] = style
        const value = resolvedValue(rows[index][col])
        if (typeof value === "number" || isDate(value)) numeric.push(`${index},${col}`)
        if (isHyperlink(rows[index][col])) links.push(`${index},${col}`)
        if (rules?.length && validationAt(rules, originalRow, col)) dropdowns.push(`${index},${col}`)
      }
      return rows[index].map((cell, col) =>
        formatCellDisplay(cell, this._styleLookup(originalRow, col)?.numFmt),
      )
    }

    const frozenRows: string[][] = []
    for (let index = 0; index < frozen; index++) frozenRows.push(serve(index))
    const windowRows: string[][] = []
    for (let index = from; index < to; index++) windowRows.push(serve(index))

    // Group markers for the row gutter, keyed by view row.
    const layout = this._layout
    const outline: Record<number, { level: number; toggle?: { start: number; end: number; collapsed: boolean } }> = {}
    const inView = (view: number) => view >= 0 && (view < frozen || (view >= from && view < to))
    if (layout) {
      for (let index = 0; index < frozen; index++) this._markLevel(outline, layout, index, originalIndices[index])
      for (let index = from; index < to; index++) this._markLevel(outline, layout, index, originalIndices[index])
      for (const toggle of this._groupToggles(layout, "row", this._allRows.length)) {
        const view = viewOf[toggle.at] ?? -1
        if (!inView(view)) continue
        outline[view] = { level: outline[view]?.level ?? 0, toggle }
      }
    }

    // Rows hidden by hand get an unhide marker on the row below them (or the
    // row above, at the end of the sheet), as Sheets draws its arrows.
    const unhide: Record<number, { start: number; end: number; after?: boolean }> = {}
    if (layout && layout.hiddenRows.size > 0) {
      const manual = (row: number) => layout.hiddenRows.has(row) && !(layout.rowLevels.get(row) ?? 0)
      const mark = (view: number) => {
        const original = originalIndices[view]
        if (manual(original - 1)) {
          let first = original - 1
          while (manual(first - 1)) first--
          unhide[view] = { start: first, end: original - 1 }
        }
        if (view === rows.length - 1 && manual(original + 1)) {
          let last = original + 1
          while (manual(last + 1)) last++
          unhide[view] = { start: original + 1, end: last, after: true }
        }
      }
      for (let index = 0; index < frozen; index++) mark(index)
      for (let index = from; index < to; index++) mark(index)
    }

    this._post("window", {
      start: from,
      unhide,
      numeric,
      links,
      dropdowns,
      rows: windowRows,
      frozenRows,
      frozenOriginalIndices: originalIndices.slice(0, frozen),
      styles,
      originalIndices: originalIndices.slice(from, to),
      merges: this._viewMerges(viewOf, (top, bottom) =>
        (top < frozen) || (bottom >= from && top < to),
      ),
      outline,
      rowVersion: this._rowVersion,
    })
  }

  private _markLevel(
    outline: Record<number, { level: number }>,
    layout: SheetLayout,
    view: number,
    original: number,
  ) {
    const level = layout.rowLevels.get(original) ?? 0
    if (level > 0) outline[view] = { level }
  }

  /**
   * Merges translated to view rows, for those whose rows are still adjacent in
   * the view. A sort, filter or collapsed group that pulls a merge's rows apart
   * shows its cells separately instead.
   */
  private _viewMerges(
    viewOf: Int32Array,
    wanted: (top: number, bottom: number) => boolean,
  ) {
    const merges: (MergeRange & { text: string; style: CellStyle | null })[] = []
    for (const merge of this._layout?.merges ?? []) {
      const top = viewOf[merge.top] ?? -1
      if (top < 0) continue
      let adjacent = true
      for (let row = merge.top + 1; row <= merge.bottom && adjacent; row++) {
        adjacent = viewOf[row] === top + (row - merge.top)
      }
      const bottom = top + (merge.bottom - merge.top)
      if (!adjacent || !wanted(top, bottom)) continue
      merges.push({
        top,
        bottom,
        left: merge.left,
        right: merge.right,
        text: formatCellDisplay(
          this._document.getCell(this._sheetIndex, merge.top, merge.left),
          this._styleLookup(merge.top, merge.left)?.numFmt,
        ),
        style: this._styleLookup(merge.top, merge.left) ?? null,
      })
    }
    return merges
  }

  private _postAggregates() {
    const { rows } = this._processed()
    this._post("aggregates", computeAggregates(rows, this._selection))
  }

  /** Feed the formula bar: the anchor cell's reference, text and formatting. */
  private _postActiveCell() {
    const anchor = this._selection[0]
    if (!anchor) {
      this._post("activeCell", null)
      return
    }

    const viewRow = Math.min(anchor.startRow, anchor.endRow)
    const col = Math.min(anchor.startCol, anchor.endCol)
    const originalRow = this._toOriginalRow(viewRow)
    if (originalRow === undefined) {
      this._post("activeCell", null)
      return
    }

    const value = this._document.getCell(this._sheetIndex, originalRow, col)
    this._post("activeCell", {
      row: viewRow,
      col,
      // Reference the underlying sheet row, so it matches what Excel shows.
      ref: `${getColumnLetter(col)}${sheetRowNumber(originalRow)}`,
      text: editText(value),
      style: this._styleLookup(originalRow, col) ?? null,
    })
  }

  // ------------------------------------------------------------------ incoming

  private async _handleMessage(message: WebviewMessage) {
    switch (message.type) {
      case "openImage":
        await this._openImage(String(message.payload?.id))
        break
      case "ready":
        // A reloaded webview has lost the pictures.
        this._sentImages.clear()
        this._postInit()
        break
      case "requestWindow":
        this._postWindow(
          Number(message.payload?.start) || 0,
          Number(message.payload?.count) || 100,
        )
        break
      case "selection":
        this._selection = Array.isArray(message.payload?.ranges)
          ? message.payload.ranges
          : []
        this._postAggregates()
        this._postActiveCell()
        break
      case "requestEditValue":
        this._sendEditValue(message.payload)
        break
      case "edit":
        this._handleCellEdit(message.payload)
        break
      case "sort":
        this._handleSort(message.payload)
        break
      case "filter":
        this._handleFilter(message.payload)
        break
      case "requestFilterOptions":
        this._sendFilterOptions(Number(message.payload?.column))
        break
      case "style":
        this._handleStyleChange(message.payload)
        break
      case "find":
        this._handleFind(message.payload)
        break
      case "replace":
        this._handleReplace(message.payload)
        break
      case "structural":
        this._handleStructural(message.payload)
        break
      case "layout":
        await this._handleLayout(message.payload)
        break
      case "switchSheet":
        this._handleSwitchSheet(message.payload?.index, message.payload?.reveal)
        break
      case "fill":
        this._fill(message.payload ?? {})
        break
      case "sheet":
        await this._handleSheet(message.payload ?? {})
        break
      case "note":
        await this._editNote()
        break
      case "link":
        await this._editLink()
        break
      case "conditionalFormat":
        await this._editConditionalFormat()
        break
      case "pickList":
        await this._pickFromList()
        break
      case "openLink":
        this._openLink(message.payload ?? {})
        break
      case "renameFile":
        await this._handleRenameFile()
        break
      case "reopenWithEncoding":
        await vscode.commands.executeCommand("sheetcraft.reopenWithEncoding", this._document.uri)
        break
      case "renameSheet":
        await this._handleRenameSheet(message.payload?.index)
        break
      case "clipboard":
        await this._handleClipboard(message.payload)
        break
      case "undo":
        await vscode.commands.executeCommand("undo")
        break
      case "redo":
        await vscode.commands.executeCommand("redo")
        break
      case "save":
        await vscode.commands.executeCommand("workbench.action.files.save")
        break
      case "autoSaveToggle":
        this._isAutoSaveEnabled = !!message.payload
        break
      case "error":
        console.error("[SheetCraft] webview error", message.payload)
        break
    }
  }

  /** Resolve a view row to its index in the underlying sheet. */
  private _toOriginalRow(viewRow: number): number | undefined {
    return this._processed().originalIndices[viewRow]
  }

  private _sendEditValue(payload: { row: number; col: number }) {
    const originalRow = this._toOriginalRow(payload?.row)
    if (originalRow === undefined) return
    const value = this._document.getCell(this._sheetIndex, originalRow, payload.col)
    this._post("editValue", {
      row: payload.row,
      col: payload.col,
      text: editText(value),
    })
  }

  private _handleCellEdit(payload: { row: number; col: number; value: string; all?: boolean }) {
    const originalRow = this._toOriginalRow(payload?.row)
    if (originalRow === undefined) return
    if (payload.all) {
      this._editSelection(originalRow, payload.col, coerceInput(String(payload.value ?? "")))
      return
    }

    const merge = coveringMerge(
      this._layout?.merges ?? [],
      originalRow,
      payload.col,
    )
    if (merge) {
      vscode.window.showInformationMessage(
        `This cell is part of a merged range. Edit ${getColumnLetter(merge.left)}${sheetRowNumber(merge.top)} instead.`,
      )
      return
    }

    const next = coerceInput(String(payload.value ?? ""))
    const before = this._document.getCell(this._sheetIndex, originalRow, payload.col)
    if (formatCellEdit(before) === formatCellEdit(next)) return

    const edit = emptyEdit("Edit cell")
    edit.cells.push({
      sheetIndex: this._sheetIndex,
      row: originalRow,
      col: payload.col,
      before,
      after: next,
    })
    this._commit(edit)
  }

  /**
   * Ctrl+Enter: the typed value goes into every selected cell. A formula's
   * relative references move with each cell, as if filled from the edited one.
   */
  private _editSelection(fromRow: number, fromCol: number, value: CellValue) {
    const { rows, originalIndices } = this._processed()
    const merges = this._layout?.merges ?? []
    const edit = emptyEdit("Edit cells")
    const seen = new Set<string>()
    this._forEachSelectedCell(rows, (viewRow, col) => {
      const row = originalIndices[viewRow]
      if (row === undefined || coveringMerge(merges, row, col)) return
      const key = `${row},${col}`
      if (seen.has(key)) return
      seen.add(key)
      const after = pastedValue({ value, row: fromRow, col: fromCol }, row - fromRow, col - fromCol)
      const before = this._document.getCell(this._sheetIndex, row, col)
      if (formatCellEdit(before) === formatCellEdit(after)) return
      edit.cells.push({ sheetIndex: this._sheetIndex, row, col, before, after })
    })
    this._commit(edit)
  }

  private _handleSort(payload: {
    column: number
    direction?: string
    byColor?: boolean
  }) {
    const column = Number(payload?.column)
    if (!Number.isInteger(column) || column < 0) return

    if (payload?.byColor) {
      this._sort = { column, direction: "asc", byColor: true }
    } else if (payload?.direction) {
      const direction = payload.direction
      this._sort =
        direction === "asc" || direction === "desc"
          ? { column, direction }
          : { column, direction: "none" }
    } else {
      this._sort = cycleSort(this._sort, column)
    }

    this._invalidateAndRefresh()
  }

  private _handleFilter(payload: { column: number; filter?: ColumnFilter }) {
    const column = Number(payload?.column)
    if (!Number.isInteger(column)) return

    if (!payload.filter) this._filters.delete(column)
    else this._filters.set(column, payload.filter)

    this._selection = []
    this._invalidateAndRefresh()
  }

  /**
   * Options for the filter popup, derived from every row in the column rather
   * than the visible ones so a filtered-out value can still be re-selected.
   */
  private _sendFilterOptions(column: number) {
    if (!Number.isInteger(column)) return
    const from = this._pinnedRows()
    this._post("filterOptions", {
      column,
      values: getColumnValues(this._allRows, column, this._styleLookup, from),
      colors: getColumnColors(this._allRows.length, column, this._styleLookup, from),
      current: this._filters.get(column) ?? null,
    })
  }

  private _handleStyleChange(payload: {
    type:
      | "bold"
      | "italic"
      | "underline"
      | "fill"
      | "fontColor"
      | "clearFill"
      | "clearFormat"
      | "align"
      | "valign"
      | "wrap"
      | "numFmt"
      | "decimals"
      | "borders"
      | "fontName"
      | "fontSize"
    color?: string
    fontName?: unknown
    size?: unknown
    align?: "left" | "center" | "right"
    valign?: unknown
    numFmt?: unknown
    delta?: unknown
    mode?: unknown
    wrap?: unknown
  }) {
    // Keyboard shortcuts arrive here even though the buttons are hidden.
    if (this._isCsv) return
    if (this._selection.length === 0) return

    const { originalIndices, rows } = this._processed()
    const LABELS: Record<string, string> = {
      bold: "Toggle bold",
      italic: "Toggle italic",
      underline: "Toggle underline",
      fill: "Change fill",
      fontColor: "Change text colour",
      clearFill: "Clear fill",
      clearFormat: "Clear formatting",
      align: "Change alignment",
      valign: "Change vertical alignment",
      wrap: "Toggle text wrapping",
      numFmt: "Change number format",
      decimals: "Change decimal places",
      borders: "Change borders",
      fontName: "Change font",
      fontSize: "Change font size",
    }
    const edit = emptyEdit(LABELS[payload.type] ?? "Change formatting")
    const seen = new Set<string>()

    // Toggles apply to the whole selection as a group: if any selected cell
    // lacks the attribute, every cell gains it. Otherwise every cell loses it.
    const toggles = ["bold", "italic", "underline"] as const
    type Toggle = (typeof toggles)[number]
    const isToggle = (toggles as readonly string[]).includes(payload.type)
    let enable = false
    if (isToggle) {
      const attribute = payload.type as Toggle
      enable = this._eachSelectedCell(rows, (viewRow, col) => {
        const originalRow = originalIndices[viewRow]
        return !this._styleLookup(originalRow, col)?.[attribute]
      })
    }

    const color =
      payload.type === "fill" || payload.type === "fontColor"
        ? sanitizeHexColor(payload.color)
        : undefined
    if ((payload.type === "fill" || payload.type === "fontColor") && !color) return

    const valign = ["top", "middle", "bottom"].includes(payload.valign as string)
      ? (payload.valign as "top" | "middle" | "bottom")
      : undefined
    if (payload.type === "valign" && !valign) return
    // A format code is display-only text, but it comes from the webview.
    const numFmt = typeof payload.numFmt === "string" ? payload.numFmt.slice(0, 120) : undefined
    if (payload.type === "numFmt" && numFmt === undefined) return
    const delta = payload.delta === 1 || payload.delta === -1 ? payload.delta : undefined
    if (payload.type === "decimals" && !delta) return
    const defaults = this._document.model.defaultFont ?? DEFAULT_FONT
    // null (or the default's name) goes back to the workbook default.
    const fontName = payload.fontName === null ? null : isSafeFontName(payload.fontName) ? payload.fontName : undefined
    if (payload.type === "fontName" && fontName === undefined) return
    const fontSize = Math.round(Number(payload.size) * 2) / 2
    if (payload.type === "fontSize" && !(fontSize >= 1 && fontSize <= 409)) return
    const WRAP_MODES = ["overflow", "wrap", "clip"]
    const BORDER_MODES = ["all", "inner", "horizontal", "vertical", "outer", "left", "top", "right", "bottom", "clear"]
    const borderMode = BORDER_MODES.includes(payload.mode as string) ? (payload.mode as string) : undefined
    if (payload.type === "borders" && !borderMode) return
    const wrapOn =
      typeof payload.wrap === "boolean"
        ? payload.wrap
        : payload.type === "wrap" &&
          this._eachSelectedCell(rows, (viewRow, col) => !this._styleLookup(originalIndices[viewRow], col)?.wrap)

    // Clicking the active alignment button clears it, matching the toggles.
    let align = payload.align
    if (payload.type === "align" && align) {
      const allAligned = !this._eachSelectedCell(rows, (viewRow, col) => {
        const originalRow = originalIndices[viewRow]
        return this._styleLookup(originalRow, col)?.align !== align
      })
      if (allAligned) align = undefined
    }

    this._forEachSelectedCell(rows, (viewRow, col, range) => {
      const originalRow = originalIndices[viewRow]
      if (originalRow === undefined) return
      const key = `${originalRow},${col}`
      if (seen.has(key)) return
      seen.add(key)

      const before = this._styleLookup(originalRow, col)
      let after: CellStyle = { ...(before ?? {}) }

      switch (payload.type) {
        case "bold":
        case "italic":
        case "underline":
          after[payload.type as Toggle] = enable
          break
        case "fill":
          after.bgColor = color
          break
        case "fontColor":
          after.fontColor = color
          break
        case "fontName":
          if (fontName && fontName !== defaults.name) after.fontName = fontName
          else delete after.fontName
          break
        case "fontSize":
          if (fontSize !== defaults.size) after.fontSize = fontSize
          else delete after.fontSize
          break
        case "clearFill":
          delete after.bgColor
          break
        case "align":
          if (align) after.align = align
          else delete after.align
          break
        case "valign":
          after.valign = valign
          break
        case "wrap":
          // The toolbar menu names a mode; the bare toggle only flips wrapping.
          if (WRAP_MODES.includes(payload.mode as string)) {
            after.wrap = payload.mode === "wrap"
            after.clip = payload.mode === "clip"
          } else {
            after.wrap = wrapOn
            if (wrapOn) delete after.clip
          }
          break
        case "numFmt":
          if (numFmt) after.numFmt = numFmt
          else delete after.numFmt
          break
        case "decimals":
          after.numFmt = adjustDecimals(
            after.numFmt,
            delta as 1 | -1,
            resolvedValue(this._document.getCell(this._sheetIndex, originalRow, col)),
          )
          break
        case "borders":
          after.borders = bordersFor(borderMode as string, after.borders, viewRow, col, range)
          if (!after.borders) delete after.borders
          break
        case "clearFormat":
          // A date keeps its format: without one Excel shows the serial number.
          after = before?.numFmt && isDate(resolvedValue(this._document.getCell(this._sheetIndex, originalRow, col)))
            ? { numFmt: before.numFmt }
            : {}
          // A note is content, not formatting.
          if (before?.note) after.note = before.note
          break
      }
      if (!after.wrap) delete after.wrap
      if (!after.clip) delete after.clip
      if (!after.valign) delete after.valign

      if (!after.bold) delete after.bold
      if (!after.italic) delete after.italic
      if (!after.underline) delete after.underline

      edit.styles.push({
        sheetIndex: this._sheetIndex,
        row: originalRow,
        col,
        before: before ? { ...before } : undefined,
        after: isEmptyStyle(after) ? undefined : after,
      })
    })

    this._commit(edit)
  }

  private _forEachSelectedCell(
    rows: CellValue[][],
    visit: (viewRow: number, col: number, range: MergeRange) => void,
  ) {
    const width = this._document.activeSheet?.colCount ?? 0
    for (const range of this._selection) {
      const startRow = Math.max(0, Math.min(range.startRow, range.endRow))
      const endRow = Math.min(rows.length - 1, Math.max(range.startRow, range.endRow))
      const startCol = Math.max(0, Math.min(range.startCol, range.endCol))
      const endCol = Math.min(width - 1, Math.max(range.startCol, range.endCol))
      const bounds = { top: startRow, bottom: endRow, left: startCol, right: endCol }
      for (let row = startRow; row <= endRow; row++) {
        for (let col = startCol; col <= endCol; col++) visit(row, col, bounds)
      }
    }
  }

  /** True when `predicate` holds for at least one selected cell. */
  private _eachSelectedCell(
    rows: CellValue[][],
    predicate: (viewRow: number, col: number) => boolean,
  ): boolean {
    let result = false
    this._forEachSelectedCell(rows, (row, col) => {
      if (!result && predicate(row, col)) result = true
    })
    return result
  }


  /**
   * Insert or delete rows/columns around the current selection.
   *
   * Row indices arrive in view coordinates. Sorting or filtering makes the view
   * order differ from the sheet order, so a structural change is only meaningful
   * against an unfiltered, unsorted view.
   */

  // -------------------------------------------------------------- find/replace

  private _searchOptions(payload: any): SearchOptions {
    return {
      query: String(payload?.query ?? ""),
      matchCase: !!payload?.matchCase,
      wholeCell: !!payload?.wholeCell,
    }
  }

  /**
   * Search the visible rows, so filtered-out cells are never navigated to.
   * With `allSheets`, the other shown sheets follow in tab order from this
   * one; their rows are sheet rows, since switching clears the filters.
   */
  private _handleFind(payload: any) {
    const options = this._searchOptions(payload)
    const current = this._sheetIndex
    const { rows } = this._processed()
    const first = findMatches(rows, options)
    const matches: { row: number; col: number; sheet: number }[] =
      first.matches.map((m) => ({ ...m, sheet: current }))
    let truncated = first.truncated
    if (payload?.allSheets) {
      for (const sheet of this._otherSheets()) {
        if (truncated) break
        const found = findMatches(this._document.model.sheets[sheet].rows, options)
        for (const m of found.matches) {
          if (matches.length >= MATCH_LIMIT) {
            truncated = true
            break
          }
          matches.push({ ...m, sheet })
        }
        truncated ||= found.truncated
      }
    }
    this._post("findResults", { matches, truncated, query: options.query })
  }

  /** The shown sheets after the active one, in tab order, wrapping round. */
  private _otherSheets(): number[] {
    const model = this._document.model
    const order = sheetOrder(model)
    const at = order.indexOf(this._sheetIndex)
    // Hidden sheets have no tab to switch to, so find skips them.
    return [...order.slice(at + 1), ...order.slice(0, Math.max(0, at))].filter(
      (index) => model.sheets[index].layout.visibility === "visible",
    )
  }

  private _handleReplace(payload: any) {
    const options = this._searchOptions(payload)
    if (options.query === "") return

    const replacement = String(payload?.replacement ?? "")
    const all = !!payload?.all
    const { rows, originalIndices } = this._processed()

    const targets: { row: number; col: number }[] = all
      ? findMatches(rows, options).matches
      : Number.isInteger(payload?.row) && Number.isInteger(payload?.col)
        ? [{ row: payload.row, col: payload.col }]
        : []

    const edit = emptyEdit(all ? "Replace all" : "Replace")
    for (const target of targets) {
      const originalRow = originalIndices[target.row]
      if (originalRow === undefined) continue

      const before = this._document.getCell(this._sheetIndex, originalRow, target.col)
      const text = replaceInCell(before, options, replacement)
      if (text === null) continue

      const after = coerceInput(text)
      if (formatCellEdit(before) === formatCellEdit(after)) continue
      edit.cells.push({
        sheetIndex: this._sheetIndex,
        row: originalRow,
        col: target.col,
        before,
        after,
      })
    }

    if (all && payload?.allSheets) {
      for (const sheetIndex of this._otherSheets()) {
        this._document.model.sheets[sheetIndex].rows.forEach((cells, row) =>
          cells.forEach((before, col) => {
            const text = replaceInCell(before, options, replacement)
            if (text === null) return
            const after = coerceInput(text)
            if (formatCellEdit(before) === formatCellEdit(after)) return
            edit.cells.push({ sheetIndex, row, col, before, after })
          }),
        )
      }
    }

    if (edit.cells.length === 0) {
      this._post("replaceDone", { replaced: 0 })
      return
    }

    this._commit(edit)
    this._post("replaceDone", { replaced: edit.cells.length })
  }

  private _handleStructural(payload: {
    kind: StructuralKind
    at?: number
    count?: number
    to?: number
    /** Deletes only: several separate runs, removed as one undo step. */
    blocks?: { at?: number; count?: number }[]
  }) {
    const kind = payload?.kind
    if (kind === "moveRows" || kind === "moveCols") {
      this._handleMove(kind, payload)
      return
    }
    if (
      kind !== "insertRows" &&
      kind !== "deleteRows" &&
      kind !== "insertCols" &&
      kind !== "deleteCols"
    ) {
      return
    }

    const isRowOp = kind === "insertRows" || kind === "deleteRows"

    if (isRowOp && (this._filters.size > 0 || this._sort)) {
      vscode.window.showWarningMessage(
        "Clear the sort and filters before inserting or deleting rows.",
      )
      return
    }

    const sheet = this._document.activeSheet
    if (!sheet) return

    const deleting = kind.startsWith("delete")
    const blocks = deleting && Array.isArray(payload.blocks) ? payload.blocks : [payload]
    const ops: { at: number; count: number }[] = []
    let removed = 0
    let limit = 0
    for (const block of [...blocks].sort((a, b) => Number(b.at) - Number(a.at))) {
      limit = isRowOp ? sheet.rows.length : sheet.colCount
      let at = Math.max(0, Number(block.at) || 0)
      let count = Math.max(1, Number(block.count) || 1)

      if (isRowOp) {
        // Rows arrive as view rows; collapsed groups make those differ from
        // sheet rows even without a sort or filter.
        const { originalIndices } = this._processed()
        const first = originalIndices[at]
        if (kind === "deleteRows") {
          const last = originalIndices[Math.min(at + count, originalIndices.length) - 1]
          if (first === undefined || last === undefined) return
          count = last - first + 1
        }
        at = first ?? limit
      }
      at = Math.min(at, limit)

      if (kind === "deleteRows" || kind === "deleteCols") {
        if (at >= limit) return
        // Never leave a sheet with no columns at all.
        removed += count
        if (kind === "deleteCols" && removed >= sheet.colCount) {
          vscode.window.showWarningMessage("A sheet must keep at least one column.")
          return
        }
      }

      const span = kind.startsWith("delete") ? Math.min(count, limit - at) : count
      if (splitsMerge(sheet.layout.merges, kind, at, span)) {
        vscode.window.showWarningMessage(
          "This would split merged cells, which isn't supported yet.",
        )
        return
      }
      ops.push({ at, count: deleting ? Math.min(count, limit - at) : count })
    }
    if (ops.length === 0) return

    const edit = emptyEdit(
      {
        insertRows: "Insert rows",
        deleteRows: "Delete rows",
        insertCols: "Insert columns",
        deleteCols: "Delete columns",
      }[kind],
    )
    for (const op of ops) edit.structural.push({ sheetIndex: this._sheetIndex, kind, ...op })

    this._selection = []
    this._commit(edit)
  }

  /** Drag and drop of whole rows or columns; rows arrive as view rows. */
  private _handleMove(
    kind: "moveRows" | "moveCols",
    payload: { at?: number; count?: number; to?: number },
  ) {
    const sheet = this._document.activeSheet
    if (!sheet) return
    if (this._filters.size > 0 || this._sort) {
      vscode.window.showWarningMessage("Clear the sort and filters before moving rows or columns.")
      return
    }
    const view = { at: Number(payload.at), count: Number(payload.count), to: Number(payload.to) }
    if (![view.at, view.count, view.to].every((n) => Number.isInteger(n) && n >= 0) || view.count < 1) return

    let { at, count, to } = view
    let limit = sheet.colCount
    if (kind === "moveRows") {
      const { originalIndices } = this._processed()
      limit = sheet.rows.length
      const first = originalIndices[view.at]
      const last = originalIndices[view.at + view.count - 1]
      if (first === undefined || last === undefined) return
      at = first
      count = last - first + 1
      to = originalIndices[view.to] ?? limit
    }
    if (at + count > limit || to > limit || (to >= at && to <= at + count)) return
    const rows = kind === "moveRows"
    // A merge wholly inside the block travels with it; one it cuts through can't.
    const cut = sheet.layout.merges.some((m) => {
      const [lo, hi] = rows ? [m.top, m.bottom] : [m.left, m.right]
      return lo < at + count && hi >= at && (lo < at || hi >= at + count)
    })
    if (cut || splitsMerge(sheet.layout.merges, rows ? "insertRows" : "insertCols", to, count)) {
      vscode.window.showErrorMessage(
        cut
          ? `Can't move these ${rows ? "rows" : "columns"}: they cut through merged cells. Select the whole merge or unmerge it.`
          : "Can't drop inside merged cells.",
      )
      return
    }

    const edit = emptyEdit(kind === "moveRows" ? "Move rows" : "Move columns")
    edit.structural.push({ sheetIndex: this._sheetIndex, kind, at, count, to })
    this._selection = []
    this._commit(edit)
    // The moved block stays selected, as in Sheets.
    this._panel.webview.postMessage({
      type: "selectLines",
      payload: {
        axis: kind === "moveRows" ? "row" : "col",
        at: view.to < view.at ? view.to : view.to - view.count,
        count: view.count,
      },
    })
  }

  // ------------------------------------------------------------------- layout

  /**
   * The first selected range in sheet coordinates. Rows go through the view,
   * so a range spanning a collapsed group includes the rows inside it.
   */
  private _selectedBlock(): MergeRange | undefined {
    const range = this._selection[0]
    if (!range) return undefined
    const { originalIndices } = this._processed()
    const top = originalIndices[Math.min(range.startRow, range.endRow)]
    const bottom = originalIndices[Math.max(range.startRow, range.endRow)]
    if (top === undefined || bottom === undefined) return undefined
    return {
      top: Math.min(top, bottom),
      bottom: Math.max(top, bottom),
      left: Math.min(range.startCol, range.endCol),
      right: Math.max(range.startCol, range.endCol),
    }
  }

  /**
   * Record a layout change as one undo step. CSV has nowhere to store a
   * layout, so there it only changes the view and never marks the file dirty
   * (saving would otherwise rewrite the CSV for nothing).
   */
  private _commitLayout(label: string, after: SheetLayout, cells: CellPatch[] = []) {
    const sheet = this._document.activeSheet
    if (!sheet) return
    if (this._isCsv) {
      sheet.layout = after
      this._invalidateAndRefresh()
      return
    }
    const edit = emptyEdit(label)
    edit.layouts.push({ sheetIndex: this._sheetIndex, before: cloneLayout(sheet.layout), after })
    edit.cells.push(...cells)
    this._commit(edit)
  }

  private _refuse(message: string) {
    vscode.window.showWarningMessage(message)
  }

  private async _handleLayout(payload: any) {
    const sheet = this._document.activeSheet
    if (!sheet) return
    switch (payload?.action) {
      case "freeze":
        this._freeze(payload)
        break
      case "merge":
        await this._merge(String(payload.mode))
        break
      case "group":
      case "ungroup":
        this._group(payload.axis === "col" ? "col" : "row", payload.action === "group" ? 1 : -1)
        break
      case "toggleGroup":
        this._toggleGroup(payload.axis === "col" ? "col" : "row", Number(payload.start), Number(payload.end))
        break
      case "groupsAll":
        this._toggleAllGroups(!!payload.collapse)
        break
      case "filter":
        this._toggleFilter()
        break
      case "hide":
        this._hide(payload.axis === "col" ? "col" : "row")
        break
      case "unhide":
        this._unhide(payload.axis === "col" ? "col" : "row", payload.start, payload.end)
        break
      case "resize":
        this._resize(payload.axis === "col" ? "col" : "row", payload.indices, payload.size)
        break
      case "autoFit":
        this._autoFit(payload.axis === "col" ? "col" : "row", payload.indices)
        break
    }
  }

  /** Original row or column indices covered by every selected range. */
  private _selectedIndices(axis: "row" | "col"): number[] {
    const { originalIndices } = this._processed()
    const out = new Set<number>()
    for (const range of this._selection) {
      const [a, b] = axis === "row" ? [range.startRow, range.endRow] : [range.startCol, range.endCol]
      for (let i = Math.max(0, Math.min(a, b)); i <= Math.max(a, b); i++) {
        const index = axis === "row" ? originalIndices[i] : i
        if (index !== undefined) out.add(index)
      }
    }
    return [...out]
  }

  /** View-supplied indices: rows arrive as view rows, columns as columns. */
  private _indicesFrom(axis: "row" | "col", raw: unknown): number[] {
    if (!Array.isArray(raw)) return []
    const { originalIndices } = this._processed()
    const max = axis === "row" ? originalIndices.length : (this._document.activeSheet?.colCount ?? 0)
    return raw
      .map(Number)
      .filter((i) => Number.isInteger(i) && i >= 0 && i < max)
      .map((i) => (axis === "row" ? originalIndices[i] : i))
  }

  private _hide(axis: "row" | "col") {
    const sheet = this._document.activeSheet!
    const indices = this._selectedIndices(axis)
    if (indices.length === 0) return
    const length = axis === "row" ? sheet.rows.length : sheet.colCount
    if (indices.length >= length) {
      this._refuse(`You can't hide every ${axis === "row" ? "row" : "column"}.`)
      return
    }
    const after = cloneLayout(sheet.layout)
    const hidden = axis === "row" ? after.hiddenRows : after.hiddenCols
    indices.forEach((i) => hidden.add(i))
    this._commitLayout(`Hide ${axis === "row" ? "rows" : "columns"}`, after)
  }

  /** Show hidden rows/columns in [start, end], or within the selection. */
  private _unhide(axis: "row" | "col", start: unknown, end: unknown) {
    const sheet = this._document.activeSheet!
    let from = Number(start)
    let to = Number(end)
    if (!Number.isInteger(from) || !Number.isInteger(to)) {
      const indices = this._selectedIndices(axis)
      if (indices.length === 0) return
      from = Math.min(...indices)
      to = Math.max(...indices)
    }
    const after = cloneLayout(sheet.layout)
    const hidden = axis === "row" ? after.hiddenRows : after.hiddenCols
    const levels = axis === "row" ? after.rowLevels : after.colLevels
    let changed = false
    for (let i = Math.min(from, to); i <= Math.max(from, to); i++) {
      // Rows in a collapsed group come back with the group's + button.
      if (hidden.has(i) && !(levels.get(i) ?? 0)) {
        hidden.delete(i)
        changed = true
      }
    }
    if (changed) this._commitLayout(`Unhide ${axis === "row" ? "rows" : "columns"}`, after)
  }

  /** Set (or with a null size, reset) the size of rows/columns in pixels. */
  private _resize(axis: "row" | "col", raw: unknown, size: unknown) {
    const sheet = this._document.activeSheet!
    const indices = this._indicesFrom(axis, raw)
    if (indices.length === 0) return
    const px = size === null ? null : Math.round(Number(size))
    if (px !== null && (!Number.isFinite(px) || px < 4 || px > 2000)) return
    const after = cloneLayout(sheet.layout)
    const sizes = axis === "row" ? after.rowHeights : after.colWidths
    for (const i of indices) {
      if (px === null) sizes.delete(i)
      else sizes.set(i, px)
    }
    this._commitLayout(axis === "row" ? "Resize rows" : "Resize columns", after)
  }

  /**
   * Fit to data. Columns are sized from the longest text in them (the host
   * holds every row; the webview only sees a window). Rows go back to the
   * default height, since text is one line unless it wraps.
   */
  private _autoFit(axis: "row" | "col", raw: unknown) {
    const sheet = this._document.activeSheet!
    const indices = this._indicesFrom(axis, raw)
    if (indices.length === 0) return
    const after = cloneLayout(sheet.layout)
    for (const i of indices) {
      if (axis === "row") {
        after.rowHeights.delete(i)
        continue
      }
      let longest = 0
      sheet.rows.forEach((row, r) => {
        const text = formatCellDisplay(row[i] ?? null, this._styleLookup(r, i)?.numFmt)
        const widest = Math.max(...text.split("\n").map((line) => line.length))
        if (widest > longest) longest = widest
      })
      after.colWidths.set(i, Math.min(600, Math.max(40, Math.round(longest * 7.5 + 18))))
    }
    this._commitLayout(axis === "row" ? "Resize rows" : "Resize columns", after)
  }

  /** Google Sheets' View > Freeze: a count of rows/columns, or up to the cursor. */
  private _freeze(payload: { rows?: unknown; cols?: unknown; toSelection?: "rows" | "cols" }) {
    const sheet = this._document.activeSheet!
    const after = cloneLayout(sheet.layout)
    const block = this._selectedBlock()

    if (payload.toSelection === "rows" && block) after.frozenRows = block.top + 1
    else if (payload.toSelection === "cols" && block) after.frozenCols = block.left + 1
    if (payload.rows !== undefined) after.frozenRows = Number(payload.rows)
    if (payload.cols !== undefined) after.frozenCols = Number(payload.cols)

    const valid = (n: number, max: number) => Number.isInteger(n) && n >= 0 && n <= max
    if (!valid(after.frozenRows, sheet.rows.length) || !valid(after.frozenCols, sheet.colCount)) return

    const splits = after.merges.some(
      (m) =>
        (m.top < after.frozenRows && after.frozenRows <= m.bottom) ||
        (m.left < after.frozenCols && after.frozenCols <= m.right),
    )
    if (splits) {
      this._refuse("Can't freeze part of a merged cell. Unmerge it or freeze a different row or column.")
      return
    }
    if (after.frozenRows === sheet.layout.frozenRows && after.frozenCols === sheet.layout.frozenCols) return
    this._commitLayout("Freeze", after)
  }

  private _viewIsReordered(): boolean {
    return this._activeFilters().size > 0 || !!this._sort
  }

  private async _merge(mode: string) {
    const sheet = this._document.activeSheet!
    if (this._isCsv) {
      this._refuse("CSV files can't store merged cells. Save as .xlsx to merge cells.")
      return
    }
    if (this._viewIsReordered()) {
      this._refuse("Clear the sort and filters before merging cells.")
      return
    }
    const block = this._selectedBlock()
    if (!block) return
    const after = cloneLayout(sheet.layout)

    if (mode === "unmerge") {
      after.merges = after.merges.filter((m) => !rangesIntersect(m, block))
      if (after.merges.length === sheet.layout.merges.length) return
      this._commitLayout("Unmerge cells", after)
      return
    }

    const targets: MergeRange[] = []
    if (mode === "horizontal") {
      if (block.left < block.right) {
        for (let row = block.top; row <= block.bottom; row++) targets.push({ ...block, top: row, bottom: row })
      }
    } else if (mode === "vertical") {
      if (block.top < block.bottom) {
        for (let col = block.left; col <= block.right; col++) targets.push({ ...block, left: col, right: col })
      }
    } else if (block.top < block.bottom || block.left < block.right) {
      targets.push(block)
    }
    if (targets.length === 0) return

    const inside = (m: MergeRange) =>
      m.top >= block.top && m.bottom <= block.bottom && m.left >= block.left && m.right <= block.right
    if (after.merges.some((m) => rangesIntersect(m, block) && !inside(m))) {
      this._refuse("The selection partly overlaps a merged cell. Select the whole merged cell, or unmerge it first.")
      return
    }
    const { frozenRows, frozenCols } = after
    const crossesFreeze = (m: MergeRange) =>
      (m.top < frozenRows && frozenRows <= m.bottom) || (m.left < frozenCols && frozenCols <= m.right)
    if (targets.some(crossesFreeze)) {
      this._refuse("Can't merge frozen and non-frozen cells.")
      return
    }

    // Like Google Sheets, only each merge's top-left value survives.
    const cells: CellPatch[] = []
    for (const target of targets) {
      for (let row = target.top; row <= target.bottom; row++) {
        for (let col = target.left; col <= target.right; col++) {
          if (row === target.top && col === target.left) continue
          const before = this._document.getCell(this._sheetIndex, row, col)
          if (!isBlank(before)) cells.push({ sheetIndex: this._sheetIndex, row, col, before, after: null })
        }
      }
    }
    if (cells.length > 0) {
      const merge = "Merge"
      const choice = await vscode.window.showWarningMessage(
        "Merging cells only keeps the top-left value. Merge anyway?",
        { modal: true },
        merge,
      )
      if (choice !== merge) return
    }

    after.merges = after.merges.filter((m) => !inside(m)).concat(targets)
    this._commitLayout("Merge cells", after, cells)
  }

  private _group(axis: "row" | "col", delta: 1 | -1) {
    const sheet = this._document.activeSheet!
    if (this._isCsv) {
      this._refuse("CSV files can't store groups. Save as .xlsx to group rows or columns.")
      return
    }
    if (axis === "row" && this._viewIsReordered()) {
      this._refuse("Clear the sort and filters before grouping rows.")
      return
    }
    const block = this._selectedBlock()
    if (!block) return

    const after = cloneLayout(sheet.layout)
    const levels = axis === "row" ? after.rowLevels : after.colLevels
    const hidden = axis === "row" ? after.hiddenRows : after.hiddenCols
    const [start, end] = axis === "row" ? [block.top, block.bottom] : [block.left, block.right]

    let changed = false
    for (let i = start; i <= end; i++) {
      const level = levels.get(i) ?? 0
      const next = Math.max(0, Math.min(MAX_OUTLINE_LEVEL, level + delta))
      if (next === level) continue
      changed = true
      if (next === 0) {
        levels.delete(i)
        // It was only hidden because its group was collapsed.
        hidden.delete(i)
      } else levels.set(i, next)
    }
    if (!changed) {
      if (delta > 0) this._refuse(`Groups can be nested at most ${MAX_OUTLINE_LEVEL} levels deep.`)
      return
    }
    const noun = axis === "row" ? "rows" : "columns"
    this._commitLayout(delta > 0 ? `Group ${noun}` : `Ungroup ${noun}`, after)
  }

  private _setGroupHidden(layout: SheetLayout, axis: "row" | "col", start: number, end: number, collapse: boolean) {
    const hidden = axis === "row" ? layout.hiddenRows : layout.hiddenCols
    for (let i = start; i <= end; i++) {
      if (collapse) hidden.add(i)
      else hidden.delete(i)
    }
  }

  private _toggleGroup(axis: "row" | "col", start: number, end: number) {
    const sheet = this._document.activeSheet!
    const levels = axis === "row" ? sheet.layout.rowLevels : sheet.layout.colLevels
    const group = outlineGroups(levels).find((g) => g.start === start && g.end === end)
    if (!group) return
    const after = cloneLayout(sheet.layout)
    let collapsed = true
    for (let i = start; i <= end && collapsed; i++) collapsed = isCollapsed(after, axis, i)
    this._setGroupHidden(after, axis, start, end, !collapsed)
    this._commitLayout(collapsed ? "Expand group" : "Collapse group", after)
  }

  private _toggleAllGroups(collapse: boolean) {
    const sheet = this._document.activeSheet!
    const after = cloneLayout(sheet.layout)
    for (const axis of ["row", "col"] as const) {
      const levels = axis === "row" ? after.rowLevels : after.colLevels
      for (const group of outlineGroups(levels)) {
        this._setGroupHidden(after, axis, group.start, group.end, collapse)
      }
    }
    this._commitLayout(collapse ? "Collapse all groups" : "Expand all groups", after)
  }

  /**
   * Google Sheets' "Create a filter": a selected range becomes the filter
   * range with its first row as the header. Otherwise the header is the top
   * of the block of non-blank rows around the cursor, across every column.
   */
  private _toggleFilter() {
    const sheet = this._document.activeSheet!
    const after = cloneLayout(sheet.layout)

    if (after.filter) {
      after.filter = null
      this._filters.clear()
      this._sort = null
      this._commitLayout("Remove filter", after)
      return
    }

    const block = this._selectedBlock()
    if (block && (block.top < block.bottom || block.left < block.right)) {
      after.filter = { top: block.top, left: block.left, right: block.right }
    } else {
      let top = block?.top ?? 0
      const blankRow = (row: number) => sheet.rows[row].every((cell) => isBlank(cell))
      while (top > 0 && !blankRow(top - 1)) top--
      after.filter = { top, left: 0, right: Math.max(0, sheet.colCount - 1) }
    }
    this._sort = null
    this._commitLayout("Create a filter", after)
  }

  /** `reveal` is a sheet cell (from find) to select once the sheet shows. */
  private _handleSwitchSheet(index?: number, reveal?: { row?: unknown; col?: unknown }) {
    const model = this._document.model
    if (typeof index !== "number" || !sheetOrder(model).includes(index)) return
    if (index === model.sheetIndex || model.sheets[index].layout.visibility !== "visible") return

    const sheet = model.sheets[index]
    model.sheetIndex = index
    this._shownSheet = index
    model.sheetName = sheet.name
    model.rows = sheet.rows
    model.styles = sheet.styles

    this._filters.clear()
    this._sort = null
    this._selection = []
    this._invalidateAndRefresh()

    const row = Number(reveal?.row)
    const col = Number(reveal?.col)
    if (Number.isInteger(row) && Number.isInteger(col)) {
      const view = this._processed().viewOf[row] ?? -1
      if (view >= 0) this._post("reveal", { row: view, col })
    }
  }

  private async _handleRenameFile() {
    const oldPath = this._document.model.filePath
    const oldBase = path.basename(oldPath)
    const ext = path.extname(oldPath)

    if (this._document.hasUnsavedChanges) {
      vscode.window.showWarningMessage(
        "Save your changes before renaming this file.",
      )
      return
    }

    const newName = await vscode.window.showInputBox({
      prompt: "Rename file",
      value: oldBase,
      validateInput: (value) => {
        if (!value || !value.trim()) return "File name cannot be empty"
        if (/[\\/:*?"<>|]/.test(value)) return "File name contains invalid characters"
        if (path.extname(value).toLowerCase() !== ext.toLowerCase()) {
          return `File extension must stay as ${ext}`
        }
        return null
      },
    })
    if (!newName || newName === oldBase) return

    const newUri = vscode.Uri.file(path.join(path.dirname(oldPath), newName))
    try {
      // workspace.fs.rename moves the open editor with the file.
      await vscode.workspace.fs.rename(this._document.uri, newUri, {
        overwrite: false,
      })
    } catch (error) {
      const msg = error instanceof Error ? error.message : "Unknown error"
      vscode.window.showErrorMessage(`Failed to rename file: ${msg}`)
    }
  }

  private async _handleRenameSheet(index?: number) {
    const model = this._document.model
    const sheetIndex = typeof index === "number" ? index : model.sheetIndex
    const sheet = model.sheets[sheetIndex]
    if (!sheet) return

    const newName = await vscode.window.showInputBox({
      prompt: "Rename sheet",
      value: sheet.name,
      validateInput: (value) => {
        const trimmed = value?.trim() ?? ""
        if (!trimmed) return "Sheet name cannot be empty"
        if (trimmed.length > 31) return "Sheet names are limited to 31 characters"
        if (/[\\/*?:[\]]/.test(trimmed)) {
          return "Sheet names cannot contain \\ / * ? : [ ]"
        }
        const clash = sheetOrder(model).some(
          (i) => i !== sheetIndex && model.sheets[i].name.toLowerCase() === trimmed.toLowerCase(),
        )
        if (clash) return "Another sheet already has that name"
        return null
      },
    })
    if (!newName || newName === sheet.name) return

    const edit = emptyEdit("Rename sheet")
    edit.sheetNames.push({
      sheetIndex,
      before: sheet.name,
      after: newName.trim(),
    })
    this._commit(edit)
  }

  // ----------------------------------------------------------------- clipboard

  /** Parse Excel/Sheets clipboard TSV, honouring quoted multi-line cells. */
  private _parseClipboard(text: string): string[][] {
    const rows: string[][] = []
    let row: string[] = []
    let field = ""
    let inQuotes = false

    for (let i = 0; i < text.length; i++) {
      const char = text[i]

      if (inQuotes) {
        if (char === '"') {
          if (text[i + 1] === '"') {
            field += '"'
            i++
          } else inQuotes = false
        } else field += char
        continue
      }

      if (char === '"' && field === "") inQuotes = true
      else if (char === "\t") {
        row.push(field)
        field = ""
      } else if (char === "\n" || char === "\r") {
        if (char === "\r" && text[i + 1] === "\n") i++
        row.push(field)
        rows.push(row)
        row = []
        field = ""
      } else field += char
    }

    if (field !== "" || row.length > 0) {
      row.push(field)
      rows.push(row)
    }

    // A trailing newline produces one empty row; that is the terminator.
    if (rows.length > 1) {
      const last = rows[rows.length - 1]
      if (last.length === 1 && last[0] === "") rows.pop()
    }

    return rows
  }

  private async _handleClipboard(payload: {
    action: "copy" | "cut" | "paste" | "pasteValues" | "clear"
  }) {
    if (payload.action === "paste" || payload.action === "pasteValues") {
      await this._paste(payload.action === "pasteValues")
      return
    }
    if (payload.action === "clear") {
      this._clearSelection()
      return
    }
    await this._copyOrCut(payload.action === "cut")
  }

  /** Blank every selected cell without touching the clipboard. */
  private _clearSelection() {
    if (this._selection.length === 0) return
    const { rows, originalIndices } = this._processed()
    const edit = emptyEdit("Clear cells")
    const seen = new Set<string>()

    this._forEachSelectedCell(rows, (viewRow, col) => {
      const originalRow = originalIndices[viewRow]
      if (originalRow === undefined) return
      const key = `${originalRow},${col}`
      if (seen.has(key)) return
      seen.add(key)

      const before = this._document.getCell(this._sheetIndex, originalRow, col)
      if (before === null) return
      edit.cells.push({
        sheetIndex: this._sheetIndex,
        row: originalRow,
        col,
        before,
        after: null,
      })
    })

    this._commit(edit)
  }

  private async _copyOrCut(isCut: boolean) {
    if (this._selection.length === 0) return
    const { rows, originalIndices, viewOf } = this._processed()

    // Copy the bounding box of every selected range, so a multi-range
    // selection exports as one rectangle instead of only its first range.
    let minRow = Infinity
    let maxRow = -Infinity
    let minCol = Infinity
    let maxCol = -Infinity
    this._forEachSelectedCell(rows, (row, col) => {
      minRow = Math.min(minRow, row)
      maxRow = Math.max(maxRow, row)
      minCol = Math.min(minCol, col)
      maxCol = Math.max(maxCol, col)
    })
    if (!Number.isFinite(minRow)) return

    const selected = new Set<string>()
    this._forEachSelectedCell(rows, (row, col) => selected.add(`${row},${col}`))

    // Separate rows or columns that line up are copied side by side, as in
    // Sheets; any other shape goes out as its bounding box.
    const sorted = (part: number) =>
      [...new Set([...selected].map((key) => Number(key.split(",")[part])))].sort((a, b) => a - b)
    let copyRows = sorted(0)
    let copyCols = sorted(1)
    if (selected.size !== copyRows.length * copyCols.length) {
      const span = (from: number, to: number) => Array.from({ length: to - from + 1 }, (_, i) => from + i)
      copyRows = span(minRow, maxRow)
      copyCols = span(minCol, maxCol)
    }

    const lines: string[] = []
    const edit = emptyEdit("Cut")
    const cells: ClipCell[][] = []
    const htmlCells: HtmlCell[][] = []

    for (const row of copyRows) {
      const fields: string[] = []
      const clipRow: ClipCell[] = []
      const htmlRow: HtmlCell[] = []
      cells.push(clipRow)
      htmlCells.push(htmlRow)
      for (const col of copyCols) {
        const inSelection = selected.has(`${row},${col}`)
        const value = inSelection ? (rows[row]?.[col] ?? null) : null
        const style = inSelection ? this._styleLookup(originalIndices[row], col) : undefined
        clipRow.push({ value, style, row: originalIndices[row] ?? row, col })
        const text = formatCellDisplay(value, style?.numFmt)
        htmlRow.push({ text, style })
        fields.push(
          /[\t\n\r"]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text,
        )

        if (isCut && inSelection) {
          const originalRow = originalIndices[row]
          if (originalRow === undefined) continue
          const before = this._document.getCell(this._sheetIndex, originalRow, col)
          if (before !== null) {
            edit.cells.push({
              sheetIndex: this._sheetIndex,
              row: originalRow,
              col,
              before,
              after: null,
            })
          }
        }
      }
      lines.push(fields.join("\t"))
    }

    const text = lines.join("\n")
    await vscode.env.clipboard.writeText(text)
    internalClip = { text, cells, cut: isCut }
    // The host clipboard API takes text only, so the webview adds the HTML
    // that carries merges and formats to Sheets and Excel.
    if (copyRows.length * copyCols.length <= HTML_CELL_LIMIT) {
      // Merges and sizes, renumbered to the rows and columns actually copied.
      const merges = this._viewMerges(viewOf, (top, bottom) => bottom >= minRow && top <= maxRow)
        .map((m) => {
          const rowsIn = copyRows.flatMap((row, i) => (row >= m.top && row <= m.bottom ? [i] : []))
          const colsIn = copyCols.flatMap((col, i) => (col >= m.left && col <= m.right ? [i] : []))
          return { top: rowsIn[0], bottom: rowsIn[rowsIn.length - 1], left: colsIn[0], right: colsIn[colsIn.length - 1] }
        })
        .filter((m) => m.top !== undefined && m.left !== undefined)
      const layout = this._layout
      const colWidths = copyCols.map((col) => layout?.colWidths.get(col))
      const rowHeights = copyRows.map((row) => layout?.rowHeights.get(originalIndices[row]))
      this._post("clipboardWrite", { text, html: clipboardHtml(htmlCells, merges, colWidths, rowHeights) })
    } else {
      vscode.window.showWarningMessage(
        `Copied values only: formatting is kept for up to ${HTML_CELL_LIMIT.toLocaleString("en-US")} cells.`,
      )
    }
    // History is recorded *after* reading the values but before they are
    // applied, so undo restores what was cut.
    if (isCut) this._commit(edit)
  }

  private async _paste(valuesOnly = false) {
    if (this._selection.length === 0) return
    const text = await vscode.env.clipboard.readText()
    if (!text) return

    const source = this._parseClipboard(text)
    if (source.length === 0) return
    // Our own copy is still on the clipboard: paste its formulas and formats
    // instead of the display text, as Sheets does. "Paste values" opts out.
    const clip = !valuesOnly && internalClip?.text === text ? internalClip : undefined

    const anchor = this._selection[0]
    const startRow = Math.min(anchor.startRow, anchor.endRow)
    const startCol = Math.min(anchor.startCol, anchor.endCol)

    // As in Sheets, a selection that is an exact multiple of the copied block
    // is filled with repeats of it, per axis. A cut moves once.
    const repeats = (selected: number, size: number) =>
      !clip?.cut && size > 0 && selected % size === 0 ? selected / size : 1
    // reduce, not Math.max(...spread): a wide paste would exceed the argument
    // limit and throw.
    const widest = source.reduce((max, row) => Math.max(max, row.length), 0)
    const height =
      source.length * repeats(Math.abs(anchor.endRow - anchor.startRow) + 1, source.length)
    const width = widest * repeats(Math.abs(anchor.endCol - anchor.startCol) + 1, widest)

    // A paste may extend the sheet rather than being truncated. Rows beyond the
    // current view can only be addressed when the view is the sheet itself, so
    // growth is limited to the unsorted, unfiltered case.
    const { originalIndices } = this._processed()
    const isIdentityView = this._filters.size === 0 && !this._sort
    const overflowsView = startRow + height > originalIndices.length

    const neededRows =
      overflowsView && isIdentityView
        ? Math.max(this._allRows.length, startRow + height)
        : this._allRows.length

    const neededCols = Math.max(
      this._document.activeSheet?.colCount ?? 0,
      startCol + width,
    )
    this._document.ensureSize(this._sheetIndex, neededRows, neededCols)

    // ensureSize can add rows, which changes the processed view.
    this._rowVersion++
    this._processedCache = null
    const refreshed = this._processed()

    const edit = emptyEdit(valuesOnly ? "Paste values" : "Paste")
    const written = new Set<string>()
    const write = (viewRow: number, col: number, text: string, from?: ClipCell) => {
      // Past the end of a filtered or sorted view there is no row to write to,
      // so the paste stops rather than landing somewhere arbitrary.
      const originalRow = refreshed.originalIndices[viewRow]
      if (originalRow === undefined) return
      // Overlapping selection ranges must not record the same cell twice.
      const key = `${originalRow},${col}`
      if (written.has(key)) return
      written.add(key)

      if (from && !this._isCsv) {
        const before = this._document.getStyle(this._sheetIndex, originalRow, col)
        if (JSON.stringify(before ?? null) !== JSON.stringify(from.style ?? null)) {
          edit.styles.push({ sheetIndex: this._sheetIndex, row: originalRow, col, before, after: from.style })
        }
      }
      const before = this._document.getCell(this._sheetIndex, originalRow, col)
      const after = from ? pastedValue(from, clip?.cut ? 0 : originalRow - from.row, clip?.cut ? 0 : col - from.col) : coerceInput(text)
      if (formatCellEdit(before) === formatCellEdit(after)) return
      edit.cells.push({
        sheetIndex: this._sheetIndex,
        row: originalRow,
        col,
        before,
        after,
      })
    }

    if (source.length === 1 && source[0].length === 1) {
      // A single value fills every selected cell, as in Excel.
      this._forEachSelectedCell(refreshed.rows, (viewRow, col) =>
        write(viewRow, col, source[0][0], clip?.cells[0]?.[0]),
      )
    } else {
      for (let r = 0; r < height; r++) {
        const line = source[r % source.length]
        for (let c = 0; c < width; c++) {
          if (startCol + c >= (this._document.activeSheet?.colCount ?? 0)) break
          const i = c % widest
          if (i >= line.length) continue // ragged clipboard row
          write(startRow + r, startCol + c, line[i], clip?.cells[r % source.length]?.[i])
        }
      }
    }
    // A cut pastes once; the source is already empty.
    if (clip?.cut) internalClip = undefined

    this._commit(edit)
  }

  /** Show a sheet picture in its own tab, with VS Code's image preview. */
  private async _openImage(id: string) {
    const [sheet, index] = id.split(":").map(Number)
    const src = this._document.model.sheets[sheet]?.images?.[index]?.src
    const match = src?.match(/^data:image\/(png|jpeg|gif);base64,(.*)$/)
    if (!match) return
    const name = path.basename(this._document.uri.fsPath, path.extname(this._document.uri.fsPath))
    await openTempImage(
      `${name}-sheet${sheet + 1}-image${index + 1}.${match[1]}`,
      Buffer.from(match[2], "base64"),
    )
  }

  // ------------------------------------------------------------ notes, links

  /** The selection's anchor cell, in model coordinates. */
  private _anchorCell(): { row: number; col: number } | undefined {
    const range = this._selection[0]
    if (!range) return undefined
    const row = this._processed().originalIndices[range.startRow]
    return row === undefined ? undefined : { row, col: range.startCol }
  }

  private async _editNote() {
    const at = this._anchorCell()
    if (!at) return
    if (this._isCsv) {
      this._refuse("CSV files can't store notes. Save as .xlsx to add notes.")
      return
    }
    const before = this._styleLookup(at.row, at.col)
    // shortcut: a one-line input box; a multi-line note editor needs a webview dialog.
    const text = await vscode.window.showInputBox({
      prompt: `Note for ${getColumnLetter(at.col)}${sheetRowNumber(at.row)} (empty removes it)`,
      value: before?.note ?? "",
    })
    if (text === undefined || text === (before?.note ?? "")) return
    const after: CellStyle = { ...(before ?? {}) }
    if (text.trim()) after.note = text
    else delete after.note
    const edit = emptyEdit(text.trim() ? "Edit note" : "Remove note")
    edit.styles.push({
      sheetIndex: this._sheetIndex,
      ...at,
      before,
      after: isEmptyStyle(after) ? undefined : after,
    })
    this._commit(edit)
  }

  /**
   * Add a rule to the selected block, or clear the rules touching it. New
   * rules take precedence over older ones, as in Sheets and Excel.
   */
  private async _editConditionalFormat() {
    const sheet = this._document.activeSheet
    if (!sheet) return
    if (this._isCsv) {
      this._refuse("CSV files can't store conditional formatting. Save as .xlsx to add it.")
      return
    }
    if (this._filters.size > 0 || this._sort) {
      this._refuse("Clear the sort and filters before adding conditional formatting.")
      return
    }
    const block = this._selectedBlock()
    if (!block) return
    const ref =
      `${getColumnLetter(block.left)}${sheetRowNumber(block.top)}:` +
      `${getColumnLetter(block.right)}${sheetRowNumber(block.bottom)}`

    const CLEAR = "Clear rules that touch the selection"
    const SCALE = "Color scale: red → yellow → green"
    const operators: Record<string, string> = {
      "Greater than": "greaterThan",
      "Less than": "lessThan",
      "Equal to": "equal",
      "Not equal to": "notEqual",
      "Between": "between",
      "Text contains": "containsText",
    }
    const kind = await vscode.window.showQuickPick([...Object.keys(operators), SCALE, CLEAR], {
      placeHolder: `Conditional formatting for ${ref}`,
    })
    if (kind === undefined) return

    const after = cloneLayout(sheet.layout)
    if (kind === CLEAR) {
      const touches = (format: ConditionalFormat) =>
        refBoxes(format.ref).some(
          (b) => b.top <= block.bottom && b.bottom >= block.top && b.left <= block.right && b.right >= block.left,
        )
      after.conditionalFormats = after.conditionalFormats.filter((f) => !touches(f))
      if (after.conditionalFormats.length === sheet.layout.conditionalFormats.length) return
      this._commitLayout("Clear conditional formatting", after)
      return
    }

    let rule: CfRule
    if (kind === SCALE) {
      rule = {
        type: "colorScale",
        cfvo: [{ type: "min" }, { type: "percentile", value: 50 }, { type: "max" }],
        color: [{ argb: "FFF8696B" }, { argb: "FFFFEB84" }, { argb: "FF63BE7B" }],
      }
    } else {
      const operator = operators[kind]
      const values: string[] = []
      for (const prompt of operator === "between" ? ["From", "To"] : ["Value"]) {
        const value = await vscode.window.showInputBox({ prompt: `${kind}: ${prompt.toLowerCase()}` })
        if (value === undefined || value === "") return
        values.push(value)
      }
      const preset = await vscode.window.showQuickPick(Object.keys(CF_PRESETS), { placeHolder: "Format" })
      if (preset === undefined) return
      const style = CF_PRESETS[preset]
      // Numbers compare as numbers; anything else as quoted text.
      const operand = (v: string) =>
        /^-?(\d+\.?\d*|\.\d+)$/.test(v.trim()) ? v.trim() : `"${v.replace(/"/g, '""')}"`
      rule =
        operator === "containsText"
          ? {
              type: "containsText",
              operator,
              text: values[0],
              // ExcelJS would build this formula without escaping quotes.
              formulae: [`NOT(ISERROR(SEARCH("${values[0].replace(/"/g, '""')}",${ref.split(":")[0]})))`],
              style,
            }
          : { type: "cellIs", operator, formulae: values.map(operand), style }
    }
    for (const format of after.conditionalFormats) {
      for (const r of format.rules) r.priority = (r.priority ?? 0) + 1
    }
    after.conditionalFormats.push({ ref, rules: [{ ...rule, priority: 1 }] })
    this._commitLayout("Conditional formatting", after)
  }

  /** Offer a list-validated cell's choices, like the Sheets dropdown chip. */
  private async _pickFromList() {
    const at = this._anchorCell()
    if (!at) return
    const rule = validationAt(this._document.activeSheet?.validations, at.row, at.col)
    if (!rule || coveringMerge(this._layout?.merges ?? [], at.row, at.col)) return
    const choices = this._listChoices(rule.formula)
    if (!choices) {
      this._refuse(`This dropdown reads from ${rule.formula}, which the editor can't resolve.`)
      return
    }
    const picked = await vscode.window.showQuickPick(choices, {
      placeHolder: `${getColumnLetter(at.col)}${sheetRowNumber(at.row)}`,
    })
    if (picked === undefined) return
    // A choice is text; "=..." stays text rather than becoming a formula.
    const after = picked.startsWith("=") ? picked : coerceInput(picked)
    const before = this._document.getCell(this._sheetIndex, at.row, at.col)
    if (formatCellEdit(before) === formatCellEdit(after)) return
    const edit = emptyEdit("Pick from list")
    edit.cells.push({ sheetIndex: this._sheetIndex, ...at, before, after })
    this._commit(edit)
  }

  /** Distinct display texts of a list rule, or undefined when unresolvable. */
  private _listChoices(formula: string): string[] | undefined {
    const source = listSource(formula)
    if (!source || Array.isArray(source)) return source
    const model = this._document.model
    const sheetIndex = source.sheet === undefined
      ? this._sheetIndex
      : sheetOrder(model).find((i) => model.sheets[i].name.toLowerCase() === source.sheet!.toLowerCase())
    if (sheetIndex === undefined) return undefined
    const sheet = model.sheets[sheetIndex]
    const seen = new Set<string>()
    // Bounded so a whole-column source can't stall the host.
    const bottom = Math.min(source.bottom, sheet.rows.length - 1, source.top + 9999)
    for (let row = source.top; row <= bottom; row++) {
      for (let col = source.left; col <= source.right; col++) {
        const text = formatCellDisplay(
          sheet.rows[row]?.[col] ?? null,
          this._document.getStyle(sheetIndex, row, col)?.numFmt,
        )
        if (text !== "") seen.add(text)
      }
    }
    return [...seen]
  }

  private async _editLink() {
    const at = this._anchorCell()
    if (!at) return
    if (this._isCsv) {
      this._refuse("CSV files can't store links. Save as .xlsx to add links.")
      return
    }
    const before = this._document.getCell(this._sheetIndex, at.row, at.col)
    if (isFormula(before)) {
      this._refuse("This cell holds a formula; a link would replace it.")
      return
    }
    const url = await vscode.window.showInputBox({
      prompt: "Link (http, https or mailto; empty removes it)",
      value: isHyperlink(before) ? before.hyperlink : "",
      validateInput: (value) =>
        !value.trim() || SAFE_LINK.test(value.trim())
          ? null
          : "Links must start with http://, https:// or mailto:",
    })
    if (url === undefined) return
    const text = isHyperlink(before) ? before.text : formatCellDisplay(before)
    const after: CellValue = url.trim()
      ? { text: text || url.trim(), hyperlink: url.trim() }
      : text || null
    if (JSON.stringify(before) === JSON.stringify(after)) return
    const edit = emptyEdit(url.trim() ? "Insert link" : "Remove link")
    edit.cells.push({ sheetIndex: this._sheetIndex, ...at, before, after })
    this._commit(edit)
  }

  /** Open a cell's link outside VS Code; only web and mail links. */
  private _openLink(payload: { row?: unknown; col?: unknown }) {
    const row = this._processed().originalIndices[Number(payload.row)]
    const col = Number(payload.col)
    if (row === undefined || !Number.isInteger(col)) return
    const value = this._document.getCell(this._sheetIndex, row, col)
    if (isHyperlink(value) && SAFE_LINK.test(value.hyperlink)) {
      void vscode.env.openExternal(vscode.Uri.parse(value.hyperlink))
    }
  }

  // -------------------------------------------------------------------- sheets

  /** Add, delete, duplicate or move a sheet; each is one undo step. */
  private async _handleSheet(payload: { action?: unknown; index?: unknown; delta?: unknown; color?: unknown }) {
    if (this._isCsv) {
      this._refuse("CSV files hold a single sheet. Save as .xlsx to add sheets.")
      return
    }
    const model = this._document.model
    const order = sheetOrder(model)
    const index = typeof payload.index === "number" ? payload.index : model.sheetIndex
    const position = order.indexOf(index)
    const taken = new Set(order.map((i) => model.sheets[i].name.toLowerCase()))
    const freeName = (candidate: (n: number) => string) => {
      for (let n = 1; ; n++) {
        const name = candidate(n)
        if (!taken.has(name.toLowerCase())) return name
      }
    }
    const shown = (i: number) => model.sheets[i].layout.visibility === "visible"
    const visible = order.filter(shown)
    // The visible sheet that takes over when `i` goes: the next tab, else the previous.
    const neighbour = (i: number) => {
      const at = order.indexOf(i)
      return order.slice(at + 1).find(shown) ?? order.slice(0, Math.max(0, at)).reverse().find(shown)
    }
    const withLayout = (i: number, change: Partial<SheetLayout>): LayoutPatch => {
      const before = cloneLayout(model.sheets[i].layout)
      return { sheetIndex: i, before, after: { ...cloneLayout(before), ...change } }
    }
    const commitOrder = (label: string, after: number[], active: number, cells: CellPatch[] = [], layouts: LayoutPatch[] = []) => {
      const edit = emptyEdit(label)
      edit.cells = cells
      edit.layouts = layouts
      edit.sheetOrder.push({ before: order, after, activeBefore: model.sheetIndex, activeAfter: active })
      this._filters.clear()
      this._sort = null
      this._selection = []
      this._commit(edit)
    }

    switch (payload.action) {
      case "add": {
        const sheet: SheetModel = {
          name: freeName((n) => `Sheet${order.length + n}`),
          originalName: "",
          colCount: 26,
          rows: Array.from({ length: 100 }, () => new Array<CellValue>(26).fill(null)),
          styles: new Map(),
          layout: emptyLayout(),
        }
        const added = this._document.addSheet(sheet)
        commitOrder("Add sheet", [...order, added], added)
        return
      }
      case "duplicate": {
        if (position < 0) return
        const source = model.sheets[index]
        const copy: SheetModel = {
          // Sheet names are limited to 31 characters.
          name: freeName((n) => `Copy of ${source.name}`.slice(0, 28) + (n === 1 ? "" : ` ${n}`)),
          originalName: "",
          colCount: source.colCount,
          rows: source.rows.map((row) => [...row]),
          styles: new Map(source.styles),
          layout: cloneLayout(source.layout),
        }
        const added = this._document.addSheet(copy)
        const after = [...order]
        after.splice(position + 1, 0, added)
        commitOrder("Duplicate sheet", after, added)
        return
      }
      case "move": {
        // Past the next visible tab: moving over a hidden sheet alone would look like nothing happened.
        const ahead = payload.delta === -1 ? order.slice(0, Math.max(0, position)).reverse() : order.slice(position + 1)
        const passed = ahead.find(shown)
        if (position < 0 || passed === undefined) return
        const to = order.indexOf(passed)
        const after = [...order]
        after.splice(position, 1)
        after.splice(to, 0, index)
        commitOrder("Move sheet", after, model.sheetIndex)
        return
      }
      case "delete": {
        if (position < 0) return
        if (visible.length <= 1) {
          this._refuse(order.length <= 1 ? "A workbook needs at least one sheet." : "A workbook needs at least one visible sheet.")
          return
        }
        const name = model.sheets[index].name
        const choice = await vscode.window.showWarningMessage(
          `Delete the sheet "${name}"? You can undo this until you close the file.`,
          { modal: true },
          "Delete",
        )
        if (choice !== "Delete") return
        const after = order.filter((i) => i !== index)
        // References to the sheet from the others break, as in Sheets.
        const cells: CellPatch[] = []
        for (const sheetIndex of after) {
          model.sheets[sheetIndex].rows.forEach((row, r) =>
            row.forEach((value, c) => {
              if (!isFormula(value)) return
              const formula = dropSheetInFormula(value.formula, name)
              if (formula !== value.formula) {
                cells.push({ sheetIndex, row: r, col: c, before: value, after: { formula } })
              }
            }),
          )
        }
        const active = index === model.sheetIndex ? neighbour(index)! : model.sheetIndex
        commitOrder("Delete sheet", after, active, cells)
        return
      }
      case "color": {
        const color = payload.color === null ? null : sanitizeHexColor(payload.color)
        if (position < 0 || color === undefined || (color !== null && !/^#[0-9a-f]{6}$/.test(color))) return
        if (model.sheets[index].layout.tabColor === color) return
        const edit = emptyEdit(color ? "Sheet tab colour" : "Reset sheet tab colour")
        edit.layouts.push(withLayout(index, { tabColor: color }))
        this._commit(edit)
        return
      }
      case "hide": {
        if (position < 0 || !shown(index)) return
        if (visible.length <= 1) {
          this._refuse("A workbook needs at least one visible sheet.")
          return
        }
        const patch = withLayout(index, { visibility: "hidden" })
        if (index === model.sheetIndex) {
          commitOrder("Hide sheet", order, neighbour(index)!, [], [patch])
        } else {
          // Another sheet: the active one keeps its filters and selection.
          const edit = emptyEdit("Hide sheet")
          edit.layouts.push(patch)
          this._commit(edit)
        }
        return
      }
      case "unhide": {
        const hidden = order.filter((i) => !shown(i))
        if (hidden.length === 0) return
        const picked = await vscode.window.showQuickPick(
          hidden.map((i) => ({
            label: model.sheets[i].name,
            description: model.sheets[i].layout.visibility === "veryHidden" ? "very hidden: Excel shows it only through VBA" : undefined,
          })),
          { canPickMany: true, placeHolder: "Sheets to unhide" },
        )
        // Names are unique, so the label finds the sheet.
        const indices = (picked ?? [])
          .map((item) => hidden.find((i) => model.sheets[i].name === item.label))
          .filter((i): i is number => i !== undefined)
        if (indices.length === 0) return
        commitOrder(
          indices.length === 1 ? "Unhide sheet" : "Unhide sheets",
          order,
          indices[0],
          [],
          indices.map((i) => withLayout(i, { visibility: "visible" })),
        )
        return
      }
    }
  }

  // ---------------------------------------------------------------------- fill

  /**
   * Fill `target` from `source`, both view ranges with the source at one end
   * of the target (the fill handle); or, with mode "down"/"right", fill the
   * selection from its first row or column (Ctrl+D, Ctrl+R). A one-row
   * selection fills from the row above, as in Sheets.
   */
  private _fill(payload: { mode?: unknown; source?: unknown; target?: unknown }) {
    const { originalIndices } = this._processed()
    const colCount = this._document.activeSheet?.colCount ?? 0
    const box = (raw: unknown) => {
      const r = raw as Partial<SelectionRange> | undefined
      const [a, b, c, d] = [r?.startRow, r?.endRow, r?.startCol, r?.endCol].map(Number)
      if (![a, b, c, d].every(Number.isInteger)) return undefined
      const out = { top: Math.min(a, b), bottom: Math.max(a, b), left: Math.min(c, d), right: Math.max(c, d) }
      const inside = out.top >= 0 && out.bottom < originalIndices.length && out.left >= 0 && out.right < colCount
      return inside ? out : undefined
    }

    let source: ReturnType<typeof box>
    let target: ReturnType<typeof box>
    if (payload.mode === "down" || payload.mode === "right") {
      target = box(this._selection[0])
      if (!target) return
      if (payload.mode === "down") {
        if (target.top === target.bottom) {
          if (target.top === 0) return
          target = { ...target, top: target.top - 1 }
        }
        source = { ...target, bottom: target.top }
      } else {
        if (target.left === target.right) {
          if (target.left === 0) return
          target = { ...target, left: target.left - 1 }
        }
        source = { ...target, right: target.left }
      }
    } else {
      source = box(payload.source)
      target = box(payload.target)
    }
    if (!source || !target) return

    const vertical = source.left === target.left && source.right === target.right
    const horizontal = source.top === target.top && source.bottom === target.bottom
    // The source must sit at one end of the target, along one axis only.
    if (!vertical && !horizontal) return
    if (vertical && !(source.top === target.top || source.bottom === target.bottom)) return
    if (horizontal && !(source.left === target.left || source.right === target.right)) return

    const sheet = this._sheetIndex
    const edit = emptyEdit("Fill")
    const put = (viewRow: number, col: number, srcRow: number, srcCol: number, picked: CellValue) => {
      const row = originalIndices[viewRow]
      const from = originalIndices[srcRow]
      const value = isFormula(picked)
        ? { formula: translateFormula(picked.formula, row - from, col - srcCol) }
        : picked
      const before = this._document.getCell(sheet, row, col)
      if (formatCellEdit(before) !== formatCellEdit(value)) {
        edit.cells.push({ sheetIndex: sheet, row, col, before, after: value })
      }
      const style = this._document.getStyle(sheet, from, srcCol)
      const oldStyle = this._document.getStyle(sheet, row, col)
      if (JSON.stringify(style ?? null) !== JSON.stringify(oldStyle ?? null)) {
        edit.styles.push({ sheetIndex: sheet, row, col, before: oldStyle, after: style })
      }
    }

    if (vertical) {
      for (let col = target.left; col <= target.right; col++) {
        const values: CellValue[] = []
        for (let r = source.top; r <= source.bottom; r++) {
          values.push(this._document.getCell(sheet, originalIndices[r], col))
        }
        for (let r = target.top; r <= target.bottom; r++) {
          if (r >= source.top && r <= source.bottom) continue
          const { value, index } = fillValue(values, r - source.top)
          put(r, col, source.top + index, col, value)
        }
      }
    } else {
      for (let r = target.top; r <= target.bottom; r++) {
        const values: CellValue[] = []
        for (let col = source.left; col <= source.right; col++) {
          values.push(this._document.getCell(sheet, originalIndices[r], col))
        }
        for (let col = target.left; col <= target.right; col++) {
          if (col >= source.left && col <= source.right) continue
          const { value, index } = fillValue(values, col - source.left)
          put(r, col, r, source.left + index, value)
        }
      }
    }
    this._commit(edit)
  }

  // -------------------------------------------------------------------- commit

  private _commit(edit: DocumentEdit) {
    this._document.pushEdit(edit)
    if (this._isAutoSaveEnabled && this._document.hasUnsavedChanges) {
      void vscode.commands.executeCommand("workbench.action.files.save")
    }
  }

  public reveal(column?: vscode.ViewColumn) {
    this._panel.reveal(column)
  }

  public dispose() {
    if (this._disposed) return
    this._disposed = true
    while (this._disposables.length) this._disposables.pop()?.dispose()
  }
}
