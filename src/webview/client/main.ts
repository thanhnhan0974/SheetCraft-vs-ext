// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import { addImageSources, drawImages, imageAt, setImages } from "./images"
import { getColumnLetter, sheetRowNumber } from "../../model"
import type { SelectionRange } from "./protocol"
import {
  MIN_COL_WIDTH,
  originalOf,
  MIN_ROW_HEIGHT,
  DEFAULT_ROW_HEIGHT,
  isVsCodeShortcut,
  persist,
  persisted,
  rowHeight,
  setRowHeights,
  state,
  vscode,
} from "./state"
import { beginHeaderDrag, selectLines } from "./drag"
import {
  dom,
  ensureWindow,
  refreshSelectionClasses,
  renderBody,
  renderHeaders,
  renderRowCount,
  renderSheetTabs,
} from "./render"
import {
  clearSelection,
  extendSelection,
  moveCursor,
  postSelection,
  scrollRowIntoView,
  selectAll,
  selectCell,
  selectColumn,
  selectRow,
} from "./selection"
import {
  closeFilterPopup,
  handleGlobalScroll,
  openFilterPopup,
  showFilterPopup,
} from "./filterPopup"
import {
  clearCopyMarquee,
  clipboard,
  closeContextMenu,
  openCellMenu,
  openColumnMenu,
  layout,
  openMenu,
  openRowMenu,
} from "./contextMenu"
import type { MenuItem } from "./contextMenu"
import {
  closeFind,
  handleFindResults,
  isFindOpen,
  onSheetChanged,
  openFind,
  step,
} from "./findPanel"
import type {
  ActiveCellPayload,
  AggregatesPayload,
  EditValuePayload,
  FilterOptionsPayload,
  FindResultsPayload,
  InitPayload,
  WindowPayload,
} from "./protocol"

// ------------------------------------------------------------------- messaging

window.addEventListener("message", (event) => {
  const message = event.data as { type: string; payload?: unknown }
  try {
    switch (message.type) {
      case "init":
        handleInit(message.payload as InitPayload)
        break
      case "window":
        handleWindow(message.payload as WindowPayload)
        break
      case "aggregates":
        handleAggregates(message.payload as AggregatesPayload | null)
        break
      case "filterOptions":
        showFilterPopup(message.payload as FilterOptionsPayload)
        break
      case "imageData":
        addImageSources(message.payload as Record<string, string>)
        break
      case "editValue":
        beginEdit(message.payload as EditValuePayload)
        break
      case "activeCell":
        handleActiveCell(message.payload as ActiveCellPayload | null)
        break
      case "selectLines": {
        const lines = message.payload as { axis: "row" | "col"; at: number; count: number }
        selectLines(lines.axis, lines.at, lines.count)
        break
      }
      case "findResults":
        handleFindResults(message.payload as FindResultsPayload)
        break
      case "clipboardWrite":
        writeRichClipboard(message.payload as { text: string; html: string })
        break
      case "reveal": {
        const cell = message.payload as { row: number; col: number }
        selectCell(cell.row, cell.col)
        scrollRowIntoView(cell.row)
        break
      }
    }
  } catch (error) {
    vscode.postMessage({
      type: "error",
      payload: { message: String(error), stack: (error as Error)?.stack },
    })
  }
})

function handleInit(payload: InitPayload) {
  state.colCount = payload.colCount
  state.isCsv = payload.isCsv
  document.querySelector(".toolbar")!.classList.toggle("csv", state.isCsv)
  state.encoding = payload.encoding
  state.frozenRows = payload.frozenRows
  state.frozenRowCount = payload.frozenRowCount
  state.frozenCols = payload.frozenCols
  state.filter = payload.filter
  state.colLevels = payload.colLevels
  state.colToggles = payload.colToggles
  state.hiddenCols = new Set(payload.hiddenCols)
  state.columnWidths = new Map(Object.entries(payload.colWidths).map(([col, w]) => [Number(col), w]))
  setRowHeights(payload.rowHeights)
  state.totalRows = payload.totalRows
  state.rowVersion = payload.rowVersion
  const sheetChanged = state.sheetIndex !== payload.sheetIndex
  state.sheetIndex = payload.sheetIndex
  state.sort = payload.sort
  state.activeFilters = new Set(payload.activeFilters)
  state.canEditStructure = payload.canEditStructure

  // Drop any selection that no longer exists after a filter or sheet change.
  state.ranges = state.ranges
    .map((range) => ({
      ...range,
      startRow: Math.min(range.startRow, Math.max(0, payload.totalRows - 1)),
      endRow: Math.min(range.endRow, Math.max(0, payload.totalRows - 1)),
    }))
    .filter(() => payload.totalRows > 0)
  if (state.cursor && state.cursor.r >= payload.totalRows) {
    state.cursor = payload.totalRows > 0 ? { r: payload.totalRows - 1, c: state.cursor.c } : null
  }

  dom.loading.classList.add("hidden")
  renderSheetTabs(payload.sheets, payload.sheetIndex, payload.sheetName, payload.canEditSheets)
  hiddenSheets = payload.hiddenSheets ?? 0
  if (payload.defaultFont) state.defaultFont = payload.defaultFont
  renderRowCount(payload.totalRows, payload.unfilteredRows)
  ;(document.getElementById("autoSaveToggle") as HTMLInputElement).checked =
    payload.isAutoSaveEnabled

  syncLayoutButtons()
  renderHeaders()
  setImages(payload.images)
  drawImages()
  ensureWindow(true)
  if (sheetChanged) onSheetChanged()
}

function handleWindow(payload: WindowPayload) {
  // Ignore a window computed against data we have already moved past.
  if (payload.rowVersion !== state.rowVersion) return
  state.pendingWindow = null
  state.windowStart = payload.start
  state.windowRows = payload.rows
  state.windowStyles = payload.styles
  state.windowOriginalIndices = payload.originalIndices
  state.frozenData = payload.frozenRows
  state.frozenOriginalIndices = payload.frozenOriginalIndices
  state.merges = payload.merges
  state.outline = payload.outline
  state.unhide = payload.unhide
  state.numeric = new Set(payload.numeric)
  state.links = new Set(payload.links)
  state.dropdowns = new Set(payload.dropdowns)
  state.windowVersion = payload.rowVersion
  renderHeaders()
  renderBody()
  drawImages()
}

const IDLE_HINT =
  "Double-click or F2 to edit · right-click a row or column header to insert or delete"

function handleAggregates(payload: AggregatesPayload | null) {
  if (!payload) {
    dom.agg.classList.add("hidden")
    dom.selInfo.textContent = IDLE_HINT
    return
  }
  dom.agg.classList.remove("hidden")
  const stats: string[] = [`COUNT ${payload.count}`]
  if (payload.numericCount > 0) {
    stats.unshift(`SUM ${payload.sum}`, `AVG ${payload.avg}`)
    stats.push(`MIN ${payload.min}`, `MAX ${payload.max}`)
  }
  dom.agg.textContent = stats.join("   ·   ")

  const cells = state.ranges.reduce(
    (total, range) =>
      total +
      (Math.abs(range.endRow - range.startRow) + 1) *
        (Math.abs(range.endCol - range.startCol) + 1),
    0,
  )
  dom.selInfo.textContent = `${cells.toLocaleString()} cell${cells === 1 ? "" : "s"} selected`
}


// ---------------------------------------------------------------- formula bar

const cellRef = document.getElementById("cellRef") as HTMLSpanElement
const formulaInput = document.getElementById("formulaInput") as HTMLTextAreaElement

let activeCell: ActiveCellPayload | null = null

function handleActiveCell(payload: ActiveCellPayload | null) {
  activeCell = payload

  if (!payload) {
    cellRef.innerHTML = "&nbsp;"
    formulaInput.value = ""
    formulaInput.disabled = true
    syncFormatButtons(null)
    return
  }

  cellRef.textContent = payload.ref
  formulaInput.disabled = false
  // Don't fight the user while they are typing in the bar.
  if (document.activeElement !== formulaInput) formulaInput.value = payload.text
  syncFormatButtons(payload.style)
}

/** Light up the toolbar toggles that apply to the anchor cell. */
function syncFormatButtons(style: ActiveCellPayload["style"]) {
  const set = (id: string, on: boolean) =>
    document.getElementById(id)?.classList.toggle("active", on)

  set("boldBtn", !!style?.bold)
  set("italicBtn", !!style?.italic)
  set("underlineBtn", !!style?.underline)
  set("alignLeftBtn", style?.align === "left")
  set("alignCenterBtn", style?.align === "center")
  set("alignRightBtn", style?.align === "right")
  // Don't overwrite what the user is typing.
  if (document.activeElement !== fontNameInput) fontNameInput.value = style?.fontName ?? state.defaultFont.name
  if (document.activeElement !== fontSizeInput) fontSizeInput.value = String(style?.fontSize ?? state.defaultFont.size)
}

/** A textarea has no CR, so compare against the text as it would show it. */
const unchanged = (value: string, original: string) => value === original.replace(/\r\n?/g, "\n")

/** Sheets: Alt+Enter starts a new line inside the cell. */
function insertNewline(box: HTMLTextAreaElement) {
  box.setRangeText("\n", box.selectionStart, box.selectionEnd, "end")
  box.dispatchEvent(new Event("input"))
}

formulaInput.onkeydown = (event) => {
  if (event.key === "Enter" && event.altKey) {
    event.preventDefault()
    insertNewline(formulaInput)
  } else if (event.key === "Enter") {
    event.preventDefault()
    const all = event.ctrlKey || event.metaKey
    if (activeCell && (all || !unchanged(formulaInput.value, activeCell.text))) {
      vscode.postMessage({
        type: "edit",
        payload: {
          row: activeCell.row,
          col: activeCell.col,
          value: formulaInput.value,
          all,
        },
      })
    }
    dom.grid.focus()
  } else if (event.key === "Escape") {
    event.preventDefault()
    if (activeCell) formulaInput.value = activeCell.text
    dom.grid.focus()
  }
  if (!isVsCodeShortcut(event)) event.stopPropagation()
}

formulaInput.onblur = () => {
  // Abandon an uncommitted edit rather than guessing the user meant to save it.
  if (activeCell) formulaInput.value = activeCell.text
}

// -------------------------------------------------------------------- editing

let editor: HTMLTextAreaElement | null = null
/** The text the editor opened with, to skip writing back an untouched cell. */
let editorOriginal: string | null = null

function requestEdit(row: number, col: number, seed?: string) {
  if (editor) commitEdit()
  state.editing = { row, col }
  pendingSeed = seed
  vscode.postMessage({ type: "requestEditValue", payload: { row, col } })
}

let pendingSeed: string | undefined

function beginEdit(payload: EditValuePayload) {
  if (
    !state.editing ||
    state.editing.row !== payload.row ||
    state.editing.col !== payload.col
  ) {
    return
  }

  const cell = dom.grid.querySelector<HTMLElement>(
    `td.cell[data-row="${payload.row}"][data-col="${payload.col}"]`,
  )
  if (!cell) {
    state.editing = null
    return
  }

  const rect = cell.getBoundingClientRect()
  const input = document.createElement("textarea")
  editorOriginal = pendingSeed === undefined ? payload.text : null
  input.className = "edit-input"
  input.value = pendingSeed ?? payload.text
  input.style.top = `${rect.top}px`
  input.style.left = `${rect.left}px`
  document.body.appendChild(input)
  // Like Sheets: the box grows over its neighbours, sideways first, then down.
  const fit = () => {
    input.style.whiteSpace = "pre"
    input.style.width = `${rect.width}px`
    input.style.height = `${rect.height}px`
    const width = Math.min(input.scrollWidth + 4, window.innerWidth - rect.left - 4)
    input.style.width = `${Math.max(rect.width, width)}px`
    input.style.whiteSpace = "pre-wrap"
    const height = Math.min(input.scrollHeight + 4, window.innerHeight - rect.top - 4)
    input.style.height = `${Math.max(rect.height, height)}px`
  }
  input.oninput = fit
  fit()
  input.focus()
  if (pendingSeed === undefined) input.select()
  else input.setSelectionRange(input.value.length, input.value.length)
  pendingSeed = undefined
  editor = input

  input.onblur = () => commitEdit()
  input.onkeydown = (event) => {
    if (event.key === "Enter" && event.altKey) {
      event.preventDefault()
      insertNewline(input)
    } else if (event.key === "Enter" && (event.ctrlKey || event.metaKey)) {
      // Sheets: Ctrl+Enter writes the value into the whole selection.
      event.preventDefault()
      commitEdit(true)
    } else if (event.key === "Enter") {
      event.preventDefault()
      commitEdit()
      moveCursor(event.shiftKey ? -1 : 1, 0)
    } else if (event.key === "Tab") {
      event.preventDefault()
      commitEdit()
      moveCursor(0, event.shiftKey ? -1 : 1)
    } else if (event.key === "Escape") {
      event.preventDefault()
      cancelEdit()
    }
    if (!isVsCodeShortcut(event)) event.stopPropagation()
  }
}

function commitEdit(all = false) {
  if (!editor || !state.editing) return
  const { row, col } = state.editing
  const value = editor.value
  editor.onblur = null
  editor.remove()
  editor = null
  state.editing = null
  if (!all && editorOriginal !== null && unchanged(value, editorOriginal)) return
  vscode.postMessage({ type: "edit", payload: { row, col, value, all } })
}

function cancelEdit() {
  if (!editor) return
  editor.onblur = null
  editor.remove()
  editor = null
  state.editing = null
  dom.grid.focus()
}

/** Clear every selected cell (Delete / Backspace). */
function clearSelectedCells() {
  if (state.ranges.length === 0) return
  vscode.postMessage({ type: "clipboard", payload: { action: "clear" } })
}

// --------------------------------------------------------------------- resize

function beginResize(event: MouseEvent, handle: HTMLElement) {
  const colAttr = handle.dataset.col
  if (colAttr !== undefined) {
    const col = Number(colAttr)
    const th = dom.head.querySelector<HTMLElement>(`th[data-col="${col}"]`)
    state.resizing = {
      type: "col",
      index: col,
      start: event.clientX,
      size: th?.offsetWidth ?? 120,
      handle,
    }
  } else {
    const row = Number(handle.closest<HTMLElement>("td.row-header")?.dataset.row)
    state.resizing = {
      type: "row",
      index: row,
      start: event.clientY,
      size: rowHeight(row),
      handle,
    }
  }
  handle.classList.add("active")
  document.body.style.cursor = state.resizing.type === "col" ? "col-resize" : "row-resize"
  event.preventDefault()
  event.stopPropagation()
}

function handleResizeMove(event: MouseEvent) {
  const resizing = state.resizing
  if (!resizing) return
  event.preventDefault()

  // A live preview only; the size is committed as one undoable edit on release.
  if (resizing.type === "col") {
    const next = Math.max(MIN_COL_WIDTH, resizing.size + (event.clientX - resizing.start))
    state.columnWidths.set(resizing.index, Math.round(next))
    applyColumnWidth(resizing.index)
  } else {
    const next = Math.max(MIN_ROW_HEIGHT, resizing.size + (event.clientY - resizing.start))
    const tr = resizing.handle.closest("tr")
    if (tr) tr.style.height = `${Math.round(next)}px`
  }
}

/** The dragged row/column, plus every other one in a whole-line selection with it. */
function resizeTargets(axis: "row" | "col", index: number): number[] {
  const whole = axis === "row" ? isSelectedRow(index) : isSelectedColumn(index)
  if (!whole) return [index]
  const out = new Set<number>()
  for (const range of state.ranges) {
    const [a, b] = axis === "row" ? [range.startRow, range.endRow] : [range.startCol, range.endCol]
    for (let i = Math.min(a, b); i <= Math.max(a, b); i++) out.add(i)
  }
  return [...out]
}

function applyColumnWidth(col: number) {
  const width = state.columnWidths.get(col) ?? 120
  const css = `${width}px`
  document
    .querySelectorAll<HTMLElement>(`th[data-col="${col}"], td[data-col="${col}"]`)
    .forEach((element) => {
      element.style.width = css
      element.style.minWidth = css
      element.style.maxWidth = css
    })
}

function endResize() {
  if (!state.resizing) return
  state.resizing.handle.classList.remove("active")
  document.body.style.cursor = ""
  const { type, index, size, handle } = state.resizing
  state.resizing = null
  const moved =
    type === "col"
      ? state.columnWidths.get(index) ?? size
      : parseFloat(handle.closest("tr")?.style.height ?? "") || size
  if (Math.round(moved) === Math.round(size)) return
  layout({ action: "resize", axis: type, indices: resizeTargets(type, index), size: Math.round(moved) })
}

// --------------------------------------------------------------------- events

/**
 * The Element an event fired on, or null.
 *
 * `event.target` is not always an Element (it can be `document` or a text
 * node), and calling `.closest()` on one of those throws, which would abort the
 * handler and leave popups stuck open.
 */
function elementFrom(event: Event): HTMLElement | null {
  const target = event.target
  // SVG icons (the filter button) are Elements but not HTMLElements; closest()
  // and the lookups below work the same on them.
  return target instanceof Element ? (target as HTMLElement) : null
}

dom.grid.addEventListener("mousedown", (event) => {
  const target = elementFrom(event)
  if (!target) return
  // A right-click leaves the selection to the context menu.
  if (event.button === 2) {
    event.preventDefault()
    return
  }
  if (target.closest(".col-resizer, .row-resizer")) {
    beginResize(event, target.closest(".col-resizer, .row-resizer") as HTMLElement)
    return
  }
  if (target.closest(".filter-icon, .dd-arrow, .col-menu, .group-toggle, .unhide")) return

  closeFilterPopup()
  closeContextMenu()
  event.preventDefault()
  dom.grid.focus()

  if (target.closest("#selectAll") || target.closest("th.corner")) {
    selectAll()
    return
  }

  const cell = target.closest<HTMLElement>("td.cell")
  // Ctrl+click follows a link, as in Excel; a plain click selects.
  if (cell?.classList.contains("link") && (event.ctrlKey || event.metaKey)) {
    vscode.postMessage({ type: "openLink", payload: { row: Number(cell.dataset.row), col: Number(cell.dataset.col) } })
    return
  }
  if (cell?.classList.contains("fill-corner") && onFillHandle(cell, event)) {
    state.fillRange = { ...state.ranges[0] }
    refreshSelectionClasses()
    return
  }
  if (cell) {
    state.isDragging = true
    selectCell(
      Number(cell.dataset.row),
      Number(cell.dataset.col),
      event.shiftKey,
      event.ctrlKey || event.metaKey,
    )
    return
  }

  if (event.button !== 0) return
  const rowHeader = target.closest<HTMLElement>("td.row-header")
  if (rowHeader) {
    beginHeaderDrag("row", Number(rowHeader.dataset.row), event)
    return
  }

  const header = target.closest<HTMLElement>("th[data-col]")
  if (header) beginHeaderDrag("col", Number(header.dataset.col), event)
})

dom.grid.addEventListener("contextmenu", (event) => {
  const target = elementFrom(event)
  event.preventDefault()
  if (!target) return

  const image = imageAt(event.clientX, event.clientY)
  if (image) {
    const view = () => vscode.postMessage({ type: "openImage", payload: { id: image } })
    openMenu([{ label: "View Image", action: view }], event.clientX, event.clientY)
    return
  }

  const rowHeader = target.closest<HTMLElement>("td.row-header")
  if (rowHeader) {
    const row = Number(rowHeader.dataset.row)
    if (!isSelectedRow(row)) selectRow(row)
    openRowMenu(row, event.clientX, event.clientY)
    return
  }

  const header = target.closest<HTMLElement>("th[data-col]")
  if (header) {
    const col = Number(header.dataset.col)
    if (!isSelectedColumn(col)) selectColumn(col)
    openColumnMenu(col, event.clientX, event.clientY)
    return
  }

  const cell = target.closest<HTMLElement>("td.cell")
  if (cell) {
    const row = Number(cell.dataset.row)
    const col = Number(cell.dataset.col)
    // Preserve an existing selection the click falls inside.
    const inSelection = state.ranges.some(
      (range) =>
        row >= Math.min(range.startRow, range.endRow) &&
        row <= Math.max(range.startRow, range.endRow) &&
        col >= Math.min(range.startCol, range.endCol) &&
        col <= Math.max(range.startCol, range.endCol),
    )
    if (!inSelection) selectCell(row, col)
    openCellMenu(event.clientX, event.clientY)
  }
})

/** Is this row already part of a whole-row selection? */
function isSelectedRow(row: number): boolean {
  return state.ranges.some(
    (range) =>
      row >= Math.min(range.startRow, range.endRow) &&
      row <= Math.max(range.startRow, range.endRow) &&
      Math.min(range.startCol, range.endCol) === 0 &&
      Math.max(range.startCol, range.endCol) >= state.colCount - 1,
  )
}

/** Is this column already part of a whole-column selection? */
function isSelectedColumn(col: number): boolean {
  return state.ranges.some(
    (range) =>
      col >= Math.min(range.startCol, range.endCol) &&
      col <= Math.max(range.startCol, range.endCol) &&
      Math.min(range.startRow, range.endRow) === 0 &&
      Math.max(range.startRow, range.endRow) >= state.totalRows - 1,
  )
}

/** Is the pointer on the handle drawn in the corner cell's bottom-right? */
function onFillHandle(cell: HTMLElement, event: MouseEvent): boolean {
  const box = cell.getBoundingClientRect()
  return event.clientX >= box.right - 8 && event.clientY >= box.bottom - 8
}

/**
 * The fill target for a drag to (row, col): the selection grown along the
 * axis the pointer has left it by the most, as in Sheets.
 */
function fillTarget(row: number, col: number): SelectionRange {
  const range = state.ranges[0]
  const top = Math.min(range.startRow, range.endRow)
  const bottom = Math.max(range.startRow, range.endRow)
  const left = Math.min(range.startCol, range.endCol)
  const right = Math.max(range.startCol, range.endCol)
  const dRow = row < top ? top - row : row > bottom ? row - bottom : 0
  const dCol = col < left ? left - col : col > right ? col - right : 0
  if (dRow >= dCol) {
    return { startRow: Math.min(top, row), endRow: Math.max(bottom, row), startCol: left, endCol: right }
  }
  return { startRow: top, endRow: bottom, startCol: Math.min(left, col), endCol: Math.max(right, col) }
}

dom.grid.addEventListener("mousemove", (event) => {
  const cell = elementFrom(event)?.closest<HTMLElement>("td.cell")
  if (state.fillRange) {
    if (!cell) return
    state.fillRange = fillTarget(Number(cell.dataset.row), Number(cell.dataset.col))
    refreshSelectionClasses()
    return
  }
  if (!state.isDragging) return
  if (cell) extendSelection(Number(cell.dataset.row), Number(cell.dataset.col))
})

document.addEventListener("mouseup", () => {
  if (state.fillRange) {
    const source = state.ranges[0]
    const target = state.fillRange
    state.fillRange = null
    const same =
      Math.min(source.startRow, source.endRow) === target.startRow &&
      Math.max(source.startRow, source.endRow) === target.endRow &&
      Math.min(source.startCol, source.endCol) === target.startCol &&
      Math.max(source.startCol, source.endCol) === target.endCol
    if (!same) {
      vscode.postMessage({ type: "fill", payload: { source, target } })
      state.ranges = [target]
      postSelection()
    }
    refreshSelectionClasses()
    return
  }
  if (state.isDragging) {
    state.isDragging = false
    postSelection()
  }
  endResize()
})

document.addEventListener("mousemove", handleResizeMove)

dom.grid.addEventListener("dblclick", (event) => {
  // Double-clicking a header edge fits the column (or row) to its data.
  const resizer = elementFrom(event)?.closest<HTMLElement>(".col-resizer, .row-resizer")
  if (resizer) {
    const axis = resizer.classList.contains("col-resizer") ? "col" : "row"
    const index = Number(
      axis === "col" ? resizer.dataset.col : resizer.closest<HTMLElement>("td.row-header")?.dataset.row,
    )
    layout({ action: "autoFit", axis, indices: resizeTargets(axis, index) })
    return
  }
  const cell = elementFrom(event)?.closest<HTMLElement>("td.cell")
  if (!cell) return
  requestEdit(Number(cell.dataset.row), Number(cell.dataset.col))
})

// Sorting from a header click, and opening the filter menu.
document.addEventListener("click", (event) => {
  const target = elementFrom(event)
  if (!target) {
    // A click that did not land on an element still dismisses transient UI.
    closeFilterPopup()
    closeContextMenu()
    return
  }

  const arrow = target.closest<HTMLElement>(".dd-arrow")?.closest<HTMLElement>("td.cell")
  if (arrow) {
    event.stopPropagation()
    selectCell(Number(arrow.dataset.row), Number(arrow.dataset.col))
    vscode.postMessage({ type: "pickList" })
    return
  }

  const filterIcon = target.closest<HTMLElement>(".filter-icon")
  if (filterIcon) {
    event.stopPropagation()
    openFilterPopup(Number(filterIcon.dataset.col), filterIcon)
    return
  }

  const colMenu = target.closest<HTMLElement>(".col-menu")
  if (colMenu) {
    event.stopPropagation()
    const col = Number(colMenu.dataset.col)
    if (!isSelectedColumn(col)) selectColumn(col)
    const rect = colMenu.getBoundingClientRect()
    openColumnMenu(col, rect.left, rect.bottom + 2)
    return
  }

  const toggle = target.closest<HTMLElement>(".group-toggle")
  if (toggle) {
    event.stopPropagation()
    layout({
      action: "toggleGroup",
      axis: toggle.dataset.axis,
      start: Number(toggle.dataset.start),
      end: Number(toggle.dataset.end),
    })
    return
  }

  const unhide = target.closest<HTMLElement>(".unhide")
  if (unhide) {
    event.stopPropagation()
    layout({
      action: "unhide",
      axis: unhide.dataset.axis,
      start: Number(unhide.dataset.start),
      end: Number(unhide.dataset.end),
    })
    return
  }

  const tab = target.closest<HTMLElement>(".sheet-tab")
  if (tab) {
    vscode.postMessage({
      type: "switchSheet",
      payload: { index: Number(tab.dataset.index) },
    })
    return
  }
  if (target.closest("#addSheetBtn")) {
    vscode.postMessage({ type: "sheet", payload: { action: "add" } })
    return
  }

  if (!target.closest(".filter-popup")) closeFilterPopup()
  if (!target.closest(".context-menu")) closeContextMenu()
})

dom.sheetTabs.addEventListener("contextmenu", (event) => {
  const tab = elementFrom(event)?.closest<HTMLElement>(".sheet-tab")
  event.preventDefault()
  if (!tab || dom.sheetTabs.dataset.editable !== "true") return
  const index = Number(tab.dataset.index)
  const sheet = (payload: Record<string, unknown>) =>
    vscode.postMessage({ type: "sheet", payload: { index, ...payload } })
  const tabs = [...dom.sheetTabs.querySelectorAll(".sheet-tab")]
  const position = tabs.indexOf(tab)
  const onlyVisible = tabs.length <= 1 ? "A workbook needs at least one visible sheet" : undefined
  openMenu(
    [
      { label: "Delete", action: () => sheet({ action: "delete" }), disabled: onlyVisible },
      { label: "Duplicate", action: () => sheet({ action: "duplicate" }) },
      { label: "Rename", action: () => vscode.postMessage({ type: "renameSheet", payload: { index } }) },
      { label: "", separator: true },
      { label: "Change colour…", action: () => pickTabColour(index, tab.dataset.color, event.clientX, event.clientY) },
      { label: "Reset colour", action: () => sheet({ action: "color", color: null }), disabled: tab.dataset.color ? undefined : "The tab has no colour" },
      { label: "", separator: true },
      { label: "Hide sheet", action: () => sheet({ action: "hide" }), disabled: onlyVisible },
      {
        label: hiddenSheets > 0 ? `Unhide sheets (${hiddenSheets})…` : "Unhide sheets…",
        action: () => sheet({ action: "unhide" }),
        disabled: hiddenSheets > 0 ? undefined : "No sheet is hidden",
      },
      { label: "", separator: true },
      { label: "Move left", action: () => sheet({ action: "move", delta: -1 }), disabled: position <= 0 ? "Already the first sheet" : undefined },
      { label: "Move right", action: () => sheet({ action: "move", delta: 1 }), disabled: position >= tabs.length - 1 ? "Already the last sheet" : undefined },
    ],
    event.clientX,
    event.clientY,
  )
})

let hiddenSheets = 0

/** Open the native colour dialog for a sheet tab, near where the menu was. */
function pickTabColour(index: number, current: string | undefined, x: number, y: number) {
  const input = document.getElementById("tabColor") as HTMLInputElement
  input.style.left = `${x}px`
  input.style.top = `${y}px`
  input.value = current ?? "#188038"
  input.onchange = () =>
    vscode.postMessage({ type: "sheet", payload: { index, action: "color", color: input.value } })
  try {
    input.showPicker()
  } catch {
    input.click()
  }
}

dom.sheetTabs.addEventListener("dblclick", (event) => {
  const tab = elementFrom(event)?.closest<HTMLElement>(".sheet-tab")
  if (tab) {
    vscode.postMessage({
      type: "renameSheet",
      payload: { index: Number(tab.dataset.index) },
    })
  }
})

let scrollScheduled = false

/**
 * Coalesce scroll events into one window fetch per frame.
 *
 * A plain requestAnimationFrame latch wedges permanently if frames stop being
 * produced (a hidden or throttled webview), which would silently freeze the
 * grid, so a timer races the frame and whichever lands first wins.
 */
function scheduleWindowFetch() {
  if (scrollScheduled) return
  scrollScheduled = true
  const run = () => {
    if (!scrollScheduled) return
    scrollScheduled = false
    ensureWindow()
  }
  requestAnimationFrame(run)
  setTimeout(run, 100)
}

dom.grid.addEventListener("scroll", () => {
  handleGlobalScroll()
  drawImages()
  closeContextMenu()
  scheduleWindowFetch()
})

window.addEventListener("resize", () => scheduleWindowFetch())

// ------------------------------------------------------------------- keyboard

/** Switch to the sheet at a tab position. Positions past the last sheet do nothing. */
function switchSheetAt(index: number) {
  const tab = dom.sheetTabs.querySelectorAll<HTMLElement>(".sheet-tab")[index]
  if (tab) vscode.postMessage({ type: "switchSheet", payload: { index: Number(tab.dataset.index) } })
}

/** Move to the neighbouring sheet, stopping at either end rather than wrapping. */
function stepSheet(delta: number) {
  const tabs = [...dom.sheetTabs.querySelectorAll<HTMLElement>(".sheet-tab")]
  const current = tabs.findIndex((tab) => tab.classList.contains("active"))
  if (current !== -1) switchSheetAt(current + delta)
}

/**
 * Put the copy on the clipboard as text and HTML. The host already wrote the
 * text, so if both ways fail Sheets and Excel still get the values.
 */
function writeRichClipboard(copy: { text: string; html: string }) {
  state.richCopy = copy
  // The copy event below fills the clipboard when the async API can't.
  const fallback = () => {
    if (document.execCommand("copy")) return
    vscode.postMessage({ type: "error", payload: { message: "Copied without formatting: clipboard refused" } })
  }
  if (!navigator.clipboard?.write || typeof ClipboardItem === "undefined") return fallback()
  const item = new ClipboardItem({
    "text/plain": new Blob([copy.text], { type: "text/plain" }),
    "text/html": new Blob([copy.html], { type: "text/html" }),
  })
  navigator.clipboard.write([item]).catch(fallback)
}

// VS Code also runs its own copy command in the webview; it must not replace
// the formatted copy with the page's (empty) DOM selection.
document.addEventListener("copy", (event) => {
  const tag = elementFrom(event)?.tagName ?? ""
  if (!state.richCopy || editor || ["INPUT", "TEXTAREA"].includes(tag)) return
  if (!window.getSelection()?.isCollapsed) return
  event.clipboardData?.setData("text/plain", state.richCopy.text)
  event.clipboardData?.setData("text/html", state.richCopy.html)
  event.preventDefault()
})

document.addEventListener("keydown", (event) => {
  if (editor) return
  const target = elementFrom(event)
  if (["INPUT", "TEXTAREA", "SELECT"].includes(target?.tagName ?? "")) return

  const ctrl = event.ctrlKey || event.metaKey
  if (sheetsShortcut(event, ctrl)) {
    event.preventDefault()
    return
  }

  if (ctrl) {
    switch (event.key.toLowerCase()) {
      case "c":
        clipboard("copy")
        return
      case "x":
        clipboard("cut")
        return
      case "v":
        clipboard(event.shiftKey ? "pasteValues" : "paste")
        return
      case "z":
        event.preventDefault()
        vscode.postMessage({ type: event.shiftKey ? "redo" : "undo" })
        return
      case "y":
        event.preventDefault()
        vscode.postMessage({ type: "redo" })
        return
      case "s":
        event.preventDefault()
        vscode.postMessage({ type: "save" })
        return
      case "a":
        event.preventDefault()
        selectAll()
        return
      case "f":
      case "h":
        event.preventDefault()
        openFind()
        return
      case "1":
      case "2":
      case "3":
      case "4":
      case "5":
      case "6":
      case "7":
      case "8":
      case "9":
        event.preventDefault()
        switchSheetAt(Number(event.key) - 1)
        return
      case "pageup":
      case "arrowleft":
        event.preventDefault()
        stepSheet(-1)
        return
      case "pagedown":
      case "arrowright":
        event.preventDefault()
        stepSheet(1)
        return
      case "home":
        event.preventDefault()
        selectCell(0, 0)
        dom.grid.scrollTop = 0
        return
      case "end":
        event.preventDefault()
        selectCell(state.totalRows - 1, state.colCount - 1)
        scrollRowIntoView(state.totalRows - 1)
        return
    }
  }

  const pageRows = Math.max(1, Math.floor(dom.grid.clientHeight / DEFAULT_ROW_HEIGHT) - 1)

  switch (event.key) {
    case "ArrowUp":
      event.preventDefault()
      moveCursor(-1, 0, event.shiftKey)
      break
    case "ArrowDown":
      event.preventDefault()
      moveCursor(1, 0, event.shiftKey)
      break
    case "ArrowLeft":
      event.preventDefault()
      moveCursor(0, -1, event.shiftKey)
      break
    case "ArrowRight":
      event.preventDefault()
      moveCursor(0, 1, event.shiftKey)
      break
    case "PageUp":
      event.preventDefault()
      moveCursor(-pageRows, 0, event.shiftKey)
      break
    case "PageDown":
      event.preventDefault()
      moveCursor(pageRows, 0, event.shiftKey)
      break
    case "Home":
      event.preventDefault()
      moveCursor(0, -state.colCount, event.shiftKey)
      break
    case "End":
      event.preventDefault()
      moveCursor(0, state.colCount, event.shiftKey)
      break
    case "Tab":
      event.preventDefault()
      moveCursor(0, event.shiftKey ? -1 : 1)
      break
    case "Enter":
    case "F2":
      event.preventDefault()
      if (state.cursor) requestEdit(state.cursor.r, state.cursor.c)
      break
    case "Delete":
    case "Backspace":
      event.preventDefault()
      clearSelectedCells()
      break
    case "Escape":
      closeContextMenu()
      clearCopyMarquee()
      if (isFindOpen()) {
        closeFind()
        break
      }
      clearSelection()
      closeFilterPopup()
      break
    case "F3":
      event.preventDefault()
      step(event.shiftKey ? -1 : 1)
      break
    default:
      // Typing over a selected cell replaces its contents, as in Excel.
      if (!ctrl && !event.altKey && event.key.length === 1 && state.cursor) {
        event.preventDefault()
        requestEdit(state.cursor.r, state.cursor.c, event.key)
      }
  }
})

// -------------------------------------------------------------------- toolbar

function bind(id: string, handler: (element: HTMLElement) => void) {
  const element = document.getElementById(id)
  if (element) element.onclick = () => handler(element)
}

const style = (payload: Record<string, unknown>) =>
  vscode.postMessage({ type: "style", payload })

/** Does the selection cover whole columns? Then group/hide act on columns. */
function wholeColumns(): boolean {
  const range = state.ranges[0]
  return !!range && Math.min(range.startRow, range.endRow) === 0 &&
    Math.max(range.startRow, range.endRow) >= state.totalRows - 1
}

/**
 * Google Sheets shortcuts. Digits are read from event.code: Shift and Alt
 * change event.key ("$", "%", "º") by keyboard layout.
 */
function sheetsShortcut(event: KeyboardEvent, ctrl: boolean): boolean {
  const range = state.ranges[0]
  const key = event.key.toLowerCase()
  if (ctrl && !event.altKey && !event.shiftKey) {
    switch (key) {
      case "b":
      case "i":
      case "u":
        style({ type: { b: "bold", i: "italic", u: "underline" }[key] })
        return true
      case "d":
        vscode.postMessage({ type: "fill", payload: { mode: "down" } })
        return true
      case "k":
        vscode.postMessage({ type: "link" })
        return true
      case "r":
        vscode.postMessage({ type: "fill", payload: { mode: "right" } })
        return true
      case "\\":
        style({ type: "clearFormat" })
        return true
      case " ":
        if (range) selectColumn(state.cursor?.c ?? range.startCol)
        return true
    }
  }
  if (ctrl && event.shiftKey && !event.altKey) {
    if (event.code === "Digit4") return style({ type: "numFmt", numFmt: '"$"#,##0.00' }), true
    if (event.code === "Digit5") return style({ type: "numFmt", numFmt: "0.00%" }), true
    if (event.code === "Digit9") return layout({ action: "unhide", axis: "row" }), true
    if (event.code === "Digit0") return layout({ action: "unhide", axis: "col" }), true
  }
  if (ctrl && event.altKey && !event.shiftKey) {
    if (event.code === "Digit9") return layout({ action: "hide", axis: "row" }), true
    if (event.code === "Digit0") return layout({ action: "hide", axis: "col" }), true
  }
  if (!ctrl && !event.shiftKey && event.altKey && key === "arrowdown") {
    vscode.postMessage({ type: "pickList" })
    return true
  }
  if (!ctrl && event.shiftKey && !event.altKey && key === "f2") {
    vscode.postMessage({ type: "note" })
    return true
  }
  if (!ctrl && event.shiftKey && !event.altKey && key === " " && range) {
    selectRow(state.cursor?.r ?? range.startRow)
    return true
  }
  if (!ctrl && event.shiftKey && event.altKey && (key === "arrowright" || key === "arrowleft")) {
    const axis = wholeColumns() ? "col" : "row"
    layout({ action: key === "arrowright" ? "group" : "ungroup", axis })
    return true
  }
  return false
}

bind("boldBtn", () => style({ type: "bold" }))
bind("italicBtn", () => style({ type: "italic" }))
bind("underlineBtn", () => style({ type: "underline" }))
bind("clearFormatBtn", () => style({ type: "clearFormat" }))
bind("alignLeftBtn", () => style({ type: "align", align: "left" }))
bind("alignCenterBtn", () => style({ type: "align", align: "center" }))
bind("alignRightBtn", () => style({ type: "align", align: "right" }))
bind("findBtn", () => openFind())
bind("saveBtn", () => vscode.postMessage({ type: "save" }))
bind("undoBtn", () => vscode.postMessage({ type: "undo" }))
bind("redoBtn", () => vscode.postMessage({ type: "redo" }))

// ------------------------------------------- number formats, borders, wrapping

/** Google Sheets' Format > Number list, as Excel format codes. */
const NUMBER_FORMATS: { label: string; code: string; sample: string }[] = [
  { label: "Automatic", code: "", sample: "" },
  { label: "Plain text", code: "@", sample: "" },
  { label: "Number", code: "#,##0.00", sample: "1,000.12" },
  { label: "Percent", code: "0.00%", sample: "10.12%" },
  { label: "Scientific", code: "0.00E+00", sample: "1.01E+03" },
  { label: "Financial", code: "#,##0.00;(#,##0.00)", sample: "(1,000.12)" },
  { label: "Currency", code: '"$"#,##0.00', sample: "$1,000.12" },
  { label: "Currency rounded", code: '"$"#,##0', sample: "$1,000" },
  { label: "Date", code: "m/d/yyyy", sample: "9/26/2008" },
  { label: "Time", code: "h:mm:ss AM/PM", sample: "3:59:00 PM" },
  { label: "Date time", code: "m/d/yyyy h:mm:ss", sample: "9/26/2008 15:59:00" },
]

bind("currencyBtn", () => style({ type: "numFmt", numFmt: '"$"#,##0.00' }))
bind("percentBtn", () => style({ type: "numFmt", numFmt: "0.00%" }))
bind("decreaseDecimalsBtn", () => style({ type: "decimals", delta: -1 }))
bind("increaseDecimalsBtn", () => style({ type: "decimals", delta: 1 }))

bindMenu("numFmtBtn", () => {
  const current = activeCell?.style?.numFmt ?? ""
  menuBelow(
    "numFmtBtn",
    NUMBER_FORMATS.map((format) => ({
      label: `${current === format.code ? "✓ " : "  "}${format.label}${format.sample ? `   ${format.sample}` : ""}`,
      action: () => style({ type: "numFmt", numFmt: format.code }),
    })),
  )
})

bindMenu("bordersBtn", () => {
  const modes: [string, string][] = [
    ["all", "All borders"],
    ["inner", "Inner borders"],
    ["horizontal", "Horizontal borders"],
    ["vertical", "Vertical borders"],
    ["outer", "Outer borders"],
    ["left", "Left border"],
    ["top", "Top border"],
    ["right", "Right border"],
    ["bottom", "Bottom border"],
    ["clear", "Clear borders"],
  ]
  menuBelow(
    "bordersBtn",
    modes.map(([mode, label]) => ({ label, action: () => style({ type: "borders", mode }) })),
  )
})

bindMenu("valignBtn", () => {
  const current = activeCell?.style?.valign
  menuBelow(
    "valignBtn",
    (["top", "middle", "bottom"] as const).map((valign) => ({
      label: `${current === valign ? "✓ " : "  "}${valign[0].toUpperCase()}${valign.slice(1)}`,
      action: () => style({ type: "valign", valign }),
    })),
  )
})

bindMenu("wrapBtn", () => {
  const current = activeCell?.style?.wrap ? "wrap" : activeCell?.style?.clip ? "clip" : "overflow"
  const item = (mode: string, label: string) => ({
    label: `${current === mode ? "✓ " : "  "}${label}`,
    action: () => style({ type: "wrap", mode }),
  })
  menuBelow("wrapBtn", [
    item("overflow", "Overflow"),
    item("wrap", "Wrap"),
    item("clip", "Clip (editor only, not saved)"),
  ])
})

// ------------------------------------------------- merge, freeze, group, filter

const NO_LAYOUT_IN_CSV = "CSV files can't store this. Save as .xlsx to keep it."

/** The first selected range, normalised, in view coordinates. */
function selectedBlock() {
  const range = state.ranges[0]
  if (!range) return null
  return {
    top: Math.min(range.startRow, range.endRow),
    bottom: Math.max(range.startRow, range.endRow),
    left: Math.min(range.startCol, range.endCol),
    right: Math.max(range.startCol, range.endCol),
  }
}

function menuBelow(id: string, items: MenuItem[]) {
  const rect = document.getElementById(id)!.getBoundingClientRect()
  openMenu(items, rect.left, rect.bottom + 4)
}

/** A toolbar button that opens a menu; the click must not reach the document, which closes menus. */
function bindMenu(id: string, build: () => void) {
  const element = document.getElementById(id)
  if (!element) return
  element.onclick = (event) => {
    event.stopPropagation()
    build()
  }
}

function syncLayoutButtons() {
  const filterBtn = document.getElementById("filterBtn")!
  filterBtn.classList.toggle("active", state.filter !== null)
  filterBtn.setAttribute("aria-pressed", String(state.filter !== null))
  filterBtn.title = state.filter ? "Remove filter" : "Create a filter"
  const freezeBtn = document.getElementById("freezeBtn")!
  freezeBtn.classList.toggle("on", state.frozenRowCount > 0 || state.frozenCols > 0)
  for (const id of ["mergeBtn", "mergeMenuBtn"]) {
    const button = document.getElementById(id) as HTMLButtonElement
    button.disabled = state.isCsv
    button.title = state.isCsv ? NO_LAYOUT_IN_CSV : id === "mergeBtn" ? "Merge cells" : "Merge options"
  }
}

function isMergedSelection(): boolean {
  const block = selectedBlock()
  return (
    !!block &&
    state.merges.some(
      (m) => m.top <= block.bottom && block.top <= m.bottom && m.left <= block.right && block.left <= m.right,
    )
  )
}

/** "row 3" or "rows 3 - 5", numbered as the gutter shows them. */
function rowsLabel(top: number, bottom: number): string {
  const number = (view: number) => {
    const original = originalOf(view)
    return original === undefined ? view + 1 : sheetRowNumber(original)
  }
  return top === bottom ? `row ${number(top)}` : `rows ${number(top)} - ${number(bottom)}`
}

function colsLabel(left: number, right: number): string {
  return left === right
    ? `column ${getColumnLetter(left)}`
    : `columns ${getColumnLetter(left)} - ${getColumnLetter(right)}`
}

// Like Google Sheets: the button merges all, or unmerges a merged selection.
bind("mergeBtn", () =>
  layout({ action: "merge", mode: isMergedSelection() ? "unmerge" : "all" }),
)

bindMenu("mergeMenuBtn", () => {
  const block = selectedBlock()
  const single = !block || (block.top === block.bottom && block.left === block.right)
  const reason = single ? "Select more than one cell" : undefined
  menuBelow("mergeMenuBtn", [
    { label: "Merge all", disabled: reason, action: () => layout({ action: "merge", mode: "all" }) },
    {
      label: "Merge horizontally",
      disabled: block && block.left === block.right ? "Select more than one column" : reason,
      action: () => layout({ action: "merge", mode: "horizontal" }),
    },
    {
      label: "Merge vertically",
      disabled: block && block.top === block.bottom ? "Select more than one row" : reason,
      action: () => layout({ action: "merge", mode: "vertical" }),
    },
    {
      label: "Unmerge",
      disabled: isMergedSelection() ? undefined : "The selection has no merged cells",
      action: () => layout({ action: "merge", mode: "unmerge" }),
    },
  ])
})

bindMenu("freezeBtn", () => {
  const cursor = state.cursor
  const row = cursor ? originalOf(cursor.r) : undefined
  const col = cursor?.c
  const mark = (on: boolean) => (on ? "✓ " : "  ")
  const rows = state.frozenRowCount
  const cols = state.frozenCols
  const noCell = "Select a cell first"
  menuBelow("freezeBtn", [
    { label: `${mark(rows === 0)}No rows`, action: () => layout({ action: "freeze", rows: 0 }) },
    { label: `${mark(rows === 1)}1 row`, action: () => layout({ action: "freeze", rows: 1 }) },
    { label: `${mark(rows === 2)}2 rows`, action: () => layout({ action: "freeze", rows: 2 }) },
    {
      label: `${mark(rows > 2 && row !== undefined && rows === row + 1)}Up to row ${row === undefined ? "…" : sheetRowNumber(row)}`,
      disabled: row === undefined ? noCell : undefined,
      action: () => layout({ action: "freeze", toSelection: "rows" }),
    },
    { label: "", separator: true },
    { label: `${mark(cols === 0)}No columns`, action: () => layout({ action: "freeze", cols: 0 }) },
    { label: `${mark(cols === 1)}1 column`, action: () => layout({ action: "freeze", cols: 1 }) },
    { label: `${mark(cols === 2)}2 columns`, action: () => layout({ action: "freeze", cols: 2 }) },
    {
      label: `${mark(cols > 2 && col !== undefined && cols === col + 1)}Up to column ${col === undefined ? "…" : getColumnLetter(col)}`,
      disabled: col === undefined ? noCell : undefined,
      action: () => layout({ action: "freeze", toSelection: "cols" }),
    },
  ])
})

bindMenu("groupBtn", () => {
  const block = selectedBlock()
  const csv = state.isCsv ? NO_LAYOUT_IN_CSV : undefined
  const none = block ? undefined : "Select cells first"
  const sorted = state.canEditStructure ? undefined : "Clear the sort and filters first"
  const rowsBlocked = csv ?? none ?? sorted
  const rows = block ? rowsLabel(block.top, block.bottom) : "rows"
  const cols = block ? colsLabel(block.left, block.right) : "columns"
  menuBelow("groupBtn", [
    { label: `Group ${rows}`, disabled: rowsBlocked, action: () => layout({ action: "group", axis: "row" }) },
    { label: `Ungroup ${rows}`, disabled: rowsBlocked, action: () => layout({ action: "ungroup", axis: "row" }) },
    { label: "", separator: true },
    { label: `Group ${cols}`, disabled: csv ?? none, action: () => layout({ action: "group", axis: "col" }) },
    { label: `Ungroup ${cols}`, disabled: csv ?? none, action: () => layout({ action: "ungroup", axis: "col" }) },
    { label: "", separator: true },
    { label: "Expand all groups", disabled: csv, action: () => layout({ action: "groupsAll", collapse: false }) },
    { label: "Collapse all groups", disabled: csv, action: () => layout({ action: "groupsAll", collapse: true }) },
  ])
})

bind("filterBtn", () => layout({ action: "filter" }))

/**
 * Wire a split colour control.
 *
 * Clicking the button applies the colour already shown, so repeating it on
 * another selection is one click; the chevron opens the native picker, and
 * choosing there applies immediately rather than requiring a second click.
 */
function bindColour(buttonId: string, inputId: string, barId: string, type: string) {
  const input = document.getElementById(inputId) as HTMLInputElement
  const bar = document.getElementById(barId) as HTMLElement
  const apply = () => style({ type, color: input.value })

  bar.style.background = input.value
  input.oninput = () => {
    bar.style.background = input.value
  }
  input.onchange = () => {
    bar.style.background = input.value
    apply()
  }
  bind(buttonId, apply)
}

// Font family and size, as in the Sheets toolbar: type or pick, Enter applies.
const fontNameInput = document.getElementById("fontName") as HTMLInputElement
const fontSizeInput = document.getElementById("fontSize") as HTMLInputElement
const FONT_SIZES = [6, 7, 8, 9, 10, 11, 12, 14, 18, 24, 36]
const applyFontSize = (size: number) => {
  if (!(size >= 1 && size <= 409)) return
  fontSizeInput.value = String(size)
  style({ type: "fontSize", size })
}
fontNameInput.onchange = () => {
  const name = fontNameInput.value.trim()
  style({ type: "fontName", fontName: name === "" ? null : name })
}
fontSizeInput.onchange = () => applyFontSize(Number(fontSizeInput.value))
for (const input of [fontNameInput, fontSizeInput]) {
  input.addEventListener("keydown", (event) => {
    if (event.key === "Enter" || event.key === "Escape") {
      event.preventDefault()
      if (event.key === "Enter") input.dispatchEvent(new Event("change"))
      dom.grid.focus()
    }
  })
}
// The steps follow the menu's sizes, like Sheets' -/+ buttons.
bind("fontSizeDownBtn", () => {
  const size = Number(fontSizeInput.value) || state.defaultFont.size
  applyFontSize([...FONT_SIZES].reverse().find((step) => step < size) ?? Math.max(1, size - 1))
})
bind("fontSizeUpBtn", () => {
  const size = Number(fontSizeInput.value) || state.defaultFont.size
  applyFontSize(FONT_SIZES.find((step) => step > size) ?? Math.min(409, size + 2))
})

bindColour("fontColorBtn", "fontColor", "fontColorBar", "fontColor")
bindColour("fillBtn", "fillColor", "fillColorBar", "fill")

/** Rarely used actions live behind an overflow menu to keep the toolbar short. */
const moreBtn = document.getElementById("moreBtn") as HTMLButtonElement
moreBtn.onclick = (event) => {
  event.stopPropagation()
  const rect = moreBtn.getBoundingClientRect()
  openMenu(
    [
      {
        label: "Rename sheet\u2026",
        action: () => vscode.postMessage({ type: "renameSheet" }),
      },
      {
        label: "Rename file\u2026",
        action: () => vscode.postMessage({ type: "renameFile" }),
      },
      ...(state.encoding
        ? [{
          label: `Reopen with encoding\u2026 (${state.encoding})`,
          action: () => vscode.postMessage({ type: "reopenWithEncoding" }),
        }]
        : []),
      { label: "", separator: true },
      {
        // The label has to describe the outcome: while following a dark host,
        // the useful override is light, not dark.
        label: themeOverridden()
          ? "Follow the VS Code theme"
          : isDarkHost()
            ? "Switch to light theme"
            : "Switch to dark theme",
        action: () =>
          applyTheme(
            themeOverridden() ? "auto" : isDarkHost() ? "light" : "dark",
          ),
      },
    ],
    rect.left,
    rect.bottom + 4,
  )
}

const autoSave = document.getElementById("autoSaveToggle") as HTMLInputElement
autoSave.onchange = () =>
  vscode.postMessage({ type: "autoSaveToggle", payload: autoSave.checked })

/** Whether the host VS Code theme is a dark one. */
function isDarkHost(): boolean {
  return (
    document.body.classList.contains("vscode-dark") ||
    document.body.classList.contains("vscode-high-contrast")
  )
}

function themeOverridden(): boolean {
  return (persisted.theme ?? "auto") !== "auto"
}

/**
 * Follow the VS Code theme by default; the overflow menu offers an explicit
 * override that persists across reloads of this panel.
 */
function applyTheme(theme: "dark" | "light" | "auto") {
  if (theme === "auto") delete document.body.dataset.theme
  else document.body.dataset.theme = theme
  persisted.theme = theme
  persist()
}

applyTheme(persisted.theme ?? "auto")

window.onerror = (message, _source, line, col, error) => {
  vscode.postMessage({
    type: "error",
    payload: { message: String(message), line, col, stack: error?.stack },
  })
  return false
}

dom.selInfo.textContent = IDLE_HINT
dom.grid.tabIndex = 0
vscode.postMessage({ type: "ready" })
