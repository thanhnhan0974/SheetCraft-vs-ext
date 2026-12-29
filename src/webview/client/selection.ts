// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import { rowHeight, rowTop, state, vscode } from "./state"
import { dom, ensureWindow, refreshSelectionClasses } from "./render"
import type { SelectionRange } from "./protocol"

function normalise(range: SelectionRange): SelectionRange {
  return {
    startRow: Math.min(range.startRow, range.endRow),
    endRow: Math.max(range.startRow, range.endRow),
    startCol: Math.min(range.startCol, range.endCol),
    endCol: Math.max(range.startCol, range.endCol),
  }
}

/**
 * Push the selection to the host.
 *
 * An empty selection is reported too — otherwise the status bar keeps showing
 * totals for a selection that no longer exists.
 */
export function postSelection() {
  vscode.postMessage({
    type: "selection",
    payload: { ranges: state.ranges.map(normalise) },
  })
}

export function clearSelection() {
  state.ranges = []
  state.cursor = null
  state.anchor = null
  state.activeRangeIndex = -1
  refreshSelectionClasses()
  postSelection()
}

export function selectCell(
  row: number,
  col: number,
  shiftKey = false,
  ctrlKey = false,
) {
  const point = { r: row, c: col }

  if (shiftKey && state.anchor) {
    state.ranges = [
      normalise({
        startRow: state.anchor.r,
        startCol: state.anchor.c,
        endRow: row,
        endCol: col,
      }),
    ]
    state.activeRangeIndex = 0
    state.cursor = point
  } else if (ctrlKey) {
    const existing = state.ranges.findIndex(
      (range) =>
        range.startRow === row &&
        range.endRow === row &&
        range.startCol === col &&
        range.endCol === col,
    )
    if (existing >= 0) state.ranges.splice(existing, 1)
    else {
      state.ranges.push({
        startRow: row,
        startCol: col,
        endRow: row,
        endCol: col,
      })
    }
    state.activeRangeIndex = state.ranges.length - 1
    state.anchor = point
    state.cursor = point
  } else {
    // Clicking a merged cell selects all of it, as in Google Sheets.
    const merge = state.merges.find((m) => m.top === row && m.left === col)
    state.ranges = [
      merge
        ? { startRow: merge.top, startCol: merge.left, endRow: merge.bottom, endCol: merge.right }
        : { startRow: row, startCol: col, endRow: row, endCol: col },
    ]
    state.anchor = point
    state.cursor = point
    state.activeRangeIndex = 0
  }

  refreshSelectionClasses()
  postSelection()
}

export function extendSelection(row: number, col: number) {
  if (!state.anchor) return
  const updated = normalise({
    startRow: state.anchor.r,
    startCol: state.anchor.c,
    endRow: row,
    endCol: col,
  })
  if (state.activeRangeIndex >= 0 && state.ranges[state.activeRangeIndex]) {
    state.ranges[state.activeRangeIndex] = updated
  } else {
    state.ranges = [updated]
  }
  state.cursor = { r: row, c: col }
  refreshSelectionClasses()
}

/** Click, Shift+click (from the anchor) or Ctrl+click (add, remove) on a header. */
function selectLine(axis: "row" | "col", index: number, shiftKey: boolean, ctrlKey: boolean) {
  const point = axis === "row" ? { r: index, c: 0 } : { r: 0, c: index }
  const from = shiftKey && state.anchor ? (axis === "row" ? state.anchor.r : state.anchor.c) : index
  const range = normalise(
    axis === "row"
      ? { startRow: from, startCol: 0, endRow: index, endCol: state.colCount - 1 }
      : { startRow: 0, startCol: from, endRow: state.totalRows - 1, endCol: index },
  )
  if (ctrlKey && !shiftKey) {
    const existing = state.ranges.findIndex((other) => JSON.stringify(normalise(other)) === JSON.stringify(range))
    if (existing >= 0) state.ranges.splice(existing, 1)
    else state.ranges.push(range)
    state.activeRangeIndex = state.ranges.length - 1
  } else {
    state.ranges = [range]
    state.activeRangeIndex = 0
  }
  if (!shiftKey || !state.anchor) state.anchor = point
  state.cursor = point
  refreshSelectionClasses()
  postSelection()
}

export function selectRow(row: number, shiftKey = false, ctrlKey = false) {
  selectLine("row", row, shiftKey, ctrlKey)
}

export function selectColumn(col: number, shiftKey = false, ctrlKey = false) {
  selectLine("col", col, shiftKey, ctrlKey)
}

export function selectAll() {
  state.ranges = [
    {
      startRow: 0,
      startCol: 0,
      endRow: Math.max(0, state.totalRows - 1),
      endCol: Math.max(0, state.colCount - 1),
    },
  ]
  state.anchor = { r: 0, c: 0 }
  state.cursor = { r: 0, c: 0 }
  state.activeRangeIndex = 0
  refreshSelectionClasses()
  postSelection()
}

/** Scroll a view row into view, requesting its window if needed. */
export function scrollRowIntoView(row: number) {
  // Frozen rows are always on screen; body rows are offset past them.
  if (row < state.frozenRows) return
  const top = rowTop(row) - rowTop(state.frozenRows)
  const height = rowHeight(row)
  const headerOffset = dom.grid.querySelector("thead")?.clientHeight ?? 0
  const viewTop = dom.grid.scrollTop
  const viewBottom = viewTop + dom.grid.clientHeight - headerOffset

  if (top < viewTop) dom.grid.scrollTop = top
  else if (top + height > viewBottom) {
    dom.grid.scrollTop = top + height - dom.grid.clientHeight + headerOffset
  }
  ensureWindow()
}

/** Move the cursor by a delta, optionally extending the selection. */
export function moveCursor(deltaRow: number, deltaCol: number, extend = false) {
  const current = state.cursor ?? { r: 0, c: 0 }
  const row = Math.max(0, Math.min(state.totalRows - 1, current.r + deltaRow))
  let col = Math.max(0, Math.min(state.colCount - 1, current.c + deltaCol))
  // Step over columns a collapsed group hides.
  const dir = deltaCol < 0 ? -1 : 1
  while (state.hiddenCols.has(col) && col + dir >= 0 && col + dir < state.colCount) col += dir

  if (extend) extendSelection(row, col)
  else selectCell(row, col)

  scrollRowIntoView(row)
}
