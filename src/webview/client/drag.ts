/**
 * Dragging on a row number or column letter: on a selected header it moves
 * that block of rows or columns, elsewhere it extends the selection.
 */

import { selectedBlocks } from "./contextMenu"
import { dom } from "./render"
import { selectColumn, selectRow } from "./selection"
import { state, vscode } from "./state"

type Axis = "row" | "col"

let drag: {
  axis: Axis
  index: number
  /** Set when the drag moves a block rather than selecting. */
  block?: { at: number; count: number }
  x: number
  y: number
  to?: number
} | null = null

const line = document.createElement("div")
line.className = "drop-line"

const select = (axis: Axis, index: number, extend = false) =>
  (axis === "row" ? selectRow : selectColumn)(index, extend)

export function beginHeaderDrag(axis: Axis, index: number, event: MouseEvent) {
  const modified = event.shiftKey || event.ctrlKey || event.metaKey
  const blocks = modified ? [] : selectedBlocks(axis)
  const block = blocks.find((b) => index >= b.at && index < b.at + b.count)
  // Separate blocks can't be moved, so a press on one of them just selects it.
  if (block && blocks.length === 1) {
    drag = { axis, index, block, x: event.clientX, y: event.clientY }
    return
  }
  if (axis === "row") selectRow(index, event.shiftKey, event.ctrlKey || event.metaKey)
  else selectColumn(index, event.shiftKey, event.ctrlKey || event.metaKey)
  if (!modified) drag = { axis, index, x: event.clientX, y: event.clientY }
}

function headerAt(axis: Axis, x: number, y: number) {
  const rect = dom.grid.getBoundingClientRect()
  // Read the header strip level with the pointer, wherever the pointer is.
  const probe =
    axis === "row"
      ? document.elementFromPoint(rect.left + 5, y)?.closest<HTMLElement>("td.row-header")
      : document.elementFromPoint(x, rect.top + 5)?.closest<HTMLElement>("th[data-col]")
  if (!probe) return undefined
  return { element: probe, index: Number(axis === "row" ? probe.dataset.row : probe.dataset.col) }
}

function end() {
  drag = null
  line.remove()
  document.body.style.cursor = ""
}

document.addEventListener("mousemove", (event) => {
  if (!drag) return
  if (event.buttons !== 1) return end()
  const { axis, block } = drag
  const target = headerAt(axis, event.clientX, event.clientY)
  if (!block) {
    if (target && target.index !== drag.index) {
      drag.index = target.index
      select(axis, target.index, true)
    }
    return
  }
  if (Math.abs(event.clientX - drag.x) + Math.abs(event.clientY - drag.y) < 4) return
  document.body.style.cursor = "grabbing"

  // shortcut: scrolls only while the pointer moves; add a timer if that feels stuck.
  const view = dom.grid.getBoundingClientRect()
  if (axis === "row") dom.grid.scrollTop += event.clientY > view.bottom - 30 ? 24 : event.clientY < view.top + 50 ? -24 : 0
  else dom.grid.scrollLeft += event.clientX > view.right - 40 ? 40 : event.clientX < view.left + 80 ? -40 : 0

  if (!target) return
  const rect = target.element.getBoundingClientRect()
  const after = axis === "row" ? event.clientY > rect.top + rect.height / 2 : event.clientX > rect.left + rect.width / 2
  const to = target.index + (after ? 1 : 0)
  // Dropping a block on itself changes nothing, so no line is shown there.
  drag.to = to >= block.at && to <= block.at + block.count ? undefined : to
  if (drag.to === undefined) return line.remove()
  Object.assign(
    line.style,
    axis === "row"
      ? { left: `${view.left}px`, top: `${(after ? rect.bottom : rect.top) - 1}px`, width: `${view.width}px`, height: "2px" }
      : { left: `${(after ? rect.right : rect.left) - 1}px`, top: `${view.top}px`, width: "2px", height: `${view.height}px` },
  )
  document.body.append(line)
})

document.addEventListener("mouseup", () => {
  if (!drag) return
  const { axis, index, block, to } = drag
  if (block && to !== undefined) {
    vscode.postMessage({
      type: "structural",
      payload: { kind: axis === "row" ? "moveRows" : "moveCols", at: block.at, count: block.count, to },
    })
  } else if (block && document.body.style.cursor !== "grabbing") {
    select(axis, index) // a plain click inside the selection picks that one line
  }
  end()
})

document.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && drag) end()
})

/** Select a block of whole rows or columns, as the host asks after a move. */
export function selectLines(axis: Axis, at: number, count: number) {
  if (!state.totalRows) return
  select(axis, at)
  if (count > 1) select(axis, at + count - 1, true)
}
