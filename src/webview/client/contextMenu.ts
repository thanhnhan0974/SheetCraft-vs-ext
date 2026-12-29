// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import { originalOf, state, vscode } from "./state"
import { refreshSelectionClasses } from "./render"
import { getColumnLetter, sheetRowNumber } from "../../model"

let cutPending = false

/**
 * Clipboard commands. Copy and cut leave a dashed marquee on the source, as
 * Sheets does; it goes with Escape, or once a cut has been pasted.
 */
export function clipboard(action: "copy" | "cut" | "paste" | "pasteValues" | "clear") {
  vscode.postMessage({ type: "clipboard", payload: { action } })
  if (action === "copy" || action === "cut") {
    state.richCopy = null
    state.copyRange = state.ranges[0] ? { ...state.ranges[0] } : null
    cutPending = action === "cut"
  } else if ((action === "paste" || action === "pasteValues") && cutPending) {
    state.copyRange = null
    cutPending = false
  } else return
  refreshSelectionClasses()
}

export function clearCopyMarquee() {
  if (!state.copyRange) return
  state.copyRange = null
  cutPending = false
  refreshSelectionClasses()
}

export interface MenuItem {
  label: string
  action?: () => void
  /** Reason the item is unavailable; shown as a tooltip when disabled. */
  disabled?: string
  separator?: boolean
}

let menu: HTMLDivElement | null = null

export function closeContextMenu() {
  menu?.remove()
  menu = null
}

export function openMenu(items: MenuItem[], x: number, y: number) {
  build(items, x, y)
}

function build(items: MenuItem[], x: number, y: number) {
  closeContextMenu()

  const element = document.createElement("div")
  element.className = "context-menu"

  for (const item of items) {
    if (item.separator) {
      const separator = document.createElement("div")
      separator.className = "sep"
      element.appendChild(separator)
      continue
    }

    const button = document.createElement("button")
    button.type = "button"
    button.textContent = item.label
    if (item.disabled) {
      button.disabled = true
      button.title = item.disabled
    } else {
      button.onclick = () => {
        closeContextMenu()
        item.action?.()
      }
    }
    element.appendChild(button)
  }

  document.body.appendChild(element)

  // Flip the menu back on screen when opened near an edge.
  const rect = element.getBoundingClientRect()
  const left = Math.min(x, window.innerWidth - rect.width - 8)
  const top = Math.min(y, window.innerHeight - rect.height - 8)
  element.style.left = `${Math.max(4, left)}px`
  element.style.top = `${Math.max(4, top)}px`

  element.addEventListener("mousedown", (event) => event.stopPropagation())
  menu = element
}

function send(kind: string, at: number, count: number) {
  vscode.postMessage({ type: "structural", payload: { kind, at, count } })
}

export function layout(payload: Record<string, unknown>) {
  vscode.postMessage({ type: "layout", payload })
}


type Block = { at: number; count: number }

/** The fully selected rows or columns, as sorted runs that don't touch. */
export function selectedBlocks(axis: "row" | "col"): Block[] {
  const last = (axis === "row" ? state.colCount : state.totalRows) - 1
  const spans = state.ranges
    .map((r) => {
      const rows = [Math.min(r.startRow, r.endRow), Math.max(r.startRow, r.endRow)]
      const cols = [Math.min(r.startCol, r.endCol), Math.max(r.startCol, r.endCol)]
      const [along, across] = axis === "row" ? [rows, cols] : [cols, rows]
      return across[0] === 0 && across[1] >= last ? along : null
    })
    .filter((span): span is number[] => span !== null)
    .sort((a, b) => a[0] - b[0])
  const blocks: Block[] = []
  for (const [from, to] of spans) {
    const previous = blocks[blocks.length - 1]
    if (previous && from <= previous.at + previous.count) {
      previous.count = Math.max(previous.count, to - previous.at + 1)
    } else blocks.push({ at: from, count: to - from + 1 })
  }
  return blocks
}

const plural = (count: number, noun: string) =>
  count === 1 ? noun : `${count} ${noun}s`

/** "rows 3 - 5", numbered as the gutter shows them. */
function rowLabel(target: { start: number; count: number }): string {
  const number = (view: number) => {
    const original = originalOf(view)
    return original === undefined ? view + 1 : sheetRowNumber(original)
  }
  const first = number(target.start)
  return target.count === 1 ? `row ${first}` : `rows ${first} - ${number(target.start + target.count - 1)}`
}

function colLabel(target: { start: number; count: number }): string {
  const first = getColumnLetter(target.start)
  return target.count === 1
    ? `column ${first}`
    : `columns ${first} - ${getColumnLetter(target.start + target.count - 1)}`
}

const SORTED_OR_FILTERED =
  "Clear the sort and filters to change rows and columns"

function indices(target: { start: number; count: number }): number[] {
  return Array.from({ length: target.count }, (_, i) => target.start + i)
}

export function openRowMenu(row: number, x: number, y: number) {
  const blocks = selectedBlocks("row")
  // Right-clicking outside the selection acts on the one under the cursor.
  const hit = blocks.find((b) => row >= b.at && row < b.at + b.count)
  const target = hit ? { start: hit.at, count: hit.count } : { start: row, count: 1 }
  const doomed = hit ? blocks : [{ at: row, count: 1 }]
  const total = doomed.reduce((sum, b) => sum + b.count, 0)
  const blocked = state.canEditStructure ? undefined : SORTED_OR_FILTERED

  build(
    [
      {
        label: `Insert ${plural(target.count, "row")} above`,
        disabled: blocked,
        action: () => send("insertRows", target.start, target.count),
      },
      {
        label: `Insert ${plural(target.count, "row")} below`,
        disabled: blocked,
        action: () =>
          send("insertRows", target.start + target.count, target.count),
      },
      { label: "", separator: true },
      {
        label: `Delete ${plural(total, "row")}`,
        disabled: blocked,
        action: () => vscode.postMessage({ type: "structural", payload: { kind: "deleteRows", blocks: doomed } }),
      },
      ...(state.isCsv ? [] : [
          { label: "", separator: true },
          {
            label: `Group ${rowLabel(target)}`,
            disabled: blocked,
            action: () => layout({ action: "group", axis: "row" }),
          },
          {
            label: `Ungroup ${rowLabel(target)}`,
            disabled: blocked,
            action: () => layout({ action: "ungroup", axis: "row" }),
          },
      ]),
      { label: "", separator: true },
      {
        label: `Hide ${rowLabel(target)}`,
        action: () => layout({ action: "hide", axis: "row" }),
      },
      {
        label: "Unhide rows",
        action: () => layout({ action: "unhide", axis: "row" }),
      },
      {
        label: "Fit to data",
        action: () => layout({ action: "autoFit", axis: "row", indices: indices(target) }),
      },
      { label: "", separator: true },
      {
        label: "Clear contents",
        action: () =>
          vscode.postMessage({ type: "clipboard", payload: { action: "clear" } }),
      },
    ],
    x,
    y,
  )
}

export function openColumnMenu(col: number, x: number, y: number) {
  const blocks = selectedBlocks("col")
  // Right-clicking outside the selection acts on the one under the cursor.
  const hit = blocks.find((b) => col >= b.at && col < b.at + b.count)
  const target = hit ? { start: hit.at, count: hit.count } : { start: col, count: 1 }
  const doomed = hit ? blocks : [{ at: col, count: 1 }]
  const total = doomed.reduce((sum, b) => sum + b.count, 0)
  const blocked = state.canEditStructure ? undefined : SORTED_OR_FILTERED

  build(
    [
      {
        label: `Insert ${plural(target.count, "column")} left`,
        disabled: blocked,
        action: () => send("insertCols", target.start, target.count),
      },
      {
        label: `Insert ${plural(target.count, "column")} right`,
        disabled: blocked,
        action: () =>
          send("insertCols", target.start + target.count, target.count),
      },
      { label: "", separator: true },
      {
        label: `Delete ${plural(total, "column")}`,
        disabled: blocked,
        action: () => vscode.postMessage({ type: "structural", payload: { kind: "deleteCols", blocks: doomed } }),
      },
      ...(state.isCsv ? [] : [
          { label: "", separator: true },
          {
            label: `Group ${colLabel(target)}`,
            action: () => layout({ action: "group", axis: "col" }),
          },
          {
            label: `Ungroup ${colLabel(target)}`,
            action: () => layout({ action: "ungroup", axis: "col" }),
          },
      ]),
      { label: "", separator: true },
      {
        label: `Hide ${colLabel(target)}`,
        action: () => layout({ action: "hide", axis: "col" }),
      },
      {
        label: "Unhide columns",
        action: () => layout({ action: "unhide", axis: "col" }),
      },
      {
        label: "Fit to data",
        action: () => layout({ action: "autoFit", axis: "col", indices: indices(target) }),
      },
      { label: "", separator: true },
      {
        label: "Sort A to Z",
        action: () =>
          vscode.postMessage({
            type: "sort",
            payload: { column: target.start, direction: "asc" },
          }),
      },
      {
        label: "Sort Z to A",
        action: () =>
          vscode.postMessage({
            type: "sort",
            payload: { column: target.start, direction: "desc" },
          }),
      },
    ],
    x,
    y,
  )
}

export function openCellMenu(x: number, y: number) {
  build(
    [
      {
        label: "Cut",
        action: () =>
          clipboard("cut"),
      },
      {
        label: "Copy",
        action: () =>
          clipboard("copy"),
      },
      {
        label: "Paste",
        action: () =>
          clipboard("paste"),
      },
      {
        label: "Paste values only",
        action: () => clipboard("pasteValues"),
      },
      ...(state.isCsv ? [] : [
          { label: "", separator: true },
          { label: "Insert link", action: () => vscode.postMessage({ type: "link" }) },
          { label: "Insert note", action: () => vscode.postMessage({ type: "note" }) },
          { label: "Conditional formatting…", action: () => vscode.postMessage({ type: "conditionalFormat" }) },
      ]),
      { label: "", separator: true },
      {
        label: "Clear contents",
        action: () =>
          vscode.postMessage({ type: "clipboard", payload: { action: "clear" } }),
      },
      ...(state.isCsv ? [] : [
          {
            label: "Remove fill colour",
            action: () =>
              vscode.postMessage({ type: "style", payload: { type: "clearFill" } }),
          },
          {
            label: "Clear formatting",
            action: () =>
              vscode.postMessage({
                type: "style",
                payload: { type: "clearFormat" },
              }),
          },
      ]),
    ],
    x,
    y,
  )
}
