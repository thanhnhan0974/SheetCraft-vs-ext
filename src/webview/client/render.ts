// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import type { CellStyle, SelectionRange } from "./protocol"
import {
  OVERSCAN,
  columnWidth,
  rowAt,
  rowHeight,
  rowTop,
  state,
  vscode,
} from "./state"
import { getColumnLetter, gridFontPx, readableTextColor, sheetRowNumber } from "../../model"

export const dom = {
  grid: document.getElementById("grid") as HTMLDivElement,
  body: document.getElementById("gridBody") as HTMLTableSectionElement,
  head: document.getElementById("gridHead") as HTMLTableSectionElement,
  loading: document.getElementById("loading") as HTMLDivElement,
  sheetTabs: document.getElementById("sheetTabs") as HTMLDivElement,
  sheetName: document.getElementById("sheetName") as HTMLSpanElement,
  selInfo: document.getElementById("selInfo") as HTMLDivElement,
  agg: document.getElementById("agg") as HTMLDivElement,
  rowCount: document.getElementById("rowCount") as HTMLSpanElement,
}

function widthStyle(col: number): string {
  const w = columnWidth(col)
  return `width:${w}px;min-width:${w}px;max-width:${w}px;`
}

const GUTTER = 52

/** Sticky left offset of a frozen column: the gutter plus the columns before it. */
function frozenLeft(col: number): number {
  let left = GUTTER
  for (let c = 0; c < col; c++) if (!state.hiddenCols.has(c)) left += columnWidth(c)
  return left
}

/** Extra inline CSS and classes that pin a frozen column while scrolling sideways. */
function frozenCol(col: number): { css: string; cls: string } {
  if (col >= state.frozenCols) return { css: "", cls: "" }
  const edge = col === state.frozenCols - 1 ? " freeze-edge-col" : ""
  return { css: `left:${frozenLeft(col)}px;`, cls: ` frozen-col${edge}` }
}

function visibleCols(): number[] {
  const cols: number[] = []
  for (let c = 0; c < state.colCount; c++) if (!state.hiddenCols.has(c)) cols.push(c)
  return cols
}

/**
 * Column letters, plus a bar above them for column groups. The letter rows
 * are rebuilt with the frozen rows, which live in the same sticky <thead>.
 */
function headerRowsHtml(): string {
  const cols = visibleCols()
  const corner = `<th class="corner" style="width:${GUTTER}px;min-width:${GUTTER}px;max-width:${GUTTER}px"></th>`
  let html = ""

  if (Object.keys(state.colLevels).length > 0) {
    html += `<tr class="col-outline">${corner}`
    for (const col of cols) {
      const level = state.colLevels[col] ?? 0
      const toggle = state.colToggles.find((t) => t.at === col)
      const frozen = frozenCol(col)
      html +=
        `<th class="outline-cell${frozen.cls}" style="${widthStyle(col)}${frozen.css}">` +
        (level > 0 ? `<span class="outline-bar-h"></span>` : "") +
        (toggle ? toggleButton("col", toggle) : "") +
        "</th>"
    }
    html += "</tr>"
  }

  html += `<tr class="col-letters">${corner.replace('class="corner"', 'id="selectAll" class="corner"')}`
  const handHidden = (c: number) => state.hiddenCols.has(c) && !state.colLevels[c]
  cols.forEach((col, index) => {
    const frozen = frozenCol(col)
    // Arrows that bring back hand-hidden columns, as Sheets draws them.
    let marks = ""
    if (handHidden(col - 1)) {
      let start = col - 1
      while (handHidden(start - 1)) start--
      marks += unhideButton("col", start, col - 1, "before")
    }
    if (index === cols.length - 1 && handHidden(col + 1)) {
      let end = col + 1
      while (handHidden(end + 1)) end++
      marks += unhideButton("col", col + 1, end, "after")
    }
    html +=
      `<th class="col-letter${frozen.cls}" data-col="${col}" style="${widthStyle(col)}${frozen.css}">` +
      `${getColumnLetter(col)}` +
      `<span class="col-menu" data-col="${col}" title="Column actions">▾</span>` +
      marks +
      `<div class="col-resizer" data-col="${col}"></div></th>`
  })
  return html + "</tr>"
}

function unhideButton(axis: "row" | "col", start: number, end: number, side: "before" | "after") {
  const label = `Unhide ${axis === "row" ? "rows" : "columns"}`
  return (
    `<button class="unhide unhide-${axis} unhide-${side}" data-axis="${axis}" data-start="${start}" ` +
    `data-end="${end}" title="${label}" aria-label="${label}"></button>`
  )
}

function toggleButton(axis: "row" | "col", toggle: { start: number; end: number; collapsed: boolean }) {
  const label = toggle.collapsed ? "Expand group" : "Collapse group"
  return (
    `<button class="group-toggle" data-axis="${axis}" data-start="${toggle.start}" data-end="${toggle.end}" ` +
    `title="${label}" aria-label="${label}">${toggle.collapsed ? "+" : "−"}</button>`
  )
}

/** Rebuild the sticky header: column letters and the frozen rows. */
export function renderHeaders() {
  const parts = [headerRowsHtml()]
  const merges = clipMerges(0, state.frozenRows)
  for (let i = 0; i < state.frozenRows; i++) {
    const last = i === state.frozenRows - 1 ? " freeze-edge-row" : ""
    parts.push(rowHtml(i, state.frozenData[i] ?? [], state.frozenOriginalIndices[i], merges, last))
  }
  dom.head.innerHTML = parts.join("")
}

export function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    // Also used inside attributes, such as a note in title="".
    .replace(/"/g, "&quot;")
}

/** Hover text for a cell showing an error value. */
const ERROR_HELP: Record<string, string> = {
  "#DIV/0!": "Division by zero or by an empty cell.",
  "#N/A": "A value was not found, for example by a lookup.",
  "#NAME?": "Unknown name: a function SheetCraft doesn't support yet, a named range, or a typo.",
  "#NULL!": "The referenced ranges don't intersect.",
  "#NUM!": "A number is invalid or out of range for this calculation.",
  "#REF!": "Invalid reference: a deleted cell, a missing sheet, or a formula that refers to itself.",
  "#VALUE!": "A value has the wrong type, such as text where a number is needed.",
  "#ERROR!": "The formula could not be read or calculated. Check its syntax.",
}

/** Find-and-replace highlighting for the current window. */
function isMatch(row: number, col: number): string {
  if (state.matches.length === 0) return ""
  const currentMatch = state.currentMatch
  if (currentMatch && currentMatch.row === row && currentMatch.col === col) {
    return " match match-current"
  }
  return state.matches.some((m) => m.row === row && m.col === col)
    ? " match"
    : ""
}

function isSelected(row: number, col: number): boolean {
  for (const range of state.ranges) {
    if (
      row >= Math.min(range.startRow, range.endRow) &&
      row <= Math.max(range.startRow, range.endRow) &&
      col >= Math.min(range.startCol, range.endCol) &&
      col <= Math.max(range.startCol, range.endCol)
    ) {
      return true
    }
  }
  return false
}

function inRange(range: SelectionRange, row: number, col: number) {
  return (
    row >= Math.min(range.startRow, range.endRow) &&
    row <= Math.max(range.startRow, range.endRow) &&
    col >= Math.min(range.startCol, range.endCol) &&
    col <= Math.max(range.startCol, range.endCol)
  )
}

/**
 * Classes that draw a range's outline on its edge cells: the selection's
 * solid border (`sel-*`) and the dashed marquee of the last copy (`cp-*`).
 */
function edgeClasses(row: number, col: number, lastRow = row, lastCol = col): string {
  let out = ""
  const edges = (range: SelectionRange, prefix: string) => {
    if (!inRange(range, row, col)) return
    if (row === Math.min(range.startRow, range.endRow)) out += ` ${prefix}-t`
    if (lastRow >= Math.max(range.startRow, range.endRow)) out += ` ${prefix}-b`
    if (col === Math.min(range.startCol, range.endCol)) out += ` ${prefix}-l`
    if (lastCol >= Math.max(range.startCol, range.endCol)) out += ` ${prefix}-r`
  }
  for (const range of state.ranges) edges(range, "sel")
  if (state.copyRange) edges(state.copyRange, "cp")
  if (state.fillRange) edges(state.fillRange, "fp")
  // The fill handle sits on the bottom-right corner of a single range.
  const only = state.ranges.length === 1 ? state.ranges[0] : undefined
  if (
    only &&
    !state.fillRange &&
    lastRow >= Math.max(only.startRow, only.endRow) &&
    lastCol >= Math.max(only.startCol, only.endCol) &&
    inRange(only, row, col)
  ) {
    out += " fill-corner"
  }
  return out
}

const EDGE_CLASSES = [
  "sel-t", "sel-b", "sel-l", "sel-r",
  "cp-t", "cp-b", "cp-l", "cp-r",
  "fp-t", "fp-b", "fp-l", "fp-r",
  "fill-corner",
]

interface PlacedMerge {
  rowspan: number
  colspan: number
  text: string
  style: CellStyle | null
}

/**
 * The merges drawn within view rows [from, to): each clipped to that band,
 * keyed by the cell that carries the rowspan, plus the set of cells it covers.
 * A merge cut by the band's edge shows its top-left text in the part we draw.
 */
function clipMerges(from: number, to: number) {
  const anchors = new Map<string, PlacedMerge>()
  const covered = new Set<string>()
  for (const merge of state.merges) {
    const top = Math.max(merge.top, from)
    const bottom = Math.min(merge.bottom, to - 1)
    if (top > bottom) continue
    let left = merge.left
    while (left <= merge.right && state.hiddenCols.has(left)) left++
    if (left > merge.right) continue
    let colspan = 0
    for (let c = left; c <= merge.right; c++) if (!state.hiddenCols.has(c)) colspan++
    anchors.set(`${top},${left}`, {
      rowspan: bottom - top + 1,
      colspan,
      text: merge.text,
      style: merge.style,
    })
    for (let r = top; r <= bottom; r++) {
      for (let c = left; c <= merge.right; c++) {
        if (r !== top || c !== left) covered.add(`${r},${c}`)
      }
    }
  }
  return { anchors, covered }
}

function cellCss(style: CellStyle | null | undefined): string {
  let css = ""
  if (style?.valign) css += `vertical-align:${style.valign};`
  const borders = style?.borders
  if (borders) {
    // Right and bottom reuse the grid line; top and left are inset shadows.
    if (borders.right) css += "border-right-color:var(--cell-border);"
    if (borders.bottom) css += "border-bottom-color:var(--cell-border);"
    if (borders.top) css += "--bt:inset 0 1px 0 var(--cell-border);"
    if (borders.left) css += "--bl:inset 1px 0 0 var(--cell-border);"
  }
  css += fontCss(style)
  if (style?.bold) css += "font-weight:bold;"
  if (style?.italic) css += "font-style:italic;"
  if (style?.underline) css += "text-decoration:underline;"
  if (style?.align) css += `text-align:${style.align};`
  // Colours are hex-validated in the extension host before they get here.
  if (style?.bgColor) css += `background-color:${style.bgColor};`
  if (style?.fontColor) css += `color:${style.fontColor};`
  else if (style?.bgColor) {
    // Keep the text legible on a fill the theme knows nothing about.
    const readable = readableTextColor(style.bgColor)
    if (readable) css += `color:${readable};`
  }
  return css
}

function gutterHtml(viewRow: number, originalRow: number | undefined): string {
  const outline = state.outline[viewRow]
  const bar = outline && outline.level > 0 ? `<span class="outline-bar-v"></span>` : ""
  const toggle = outline?.toggle ? toggleButton("row", outline.toggle) : ""
  const hidden = state.unhide[viewRow]
  const unhide = hidden ? unhideButton("row", hidden.start, hidden.end, hidden.after ? "after" : "before") : ""
  return (
    `<td class="row-header" data-row="${viewRow}">${bar}${toggle}${unhide}` +
    `${originalRow === undefined ? "" : sheetRowNumber(originalRow)}` +
    `<div class="row-resizer"></div></td>`
  )
}

/**
 * A cell's own font. The name is checked by the host (letters, digits, space,
 * dot, dash, underscore) so it can sit in single quotes; an unknown font falls
 * back to the editor's.
 */
function fontCss(style: CellStyle | null | undefined): string {
  let css = ""
  if (style?.fontName) css += `font-family:'${style.fontName}',var(--vscode-font-family),sans-serif;`
  if (style?.fontSize) css += `font-size:${gridFontPx(style.fontSize, state.defaultFont.size)}px;`
  return css
}

let measure: CanvasRenderingContext2D | null | undefined
let bodyFont = ""

/** Text width in the cell font; Infinity when the canvas is unavailable. */
function textWidth(text: string, style: CellStyle | null | undefined): number {
  if (measure === undefined) {
    measure = document.createElement("canvas").getContext("2d")
    const body = getComputedStyle(document.body)
    bodyFont = `${body.fontSize} ${body.fontFamily}`
  }
  if (!measure) return Infinity
  const font =
    style?.fontName || style?.fontSize
      ? `${gridFontPx(style.fontSize, state.defaultFont.size)}px ${style.fontName ? `'${style.fontName}',` : ""}${bodyFont.slice(bodyFont.indexOf(" ") + 1)}`
      : bodyFont
  measure.font = `${style?.italic ? "italic " : ""}${style?.bold ? "bold " : ""}${font}`
  return measure.measureText(text).width
}

/** Cell padding on both sides (see `th, td` in styles.ts). */
const CELL_PADDING = 14

/**
 * How far a cell's text runs into empty neighbours, in px, as in Sheets:
 * left-aligned text runs right, right-aligned runs left, centred both ways
 * equally, and only as far as the text needs. Neighbours stop it when they
 * hold text, belong to a merge, carry a control, or sit across the
 * frozen-column edge. Undefined when nothing spills.
 */
function overflowSpan(
  viewRow: number,
  rowData: string[],
  cols: number[],
  index: number,
  style: CellStyle | null | undefined,
  merges: ReturnType<typeof clipMerges>,
  isFilterHeader: boolean,
): { left: number; right: number } | undefined {
  const excess = textWidth(rowData[cols[index]] ?? "", style) + CELL_PADDING - columnWidth(cols[index])
  if (excess <= 0) return undefined
  const align = style?.align
  const frozen = cols[index] < state.frozenCols
  const free = (c: number) => {
    const key = `${viewRow},${c}`
    return (
      (rowData[c] ?? "") === "" &&
      !merges.covered.has(key) &&
      !merges.anchors.has(key) &&
      !state.dropdowns.has(key) &&
      !isFilterHeader &&
      c < state.frozenCols === frozen
    )
  }
  const run = (step: 1 | -1, need: number) => {
    let px = 0
    for (let i = index + step; px < need && i >= 0 && i < cols.length && free(cols[i]); i += step) {
      px += columnWidth(cols[i])
    }
    return Math.min(px, need)
  }
  let left = 0
  let right = 0
  if (align === "right") left = run(-1, excess)
  else if (align === "center") left = right = Math.min(run(-1, excess / 2), run(1, excess / 2))
  else right = run(1, excess)
  return left || right ? { left: Math.ceil(left), right: Math.ceil(right) } : undefined
}

/**
 * Per row: each spilling cell's extent, and the columns whose right grid line
 * the spilled text crosses (Sheets hides those lines).
 */
function rowSpills(
  viewRow: number,
  rowData: string[],
  cols: number[],
  merges: ReturnType<typeof clipMerges>,
  isFilterHeader: boolean,
) {
  const spills = new Map<number, { left: number; right: number }>()
  const crossed = new Set<number>()
  const filter = state.filter
  cols.forEach((col, index) => {
    const key = `${viewRow},${col}`
    const style = state.windowStyles[key]
    if (
      merges.covered.has(key) || merges.anchors.has(key) || style?.wrap || style?.clip ||
      (rowData[col] ?? "") === "" || state.numeric.has(key) || state.dropdowns.has(key) ||
      (isFilterHeader && filter && col >= filter.left && col <= filter.right)
    ) {
      return
    }
    const spill = overflowSpan(viewRow, rowData, cols, index, style, merges, isFilterHeader)
    if (!spill) return
    spills.set(col, spill)
    // Right edges relative to this cell's left edge; text covers [-left, width + right].
    let edge = columnWidth(col)
    for (let i = index; i < cols.length && edge < columnWidth(col) + spill.right; i++) {
      crossed.add(cols[i])
      edge += columnWidth(cols[i + 1] ?? col)
    }
    edge = 0
    for (let i = index - 1; i >= 0 && edge > -spill.left; i--) {
      crossed.add(cols[i])
      edge -= columnWidth(cols[i])
    }
  })
  return { spills, crossed }
}

/** The spill box is absolutely placed, so alignment moves to flex. */
function spillAlign(style: CellStyle | null | undefined): string {
  const justify = style?.align === "right" ? "flex-end" : style?.align === "center" ? "center" : "flex-start"
  const items = style?.valign === "top" ? "flex-start" : style?.valign === "bottom" ? "flex-end" : "center"
  return `justify-content:${justify};align-items:${items};`
}

function rowHtml(
  viewRow: number,
  rowData: string[],
  originalRow: number | undefined,
  merges: ReturnType<typeof clipMerges>,
  rowClass = "",
): string {
  const filter = state.filter
  const isFilterHeader = filter !== null && originalRow === filter.top
  const parts = [
    `<tr class="${rowClass.trim()}" style="height:${rowHeight(viewRow)}px">`,
    gutterHtml(viewRow, originalRow),
  ]

  const cols = visibleCols()
  const { spills, crossed } = rowSpills(viewRow, rowData, cols, merges, isFilterHeader)
  for (const col of cols) {
    const key = `${viewRow},${col}`
    if (merges.covered.has(key)) continue
    const merge = merges.anchors.get(key)
    const style = merge ? merge.style : state.windowStyles[key]
    const frozen = frozenCol(col)
    const css = (merge ? "" : widthStyle(col)) + frozen.css + cellCss(style)

    const selected = isSelected(viewRow, col) ? " selected" : ""
    const matched = isMatch(viewRow, col)
    const isCursor =
      state.cursor && state.cursor.r === viewRow && state.cursor.c === col ? " cursor" : ""
    const text = merge ? merge.text : (rowData[col] ?? "")
    // An explicit alignment wins over the automatic numeric right-align.
    const numeric = !style?.align && state.numeric.has(key) ? " numeric" : ""
    const span = merge ? ` rowspan="${merge.rowspan}" colspan="${merge.colspan}"` : ""
    const mergedClass = merge ? " merged" : ""
    const link = state.links.has(key) ? " link" : ""
    // The note shows as a corner mark and, on hover, as the cell's tooltip,
    // under the explanation of an error value.
    const hint = [ERROR_HELP[text], style?.note].filter(Boolean).join("\n\n")
    const note = hint ? ` title="${escapeHtml(hint)}"` : ""
    const noteClass = style?.note ? " has-note" : ""
    const edges = merge
      ? edgeClasses(viewRow, col, viewRow + merge.rowspan - 1, lastSpannedCol(col, merge.colspan))
      : edgeClasses(viewRow, col)
    // A wrapped cell's text is boxed to the row's height: a table row would
    // otherwise grow to fit it and throw the scroll offsets out.
    const spill = spills.get(col)
    const body = style?.wrap
      ? `<div class="wrap" style="max-height:${rowHeight(viewRow) * (merge?.rowspan ?? 1) - 2}px">${escapeHtml(text)}</div>`
      : spill
        ? `<div class="spill" style="left:${-spill.left}px;right:${-spill.right}px;${spillAlign(style)}">${escapeHtml(text)}</div>`
        : escapeHtml(text)
    const spillClass = (spill ? " overflow" : "") + (crossed.has(col) ? " spill-through" : "")

    let icon = ""
    let filterClass = ""
    if (isFilterHeader && col >= filter.left && col <= filter.right) {
      const active = state.activeFilters.has(col) || state.sort?.column === col
      filterClass = active ? " filter-header filtered" : " filter-header"
      icon = `<span class="filter-icon" data-col="${col}" title="Sort and filter">${FILTER_GLYPH}</span>`
    } else if (state.dropdowns.has(key)) {
      filterClass = " has-dropdown"
      icon = `<span class="dd-arrow" title="Choose from list (Alt+Down)">&#9662;</span>`
    }

    parts.push(
      `<td class="cell${selected}${isCursor}${numeric}${matched}${mergedClass}${frozen.cls}${filterClass}${link}${noteClass}${spillClass}${edges}" ` +
        `data-row="${viewRow}" data-col="${col}"${span}${note} style="${css}">` +
        body +
        icon +
        "</td>",
    )
  }
  parts.push("</tr>")
  return parts.join("")
}

/** The last column a colspan reaches, skipping hidden columns. */
function lastSpannedCol(col: number, colspan: number): number {
  let last = col
  let shown = 1
  while (shown < colspan) {
    last++
    if (!state.hiddenCols.has(last)) shown++
  }
  return last
}

const FILTER_GLYPH =
  '<svg viewBox="0 0 16 16" width="11" height="11" aria-hidden="true"><path d="M2 3h12l-4.6 5.4V13l-2.8-1.4V8.4z" fill="currentColor"/></svg>'

/**
 * Render the current window plus spacer rows standing in for everything above
 * and below it, so the DOM holds a screenful of cells instead of the sheet.
 * Frozen rows are not part of the body: they sit in the sticky header.
 */
export function renderBody() {
  const cols = visibleCols().length
  const start = state.windowStart
  const rows = state.windowRows
  const frozen = state.frozenRows

  const before = Math.max(0, rowTop(start) - rowTop(frozen))
  const after = Math.max(0, rowTop(state.totalRows) - rowTop(start + rows.length))

  const parts: string[] = []
  if (before > 0) {
    parts.push(`<tr class="spacer" style="height:${before}px"><td colspan="${cols + 1}"></td></tr>`)
  }

  const merges = clipMerges(start, start + rows.length)
  for (let i = 0; i < rows.length; i++) {
    parts.push(rowHtml(start + i, rows[i], state.windowOriginalIndices[i], merges))
  }

  if (after > 0) {
    parts.push(`<tr class="spacer" style="height:${after}px"><td colspan="${cols + 1}"></td></tr>`)
  }

  dom.body.innerHTML = parts.join("")
  updateHeaderSelectionState()
}

/** Highlight column/row headers covered by the selection. */
function updateHeaderSelectionState() {
  const colSelected = new Set<number>()
  let fullColumns = false
  for (const range of state.ranges) {
    const top = Math.min(range.startRow, range.endRow)
    const bottom = Math.max(range.startRow, range.endRow)
    if (top === 0 && bottom >= state.totalRows - 1) fullColumns = true
    for (
      let c = Math.min(range.startCol, range.endCol);
      c <= Math.max(range.startCol, range.endCol);
      c++
    ) {
      colSelected.add(c)
    }
  }

  dom.head.querySelectorAll<HTMLElement>("th.col-letter").forEach((th) => {
    const col = Number(th.dataset.col)
    th.classList.toggle("col-selected", fullColumns && colSelected.has(col))
    th.classList.toggle("col-active", colSelected.has(col))
  })

  dom.grid.querySelectorAll<HTMLElement>("td.row-header").forEach((cell) => {
    const row = Number(cell.dataset.row)
    const full = state.ranges.some(
      (range) =>
        row >= Math.min(range.startRow, range.endRow) &&
        row <= Math.max(range.startRow, range.endRow) &&
        Math.min(range.startCol, range.endCol) === 0 &&
        Math.max(range.startCol, range.endCol) >= state.colCount - 1,
    )
    cell.classList.toggle("row-selected", full)
    cell.classList.toggle(
      "row-active",
      state.ranges.some(
        (range) => row >= Math.min(range.startRow, range.endRow) && row <= Math.max(range.startRow, range.endRow),
      ),
    )
  })
}

/**
 * Repaint selection classes without rebuilding the DOM.
 *
 * Drag-select used to run a full-grid querySelectorAll on every mousemove; this
 * only touches the rows currently materialised.
 */
export function refreshSelectionClasses() {
  dom.grid.querySelectorAll<HTMLElement>("td.cell").forEach((cell) => {
    const row = Number(cell.dataset.row)
    const col = Number(cell.dataset.col)
    cell.classList.toggle("selected", isSelected(row, col))
    cell.classList.toggle(
      "cursor",
      !!state.cursor && state.cursor.r === row && state.cursor.c === col,
    )
    const matched = isMatch(row, col)
    cell.classList.toggle("match", matched !== "")
    cell.classList.toggle("match-current", matched.includes("match-current"))
    const rowspan = Number(cell.getAttribute("rowspan") ?? 1)
    const colspan = Number(cell.getAttribute("colspan") ?? 1)
    const edges = edgeClasses(row, col, row + rowspan - 1, lastSpannedCol(col, colspan)).trim().split(" ")
    for (const name of EDGE_CLASSES) cell.classList.toggle(name, edges.includes(name))
  })
  updateHeaderSelectionState()
}

/** Which rows the viewport needs right now, including overscan. */
export function visibleRange(): { start: number; count: number } {
  const scrollTop = dom.grid.scrollTop
  const height = dom.grid.clientHeight || 600
  // Body row 0 is the first row after the frozen ones.
  const frozen = state.frozenRows
  const base = rowTop(frozen)
  const first = Math.max(frozen, rowAt(base + scrollTop) - OVERSCAN)
  const last = Math.min(state.totalRows - 1, rowAt(base + scrollTop + height) + OVERSCAN)
  return {
    start: first,
    count: Math.max(0, last - first + 1),
  }
}

/** Ask the host for rows if the viewport has moved outside what we hold. */
export function ensureWindow(force = false) {
  const { start, count } = visibleRange()
  const haveStart = state.windowStart
  const haveEnd = state.windowStart + state.windowRows.length

  const covered =
    !force &&
    state.windowVersion === state.rowVersion &&
    start >= haveStart &&
    start + count <= haveEnd

  if (covered) return

  const pending = state.pendingWindow
  if (
    !force &&
    pending &&
    pending.start === start &&
    pending.count === count
  ) {
    return
  }

  state.pendingWindow = { start, count }
  vscode.postMessage({ type: "requestWindow", payload: { start, count } })
}

export function renderSheetTabs(
  sheets: { name: string; index: number; color?: string | null }[],
  activeIndex: number,
  activeName: string,
  editable: boolean,
) {
  dom.sheetTabs.dataset.editable = String(editable)
  // A CSV has one sheet and the tab strip is noise, but the name still
  // belongs somewhere, so it moves to the status bar instead.
  if (sheets.length <= 1 && !editable) {
    dom.sheetTabs.innerHTML = ""
    dom.sheetTabs.classList.add("hidden")
    dom.sheetName.textContent = activeName
    dom.sheetName.classList.remove("hidden")
    return
  }
  dom.sheetName.classList.add("hidden")
  dom.sheetTabs.classList.remove("hidden")
  dom.sheetTabs.innerHTML = sheets
    .map(
      (sheet) =>
        `<button class="sheet-tab${sheet.index === activeIndex ? " active" : ""}" ` +
        // The host only sends #rrggbb; checked again because it lands in markup.
        (sheet.color && /^#[0-9a-f]{6}$/i.test(sheet.color) ? `style="--tab-color:${sheet.color}" data-color="${sheet.color}" ` : "") +
        `data-index="${sheet.index}" title="Double-click to rename, right-click for more">${escapeHtml(sheet.name)}</button>`,
    )
    .join("")
  if (editable) {
    dom.sheetTabs.insertAdjacentHTML(
      "afterbegin",
      `<button class="add-sheet" id="addSheetBtn" title="Add sheet" aria-label="Add sheet">+</button>`,
    )
  }
}

export function renderRowCount(total: number, unfiltered: number) {
  const filtered = total !== unfiltered
  dom.rowCount.textContent = filtered
    ? `${total.toLocaleString()} of ${unfiltered.toLocaleString()} rows`
    : `${total.toLocaleString()} rows`
  dom.rowCount.classList.toggle("filtered", filtered)
}
