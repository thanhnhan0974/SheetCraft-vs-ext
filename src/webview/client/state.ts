// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import type {
  CellStyle,
  GroupToggle,
  InitPayload,
  Match,
  RowOutline,
  SelectionRange,
  ViewMerge,
  VsCodeApi,
} from "./protocol"

export const DEFAULT_COL_WIDTH = 120
export const DEFAULT_ROW_HEIGHT = 28
export const MIN_COL_WIDTH = 50
export const MIN_ROW_HEIGHT = 22
/** Extra rows rendered above and below the viewport to smooth scrolling. */
export const OVERSCAN = 12

export const vscode: VsCodeApi = acquireVsCodeApi()

/**
 * Is this key one VS Code must see? The webview host handles clipboard, undo
 * and select-all from a window listener, so text boxes have to let Ctrl/Cmd
 * keys bubble or those shortcuts do nothing. AltGr reports Ctrl on Windows but
 * is typing (it gives @, { and the like), so it is not a shortcut.
 */
export function isVsCodeShortcut(event: KeyboardEvent): boolean {
  return (event.ctrlKey || event.metaKey) && !event.getModifierState("AltGraph")
}

interface PersistedState {
  theme?: "dark" | "light" | "auto"
}

export const persisted: PersistedState =
  (vscode.getState() as PersistedState) || {}

export function persist() {
  vscode.setState(persisted)
}

export const state = {
  colCount: 0,
  totalRows: 0,
  rowVersion: -1,
  sheetIndex: 0,
  activeFilters: new Set<number>(),
  sort: null as InitPayload["sort"],
  canEditStructure: true,
  isCsv: false,
  /** The last copy from the grid, until the next one. */
  richCopy: null as { text: string; html: string } | null,
  encoding: undefined as string | undefined,
  /** Frozen view rows (rendered in the sticky header) and frozen columns. */
  frozenRows: 0,
  frozenRowCount: 0,
  frozenCols: 0,
  filter: null as InitPayload["filter"],
  colLevels: {} as Record<number, number>,
  colToggles: [] as GroupToggle[],
  hiddenCols: new Set<number>(),

  /** Find-and-replace hits in the current view, and the focused one. */
  matches: [] as Match[],
  currentMatch: null as Match | null,

  /** Rows currently materialised in the DOM. */
  windowStart: 0,
  windowRows: [] as string[][],
  windowStyles: {} as Record<string, CellStyle>,
  /** The workbook default font; a cell's own size scales from it. */
  defaultFont: { name: "Calibri", size: 11 },
  windowOriginalIndices: [] as number[],
  frozenData: [] as string[][],
  frozenOriginalIndices: [] as number[],
  merges: [] as ViewMerge[],
  outline: {} as Record<number, RowOutline>,
  windowVersion: -1,
  pendingWindow: null as { start: number; count: number } | null,

  /** Column widths from the sheet layout, by column index. */
  columnWidths: new Map<number, number>(),
  /** Unhide markers for hand-hidden rows, by view row. */
  unhide: {} as Record<number, { start: number; end: number; after?: boolean }>,
  /** Where the last copy or cut came from, in view coordinates. */
  copyRange: null as SelectionRange | null,
  /** While the fill handle is dragged: the range it would fill. */
  fillRange: null as SelectionRange | null,
  numeric: new Set<string>(),
  /** "viewRow,col" of cells holding a hyperlink. */
  links: new Set<string>(),
  dropdowns: new Set<string>(),

  ranges: [] as SelectionRange[],
  anchor: null as { r: number; c: number } | null,
  cursor: null as { r: number; c: number } | null,
  isDragging: false,
  activeRangeIndex: -1,

  editing: null as { row: number; col: number } | null,
  resizing: null as
    | { type: "col" | "row"; index: number; start: number; size: number; handle: HTMLElement }
    | null,
}

export function columnWidth(col: number): number {
  return state.columnWidths.get(col) ?? DEFAULT_COL_WIDTH
}

/** The sheet row index behind a view row, when that row is loaded. */
export function originalOf(viewRow: number): number | undefined {
  if (viewRow < state.frozenRows) return state.frozenOriginalIndices[viewRow]
  return state.windowOriginalIndices[viewRow - state.windowStart]
}

/**
 * Row geometry. Most rows have the default height, so only the others are
 * kept: sorted view rows plus a running total of how much each adds over the
 * default. Offsets are then a binary search, not a walk over every row.
 */
let customRows: number[] = []
let customHeights = new Map<number, number>()
let extraBefore: number[] = []

export function setRowHeights(heights: Record<number, number>) {
  customHeights = new Map(Object.entries(heights).map(([row, h]) => [Number(row), h]))
  customRows = [...customHeights.keys()].sort((a, b) => a - b)
  extraBefore = []
  let total = 0
  for (const row of customRows) {
    total += (customHeights.get(row) ?? DEFAULT_ROW_HEIGHT) - DEFAULT_ROW_HEIGHT
    extraBefore.push(total)
  }
}

export function rowHeight(viewRow: number): number {
  return customHeights.get(viewRow) ?? DEFAULT_ROW_HEIGHT
}

/** Pixel offset of a view row's top edge from view row 0. */
export function rowTop(viewRow: number): number {
  let lo = 0
  let hi = customRows.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (customRows[mid] < viewRow) lo = mid + 1
    else hi = mid
  }
  return viewRow * DEFAULT_ROW_HEIGHT + (lo > 0 ? extraBefore[lo - 1] : 0)
}

/** The view row whose band contains `offset`, clamped to the sheet. */
export function rowAt(offset: number): number {
  let lo = 0
  let hi = Math.max(0, state.totalRows - 1)
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1
    if (rowTop(mid) <= offset) lo = mid
    else hi = mid - 1
  }
  return lo
}
