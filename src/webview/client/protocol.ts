// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import type { CellStyle, FilterRange, MergeRange } from "../../model"
import type { ColumnFilter, SortState } from "../../grid"

export type { CellStyle, ColumnFilter, FilterRange, SortState }

export interface GroupToggle {
  /** Index of the row/column carrying the +/- button. */
  at: number
  start: number
  end: number
  collapsed: boolean
}

export interface InitPayload {
  images: ViewImage[]
  colCount: number
  totalRows: number
  unfilteredRows: number
  rowVersion: number
  sheets: { name: string; index: number; color?: string | null }[]
  /** How many sheets are hidden; they have no tab. */
  hiddenSheets?: number
  /** False for CSV: one sheet only. */
  canEditSheets: boolean
  /** What cells without their own font show. */
  defaultFont?: { name: string; size: number }
  sheetIndex: number
  sheetName: string
  fileName: string
  isAutoSaveEnabled: boolean
  sort: SortState | null
  activeFilters: number[]
  /** False while a sort or filter is active: row indices would be ambiguous. */
  canEditStructure: boolean
  isCsv: boolean
  /** The CSV's text encoding, as a label; absent for workbooks. */
  encoding?: string
  /** Frozen rows still visible, as view rows 0..frozenRows-1. */
  frozenRows: number
  /** The sheet's frozen row count, for the Freeze menu. */
  frozenRowCount: number
  frozenCols: number
  filter: FilterRange | null
  colLevels: Record<number, number>
  colToggles: GroupToggle[]
  /** Hidden columns, whether by hand or by a collapsed group. */
  hiddenCols: number[]
  /** Column widths in pixels, for columns that have one. */
  colWidths: Record<number, number>
  /** Row heights in pixels by view row, for rows that have one. */
  rowHeights: Record<number, number>
}

/** A merge in view rows, with its top-left cell's text for clipped pieces. */
export interface ViewMerge extends MergeRange {
  text: string
  style: CellStyle | null
}

export interface RowOutline {
  level: number
  toggle?: { start: number; end: number; collapsed: boolean }
}

export interface Match {
  row: number
  col: number
  /** Model sheet index; rows on other sheets are sheet rows, not view rows. */
  sheet: number
}

export interface FindResultsPayload {
  query: string
  matches: Match[]
  truncated: boolean
}

export interface ActiveCellPayload {
  row: number
  col: number
  ref: string
  text: string
  style: CellStyle | null
}

export interface WindowPayload {
  start: number
  rows: string[][]
  /** View rows 0..frozen-1, sent with every window. */
  frozenRows: string[][]
  frozenOriginalIndices: number[]
  styles: Record<string, CellStyle>
  originalIndices: number[]
  merges: ViewMerge[]
  outline: Record<number, RowOutline>
  /** Hand-hidden rows next to a view row: below it, or above it when `after`. */
  unhide: Record<number, { start: number; end: number; after?: boolean }>
  /** "viewRow,col" of cells holding a number or date. */
  numeric: string[]
  links: string[]
  /** Cells with a list rule, shown with a dropdown arrow. */
  dropdowns: string[]
  rowVersion: number
}

export interface AggregatesPayload {
  sum: string
  avg: string
  min: string
  max: string
  count: number
  numericCount: number
}

export interface FilterOptionsPayload {
  column: number
  values: string[]
  colors: string[]
  current: ColumnFilter | null
}

export interface EditValuePayload {
  row: number
  col: number
  text: string
}

export interface SelectionRange {
  startRow: number
  startCol: number
  endRow: number
  endCol: number
}

export interface VsCodeApi {
  postMessage(message: { type: string; payload?: unknown }): void
  getState(): unknown
  setState(state: unknown): void
}

declare global {
  function acquireVsCodeApi(): VsCodeApi
}

/** A sheet picture, placed by view row. */
export interface ViewImage {
  id: string
  from: { row: number; col: number; dx: number; dy: number }
  to?: { row: number; col: number; dx: number; dy: number }
  width?: number
  height?: number
}
