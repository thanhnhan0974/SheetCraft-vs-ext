// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import { formatNumber } from "./numberFormat"

/**
 * Shared cell value model.
 *
 * The extension host keeps *raw* cell values (numbers, Dates, booleans, formula
 * objects). The webview only ever receives display strings. Sorting, filtering
 * and aggregates all run in the host against the same display string the
 * webview shows, so the two sides can never disagree about what a cell "is".
 */

export interface FormulaValue {
  formula: string
  result?: string | number | boolean | Date | null
}

export interface HyperlinkValue {
  text: string
  hyperlink: string
}

export type CellValue =
  | string
  | number
  | boolean
  | Date
  | null
  | FormulaValue
  | HyperlinkValue

export type HorizontalAlign = "left" | "center" | "right"
export type VerticalAlign = "top" | "middle" | "bottom"

/** Which edges of a cell carry a border. The file's own line style is kept. */
export interface BorderEdges {
  top?: boolean
  right?: boolean
  bottom?: boolean
  left?: boolean
}

/** Cell style information we round-trip through the UI. */
export interface CellStyle {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  /** Font family and size (pt); absent where they are the workbook default. */
  fontName?: string
  fontSize?: number
  bgColor?: string
  fontColor?: string
  align?: HorizontalAlign
  valign?: VerticalAlign
  wrap?: boolean
  /**
   * Cut text at the cell edge instead of overflowing into empty neighbours.
   * Display only: .xlsx has no such setting, so it is never saved and the
   * file reopens as overflow, as Excel shows it.
   */
  clip?: boolean
  /** Excel number-format code; absent means General. */
  numFmt?: string
  borders?: BorderEdges
  /**
   * The cell's note (an Excel comment), as plain text. Kept with the format so
   * it shifts with rows and columns, undoes, and copies with paste and fill,
   * as notes do in Sheets.
   */
  note?: string
}

/** The workbook's default font: what cells without their own font show. */
export interface DefaultFont {
  name: string
  size: number
}

export const DEFAULT_FONT: DefaultFont = { name: "Calibri", size: 11 }

/**
 * Font names that are safe inside a CSS style attribute: letters of any
 * script, digits, space, dot, dash and underscore.
 */
export function isSafeFontName(name: unknown): name is string {
  return typeof name === "string" && /^[\p{L}\p{N} ._-]{1,63}$/u.test(name)
}

/** A cell font's name and size as CellStyle keeps them: only where they differ from the default. */
export function fontStyleOf(
  font: { name?: unknown; size?: unknown } | undefined,
  defaults: DefaultFont,
): Pick<CellStyle, "fontName" | "fontSize"> {
  const out: Pick<CellStyle, "fontName" | "fontSize"> = {}
  if (isSafeFontName(font?.name) && font?.name !== defaults.name) out.fontName = font?.name as string
  const size = Number(font?.size)
  if (size > 0 && size <= 409 && size !== defaults.size) out.fontSize = size
  return out
}

/** The grid draws the default font at this size (px); others scale from it. */
export const GRID_FONT_PX = 13

/** Pixel size the grid draws a font size (pt) at. */
export function gridFontPx(size: number | undefined, defaultSize: number): number {
  return size ? Math.round((GRID_FONT_PX * size * 10) / defaultSize) / 10 : GRID_FONT_PX
}

/**
 * Display height for a row whose biggest font is `size`, or undefined when
 * the default row (28px, the client's DEFAULT_ROW_HEIGHT) already fits it.
 * Excel autofits such rows on open, so nothing is saved.
 */
export function autoRowHeight(size: number, defaultSize: number): number | undefined {
  const height = Math.ceil(gridFontPx(size, defaultSize) * 1.5 + 8)
  return height > 28 ? height : undefined
}

/** True when a style carries no formatting and can be dropped entirely. */
export function isEmptyStyle(style: CellStyle | undefined): boolean {
  if (!style) return true
  return (
    !style.bold &&
    !style.italic &&
    !style.underline &&
    !style.fontName &&
    !style.fontSize &&
    !style.bgColor &&
    !style.fontColor &&
    !style.align &&
    !style.valign &&
    !style.wrap &&
    !style.clip &&
    !style.numFmt &&
    !style.note &&
    !(style.borders && (style.borders.top || style.borders.right || style.borders.bottom || style.borders.left))
  )
}

export function isFormula(value: unknown): value is FormulaValue {
  return (
    typeof value === "object" &&
    value !== null &&
    typeof (value as FormulaValue).formula === "string"
  )
}

/** Results worked out by calc.ts, which win over the file's cached ones. */
export const computedResults = new WeakMap<FormulaValue, CellValue>()

export function resultOf(value: FormulaValue): CellValue {
  return (computedResults.has(value) ? computedResults.get(value) : value.result ?? null) as CellValue
}

export function isHyperlink(value: unknown): value is HyperlinkValue {
  return (
    typeof value === "object" &&
    value !== null &&
    typeof (value as HyperlinkValue).hyperlink === "string"
  )
}

export function isDate(value: unknown): value is Date {
  return value instanceof Date && !isNaN(value.getTime())
}

/**
 * Only `#rgb` / `#rrggbb` / `#rrggbbaa` survive. Anything else is dropped.
 *
 * Colours originate in untrusted workbook bytes and are interpolated into a
 * `style="..."` attribute in the webview, so an unvalidated value is an HTML
 * injection vector. Reject rather than escape: a colour is never legitimately
 * anything but hex here.
 */
export function sanitizeHexColor(value: unknown): string | undefined {
  if (typeof value !== "string") return undefined
  const trimmed = value.trim()
  if (!/^#(?:[0-9a-fA-F]{3}|[0-9a-fA-F]{6}|[0-9a-fA-F]{8})$/.test(trimmed)) {
    return undefined
  }
  return trimmed.toLowerCase()
}

/**
 * Black or white text, whichever is readable on `background`.
 *
 * A user-chosen fill is an arbitrary colour, but the grid's foreground follows
 * the VS Code theme. Pale yellow under a dark theme therefore renders light-grey
 * text on a light fill, which is close to illegible, so the fill picks its own
 * contrasting foreground unless one was set explicitly.
 *
 * Uses the WCAG relative-luminance formula.
 */
export function readableTextColor(background: string): string | undefined {
  const safe = sanitizeHexColor(background)
  if (!safe) return undefined
  const hex = normalizeHexColor(safe).slice(1)

  const channel = (value: number) => {
    const srgb = value / 255
    return srgb <= 0.03928 ? srgb / 12.92 : Math.pow((srgb + 0.055) / 1.055, 2.4)
  }

  const r = channel(parseInt(hex.slice(0, 2), 16))
  const g = channel(parseInt(hex.slice(2, 4), 16))
  const b = channel(parseInt(hex.slice(4, 6), 16))
  const luminance = 0.2126 * r + 0.7152 * g + 0.0722 * b

  // Contrast against white is (1.05)/(L+0.05); against black (L+0.05)/0.05.
  return luminance > 0.179 ? "#1a1a1a" : "#ffffff"
}

/** Expand `#abc` to `#aabbcc` so downstream ARGB conversion is uniform. */
export function normalizeHexColor(value: string): string {
  if (value.length === 4) {
    return (
      "#" + value[1] + value[1] + value[2] + value[2] + value[3] + value[3]
    )
  }
  return value
}

/** `#rrggbb` (or `#rrggbbaa`) -> ExcelJS `AARRGGBB`. */
export function hexToArgb(value: string): string | undefined {
  const safe = sanitizeHexColor(value)
  if (!safe) return undefined
  const hex = normalizeHexColor(safe).slice(1).toUpperCase()
  if (hex.length === 6) return "FF" + hex
  // #rrggbbaa -> AARRGGBB
  return hex.slice(6, 8) + hex.slice(0, 6)
}

/** ExcelJS `AARRGGBB` -> `#rrggbb`, rejecting anything malformed. */
export function argbToHex(argb: unknown): string | undefined {
  if (typeof argb !== "string") return undefined
  if (!/^[0-9a-fA-F]{8}$/.test(argb) && !/^[0-9a-fA-F]{6}$/.test(argb)) {
    return undefined
  }
  const rgb = argb.length === 8 ? argb.slice(2) : argb
  return sanitizeHexColor("#" + rgb)
}

function pad(n: number): string {
  return n < 10 ? "0" + n : String(n)
}

/**
 * A date is displayed (and therefore filtered/copied) as `YYYY-MM-DD`, plus
 * `HH:MM:SS` when the time component is non-zero.
 *
 * Excel stores dates as UTC-midnight serials, so the UTC accessors are correct
 * here; using local getters shifts dates by a day in negative-offset zones.
 */
export function formatDate(value: Date): string {
  const y = value.getUTCFullYear()
  const m = pad(value.getUTCMonth() + 1)
  const d = pad(value.getUTCDate())
  const hh = value.getUTCHours()
  const mm = value.getUTCMinutes()
  const ss = value.getUTCSeconds()
  const datePart = `${y}-${m}-${d}`
  if (hh === 0 && mm === 0 && ss === 0) return datePart
  return `${datePart} ${pad(hh)}:${pad(mm)}:${pad(ss)}`
}

/**
 * The single source of truth for how a cell reads as text. Used for rendering,
 * filtering, aggregates and clipboard export.
 */
export function formatCellDisplay(value: CellValue, numFmt?: string): string {
  if (value === null || value === undefined) return ""
  if (typeof value === "string") return value
  if (typeof value === "number") {
    if (!Number.isFinite(value)) return ""
    return formatNumber(value, numFmt) ?? String(value)
  }
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE"
  if (isDate(value)) return formatNumber(value, numFmt) ?? formatDate(value)
  if (isFormula(value)) {
    // Show the cached result; fall back to the formula text when Excel never
    // stored one (otherwise the cell renders as "[object Object]").
    const result = resultOf(value)
    if (result === null || result === undefined) return "=" + value.formula
    return formatCellDisplay(result, numFmt)
  }
  if (isHyperlink(value)) return value.text ?? value.hyperlink
  return String(value)
}

/** The text shown when a cell is opened for editing (formulas show as `=...`). */
export function formatCellEdit(value: CellValue): string {
  if (isFormula(value)) return "=" + value.formula
  return formatCellDisplay(value)
}

/**
 * The text the cell editor opens with. Text that typing would turn into
 * something else ("1.10", "true", "'x") gets Excel's apostrophe, so that
 * committing it untouched leaves the cell as it was.
 */
export function editText(value: CellValue): string {
  if (typeof value === "string" && formatCellEdit(coerceInput(value)) !== value) return "'" + value
  return formatCellEdit(value)
}

/** Same type and value; dates compare by time. */
export function sameCellValue(a: CellValue, b: CellValue): boolean {
  const key = (value: CellValue) => typeof value + JSON.stringify(value ?? null)
  return key(a) === key(b)
}

const DATE_ONLY = /^(\d{4})-(\d{2})-(\d{2})$/
const DATE_TIME = /^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::(\d{2}))?$/

/**
 * Turn raw editor input into a typed cell value.
 *
 * Storing everything as a string is what breaks downstream formulas, so numbers,
 * dates, booleans and formulas are recovered here. Leading-zero strings
 * ("007", "00501") and anything quoted with a leading apostrophe stay text,
 * matching Excel's own behaviour.
 */
export function coerceInput(input: string): CellValue {
  if (input === "") return null

  if (input.startsWith("=") && input.length > 1) {
    return { formula: input.slice(1) }
  }

  // Excel's "force text" prefix.
  if (input.startsWith("'")) return input.slice(1)

  const trimmed = input.trim()
  if (trimmed === "") return input

  const upper = trimmed.toUpperCase()
  if (upper === "TRUE") return true
  if (upper === "FALSE") return false

  // Preserve identifiers that merely look numeric: leading zeros, a leading
  // "+", and anything too long to survive as an IEEE double.
  const numericLike = /^-?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/.test(trimmed)
  if (numericLike) {
    const hasLeadingZero = /^-?0\d/.test(trimmed)
    if (!hasLeadingZero && trimmed.replace(/[-.]/g, "").length <= 15) {
      const num = Number(trimmed)
      if (Number.isFinite(num)) return num
    }
    return input
  }

  const dateOnly = DATE_ONLY.exec(trimmed)
  if (dateOnly) {
    const parsed = Date.UTC(
      Number(dateOnly[1]),
      Number(dateOnly[2]) - 1,
      Number(dateOnly[3]),
    )
    const date = new Date(parsed)
    if (!isNaN(date.getTime())) return date
  }

  const dateTime = DATE_TIME.exec(trimmed)
  if (dateTime) {
    const parsed = Date.UTC(
      Number(dateTime[1]),
      Number(dateTime[2]) - 1,
      Number(dateTime[3]),
      Number(dateTime[4]),
      Number(dateTime[5]),
      dateTime[6] ? Number(dateTime[6]) : 0,
    )
    const date = new Date(parsed)
    if (!isNaN(date.getTime())) return date
  }

  return input
}

/** Numeric view of a cell for SUM/AVG and numeric comparisons. */
export function toNumber(value: CellValue): number | null {
  if (typeof value === "number") return Number.isFinite(value) ? value : null
  if (typeof value === "boolean") return value ? 1 : 0
  if (isDate(value)) return value.getTime()
  if (isFormula(value)) return toNumber(resultOf(value))
  if (typeof value === "string") {
    const trimmed = value.trim()
    if (trimmed === "") return null
    const num = Number(trimmed)
    return Number.isFinite(num) ? num : null
  }
  return null
}

/** True when the cell holds no content at all (used for COUNT and blank rows). */
export function isBlank(value: CellValue): boolean {
  return formatCellDisplay(value).trim() === ""
}

const collator = new Intl.Collator(undefined, {
  numeric: true,
  sensitivity: "base",
})

/**
 * Type-aware ordering: numbers numerically, dates chronologically, everything
 * else via a natural-order collator. Blanks always sort last, as in Excel.
 */
export function compareValues(a: CellValue, b: CellValue): number {
  const aBlank = isBlank(a)
  const bBlank = isBlank(b)
  if (aBlank && bBlank) return 0
  if (aBlank) return 1
  if (bBlank) return -1

  const aResolved = isFormula(a) ? resultOf(a) : a
  const bResolved = isFormula(b) ? resultOf(b) : b

  if (isDate(aResolved) && isDate(bResolved)) {
    return aResolved.getTime() - bResolved.getTime()
  }

  const aNum = toNumber(aResolved)
  const bNum = toNumber(bResolved)
  if (aNum !== null && bNum !== null) return aNum - bNum
  if (aNum !== null) return -1
  if (bNum !== null) return 1

  return collator.compare(formatCellDisplay(a), formatCellDisplay(b))
}

/** A merged range in model coordinates (row 0 = sheet row 1), inclusive. */
export interface MergeRange {
  top: number
  left: number
  bottom: number
  right: number
}

/**
 * Where a filter sits, as in Google Sheets: `top` is its header row, which
 * carries the filter buttons; the rows below it are the ones filtered.
 */
export interface FilterRange {
  top: number
  left: number
  right: number
}

/**
 * Sheet structure beyond cell values. Kept as one value so an edit can record
 * it before and after, and so a structural change can be undone exactly.
 */
/**
 * A conditional-format block as ExcelJS reads it: `ref` is an sqref ("A1:A9
 * C1:C9") and rules stay in ExcelJS's shape, so kinds the editor doesn't
 * display still save unchanged.
 */
export interface ConditionalFormat {
  ref: string
  rules: CfRule[]
}

export interface CfRule {
  type?: string
  operator?: string
  priority?: number
  formulae?: unknown[]
  text?: string
  style?: {
    fill?: { type?: string; pattern?: string; bgColor?: { argb?: string }; fgColor?: { argb?: string } } | null
    font?: { bold?: boolean; italic?: boolean; underline?: unknown; color?: { argb?: string } } | null
  }
  cfvo?: { type?: string; value?: unknown }[]
  color?: { argb?: string }[]
  [key: string]: unknown
}

export interface SheetLayout {
  merges: MergeRange[]
  frozenRows: number
  frozenCols: number
  /** Outline (group) level by index; a missing entry is level 0. */
  rowLevels: Map<number, number>
  colLevels: Map<number, number>
  /** Every hidden row/column, whether or not it belongs to a group. */
  hiddenRows: Set<number>
  hiddenCols: Set<number>
  filter: FilterRange | null
  /** Sizes in pixels that differ from the default, by index. */
  colWidths: Map<number, number>
  rowHeights: Map<number, number>
  conditionalFormats: ConditionalFormat[]
  /**
   * Sheet-tab colour as #rrggbb; null for none, or for a theme colour we
   * cannot draw (saving then leaves the file's colour alone).
   */
  tabColor: string | null
  /** Only visible sheets get a tab. "veryHidden" is Excel's VBA-only state. */
  visibility: SheetVisibility
}

export type SheetVisibility = "visible" | "hidden" | "veryHidden"

export function emptyLayout(): SheetLayout {
  return {
    merges: [],
    frozenRows: 0,
    frozenCols: 0,
    rowLevels: new Map(),
    colLevels: new Map(),
    hiddenRows: new Set(),
    hiddenCols: new Set(),
    filter: null,
    colWidths: new Map(),
    rowHeights: new Map(),
    conditionalFormats: [],
    tabColor: null,
    visibility: "visible",
  }
}

export function cloneLayout(layout: SheetLayout): SheetLayout {
  return {
    merges: layout.merges.map((merge) => ({ ...merge })),
    frozenRows: layout.frozenRows,
    frozenCols: layout.frozenCols,
    rowLevels: new Map(layout.rowLevels),
    colLevels: new Map(layout.colLevels),
    hiddenRows: new Set(layout.hiddenRows),
    hiddenCols: new Set(layout.hiddenCols),
    filter: layout.filter ? { ...layout.filter } : null,
    colWidths: new Map(layout.colWidths),
    rowHeights: new Map(layout.rowHeights),
    conditionalFormats: JSON.parse(JSON.stringify(layout.conditionalFormats)),
    tabColor: layout.tabColor,
    visibility: layout.visibility,
  }
}

/** Excel's limit on outline nesting. */
export const MAX_OUTLINE_LEVEL = 7

/**
 * Runs of consecutive indices at outline level 1 or deeper: the outermost
 * groups, which are what the +/- buttons collapse and expand.
 */
export function outlineGroups(levels: Map<number, number>): { start: number; end: number }[] {
  const indices = [...levels.entries()]
    .filter(([, level]) => level > 0)
    .map(([index]) => index)
    .sort((a, b) => a - b)
  const groups: { start: number; end: number }[] = []
  for (const index of indices) {
    const last = groups[groups.length - 1]
    if (last && last.end === index - 1) last.end = index
    else groups.push({ start: index, end: index })
  }
  return groups
}

/** Hidden because a group is collapsed, as opposed to hidden by hand. */
export function isCollapsed(layout: SheetLayout, axis: "row" | "col", index: number): boolean {
  const levels = axis === "row" ? layout.rowLevels : layout.colLevels
  const hidden = axis === "row" ? layout.hiddenRows : layout.hiddenCols
  return hidden.has(index) && (levels.get(index) ?? 0) > 0
}

/**
 * The merge that covers this cell, unless the cell is that merge's top-left
 * master. Covered cells hold no value of their own: a write to one lands on
 * the master in the saved file.
 */
export function coveringMerge(
  merges: readonly MergeRange[],
  row: number,
  col: number,
): MergeRange | undefined {
  return merges.find(
    (m) =>
      row >= m.top &&
      row <= m.bottom &&
      col >= m.left &&
      col <= m.right &&
      (row !== m.top || col !== m.left),
  )
}

export function rangesIntersect(a: MergeRange, b: MergeRange): boolean {
  return a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right
}

/** Excel stores column widths in characters and row heights in points. */
export function excelWidthToPx(width: number): number {
  return Math.round(width * 7 + 5)
}
export function pxToExcelWidth(px: number): number {
  return Math.round(((px - 5) / 7) * 100) / 100
}
export function pointsToPx(points: number): number {
  return Math.round((points * 4) / 3)
}
export function pxToPoints(px: number): number {
  return Math.round(px * 75) / 100
}

/** The 1-based sheet row a model row lives on. */
export function sheetRowNumber(modelRow: number): number {
  return modelRow + 1
}

/** Generate a column letter from a zero-based index (0 -> A, 26 -> AA). */
export function getColumnLetter(index: number): string {
  let result = ""
  let n = index
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result
    n = Math.floor(n / 26) - 1
  }
  return result
}
