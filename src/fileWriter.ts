// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import * as fs from "fs"
import * as path from "path"
import ExcelJS from "exceljs"
import { TableModel, CsvDialect, SheetModel, encodeCsvRow, noteText, readCellValue, sheetOrder } from "./fileParser"
import { readXlsx } from "./readXlsx"
import { encodeText, encodingLabel } from "./encoding"
import { StructuralOp, moveOf } from "./structural"
import { placeImages } from "./images"
import { Move, movedIndex } from "./references"
import {
  CellStyle,
  CellValue,
  excelWidthToPx,
  formatCellDisplay,
  argbToHex,
  DEFAULT_FONT,
  DefaultFont,
  fontStyleOf,
  getColumnLetter,
  hexToArgb,
  pointsToPx,
  pxToExcelWidth,
  pxToPoints,
  isDate,
  isFormula,
  isHyperlink,
  sameCellValue,
} from "./model"

/**
 * What changed since the file was loaded.
 *
 * Keys are `sheetIndex:row,col` using model coordinates. Saving applies only
 * these, so every sheet, formula, merge, chart, column width and number format
 * we never touched survives untouched.
 */
export interface DirtyState {
  cells: Set<string>
  styles: Set<string>
  sheetNames: boolean
  /** Sheets whose layout (merges, freeze, groups, filter range) changed. */
  layouts: Set<number>
  /** Sheets were added, deleted or moved. */
  sheetOrder: boolean
}

export function emptyDirtyState(): DirtyState {
  return { cells: new Set(), styles: new Set(), sheetNames: false, layouts: new Set(), sheetOrder: false }
}

export function dirtyKey(sheetIndex: number, row: number, col: number): string {
  return `${sheetIndex}:${row},${col}`
}

function parseDirtyKey(key: string): {
  sheetIndex: number
  row: number
  col: number
} {
  const [sheetPart, cellPart] = key.split(":")
  const [row, col] = cellPart.split(",")
  return {
    sheetIndex: Number(sheetPart),
    row: Number(row),
    col: Number(col),
  }
}

/** Convert our CellValue union back into something ExcelJS understands. */
function toExcelValue(value: CellValue): ExcelJS.CellValue {
  if (value === null || value === undefined) return null
  if (isFormula(value)) {
    return {
      formula: value.formula,
      result: value.result as never,
    } as ExcelJS.CellFormulaValue
  }
  if (isHyperlink(value)) {
    return {
      text: value.text,
      hyperlink: value.hyperlink,
    } as ExcelJS.CellHyperlinkValue
  }
  if (isDate(value)) return value
  return value as ExcelJS.CellValue
}

/**
 * Apply our three tracked style properties without disturbing the rest of the
 * cell's formatting (size, family, italics, borders, number format...).
 */
function applyCellStyle(cell: ExcelJS.Cell, style: CellStyle | undefined, defaults: DefaultFont) {
  // ExcelJS gives every cell read with the same style index one shared style
  // object; without a copy, formatting this cell reformats all of them.
  cell.style = { ...cell.style }
  // An unchanged note keeps its rich text and box size.
  if ((style?.note ?? "") !== noteText(cell.note)) {
    if (style?.note) cell.note = style.note
    else {
      // shortcut: ExcelJS 4.4 has no API to remove a note. Its writer reads
      // the note from two private places, both cleared here. Recheck when
      // upgrading ExcelJS (a round-trip test covers it).
      const internals = cell as unknown as { _comment?: unknown; _value?: { model?: { comment?: unknown } } }
      internals._comment = undefined
      if (internals._value?.model) delete internals._value.model.comment
    }
  }

  const font: Partial<ExcelJS.Font> = { ...(cell.font || {}) }
  font.bold = !!style?.bold
  font.italic = !!style?.italic
  // Compared with what reading gives, so a font name we can't show stays.
  const read = fontStyleOf(cell.font, defaults)
  if (read.fontName !== style?.fontName) font.name = style?.fontName ?? defaults.name
  if (read.fontSize !== style?.fontSize) font.size = style?.fontSize ?? defaults.size
  if (style?.underline) font.underline = true
  else delete font.underline

  const fontArgb = style?.fontColor ? hexToArgb(style.fontColor) : undefined
  if (fontArgb) font.color = { argb: fontArgb }
  else delete font.color

  cell.font = font as ExcelJS.Font

  const fillArgb = style?.bgColor ? hexToArgb(style.bgColor) : undefined
  if (fillArgb) {
    cell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: fillArgb },
    }
  } else if (cell.fill && cell.fill.type === "pattern") {
    cell.fill = { type: "pattern", pattern: "none" }
  }

  // Justify, distributed, indent and rotation are not modelled and stay.
  const alignment = { ...(cell.alignment || {}) }
  if (style?.align) alignment.horizontal = style.align
  else delete alignment.horizontal
  if (style?.valign) alignment.vertical = style.valign
  else if (["top", "middle", "bottom"].includes(alignment.vertical as string)) delete alignment.vertical
  if (style?.wrap) alignment.wrapText = true
  else delete alignment.wrapText
  cell.alignment = alignment

  const current = cell.numFmt && cell.numFmt.toLowerCase() !== "general" ? cell.numFmt : undefined
  if (current !== style?.numFmt) cell.numFmt = style?.numFmt ?? "General"

  // Only edges that changed are touched, so a file's own line style and
  // colour survive; a new edge is a thin black line, as Sheets draws it.
  const border: Partial<ExcelJS.Borders> = { ...(cell.border || {}) }
  let bordersChanged = false
  for (const edge of ["top", "right", "bottom", "left"] as const) {
    const wanted = !!style?.borders?.[edge]
    if (wanted === !!border[edge]?.style) continue
    bordersChanged = true
    if (wanted) border[edge] = { style: "thin", color: { argb: "FF000000" } }
    else delete border[edge]
  }
  if (bordersChanged) cell.border = border as ExcelJS.Borders
}

/**
 * Locate a shown sheet's worksheet by the name it has on disk. Position is a
 * fallback only while no sheet was ever added, deleted or moved.
 */
function findWorksheet(
  workbook: ExcelJS.Workbook,
  model: TableModel,
  sheetIndex: number,
): ExcelJS.Worksheet | undefined {
  const sheet = model.sheets[sheetIndex]
  if (!sheet) return undefined
  if (model.sheetOrder) {
    if (!sheet.originalName || !model.sheetOrder.includes(sheetIndex)) return undefined
    return workbook.getWorksheet(sheet.originalName) ?? undefined
  }
  return (
    workbook.getWorksheet(sheet.originalName) ??
    workbook.worksheets[sheetIndex] ??
    undefined
  )
}

/** Write a whole sheet into an empty worksheet. */
function writeWholeSheet(worksheet: ExcelJS.Worksheet, sheet: SheetModel, defaults: DefaultFont): void {
  sheet.rows.forEach((rowData, rowIndex) => {
    const row = worksheet.addRow(rowData.map(toExcelValue))
    rowData.forEach((_, colIndex) => {
      const style = sheet.styles.get(`${rowIndex},${colIndex}`)
      if (style) applyCellStyle(row.getCell(colIndex + 1), style, defaults)
    })
  })

  applyLayout(worksheet, sheet)

  worksheet.columns?.forEach((column, index) => {
    if (sheet.layout.colWidths.has(index)) return
    let maxLength = 0
    sheet.rows.forEach((row) => {
      const length = formatCellDisplay(row[index] ?? null).length
      if (length > maxLength) maxLength = length
    })
    column.width = Math.min(Math.max(maxLength + 2, 10), 50)
  })
}

/**
 * Bring the file's sheet list in line with the model's tab order: drop the
 * worksheets no longer shown, then add the sheets the file lacks.
 */
function removeHiddenSheets(workbook: ExcelJS.Workbook, model: TableModel): void {
  if (!model.sheetOrder) return
  const kept = new Set(model.sheetOrder.map((index) => findWorksheet(workbook, model, index)))
  const removed = new Set<string>()
  for (const worksheet of [...workbook.worksheets]) {
    if (kept.has(worksheet)) continue
    removed.add(worksheet.name.toLowerCase())
    workbook.removeWorksheet(worksheet.id)
  }
  if (removed.size === 0) return
  // ExcelJS keeps defined names that point into a removed sheet, which Excel
  // reads as a broken workbook. Their ranges go; a name left with none goes.
  const sheetOf = (range: string) =>
    range.includes("!") ? range.slice(0, range.lastIndexOf("!")).replace(/^'|'$/g, "").replace(/''/g, "'") : ""
  workbook.definedNames.model = workbook.definedNames.model
    .map((name) => ({ ...name, ranges: name.ranges.filter((r) => !removed.has(sheetOf(r).toLowerCase())) }))
    .filter((name) => name.ranges.length > 0)
}

function addAndOrderSheets(workbook: ExcelJS.Workbook, model: TableModel): void {
  if (!model.sheetOrder) return
  model.sheetOrder.forEach((index, position) => {
    const sheet = model.sheets[index]
    let worksheet = findWorksheet(workbook, model, index)
    if (!worksheet) {
      worksheet = workbook.addWorksheet(sheet.name)
      writeWholeSheet(worksheet, sheet, model.defaultFont ?? DEFAULT_FONT)
    }
    // Untyped in ExcelJS 4.4, but `workbook.worksheets` (and so the saved
    // tab order) is sorted by it.
    const ordered = worksheet as unknown as { orderNo: number }
    ordered.orderNo = position
  })
  // The active tab must still exist.
  for (const view of workbook.views ?? []) {
    if ((view.activeTab ?? 0) >= model.sheetOrder.length) view.activeTab = 0
    if ((view.firstSheet ?? 0) >= model.sheetOrder.length) view.firstSheet = 0
  }
}

/** Excel must not open on a hidden sheet: the active and first tabs move to the first visible one. */
function openOnVisibleSheet(workbook: ExcelJS.Workbook): void {
  const sheets = workbook.worksheets
  const visible = (position: number) => (sheets[position]?.state ?? "visible") === "visible"
  const first = sheets.findIndex((_, position) => visible(position))
  if (first < 0) return
  if (!workbook.views?.length) {
    if (!visible(0)) {
      workbook.views = [{ x: 0, y: 0, width: 10000, height: 20000, firstSheet: first, activeTab: first, visibility: "visible" }]
    }
    return
  }
  for (const view of workbook.views) {
    if (!visible(view.activeTab ?? 0)) view.activeTab = first
    if (!visible(view.firstSheet ?? 0)) view.firstSheet = first
  }
}

/**
 * Perform the worksheet splice matching a model-level structural operation.
 *
 * Model row 0 is sheet row 1 and model column 0 is sheet column 1.
 */
function applyStructuralToWorksheet(
  worksheet: ExcelJS.Worksheet,
  op: StructuralOp,
) {
  const blanks = Array.from({ length: op.count }, () => [] as unknown[])

  switch (op.kind) {
    case "moveRows":
      moveOnWorksheet(worksheet, "row", moveOf(op))
      break
    case "moveCols":
      moveOnWorksheet(worksheet, "col", moveOf(op))
      break
    case "insertRows":
      worksheet.spliceRows(op.at + 1, 0, ...blanks)
      break
    case "deleteRows":
      worksheet.spliceRows(op.at + 1, op.count)
      break
    case "insertCols":
      worksheet.spliceColumns(op.at + 1, 0, ...blanks)
      break
    case "deleteCols":
      worksheet.spliceColumns(op.at + 1, op.count)
      break
  }
}

/**
 * ExcelJS has no move, so every cell between the block and its destination is
 * lifted with its style, note and link, then put down at its new address.
 * Formulas are left blank here: all of them on this sheet are dirty and are
 * written from the model afterwards. Heights, widths and merges come from
 * applyLayout.
 */
function moveOnWorksheet(worksheet: ExcelJS.Worksheet, axis: "row" | "col", move: Move) {
  type Raw = { model: ExcelJS.CellModel; _comment?: unknown }
  const from = Math.min(move.at, move.to) + 1
  const until = Math.max(move.at + move.count, move.to)
  const lines = axis === "row" ? Math.max(worksheet.columnCount, 1) : worksheet.rowCount
  const at = (line: number, cross: number) =>
    (axis === "row" ? worksheet.getCell(line, cross) : worksheet.getCell(cross, line)) as unknown as Raw & { address: string }
  const header = (line: number) =>
    (axis === "row" ? worksheet.getRow(line) : worksheet.getColumn(line)) as unknown as { style?: object }

  const lifted: { line: number; style?: object; cells: ExcelJS.CellModel[] }[] = []
  for (let line = from; line <= until; line++) {
    const cells: ExcelJS.CellModel[] = []
    for (let cross = 1; cross <= lines; cross++) cells.push({ ...at(line, cross).model })
    lifted.push({ line, style: header(line).style, cells })
  }
  for (const { line, style, cells } of lifted) {
    const target = movedIndex(line - 1, move) + 1
    header(target).style = style ?? {}
    cells.forEach((model, i) => {
      const cell = at(target, i + 1)
      const formula = model.type === ExcelJS.ValueType.Formula
      cell._comment = undefined // the model setter only ever adds a note
      cell.model = {
        ...model,
        address: cell.address,
        ...(formula ? { type: ExcelJS.ValueType.Null, value: undefined } : {}),
      } as unknown as ExcelJS.CellModel
    })
  }

  const validations = (worksheet as unknown as { dataValidations?: { model: Record<string, unknown> } })
    .dataValidations
  if (!validations) return
  validations.model = Object.fromEntries(
    Object.entries(validations.model).map(([key, rule]) => {
      const m = /^([A-Z]+)(\d+)$/.exec(key)
      if (!m) return [key, rule]
      const col = [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0)
      const row = Number(m[2])
      return axis === "row"
        ? [`${m[1]}${movedIndex(row - 1, move) + 1}`, rule]
        : [`${getColumnLetter(movedIndex(col - 1, move))}${row}`, rule]
    }),
  )
}

function unmergeAll(worksheet: ExcelJS.Worksheet) {
  type Box = { top: number; left: number; bottom: number; right: number }
  const merges = (worksheet as unknown as { _merges: Record<string, Box> })._merges
  for (const [address, box] of Object.entries(merges)) {
    const cells: ExcelJS.Cell[] = []
    for (let r = box.top; r <= box.bottom; r++) {
      for (let c = box.left; c <= box.right; c++) cells.push(worksheet.getCell(r, c))
    }
    // Unmerging gives covered cells the master's style, losing their borders.
    const styles = cells.map((cell) => cell.style)
    worksheet.unMergeCells(address)
    cells.forEach((cell, i) => (cell.style = styles[i]))
  }
}

function filterRef(worksheet: ExcelJS.Worksheet): string | undefined {
  const autoFilter = worksheet.autoFilter as unknown
  if (!autoFilter) return undefined
  if (typeof autoFilter === "string") return autoFilter.replace(/\$/g, "")
  const { from, to } = autoFilter as { from: unknown; to: unknown }
  const ref = (point: unknown) =>
    typeof point === "string"
      ? point
      : `${getColumnLetter((point as { column: number }).column - 1)}${(point as { row: number }).row}`
  return `${ref(from)}:${ref(to)}`
}

/**
 * Write the model's layout onto a worksheet whose merges were cleared first.
 *
 * ExcelJS splices move cells but not row/column outline levels, hidden flags
 * or merges, so after a structural change these are rewritten from the model,
 * which has been shifting them all along. Attributes the model agrees with are
 * left as they are.
 */
function applyLayout(worksheet: ExcelJS.Worksheet, sheet: SheetModel) {
  const layout = sheet.layout

  // Compared with the file, so a theme tab colour we read as null survives.
  if ((argbToHex(worksheet.properties.tabColor?.argb) ?? null) !== layout.tabColor) {
    const argb = layout.tabColor ? hexToArgb(layout.tabColor) : undefined
    if (argb) worksheet.properties.tabColor = { argb }
    else delete (worksheet.properties as { tabColor?: unknown }).tabColor
  }
  if ((worksheet.state ?? "visible") !== layout.visibility) worksheet.state = layout.visibility

  // ExcelJS neither shifts these on splice nor exposes a typed setter.
  const target = worksheet as unknown as { conditionalFormattings: unknown[] }
  if (JSON.stringify(target.conditionalFormattings ?? []) !== JSON.stringify(layout.conditionalFormats)) {
    target.conditionalFormattings = JSON.parse(JSON.stringify(layout.conditionalFormats))
  }

  for (const m of layout.merges) {
    worksheet.mergeCellsWithoutStyle(m.top + 1, m.left + 1, m.bottom + 1, m.right + 1)
  }

  const view = (worksheet.views?.[0] ?? {}) as Partial<ExcelJS.WorksheetViewFrozen>
  const isFrozen = view.state === "frozen"
  const frozenRows = isFrozen ? Number(view.ySplit) || 0 : 0
  const frozenCols = isFrozen ? Number(view.xSplit) || 0 : 0
  if (frozenRows !== layout.frozenRows || frozenCols !== layout.frozenCols) {
    // Keep zoom, gridlines and the rest of the view; only the split changes.
    const next = { ...view } as Record<string, unknown>
    delete next.xSplit
    delete next.ySplit
    delete next.topLeftCell
    if (layout.frozenRows > 0 || layout.frozenCols > 0) {
      next.state = "frozen"
      if (layout.frozenCols > 0) next.xSplit = layout.frozenCols
      if (layout.frozenRows > 0) next.ySplit = layout.frozenRows
      next.topLeftCell = `${getColumnLetter(layout.frozenCols)}${layout.frozenRows + 1}`
    } else {
      next.state = "normal"
    }
    worksheet.views = [next as unknown as ExcelJS.WorksheetView, ...(worksheet.views ?? []).slice(1)]
  }

  let maxRowLevel = 0
  const rowCount = Math.max(worksheet.rowCount, sheet.rows.length)
  for (let r = 1; r <= rowCount; r++) {
    const level = layout.rowLevels.get(r - 1) ?? 0
    const hidden = layout.hiddenRows.has(r - 1)
    maxRowLevel = Math.max(maxRowLevel, level)
    const height = layout.rowHeights.get(r - 1)
    const row = worksheet.findRow(r)
    if (!row && level === 0 && !hidden && height === undefined) continue
    const target = row ?? worksheet.getRow(r)
    if ((target.outlineLevel ?? 0) !== level) target.outlineLevel = level
    if (!!target.hidden !== hidden) target.hidden = hidden
    const fileHeight = target.height ? pointsToPx(target.height) : undefined
    if (height !== fileHeight) target.height = height === undefined ? (undefined as never) : pxToPoints(height)
    // ExcelJS writes no <row> for a row without cells or height, which would
    // drop the level and hidden flag of a blank grouped row. An empty cell
    // keeps the row element and adds no <c> to the file.
    if (level > 0 || hidden) target.getCell(1)
  }

  let maxColLevel = 0
  const colCount = Math.max(worksheet.columnCount, sheet.colCount)
  for (let c = 1; c <= colCount; c++) {
    const level = layout.colLevels.get(c - 1) ?? 0
    const hidden = layout.hiddenCols.has(c - 1)
    maxColLevel = Math.max(maxColLevel, level)
    const column = worksheet.getColumn(c)
    if ((column.outlineLevel ?? 0) !== level) column.outlineLevel = level
    if (!!column.hidden !== hidden) column.hidden = hidden
    const width = layout.colWidths.get(c - 1)
    const fileWidth = column.width ? excelWidthToPx(column.width) : undefined
    if (width !== fileWidth) column.width = width === undefined ? (undefined as never) : pxToExcelWidth(width)
  }
  // Excel only draws the outline gutter when the sheet declares its depth.
  worksheet.properties.outlineLevelRow = maxRowLevel
  worksheet.properties.outlineLevelCol = maxColLevel

  // The filter range's bottom is not modelled, so a range whose top row and
  // columns still match is kept exactly as the file had it.
  const filter = layout.filter
  const current = filterRef(worksheet)
  const wanted = filter
    ? `${getColumnLetter(filter.left)}${filter.top + 1}:${getColumnLetter(filter.right)}`
    : undefined
  const currentPrefix = current?.replace(/(:[A-Z]+)\d+$/i, "$1")
  if (wanted !== currentPrefix) {
    worksheet.autoFilter = filter
      ? `${getColumnLetter(filter.left)}${filter.top + 1}:${getColumnLetter(filter.right)}${Math.max(sheet.rows.length, filter.top + 1)}`
      : (undefined as never)
  }
}

/** Build a workbook from scratch (Save As from CSV, or a missing source). */
function buildWorkbookFromModel(model: TableModel): ExcelJS.Workbook {
  const workbook = new ExcelJS.Workbook()

  for (const index of sheetOrder(model)) {
    const sheet = model.sheets[index]
    writeWholeSheet(workbook.addWorksheet(sheet.name || "Sheet1"), sheet, model.defaultFont ?? DEFAULT_FONT)
  }

  if (workbook.worksheets.length === 0) workbook.addWorksheet("Sheet1")
  return workbook
}

/**
 * Save an Excel workbook by patching the original file rather than rebuilding
 * it. When no usable source exists the workbook is generated from the model.
 */
export async function writeExcel(
  targetPath: string,
  model: TableModel,
  dirty: DirtyState,
  sourcePath?: string,
  structural: readonly StructuralOp[] = [],
): Promise<void> {
  const base = sourcePath ?? model.filePath
  const baseExt = path.extname(base).toLowerCase()
  const canPatch =
    (baseExt === ".xlsx" || baseExt === ".xlsm") && fs.existsSync(base)

  let workbook: ExcelJS.Workbook

  if (canPatch) {
    workbook = new ExcelJS.Workbook()
    await readXlsx(workbook, base)

    // ExcelJS splices move merged cells but not the sheet's merge list, which
    // then saves merges in the wrong place or drops them. So unmerge, splice
    // plain cells, and lay the sheet out again from the model.
    const relaid = new Set([
      ...structural.map((op) => op.sheetIndex),
      ...dirty.layouts,
    ])
    for (const sheetIndex of relaid) {
      const worksheet = findWorksheet(workbook, model, sheetIndex)
      if (worksheet) unmergeAll(worksheet)
    }

    // Replay structural changes first so the sheet has the same shape as the
    // model; every cell patch below is expressed in post-splice coordinates.
    for (const op of structural) {
      const worksheet = findWorksheet(workbook, model, op.sheetIndex)
      if (!worksheet) continue
      applyStructuralToWorksheet(worksheet, op)
    }

    for (const sheetIndex of relaid) {
      const worksheet = findWorksheet(workbook, model, sheetIndex)
      const sheet = model.sheets[sheetIndex]
      if (worksheet && sheet) applyLayout(worksheet, sheet)
    }

    model.sheets.forEach((sheet, sheetIndex) => {
      const worksheet = sheet.images && findWorksheet(workbook, model, sheetIndex)
      if (worksheet) placeImages(worksheet, sheet.images!)
    })

    const spliced = new Set(structural.map((op) => op.sheetIndex))
    for (const key of dirty.cells) {
      const { sheetIndex, row, col } = parseDirtyKey(key)
      const worksheet = findWorksheet(workbook, model, sheetIndex)
      if (!worksheet) continue
      const value = model.sheets[sheetIndex]?.rows[row]?.[col] ?? null
      const cell = worksheet.getRow(row + 1).getCell(col + 1)
      // Assigning to a covered cell of a merge overwrites the merge's master.
      if (cell.type === ExcelJS.ValueType.Merge) continue
      // A cell edited and undone already holds its value: rewriting it drops
      // rich text runs, an error's type or a shared formula. Skipped after a
      // splice, which leaves shared clones pointing at the wrong master.
      if (!spliced.has(sheetIndex) && sameCellValue(readCellValue(cell), value)) continue
      cell.value = toExcelValue(value)
    }

    for (const key of dirty.styles) {
      const { sheetIndex, row, col } = parseDirtyKey(key)
      const worksheet = findWorksheet(workbook, model, sheetIndex)
      if (!worksheet) continue
      const style = model.sheets[sheetIndex]?.styles.get(`${row},${col}`)
      applyCellStyle(worksheet.getRow(row + 1).getCell(col + 1), style, model.defaultFont ?? DEFAULT_FONT)
    }

    // Before renaming: a sheet may take the name of one that was deleted.
    removeHiddenSheets(workbook, model)

    if (dirty.sheetNames) {
      model.sheets.forEach((sheet, index) => {
        const worksheet = findWorksheet(workbook, model, index)
        if (worksheet && worksheet.name !== sheet.name) {
          worksheet.name = sheet.name
        }
      })
    }
    addAndOrderSheets(workbook, model)
    openOnVisibleSheet(workbook)
  } else {
    workbook = buildWorkbookFromModel(model)
  }

  // Cached results may predate an edit, so have the next app recalculate.
  workbook.calcProperties.fullCalcOnLoad = true

  await workbook.xlsx.writeFile(targetPath)
}

const DEFAULT_CSV_DIALECT: CsvDialect = {
  delimiter: ",",
  newline: "\n",
  bom: false,
  trailingNewline: true,
  fieldCounts: [],
}

/**
 * Write CSV back in the shape it arrived: same delimiter, same line endings,
 * same BOM, same trailing-newline convention. Otherwise every save shows up as
 * a whole-file diff in git.
 */
export async function writeCsv(
  targetPath: string,
  model: TableModel,
): Promise<void> {
  const dialect = model.csvDialect ?? DEFAULT_CSV_DIALECT
  const encoding = dialect.encoding ?? "utf-8"
  if (dialect.lossy) {
    // The U+FFFD shown for those bytes would replace them for good.
    throw new Error(
      `Some bytes in this file aren't valid ${encodingLabel(encoding)}, so saving would ` +
      "destroy them. Reopen it with the right encoding (SheetCraft: Reopen with Encoding).",
    )
  }

  const used = new Map<string, number>()
  const lines = model.rows.map((row, index) => {
    const written = encodeCsvRow(row, dialect.delimiter)
    // An unchanged line goes back out as it came in, wherever it has moved.
    const raws = dialect.rawRows?.get(written)
    const seen = used.get(written) ?? 0
    if (raws && seen < raws.length) {
      used.set(written, seen + 1)
      return raws[seen]
    }
    // Drop the padding added on read, so a short or empty line goes back out
    // as it came in rather than as a row of bare delimiters.
    const width = dialect.fieldCounts[index]
    const fields = [...row]
    if (width !== undefined) {
      while (fields.length > width && formatCellDisplay(fields[fields.length - 1]) === "") {
        fields.pop()
      }
    }
    return fields.length === row.length ? written : encodeCsvRow(fields, dialect.delimiter)
  })

  let content = lines.join(dialect.newline)

  if (dialect.trailingNewline) content += dialect.newline
  if (dialect.bom) content = "﻿" + content

  // Encode before writing, so an unencodable character fails the save
  // without touching the file.
  await fs.promises.writeFile(targetPath, encodeText(content, encoding))
}

/** Save to whichever format the target path implies. */
export async function writeFile(
  targetPath: string,
  model: TableModel,
  dirty: DirtyState,
  sourcePath?: string,
  structural: readonly StructuralOp[] = [],
): Promise<void> {
  const ext = path.extname(targetPath).toLowerCase()
  if (ext === ".xlsx" || ext === ".xlsm") {
    await writeExcel(targetPath, model, dirty, sourcePath, structural)
    return
  }
  if (ext === ".csv" || ext === ".tsv") {
    await writeCsv(targetPath, model)
    return
  }
  throw new Error(`Unsupported save format: ${ext}`)
}
