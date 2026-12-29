// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import * as fs from "fs"
import * as path from "path"
import ExcelJS from "exceljs"
import { readXlsx } from "./readXlsx"
import { SheetImage, readImages } from "./images"
import Papa from "papaparse"
import {
  BorderEdges,
  CellStyle,
  CellValue,
  FilterRange,
  DEFAULT_FONT,
  DefaultFont,
  SheetLayout,
  argbToHex,
  emptyLayout,
  fontStyleOf,
  excelWidthToPx,
  formatCellDisplay,
  isFormula,
  getColumnLetter,
  pointsToPx,
} from "./model"
import { decodeBytes } from "./encoding"
import { ListValidation, collapseListValidations } from "./validation"

export { getColumnLetter }
export type { CellStyle, CellValue }

export interface SheetModel {
  /** Current (possibly renamed) sheet name. */
  name: string
  /**
   * Name the sheet has on disk, used to find it again when saving; "" for a
   * sheet the file doesn't have yet (added, duplicated, or a deletion undone
   * after a save).
   */
  originalName: string
  /** Number of columns; every row is padded to it. */
  colCount: number
  /** Row 0 is sheet row 1: no row is treated as a header. */
  rows: CellValue[][]
  /** Key: "row,col" in model coordinates. */
  styles: Map<string, CellStyle>
  layout: SheetLayout
  /** List rules as read; not shifted by structural edits (nor is the file's). */
  validations?: ListValidation[]
  /** Read-only, and like the file's own they stay put on structural edits. */
  images?: SheetImage[]
}

/** CSV byte-level details we must reproduce so saving is not a rewrite. */
export interface CsvDialect {
  delimiter: string
  newline: string
  bom: boolean
  trailingNewline: boolean
  /**
   * Fields each line had as read, by row. Rows are padded to the widest line
   * in the grid; the writer drops that padding again, so a short line or an
   * empty line goes back out as it came in. Inserted rows have no entry.
   */
  fieldCounts: (number | undefined)[]
  /** WHATWG encoding name; absent means UTF-8. */
  encoding?: string
  /** The encoding was guessed because the file isn't UTF-8. */
  guessedEncoding?: boolean
  /** Some bytes weren't valid in the encoding; saving would replace them. */
  lossy?: boolean
  /**
   * Lines the writer wouldn't reproduce from their values (quotes it doesn't
   * need, short lines), keyed by the writer's text for their padded row, in
   * file order. Unchanged rows go back out as they came in.
   */
  rawRows?: Map<string, string[]>
}

/** How to read a CSV's bytes: a chosen encoding, else VS Code's files.encoding as a hint. */
export interface CsvReadOptions {
  encoding?: string
  fallbackEncoding?: string
}

export interface TableModel {
  rows: CellValue[][]
  styles: Map<string, CellStyle>
  sheetName: string
  sheetIndex: number
  sheets: SheetModel[]
  filePath: string
  /** mtime at load time; used to detect edits made outside the editor. */
  mtimeMs: number
  csvDialect?: CsvDialect
  /**
   * The sheets shown, by index into `sheets`, in tab order. Absent until a
   * sheet is added, deleted or moved. Sheets are never removed from `sheets`,
   * so every index held by undo history and dirty keys stays valid.
   */
  sheetOrder?: number[]
  /** What cells without their own font show; absent for CSV. */
  defaultFont?: DefaultFont
}

/** The sheets shown, in tab order. */
export function sheetOrder(model: TableModel): number[] {
  return model.sheetOrder ?? model.sheets.map((_, index) => index)
}

/** ExcelJS reads OOXML only — there is no BIFF (.xls) reader in the library. */
export class UnsupportedLegacyXlsError extends Error {
  constructor(filePath: string) {
    super(
      `Legacy .xls files are not supported (${path.basename(filePath)}). ` +
        `Open it in Excel or LibreOffice and re-save as .xlsx.`,
    )
    this.name = "UnsupportedLegacyXlsError"
  }
}

function statMtime(filePath: string): number {
  try {
    return fs.statSync(filePath).mtimeMs
  } catch {
    return 0
  }
}

/**
 * Normalise one ExcelJS cell into our CellValue union.
 *
 * Formulas keep both the expression and its cached result so a save can write
 * the formula back instead of freezing it into a literal.
 */
export function readCellValue(cell: ExcelJS.Cell): CellValue {
  // A covered cell of a merge reports the master's value; it has none itself.
  if (cell.type === ExcelJS.ValueType.Merge) return null

  const value = cell.value

  if (value === null || value === undefined) return null

  if (typeof value === "object") {
    if ("richText" in value && Array.isArray(value.richText)) {
      return value.richText.map((rt) => rt.text).join("")
    }
    if ("formula" in value || "sharedFormula" in value) {
      const formulaValue = value as ExcelJS.CellFormulaValue &
        ExcelJS.CellSharedFormulaValue
      // `sharedFormula` is the master's *address*; `cell.formula` translates
      // the master's expression to this cell.
      const formula = cell.formula || formulaValue.formula || ""
      const result = formulaValue.result
      if (result !== null && result !== undefined && typeof result === "object") {
        // An error result such as { error: '#DIV/0!' }.
        if ("error" in result) {
          return { formula, result: String(result.error) }
        }
      }
      return { formula, result: result as CellValue as never }
    }
    if ("hyperlink" in value) {
      const link = value as ExcelJS.CellHyperlinkValue
      // Formatted link text arrives as rich text; the model holds a string.
      const text: unknown = link.text ?? link.hyperlink
      const rich = (text as { richText?: { text: string }[] }).richText
      return { text: rich ? rich.map((rt) => rt.text).join("") : String(text), hyperlink: link.hyperlink }
    }
    if ("error" in value) {
      return String((value as ExcelJS.CellErrorValue).error)
    }
    if (value instanceof Date) return value
  }

  if (
    typeof value === "string" ||
    typeof value === "number" ||
    typeof value === "boolean"
  ) {
    return value
  }

  return String(value)
}

/**
 * shortcut: the real default is fonts[0] in styles.xml, which ExcelJS does not
 * expose; the commonest font of the first 20,000 cells with one stands in.
 * Read styles.xml directly if a workbook ever guesses wrong.
 */
function guessDefaultFont(workbook: ExcelJS.Workbook): DefaultFont {
  const counts = new Map<string, number>()
  let sampled = 0
  for (const worksheet of workbook.worksheets) {
    worksheet.eachRow((row) => {
      if (sampled >= 20_000) return
      row.eachCell((cell) => {
        const font = cell.font
        if (!font?.name || !font.size) return
        const key = `${font.size}|${font.name}`
        counts.set(key, (counts.get(key) ?? 0) + 1)
        sampled++
      })
    })
  }
  let best: string | undefined
  for (const [key, count] of counts) if (!best || count > counts.get(best)!) best = key
  if (!best) return { ...DEFAULT_FONT }
  const bar = best.indexOf("|")
  return { size: Number(best.slice(0, bar)), name: best.slice(bar + 1) }
}

function readCellStyle(cell: ExcelJS.Cell, defaults: DefaultFont): CellStyle | undefined {
  const style: CellStyle = fontStyleOf(cell.font, defaults)

  if (cell.font?.bold) style.bold = true
  if (cell.font?.italic) style.italic = true
  if (cell.font?.underline) style.underline = true

  const horizontal = cell.alignment?.horizontal
  if (horizontal === "left" || horizontal === "center" || horizontal === "right") {
    style.align = horizontal
  }
  const vertical = cell.alignment?.vertical
  if (vertical === "top" || vertical === "middle" || vertical === "bottom") {
    style.valign = vertical
  }
  if (cell.alignment?.wrapText) style.wrap = true

  const numFmt = cell.numFmt
  if (typeof numFmt === "string" && numFmt !== "" && numFmt.toLowerCase() !== "general") {
    style.numFmt = numFmt
  }

  const border = cell.border
  if (border) {
    const borders: BorderEdges = {}
    for (const edge of ["top", "right", "bottom", "left"] as const) {
      if (border[edge]?.style) borders[edge] = true
    }
    if (Object.keys(borders).length > 0) style.borders = borders
  }

  const fill = cell.fill
  if (fill && fill.type === "pattern" && fill.pattern !== "none") {
    const hex = argbToHex((fill as ExcelJS.FillPattern).fgColor?.argb)
    if (hex) style.bgColor = hex
  }

  const fontColor = argbToHex(cell.font?.color?.argb)
  if (fontColor) style.fontColor = fontColor

  const note = noteText(cell.note)
  if (note) style.note = note

  return Object.keys(style).length > 0 ? style : undefined
}

/** A note's plain text; ExcelJS gives a string or rich-text runs. */
export function noteText(note: unknown): string {
  if (typeof note === "string") return note
  const texts = (note as { texts?: { text?: string }[] } | undefined)?.texts
  return Array.isArray(texts) ? texts.map((run) => run.text ?? "").join("") : ""
}

/** "A2:C10" (or ExcelJS's object form) -> a filter range, or null. */
function readAutoFilter(autoFilter: unknown): FilterRange | null {
  if (!autoFilter) return null
  if (typeof autoFilter === "object") {
    const { from, to } = autoFilter as {
      from?: string | { row: number; column: number }
      to?: string | { row: number; column: number }
    }
    if (typeof from === "object" && typeof to === "object") {
      return { top: from.row - 1, left: from.column - 1, right: to.column - 1 }
    }
    if (typeof from === "string" && typeof to === "string") {
      return readAutoFilter(`${from}:${to}`)
    }
    return null
  }
  const match = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?\d+)?$/i.exec(String(autoFilter))
  if (!match) return null
  const left = columnIndex(match[1])
  return { top: Number(match[2]) - 1, left, right: match[3] ? columnIndex(match[3]) : left }
}

/** "A" -> 0, "AA" -> 26: the inverse of getColumnLetter. */
export function columnIndex(letters: string): number {
  let index = 0
  for (const char of letters.toUpperCase()) index = index * 26 + (char.charCodeAt(0) - 64)
  return index - 1
}

function readLayout(worksheet: ExcelJS.Worksheet, rowCount: number, colCount: number): SheetLayout {
  const layout = emptyLayout()
  // A copy: the writer compares it with the file's to leave untouched blocks alone.
  layout.conditionalFormats = JSON.parse(
    JSON.stringify((worksheet as unknown as { conditionalFormattings?: unknown[] }).conditionalFormattings ?? []),
  )

  // ExcelJS has no public accessor short of building the whole sheet model.
  const merges = (worksheet as unknown as {
    _merges: Record<string, { top: number; left: number; bottom: number; right: number }>
  })._merges
  layout.merges = Object.values(merges ?? {}).map((range) => ({
    top: range.top - 1,
    left: range.left - 1,
    bottom: range.bottom - 1,
    right: range.right - 1,
  }))

  const view = worksheet.views?.[0] as Partial<ExcelJS.WorksheetViewFrozen> | undefined
  if (view?.state === "frozen") {
    layout.frozenRows = Math.max(0, Number(view.ySplit) || 0)
    layout.frozenCols = Math.max(0, Number(view.xSplit) || 0)
  }

  for (let row = 1; row <= rowCount; row++) {
    const found = worksheet.findRow(row)
    if (!found) continue
    if (found.outlineLevel) layout.rowLevels.set(row - 1, found.outlineLevel)
    if (found.hidden) layout.hiddenRows.add(row - 1)
    if (found.height) layout.rowHeights.set(row - 1, pointsToPx(found.height))
  }
  for (let col = 1; col <= colCount; col++) {
    const column = worksheet.getColumn(col)
    if (column.outlineLevel) layout.colLevels.set(col - 1, column.outlineLevel)
    if (column.hidden) layout.hiddenCols.add(col - 1)
    if (column.width) layout.colWidths.set(col - 1, excelWidthToPx(column.width))
  }

  layout.filter = readAutoFilter(worksheet.autoFilter)
  layout.tabColor = argbToHex(worksheet.properties?.tabColor?.argb) ?? null
  if (worksheet.state === "hidden" || worksheet.state === "veryHidden") layout.visibility = worksheet.state
  return layout
}

/**
 * Parse an Excel workbook.
 *
 * Rows are read positionally from sheet row 1 through `rowCount`, *including*
 * blank rows, so model row `i` is always sheet row `i + 1`. That keeps style
 * keys aligned and lets the writer patch cells in place.
 */
export async function parseExcel(filePath: string): Promise<TableModel> {
  const mtimeMs = statMtime(filePath)
  const workbook = new ExcelJS.Workbook()
  await readXlsx(workbook, filePath)

  const sheets: SheetModel[] = []
  const defaultFont = guessDefaultFont(workbook)

  workbook.worksheets.forEach((worksheet) => {
    // The grid reaches far enough to show every picture.
    const images = readImages(workbook, worksheet)
    const reach = (axis: "row" | "col") =>
      images.reduce((max, image) => Math.max(max, (image.to ?? image.from)[axis] + 1), 1)
    const colCount = Math.max(worksheet.columnCount || 0, reach("col"))
    const rowCount = Math.max(worksheet.rowCount || 0, reach("row"))

    const rows: CellValue[][] = []
    const styles = new Map<string, CellStyle>()

    for (let rowNumber = 1; rowNumber <= rowCount; rowNumber++) {
      const row = worksheet.getRow(rowNumber)
      const modelRow = rowNumber - 1
      const rowData: CellValue[] = []

      for (let col = 1; col <= colCount; col++) {
        const cell = row.getCell(col)
        rowData.push(readCellValue(cell))

        const style = readCellStyle(cell, defaultFont)
        if (style) styles.set(`${modelRow},${col - 1}`, style)
      }

      rows.push(rowData)
    }

    sheets.push({
      name: worksheet.name,
      originalName: worksheet.name,
      colCount,
      rows,
      styles,
      layout: readLayout(worksheet, rowCount, colCount),
      images,
      validations: collapseListValidations(
        (worksheet as unknown as { dataValidations?: { model?: Record<string, unknown> } })
          .dataValidations?.model ?? {},
      ),
    })
  })

  if (sheets.length === 0) {
    throw new Error("No worksheets found in the Excel file")
  }

  // A hidden sheet has no tab, so it cannot be the one shown.
  const shownIndex = Math.max(0, sheets.findIndex((sheet) => sheet.layout.visibility === "visible"))
  const active = sheets[shownIndex]

  return {
    rows: active.rows,
    styles: active.styles,
    sheetName: active.name,
    sheetIndex: shownIndex,
    defaultFont,
    sheets,
    filePath,
    mtimeMs,
  }
}

const DELIMITER_CANDIDATES = [",", ";", "\t", "|"]

/**
 * Guess the delimiter by counting candidates outside quoted sections.
 *
 * Papa's own auto-detection silently falls back to "," on short files (a
 * two-line semicolon CSV parses as a single column), so we decide it here and
 * pass the result to Papa explicitly.
 */
export function guessDelimiter(content: string, fallback = ","): string {
  const lines = content.split(/\r?\n/).filter((line) => line !== "").slice(0, 20)
  if (lines.length === 0) return fallback

  let best = fallback
  let bestCount = 0

  for (const candidate of DELIMITER_CANDIDATES) {
    const counts = lines.map((line) => {
      let inQuotes = false
      let count = 0
      for (let i = 0; i < line.length; i++) {
        const char = line[i]
        if (char === '"') inQuotes = !inQuotes
        else if (char === candidate && !inQuotes) count++
      }
      return count
    })

    if (counts[0] === 0) continue
    // Every line must agree, otherwise this character is just data.
    const consistent = counts.every((count) => count === counts[0])
    if (consistent && counts[0] > bestCount) {
      best = candidate
      bestCount = counts[0]
    }
  }

  return best
}

/** A CSV record: its text in the file, and the line break that ended it ("" at the end). */
export interface CsvRecord {
  start: number
  end: number
  eol: string
}

/**
 * Split CSV text into records at line breaks outside quotes, reading quotes
 * as Papa does. CRLF, LF and CR each end a record, as in Excel; Papa alone
 * picks one kind and folds lines ending in another into cells.
 */
export function splitCsvRecords(content: string, delimiter: string): CsvRecord[] {
  const records: CsvRecord[] = []
  let start = 0
  let fieldStart = true
  for (let i = 0; i < content.length; i++) {
    const char = content[i]
    if (char === '"' && fieldStart) {
      i = closingQuote(content, i, delimiter)
      fieldStart = false
    } else if (char === "\r" || char === "\n") {
      const eol = char === "\r" && content[i + 1] === "\n" ? "\r\n" : char
      records.push({ start, end: i, eol })
      i += eol.length - 1
      start = i + 1
      fieldStart = true
    } else {
      fieldStart = char === delimiter
    }
  }
  if (start < content.length) records.push({ start, end: content.length, eol: "" })
  return records
}

/** The quote closing the field opened at `open`; the end of the text if none does. */
function closingQuote(content: string, open: number, delimiter: string): number {
  const ends = (char: string | undefined) =>
    char === undefined || char === delimiter || char === "\n" || char === "\r"
  for (let quote = content.indexOf('"', open + 1); quote !== -1; quote = content.indexOf('"', quote + 1)) {
    if (content[quote + 1] === '"') {
      quote++
      continue
    }
    // Papa allows spaces between a closing quote and what follows it.
    let next = quote + 1
    while (!ends(content[next]) && content[next].trim() === "") next++
    if (ends(content[next])) return quote
  }
  return content.length - 1
}

/**
 * Sniff the byte-level shape of a CSV so we can write it back unchanged apart
 * from the cells that were actually edited.
 */
export function detectCsvDialect(records: CsvRecord[], delimiter: string, bom: boolean): CsvDialect {
  const counts = new Map<string, number>([["\n", 0]])
  for (const { eol } of records) if (eol) counts.set(eol, (counts.get(eol) ?? 0) + 1)
  // The commonest break; a file mixing them is written back with this one.
  let newline = "\n"
  for (const [eol, count] of counts) if (count > counts.get(newline)!) newline = eol
  return {
    delimiter: delimiter || ",",
    newline,
    bom,
    trailingNewline: records.length > 0 && records[records.length - 1].eol !== "",
    fieldCounts: [],
  }
}

/** A row as the CSV writer puts it: quoted only where it must be. */
export function encodeCsvRow(row: CellValue[], delimiter: string): string {
  return row.map((value) => {
    // A typed formula is saved as typed, never as the result computed for it.
    const typed = isFormula(value) && (value.result === null || value.result === undefined)
    const text = typed ? "=" + value.formula : formatCellDisplay(value)
    const needsQuotes =
      text.includes(delimiter) || text.includes('"') || text.includes("\n") || text.includes("\r")
    return needsQuotes ? `"${text.replace(/"/g, '""')}"` : text
  }).join(delimiter)
}

/**
 * Parse a CSV file.
 *
 * Every value stays a string: CSV has no type information, and coercing here
 * would destroy identifiers like "007" or "00501" on the round trip.
 */
export async function parseCsv(filePath: string, options: CsvReadOptions = {}): Promise<TableModel> {
  const mtimeMs = statMtime(filePath)
  const decoded = decodeBytes(fs.readFileSync(filePath), options.encoding, options.fallbackEncoding)
  let fileContent = decoded.text
  const hasBom = fileContent.charCodeAt(0) === 0xfeff
  if (hasBom) fileContent = fileContent.slice(1)

  const ext = path.extname(filePath).toLowerCase()
  const delimiter = guessDelimiter(fileContent, ext === ".tsv" ? "\t" : ",")

  const records = splitCsvRecords(fileContent, delimiter)
  const dialect = detectCsvDialect(records, delimiter, hasBom)
  // Papa reads one kind of line break: give a file mixing them its commonest.
  const mixed = records.some(({ eol }) => eol && eol !== dialect.newline)
  const input = mixed
    ? records.map(({ start, end }) => fileContent.slice(start, end)).join(dialect.newline) +
      (dialect.trailingNewline ? dialect.newline : "")
    : fileContent

  return new Promise((resolve, reject) => {
    Papa.parse<string[]>(input, {
      header: false,
      delimiter,
      newline: dialect.newline as "\n",
      // Blank lines are content: dropping them silently deletes rows.
      skipEmptyLines: false,
      complete: (results) => {
        const data = results.data

        dialect.encoding = decoded.encoding
        if (decoded.guessed) dialect.guessedEncoding = true
        if (decoded.lossy) dialect.lossy = true

        // Papa emits a trailing [""] row for a file ending in a newline; that
        // is the terminator, not a row.
        if (
          dialect.trailingNewline &&
          data.length > 0 &&
          data[data.length - 1].length === 1 &&
          data[data.length - 1][0] === ""
        ) {
          data.pop()
        }

        const colCount = Math.max(
          1,
          data.reduce((max, row) => Math.max(max, row.length), 0),
        )
        // Pad short rows so the grid is rectangular; the field counts let the
        // writer undo that padding.
        dialect.fieldCounts = data.map((row) => row.length)
        const rows: CellValue[][] = data.map((row) =>
          Array.from({ length: colCount }, (_, i) => row[i] ?? ""),
        )

        // Keep the text of lines the writer would write differently. Only
        // when Papa saw the same lines as the splitter, so each row has its own.
        const raws = new Map<string, string[]>()
        let quote = fileContent.indexOf('"')
        if (data.length === records.length) {
          rows.forEach((row, index) => {
            const { start, end } = records[index]
            if (quote !== -1 && quote < start) quote = fileContent.indexOf('"', start)
            // A full line without quotes is exactly what the writer writes.
            if (data[index].length === colCount && (quote === -1 || quote >= end)) return
            const raw = fileContent.slice(start, end)
            const written = encodeCsvRow(row, delimiter)
            if (raw === written) return
            const list = raws.get(written)
            if (list) list.push(raw)
            else raws.set(written, [raw])
          })
        }
        if (raws.size > 0) dialect.rawRows = raws

        const styles = new Map<string, CellStyle>()
        resolve({
          rows,
          styles,
          sheetName: "Sheet1",
          sheetIndex: 0,
          sheets: [
            {
              name: "Sheet1",
              originalName: "Sheet1",
              colCount,
              rows,
              styles,
              layout: emptyLayout(),
            },
          ],
          filePath,
          mtimeMs,
          csvDialect: dialect,
        })
      },
      error: (error: Error) => {
        reject(new Error(`Failed to parse CSV: ${error.message}`))
      },
    })
  })
}

export async function parseFile(filePath: string, csv: CsvReadOptions = {}): Promise<TableModel> {
  const ext = path.extname(filePath).toLowerCase()

  if (ext === ".xls") throw new UnsupportedLegacyXlsError(filePath)
  if (ext === ".xlsx" || ext === ".xlsm") return parseExcel(filePath)
  if (ext === ".csv" || ext === ".tsv") return parseCsv(filePath, csv)

  throw new Error(
    `Unsupported file type: ${ext}. Supported types: .xlsx, .xlsm, .csv, .tsv`,
  )
}
