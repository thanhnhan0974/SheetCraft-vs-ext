/**
 * Formula results for display (D-04). Nothing here is written to a file: the
 * model keeps the formula and the result Excel cached, and computed values sit
 * beside them in a WeakMap.
 */
import FormulaParser from "fast-formula-parser"
import { DepParser } from "fast-formula-parser/grammar/dependency/hooks"
import { TableModel, sheetOrder } from "./fileParser"
import { CellValue, FormulaValue, computedResults, isDate, isFormula, isHyperlink } from "./model"

const EXCEL_EPOCH = 25569 // 1970-01-01 as an Excel serial
const DAY = 86400000
const ERROR_CODE = /^#(DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!)$/
const HANDLES_ERRORS = /\b(IF|IFERROR|IFNA|IS[A-Z]*|COUNT[A-Z]*)\(/i

interface Ref {
  sheet: string
  row?: number
  col?: number
  from?: { row: number; col: number }
  to?: { row: number; col: number }
}

interface Node {
  value: FormulaValue
  sheet: number
  row: number // 1-based, as the parser counts
  col: number
  deps?: Node[]
  affected?: boolean
  state?: "visiting" | "done"
  broken?: boolean
  /** What to show if it is broken and the file has no result for it. */
  tag?: string
}

type Arg = { value: unknown }

const flat = (args: Arg[]): unknown[] =>
  args.flatMap((a) => (Array.isArray(a.value) ? a.value.flat() : [a.value]))
const numbers = (args: Arg[]) => flat(args).filter((v): v is number => typeof v === "number")

/** The common functions the library lacks. */
function extraFunctions(library: () => any) {
  const matches = (value: unknown, criteria: Arg) =>
    library().functions.COUNTIF({ value: [[value]], isArray: true }, criteria) === 1
  /** Positions that meet every (range, criteria) pair. */
  const meeting = (pairs: Arg[]) => {
    const ranges = pairs.filter((_, i) => i % 2 === 0).map((a) => flat([a]))
    return (ranges[0] ?? [])
      .map((_, i) => i)
      .filter((i) => ranges.every((range, p) => matches(range[i], pairs[p * 2 + 1])))
  }
  return {
    MAX: (...args: Arg[]) => numbers(args).reduce((a, b) => Math.max(a, b), -Infinity) || 0,
    MIN: (...args: Arg[]) => numbers(args).reduce((a, b) => Math.min(a, b), Infinity) || 0,
    COUNTA: (...args: Arg[]) => flat(args).filter((v) => v !== null && v !== "").length,
    COUNTIFS: (...pairs: Arg[]) => meeting(pairs).length,
    SUMIFS: (sum: Arg, ...pairs: Arg[]) => {
      const values = flat([sum])
      return meeting(pairs).reduce((total: number, i) => total + (typeof values[i] === "number" ? (values[i] as number) : 0), 0)
    },
    MATCH: (lookup: Arg, range: Arg, type?: Arg) => {
      const list = flat([range])
      const mode = type ? Number(type.value) : 1
      const key = (v: unknown) => (typeof v === "string" ? v.toLowerCase() : v)
      const wanted = key(lookup.value) as number
      let found = -1
      for (let i = 0; i < list.length; i++) {
        const item = key(list[i]) as number
        if (mode === 0) {
          if (item === wanted) return i + 1
        } else if (typeof item === typeof wanted && (mode > 0 ? item <= wanted : item >= wanted)) {
          found = i
        }
      }
      if (found < 0) throw (FormulaParser as any).FormulaError.NA
      return found + 1
    },
    TEXTJOIN: (delimiter: Arg, ignoreEmpty: Arg, ...args: Arg[]) =>
      flat(args)
        .filter((v) => !ignoreEmpty.value || (v !== null && v !== ""))
        .map((v) => v ?? "")
        .join(String(delimiter.value)),
  }
}

/**
 * Compute the formulas whose cached result can't be trusted: those with none,
 * and those that read a changed cell, directly or through other formulas.
 * `touched` holds "sheet,row,col" keys (0-based), or "all". A formula the
 * library can't evaluate keeps what the file had.
 */
export function recalculate(model: TableModel, touched: ReadonlySet<string> | "all"): void {
  const nodes = new Map<string, Node>()
  const columns = new Map<string, Node[]>() // formulas of one column, by row
  const seen = new Set<FormulaValue>()
  model.sheets.forEach((sheet, s) =>
    sheet.rows.forEach((row, r) =>
      row.forEach((value, c) => {
        if (!isFormula(value)) return
        // One object in two places would share one result.
        if (seen.has(value)) row[c] = value = { ...value }
        seen.add(value)
        computedResults.delete(value)
        const node: Node = { value, sheet: s, row: r + 1, col: c + 1 }
        nodes.set(`${s},${r},${c}`, node)
        const column = columns.get(`${s},${c}`)
        if (column) column.push(node)
        else columns.set(`${s},${c}`, [node])
      }),
    ),
  )
  if (nodes.size === 0) return

  const sheetIndex = new Map(model.sheets.map((sheet, i) => [sheet.name.toLowerCase(), i]))
  const changed = touched === "all" ? [] : [...touched].map((key) => key.split(",").map(Number))

  /** A reference as 0-based bounds clipped to the sheet; null if the sheet is gone. */
  const bounds = (ref: Ref) => {
    const s = sheetIndex.get(String(ref.sheet).toLowerCase())
    if (s === undefined || !sheetOrder(model).includes(s)) return null
    const from = ref.from ?? { row: ref.row!, col: ref.col! }
    const to = ref.to ?? from
    const sheet = model.sheets[s]
    return {
      s,
      top: from.row - 1,
      left: from.col - 1,
      bottom: Math.min(to.row, sheet.rows.length) - 1,
      right: Math.min(to.col, sheet.colCount) - 1,
    }
  }

  let readError: string | undefined
  /** An error value goes to the library as its own error object. */
  const asError = (code: string) => {
    readError ??= code
    return new (FormulaParser as any).FormulaError(code)
  }

  const read = (s: number, r: number, c: number): unknown => {
    let value: CellValue = model.sheets[s].rows[r]?.[c] ?? null
    if (isFormula(value)) {
      value = (computedResults.has(value) ? computedResults.get(value) : value.result) as CellValue
    }
    if (value === null || value === undefined) return null
    if (isDate(value)) return value.getTime() / DAY + EXCEL_EPOCH
    if (isHyperlink(value)) return value.text
    const code = typeof value === "object" ? (value as { error?: unknown }).error : value
    if (typeof code === "string" && ERROR_CODE.test(code)) return asError(code)
    return typeof value === "object" ? String(value) : value
  }

  const parser: any = new FormulaParser({
    functions: extraFunctions(() => parser),
    onCell: (ref: Ref) => {
      const at = bounds(ref)
      if (!at) throw (FormulaParser as any).FormulaError.REF
      return read(at.s, at.top, at.left)
    },
    onRange: (ref: Ref) => {
      const at = bounds(ref)
      if (!at) throw (FormulaParser as any).FormulaError.REF
      const out: unknown[][] = []
      for (let r = at.top; r <= at.bottom; r++) {
        const line: unknown[] = []
        for (let c = at.left; c <= at.right; c++) line.push(read(at.s, r, c))
        out.push(line)
      }
      return out
    },
  })
  const depParser = new DepParser()
  const position = (node: Node) => ({ sheet: model.sheets[node.sheet].name, row: node.row, col: node.col })

  /** Leave the file's result if it has one; otherwise show a short tag. */
  const fail = (node: Node, tag: string) => {
    node.broken = true
    node.tag ??= tag
    if (node.value.result === null || node.value.result === undefined) {
      computedResults.set(node.value, node.tag)
    }
  }

  const link = (node: Node) => {
    node.deps = []
    node.affected = touched === "all" || node.value.result === null || node.value.result === undefined
    let refs: Ref[]
    try {
      refs = depParser.parse(node.value.formula, position(node))
    } catch {
      fail(node, "#ERROR!")
      return
    }
    for (const ref of refs) {
      const at = bounds(ref)
      if (!at) {
        node.tag = "#REF!"
        continue
      }
      if (changed.some(([s, r, c]) => s === at.s && r >= at.top && r <= at.bottom && c >= at.left && c <= at.right)) {
        node.affected = true
      }
      // shortcut: a linear scan per referenced column; index by row if large
      // running totals make edits slow.
      for (let c = at.left; c <= at.right; c++) {
        for (const other of columns.get(`${at.s},${c}`) ?? []) {
          if (other.row - 1 >= at.top && other.row - 1 <= at.bottom) node.deps.push(other)
        }
      }
    }
  }

  const evaluate = (node: Node) => {
    for (const dep of node.deps!) {
      if (dep.affected) node.affected = true
      // A dependency with no usable value would be read as empty.
      // Not done means a cycle.
      if (dep.state !== "done") fail(node, "#REF!")
      else if (dep.broken && dep.value.result == null) fail(node, dep.tag!)
    }
    if (node.broken) {
      fail(node, "#ERROR!")
      return
    }
    if (!node.affected) return
    let result: unknown
    readError = undefined
    try {
      result = parser.parse(node.value.formula, position(node))
    } catch (e) {
      fail(node, /not implemented/i.test((e as Error).message) ? "#NAME?" : "#ERROR!")
      return
    }
    const error = (result as { _error?: string } | null)?._error
    // #ERROR! is "not implemented"; #NAME? is usually a defined name.
    if (error === "#ERROR!" || error === "#NAME?") {
      fail(node, /not implemented/i.test((result as Error).message) ? "#NAME?" : error)
      return
    }
    // The library's SUM and friends skip errors and return a number, so pass
    // the error on unless the formula may be handling it.
    const output = !error && readError && !HANDLES_ERRORS.test(node.value.formula) ? readError : error
    if (typeof result === "number" && /^(TODAY|NOW|DATE|EDATE|EOMONTH)\(/i.test(node.value.formula)) {
      result = new Date(Math.round((result - EXCEL_EPOCH) * DAY))
    }
    computedResults.set(node.value, (output ?? result ?? 0) as CellValue)
  }

  // Depth-first without recursion: a running total can be 100k formulas deep.
  for (const root of nodes.values()) {
    const stack = [root]
    while (stack.length > 0) {
      const node = stack[stack.length - 1]
      if (node.state === "done") {
        stack.pop()
      } else if (node.state === "visiting") {
        evaluate(node)
        node.state = "done"
        stack.pop()
      } else {
        node.state = "visiting"
        link(node)
        // A dependency still "visiting" is a cycle; evaluate() marks it broken.
        for (const dep of node.deps!) if (!dep.state) stack.push(dep)
      }
    }
  }
}
