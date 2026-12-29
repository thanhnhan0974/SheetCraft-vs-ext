/**
 * A1 references inside formula text: find them, and move them.
 *
 * Used when rows/columns are inserted or deleted (every reference to the
 * changed sheet follows its cells, absolute or not), when a sheet is renamed,
 * and when a formula is copied or filled (relative parts move by the offset,
 * `$` parts stay). String literals and structured references (`Table[Col]`)
 * are left alone.
 */

import { getColumnLetter } from "./model"

const MAX_ROW = 1048576
const MAX_COL = 16384

/** One reference as written: optional sheet prefix, then the address part. */
interface Ref {
  sheet?: string
  /** The prefix exactly as written, including the `!`. */
  prefix: string
  /** Endpoints; a whole-row range has no columns, a whole-column range no rows. */
  parts: Endpoint[]
}

interface Endpoint {
  col?: number
  colAbs?: boolean
  row?: number
  rowAbs?: boolean
}

const SHEET = String.raw`(?:'(?:[^']|'')+'|[A-Za-z_À-￿][\w.À-￿]*)!`
const CELL = String.raw`\$?[A-Za-z]{1,3}\$?\d+`
const COL = String.raw`\$?[A-Za-z]{1,3}`
const ROW = String.raw`\$?\d+`
const TOKEN = new RegExp(
  String.raw`(${SHEET})?(${CELL}(?::${CELL})?|${COL}:${COL}|${ROW}:${ROW})`,
  "y",
)

function columnNumber(letters: string): number {
  let n = 0
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n
}

function parseEndpoint(text: string): Endpoint | undefined {
  const m = /^(\$?)([A-Za-z]{1,3})?(\$?)(\d+)?$/.exec(text)
  if (!m || (!m[2] && !m[4])) return undefined
  const endpoint: Endpoint = {}
  if (m[2]) {
    endpoint.col = columnNumber(m[2])
    endpoint.colAbs = m[1] === "$"
    if (endpoint.col > MAX_COL) return undefined
  }
  if (m[4]) {
    endpoint.row = Number(m[4])
    endpoint.rowAbs = m[2] ? m[3] === "$" : m[1] === "$"
    if (endpoint.row < 1 || endpoint.row > MAX_ROW) return undefined
  }
  return endpoint
}

function writeEndpoint(e: Endpoint): string {
  let out = ""
  if (e.col !== undefined) out += (e.colAbs ? "$" : "") + getColumnLetter(e.col - 1)
  if (e.row !== undefined) out += (e.rowAbs ? "$" : "") + e.row
  return out
}

function unquote(prefix: string): string {
  const name = prefix.slice(0, -1)
  return name.startsWith("'") ? name.slice(1, -1).replace(/''/g, "'") : name
}

export function quoteSheetName(name: string): string {
  return /^[A-Za-z_][\w.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`
}

/**
 * Rewrite every reference in a formula. `edit` returns the new reference, or
 * null for one that no longer exists (written `#REF!`), or a string to write
 * in its place, or undefined to keep it.
 */
function rewrite(formula: string, edit: (ref: Ref) => Ref | string | null | undefined): string {
  let out = ""
  let i = 0
  while (i < formula.length) {
    const ch = formula[i]
    if (ch === '"') {
      // A string literal; "" is an escaped quote inside it.
      let j = i + 1
      while (j < formula.length) {
        if (formula[j] === '"') {
          if (formula[j + 1] === '"') j += 2
          else break
        } else j++
      }
      out += formula.slice(i, j + 1)
      i = j + 1
      continue
    }
    if (ch === "[") {
      let depth = 0
      let j = i
      for (; j < formula.length; j++) {
        if (formula[j] === "[") depth++
        else if (formula[j] === "]" && --depth === 0) break
      }
      out += formula.slice(i, j + 1)
      i = j + 1
      continue
    }
    const prev = i > 0 ? formula[i - 1] : ""
    if (!/[\w.$À-￿]/.test(prev)) {
      TOKEN.lastIndex = i
      const m = TOKEN.exec(formula)
      const next = m ? formula[i + m[0].length] ?? "" : ""
      // "LOG10(" is a function and "A1B" a name, not references.
      if (m && !/[\w.(!À-￿]/.test(next)) {
        const prefix = m[1] ?? ""
        const parts = m[2].split(":").map(parseEndpoint)
        if (parts.every((p) => p !== undefined)) {
          const ref: Ref = { prefix, sheet: prefix ? unquote(prefix) : undefined, parts: parts as Endpoint[] }
          const result = edit(ref)
          if (result === undefined) out += m[0]
          else if (result === null) out += prefix + "#REF!"
          else if (typeof result === "string") out += result
          else {
            const text = result.prefix + result.parts.map(writeEndpoint).join(":")
            // Untouched references keep their exact spelling.
            out += text.toUpperCase() === m[0].toUpperCase() ? m[0] : text
          }
          i += m[0].length
          continue
        }
      }
    }
    out += ch
    i++
  }
  return out
}

/**
 * Follow an insert/delete of `count` rows or columns at 0-based `at` on sheet
 * `changed`. `own` is the name of the sheet the formula lives on.
 */
export function shiftFormula(
  formula: string,
  own: string,
  changed: string,
  axis: "row" | "col",
  at: number,
  delta: number,
): string {
  const key = axis === "row" ? "row" : "col"
  // 1-based positions: the band starts at at+1.
  const start = at + 1
  const removed = delta < 0 ? -delta : 0
  const move = (x: number, end: "start" | "end"): number | undefined => {
    if (x < start) return x
    if (delta > 0) return x + delta
    if (x >= start + removed) return x - removed
    // Inside the deleted band: a range keeps what survives on either side.
    return end === "start" ? start : start - 1
  }
  return rewrite(formula, (ref) => {
    if ((ref.sheet ?? own).toLowerCase() !== changed.toLowerCase()) return undefined
    const parts = ref.parts.map((p) => ({ ...p }))
    const values = parts.map((p) => p[key])
    if (values.every((v) => v === undefined)) return undefined
    if (parts.length === 1) {
      const v = values[0] as number
      if (delta < 0 && v >= start && v < start + removed) return null
      parts[0][key] = move(v, "start")
      return { ...ref, parts }
    }
    const [a, b] = values as [number, number]
    const lo = Math.min(a, b)
    const hi = Math.max(a, b)
    const newLo = move(lo, "start") as number
    const newHi = move(hi, "end") as number
    if (newHi < newLo) return null
    const loIndex = a <= b ? 0 : 1
    parts[loIndex][key] = newLo
    parts[1 - loIndex][key] = newHi
    return { ...ref, parts }
  })
}

/**
 * A move: the block [at, at+count) goes before index `to`, both counted
 * before the move. `to` must lie outside the block.
 */
export interface Move {
  at: number
  count: number
  to: number
}

/** Where the block starts once moved. */
export const movedStart = ({ at, count, to }: Move) => (to < at ? to : to - count)

/** The move that puts everything back. */
export function invertMove(move: Move): Move {
  const { at, count, to } = move
  return { at: movedStart(move), count, to: to < at ? at + count : at }
}

/** Where the indices lo..hi end up, as sorted runs. */
export function moveSpans(lo: number, hi: number, move: Move): [number, number][] {
  const { at, count, to } = move
  const segments: [number, number, number][] =
    to < at
      ? [[0, to - 1, 0], [to, at - 1, count], [at, at + count - 1, to - at], [at + count, Infinity, 0]]
      : [[0, at - 1, 0], [at, at + count - 1, to - at - count], [at + count, to - 1, -count], [to, Infinity, 0]]
  const spans = segments
    .map(([from, until, by]): [number, number] => [Math.max(lo, from) + by, Math.min(hi, until) + by])
    .filter(([a, b]) => a <= b)
    .sort((a, b) => a[0] - b[0])
  const out: [number, number][] = []
  for (const span of spans) {
    const last = out[out.length - 1]
    if (last && span[0] <= last[1] + 1) last[1] = Math.max(last[1], span[1])
    else out.push(span)
  }
  return out
}

export const movedIndex = (index: number, move: Move) => moveSpans(index, index, move)[0][0]

/**
 * A range after a move. It keeps the same cells when they stay together;
 * otherwise it behaves as a delete followed by an insert, as in Excel.
 */
export function moveRange(lo: number, hi: number, move: Move): [number, number] {
  const spans = moveSpans(lo, hi, move)
  if (spans.length === 1) return spans[0]
  const { at, count } = move
  let from = lo < at ? lo : Math.max(at, lo - count)
  let until = hi >= at + count ? hi - count : Math.min(hi, at - 1)
  const start = movedStart(move)
  if (start <= from) from += count
  if (start <= until) until += count
  return [from, until]
}

/** Follow a move of rows or columns on sheet `changed`. */
export function moveFormula(
  formula: string,
  own: string,
  changed: string,
  axis: "row" | "col",
  move: Move,
): string {
  return rewrite(formula, (ref) => {
    if ((ref.sheet ?? own).toLowerCase() !== changed.toLowerCase()) return undefined
    const parts = ref.parts.map((p) => ({ ...p }))
    const values = parts.map((p) => p[axis])
    if (values.every((v) => v === undefined)) return undefined
    if (parts.length === 1) {
      parts[0][axis] = movedIndex((values[0] as number) - 1, move) + 1
    } else {
      const [a, b] = values as [number, number]
      const [lo, hi] = moveRange(Math.min(a, b) - 1, Math.max(a, b) - 1, move)
      parts[a <= b ? 0 : 1][axis] = lo + 1
      parts[a <= b ? 1 : 0][axis] = hi + 1
    }
    return { ...ref, parts }
  })
}

/** Point references at a sheet's new name. */
export function renameSheetInFormula(formula: string, from: string, to: string): string {
  return rewrite(formula, (ref) =>
    ref.sheet !== undefined && ref.sheet.toLowerCase() === from.toLowerCase()
      ? { ...ref, prefix: quoteSheetName(to) + "!" }
      : undefined,
  )
}

/** Move the relative parts of every reference, as a copy or fill does. */
export function translateFormula(formula: string, rows: number, cols: number): string {
  if (rows === 0 && cols === 0) return formula
  return rewrite(formula, (ref) => {
    const parts = ref.parts.map((p) => ({ ...p }))
    for (const p of parts) {
      if (p.row !== undefined && !p.rowAbs) p.row += rows
      if (p.col !== undefined && !p.colAbs) p.col += cols
      if (p.row !== undefined && (p.row < 1 || p.row > MAX_ROW)) return null
      if (p.col !== undefined && (p.col < 1 || p.col > MAX_COL)) return null
    }
    return { ...ref, parts }
  })
}

/** References to a deleted sheet become #REF!, as in Excel and Sheets. */
export function dropSheetInFormula(formula: string, name: string): string {
  return rewrite(formula, (ref) =>
    ref.sheet !== undefined && ref.sheet.toLowerCase() === name.toLowerCase() ? "#REF!" : undefined,
  )
}
