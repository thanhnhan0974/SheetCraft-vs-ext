/**
 * List data validation (dropdowns), read-only: the rules stay in the file as
 * ExcelJS read them, and the editor only offers their values.
 */

/** One column run of cells sharing a list rule, in model coordinates. */
export interface ListValidation {
  /** The rule's source: `"a,b,c"` or a range such as `Sheet2!$A$1:$A$9`. */
  formula: string
  col: number
  top: number
  bottom: number
}

/** A range source, in model coordinates; `sheet` is undefined for this sheet. */
export interface RangeSource {
  sheet?: string
  top: number
  left: number
  bottom: number
  right: number
}

const ADDRESS = /^([A-Z]{1,3})(\d+)$/
const RANGE =
  /^(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i

function columnIndex(letters: string): number {
  let index = 0
  for (const char of letters.toUpperCase()) index = index * 26 + (char.charCodeAt(0) - 64)
  return index - 1
}

/**
 * ExcelJS expands every rule to one entry per cell (a whole-column rule is a
 * million keys), so collapse list rules into column runs.
 */
export function collapseListValidations(byAddress: Record<string, unknown>): ListValidation[] {
  const rows = new Map<string, number[]>()
  for (const [address, rule] of Object.entries(byAddress)) {
    const r = rule as { type?: string; formulae?: unknown[] } | undefined
    if (r?.type !== "list" || typeof r.formulae?.[0] !== "string") continue
    const m = ADDRESS.exec(address)
    if (!m) continue
    const key = `${columnIndex(m[1])}\u0000${r.formulae[0]}`
    let list = rows.get(key)
    if (!list) rows.set(key, (list = []))
    list.push(Number(m[2]) - 1)
  }

  const runs: ListValidation[] = []
  for (const [key, list] of rows) {
    const [col, formula] = key.split("\u0000")
    list.sort((a, b) => a - b)
    let top = list[0]
    for (let i = 1; i <= list.length; i++) {
      if (i < list.length && list[i] === list[i - 1] + 1) continue
      runs.push({ formula, col: Number(col), top, bottom: list[i - 1] })
      top = list[i]
    }
  }
  return runs
}

export function validationAt(
  rules: readonly ListValidation[] | undefined,
  row: number,
  col: number,
): ListValidation | undefined {
  return rules?.find((r) => r.col === col && row >= r.top && row <= r.bottom)
}

/**
 * The literal items of `"a,b,c"`, or the range the list reads from.
 * Undefined for a named range or anything else we don't resolve.
 */
export function listSource(formula: string): string[] | RangeSource | undefined {
  if (formula.startsWith('"') && formula.endsWith('"') && formula.length >= 2) {
    return formula
      .slice(1, -1)
      .replace(/""/g, '"')
      .split(",")
      .map((item) => item.trim())
      .filter((item) => item !== "")
  }
  const m = RANGE.exec(formula.trim())
  if (!m) return undefined
  const top = Number(m[4]) - 1
  const left = columnIndex(m[3])
  const bottom = m[6] ? Number(m[6]) - 1 : top
  const right = m[5] ? columnIndex(m[5]) : left
  const sheet = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]
  return {
    sheet,
    top: Math.min(top, bottom),
    left: Math.min(left, right),
    bottom: Math.max(top, bottom),
    right: Math.max(left, right),
  }
}
