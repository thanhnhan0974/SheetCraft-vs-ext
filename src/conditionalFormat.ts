/**
 * Conditional formatting: which display style a rule gives a cell, and how
 * rules follow row/column inserts and deletes.
 *
 * Shown: cellIs with constant operands, text rules (contains, not contains,
 * begins/ends with) and 2/3-colour scales. Rules that need formula evaluation
 * (expression, top 10, above average, duplicates) and data bars / icon sets
 * are kept in the file but not drawn.
 */

import { CellStyle, CfRule, ConditionalFormat, MergeRange, argbToHex } from "./model"
import { shiftFormula } from "./references"
import { listSource } from "./validation"

/** The rectangles of an sqref such as "A1:B5 D2". */
export function refBoxes(ref: string): MergeRange[] {
  const boxes: MergeRange[] = []
  for (const part of ref.trim().split(/\s+/)) {
    const source = listSource(part)
    if (source && !Array.isArray(source) && source.sheet === undefined) boxes.push(source)
  }
  return boxes
}

const inBox = (box: MergeRange, row: number, col: number) =>
  row >= box.top && row <= box.bottom && col >= box.left && col <= box.right

/** A rule operand we can use without evaluating formulas. */
function constant(operand: unknown): number | string | undefined {
  if (typeof operand === "number") return operand
  if (typeof operand !== "string") return undefined
  const text = operand.trim()
  if (/^-?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(text)) return Number(text)
  if (/^"(?:[^"]|"")*"$/.test(text)) return text.slice(1, -1).replace(/""/g, '"')
  return undefined
}

function compare(value: unknown, operand: number | string): number | undefined {
  // Excel compares a blank cell as 0 (or as "" against text).
  if (typeof operand === "number") {
    const n = value === null || value === undefined ? 0 : value
    return typeof n === "number" ? n - operand : undefined
  }
  if (typeof value === "number") return undefined
  return String(value ?? "").toLowerCase().localeCompare(operand.toLowerCase())
}

function cellIs(rule: CfRule, value: unknown): boolean {
  const [a, b] = (rule.formulae ?? []).map(constant)
  if (a === undefined) return false
  const x = compare(value, a)
  if (x === undefined) return false
  switch (rule.operator) {
    case "equal": return x === 0
    case "notEqual": return x !== 0
    case "greaterThan": return x > 0
    case "lessThan": return x < 0
    case "greaterThanOrEqual": return x >= 0
    case "lessThanOrEqual": return x <= 0
    case "between":
    case "notBetween": {
      if (b === undefined) return false
      const y = compare(value, b)
      if (y === undefined) return false
      const inside = (x >= 0 && y <= 0) || (x <= 0 && y >= 0)
      return rule.operator === "between" ? inside : !inside
    }
  }
  return false
}

/** Excel stores the needle in `text`; ExcelJS round-trips only the formula. */
function needle(rule: CfRule): string | undefined {
  if (typeof rule.text === "string") return rule.text
  const formula = rule.formulae?.[0]
  const m = typeof formula === "string" ? /"((?:[^"]|"")*)"/.exec(formula) : null
  return m ? m[1].replace(/""/g, '"') : undefined
}

function textRule(rule: CfRule, value: unknown): boolean {
  const text = needle(rule)?.toLowerCase()
  if (text === undefined) return false
  const hay = value === null || value === undefined ? "" : String(value).toLowerCase()
  switch (rule.operator) {
    case "notContains": return !hay.includes(text)
    case "beginsWith": return hay.startsWith(text)
    case "endsWith": return hay.endsWith(text)
    default: return hay.includes(text)
  }
}

function matches(rule: CfRule, value: unknown): boolean {
  if (rule.type === "cellIs") return cellIs(rule, value)
  if (rule.type === "containsText") return textRule(rule, value)
  return false
}

function rgb(hex: string): [number, number, number] {
  return [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16)) as [number, number, number]
}

/** A colour-scale rule's colour for `value`, given the range's min and max. */
function scaleColor(rule: CfRule, value: number, stats: { min: number; max: number }): string | undefined {
  const colors = (rule.color ?? []).map((c) => argbToHex(c?.argb))
  const cfvo = rule.cfvo ?? []
  if (colors.length < 2 || colors.length !== cfvo.length || colors.some((c) => !c)) return undefined
  const points = cfvo.map((v) => {
    const n = Number(v?.value)
    switch (v?.type) {
      case "min": return stats.min
      case "max": return stats.max
      case "num": return n
      // shortcut: percentile is treated as percent; exact needs a sorted range.
      case "percent":
      case "percentile": return stats.min + ((stats.max - stats.min) * n) / 100
      default: return NaN
    }
  })
  if (points.some((p) => !Number.isFinite(p))) return undefined
  let i = 0
  while (i < points.length - 2 && value > points[i + 1]) i++
  const lo = points[i]
  const hi = points[i + 1]
  const t = hi === lo ? 0 : Math.max(0, Math.min(1, (value - lo) / (hi - lo)))
  const [a, b] = [rgb(colors[i]!), rgb(colors[i + 1]!)]
  return "#" + a.map((v, k) => Math.round(v + (b[k] - v) * t).toString(16).padStart(2, "0")).join("")
}

/**
 * The style rules add to a cell, or undefined. `value` is the cell's value
 * (a formula's cached result); `stats(i)` is the numeric min/max over format
 * i's ranges, asked for only by colour scales. The lowest priority number
 * wins each property, as in Excel.
 */
export function conditionalStyle(
  formats: readonly ConditionalFormat[],
  row: number,
  col: number,
  value: unknown,
  stats: (index: number) => { min: number; max: number } | undefined,
): CellStyle | undefined {
  const hits: { rule: CfRule; index: number }[] = []
  formats.forEach((format, index) => {
    if (refBoxes(format.ref).some((box) => inBox(box, row, col))) {
      for (const rule of format.rules) hits.push({ rule, index })
    }
  })
  if (hits.length === 0) return undefined
  hits.sort((a, b) => (a.rule.priority ?? 0) - (b.rule.priority ?? 0))

  const style: CellStyle = {}
  for (const { rule, index } of hits) {
    if (rule.type === "colorScale") {
      const range = typeof value === "number" ? stats(index) : undefined
      const color = range && scaleColor(rule, value as number, range)
      if (color) style.bgColor ??= color
      continue
    }
    if (!matches(rule, value)) continue
    const fill = rule.style?.fill
    const font = rule.style?.font
    const bg = argbToHex(fill?.bgColor?.argb ?? fill?.fgColor?.argb)
    if (bg) style.bgColor ??= bg
    const fg = argbToHex(font?.color?.argb)
    if (fg) style.fontColor ??= fg
    if (font?.bold) style.bold ??= true
    if (font?.italic) style.italic ??= true
    if (font?.underline) style.underline ??= true
  }
  return Object.keys(style).length > 0 ? style : undefined
}

/** Numeric min and max over a format's ranges, for colour scales. */
export function rangeStats(
  format: ConditionalFormat,
  valueAt: (row: number, col: number) => unknown,
): { min: number; max: number } | undefined {
  let min = Infinity
  let max = -Infinity
  for (const box of refBoxes(format.ref)) {
    for (let row = box.top; row <= box.bottom; row++) {
      for (let col = box.left; col <= box.right; col++) {
        const v = valueAt(row, col)
        if (typeof v !== "number") continue
        if (v < min) min = v
        if (v > max) max = v
      }
    }
  }
  return min <= max ? { min, max } : undefined
}

/**
 * Follow an insert/delete on this sheet: ranges and rule formulas move; a
 * range wholly deleted goes, and a block left with no range goes too.
 */
export function shiftConditionalFormats(
  formats: readonly ConditionalFormat[],
  axis: "row" | "col",
  at: number,
  delta: number,
): ConditionalFormat[] {
  // "" for both names: unprefixed references are this sheet's own.
  return mapConditionalFormats(formats, (text) => shiftFormula(text, "", "", axis, at, delta))
}

export function mapConditionalFormats(
  formats: readonly ConditionalFormat[],
  shift: (text: string) => string,
): ConditionalFormat[] {
  const out: ConditionalFormat[] = []
  for (const format of formats) {
    const ref = format.ref
      .trim()
      .split(/\s+/)
      .map(shift)
      .filter((part) => !part.includes("#REF!"))
      .join(" ")
    if (!ref) continue
    const rules = format.rules.map((rule) =>
      rule.formulae
        ? { ...rule, formulae: rule.formulae.map((f) => (typeof f === "string" ? shift(f) : f)) }
        : rule,
    )
    out.push({ ref, rules })
  }
  return out
}
