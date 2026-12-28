import { test } from "node:test"
import assert from "node:assert/strict"

import { recalculate } from "../calc"
import { CellValue, formatCellDisplay, formatCellEdit } from "../model"
import { TableModel, encodeCsvRow } from "../fileParser"

function model(rows: CellValue[][]): TableModel {
  const sheet = { name: "S", rows, colCount: Math.max(...rows.map((r) => r.length)) }
  return { sheets: [sheet], sheetOrder: [0] } as unknown as TableModel
}
const f = (formula: string, result?: number) => ({ formula, result })
const shown = (m: TableModel) => m.sheets[0].rows.map((r) => r.map((v) => formatCellDisplay(v)))

test("new formulas are computed, in dependency order, with the added functions", () => {
  const m = model([
    [f("B1*2"), f("SUM(A2:C2)"), f("MAX(A2:C2)+MIN(A2:C2)")],
    [1, 2, 3],
    [f('SUMIFS(A2:C2,A2:C2,">1")'), f("MATCH(3,A2:C2,0)"), f("COUNTA(A2:C2)&S!A2")],
    [f("1/0"), f("UNIQUE(A2:C2)"), f("B4+1")],
    [f("B5"), f("A5")],
  ])
  recalculate(m, new Set())
  assert.deepEqual(shown(m)[0], ["12", "6", "4"])
  assert.deepEqual(shown(m)[2], ["5", "3", "31"])
  // Unsupported functions, their dependents and cycles show a short tag.
  assert.deepEqual(shown(m)[3], ["#DIV/0!", "#NAME?", "#NAME?"])
  assert.deepEqual(shown(m)[4], ["#REF!", "#REF!"])
})

test("an error in a range reaches the total unless it is handled", () => {
  const m = model([[f("1/0"), 2, f("SUM(A1:B1)"), f("C1+1"), f("IFERROR(C1,5)")]])
  recalculate(m, new Set())
  assert.deepEqual(shown(m)[0], ["#DIV/0!", "2", "#DIV/0!", "#DIV/0!", "5"])
})

test("unresolvable formulas get a tag, never their own text", () => {
  const m = model([[f("Total*2"), f("Gone!A1"), f("SUM((("), f("UNIQUE(A1)", 7)]])
  recalculate(m, new Set())
  assert.deepEqual(shown(m)[0], ["#NAME?", "#REF!", "#ERROR!", "7"])
  assert.equal(formatCellEdit(m.sheets[0].rows[0][0]), "=Total*2")
})

test("a cached result is kept until something it reads changes", () => {
  const m = model([[1, f("A1*10", 99), f("B1+1", 100), f("7", 8)]])
  recalculate(m, new Set())
  assert.deepEqual(shown(m)[0], ["1", "99", "100", "8"])
  recalculate(m, new Set(["0,0,0"]))
  assert.deepEqual(shown(m)[0], ["1", "10", "11", "8"])
})

test("computed results never reach the CSV text or the formula", () => {
  const m = model([[2, f("A1*3")]])
  recalculate(m, new Set())
  assert.equal(formatCellDisplay(m.sheets[0].rows[0][1]), "6")
  assert.equal(formatCellEdit(m.sheets[0].rows[0][1]), "=A1*3")
  assert.equal(encodeCsvRow(m.sheets[0].rows[0], ","), "2,=A1*3")
})
