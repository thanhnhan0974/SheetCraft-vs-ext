import { test, describe } from "node:test"
import assert from "node:assert/strict"

import { conditionalStyle, rangeStats, shiftConditionalFormats } from "../conditionalFormat"
import { ConditionalFormat } from "../model"

const red = { fill: { bgColor: { argb: "FFFFC7CE" } }, font: { color: { argb: "FF9C0006" } } }
const bold = { font: { bold: true } }
const none = () => undefined

describe("conditionalStyle", () => {
  test("cellIs compares constants; a blank counts as 0", () => {
    const formats: ConditionalFormat[] = [
      { ref: "A1:A9", rules: [{ type: "cellIs", operator: "greaterThan", formulae: ["25"], style: red }] },
      { ref: "B1:B9", rules: [{ type: "cellIs", operator: "between", formulae: ["-1", "1"], style: bold }] },
      { ref: "C1", rules: [{ type: "cellIs", operator: "equal", formulae: ['"Yes"'], style: bold }] },
    ]
    assert.deepEqual(conditionalStyle(formats, 0, 0, 30, none), { bgColor: "#ffc7ce", fontColor: "#9c0006" })
    assert.equal(conditionalStyle(formats, 0, 0, 20, none), undefined)
    assert.equal(conditionalStyle(formats, 0, 0, "text", none), undefined)
    assert.deepEqual(conditionalStyle(formats, 3, 1, null, none), { bold: true })
    assert.deepEqual(conditionalStyle(formats, 0, 2, "yes", none), { bold: true })
    assert.equal(conditionalStyle(formats, 9, 0, 30, none), undefined, "outside the range")
  })

  test("text rules read the needle from text or from the formula", () => {
    const formats: ConditionalFormat[] = [
      { ref: "A1", rules: [{ type: "containsText", operator: "containsText", text: "ok", style: bold }] },
      { ref: "B1", rules: [{ type: "containsText", operator: "beginsWith", formulae: ['LEFT(B1,2)="ab"'], style: bold }] },
    ]
    assert.deepEqual(conditionalStyle(formats, 0, 0, "Is OK?", none), { bold: true })
    assert.deepEqual(conditionalStyle(formats, 0, 1, "abc", none), { bold: true })
    assert.equal(conditionalStyle(formats, 0, 1, "cab", none), undefined)
  })

  test("the lower priority number wins; colour scales interpolate", () => {
    const formats: ConditionalFormat[] = [
      { ref: "A1:A3", rules: [{ type: "cellIs", operator: "greaterThan", formulae: ["0"], priority: 2, style: red }] },
      {
        ref: "A1:A3",
        rules: [{
          type: "colorScale",
          priority: 1,
          cfvo: [{ type: "min" }, { type: "max" }],
          color: [{ argb: "FF000000" }, { argb: "FFFFFFFF" }],
        }],
      },
    ]
    const values = [0, 5, 10]
    const stats = (i: number) => rangeStats(formats[i], (row) => values[row])
    assert.deepEqual(conditionalStyle(formats, 1, 0, 5, stats), { bgColor: "#808080", fontColor: "#9c0006" })
  })
})

describe("shiftConditionalFormats", () => {
  const format: ConditionalFormat = {
    ref: "A2:A5 C3",
    rules: [{ type: "expression", formulae: ["A2>Other!A1"] }],
  }

  test("an insert moves ranges and rule formulas, not other sheets' references", () => {
    assert.deepEqual(shiftConditionalFormats([format], "row", 0, 2), [
      { ref: "A4:A7 C5", rules: [{ type: "expression", formulae: ["A4>Other!A1"] }] },
    ])
  })

  test("a range deleted whole goes; a block with no range left goes", () => {
    assert.equal(shiftConditionalFormats([format], "row", 2, -1)[0].ref, "A2:A4")
    assert.deepEqual(shiftConditionalFormats([{ ref: "B1:B3", rules: [] }], "col", 1, -1), [])
  })
})
