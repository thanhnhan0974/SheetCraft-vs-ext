import { test, describe } from "node:test"
import assert from "node:assert/strict"

import { adjustDecimals, formatNumber, isGeneralFormat } from "../numberFormat"

describe("formatNumber", () => {
  const cases: [number | Date, string, string][] = [
    [1234.5, "#,##0.00", "1,234.50"],
    [0.256, "0.00%", "25.60%"],
    [-5, '"$"#,##0.00;("$"#,##0.00)', "($5.00)"],
    [1234.5, "[$€-407]#,##0.00", "€1,234.50"],
    [0, '0.00;-0.00;"-"', "-"],
    [12345.678, "0.00E+00", "1.23E+04"],
    [1234567, '#,##0,"K"', "1,235K"],
    [0.5, "#.##", ".5"],
    [42, "00000", "00042"],
    [5, "[Red]0", "5"],
    [new Date(Date.UTC(2024, 0, 5, 14, 7, 9)), "yyyy-mm-dd hh:mm:ss", "2024-01-05 14:07:09"],
    [new Date(Date.UTC(2024, 0, 5, 14, 7, 9)), "h:mm AM/PM", "2:07 PM"],
    [new Date(Date.UTC(2024, 0, 5)), "dddd, mmmm d, yyyy", "Friday, January 5, 2024"],
    [new Date(Date.UTC(2024, 0, 5)), "m/d/yyyy", "1/5/2024"],
  ]
  for (const [value, code, expected] of cases) {
    test(`${code} → ${expected}`, () => assert.equal(formatNumber(value, code), expected))
  }

  test("fractions are not supported and fall back", () => {
    assert.equal(formatNumber(0.5, "# ?/?"), undefined)
  })

  test("General and text formats count as general", () => {
    assert.ok(isGeneralFormat("General"))
    assert.ok(isGeneralFormat("@"))
    assert.ok(!isGeneralFormat("0.00"))
  })
})

describe("adjustDecimals", () => {
  test("adds and removes decimal places", () => {
    assert.equal(adjustDecimals("0%", 1, 0.5), "0.0%")
    assert.equal(adjustDecimals("#,##0.00", -1, 1), "#,##0.0")
  })
})
