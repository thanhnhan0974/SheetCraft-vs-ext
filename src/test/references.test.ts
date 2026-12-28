import { test, describe } from "node:test"
import assert from "node:assert/strict"

import { renameSheetInFormula, shiftFormula, translateFormula } from "../references"

describe("shiftFormula", () => {
  test("an insert moves references at or after the band, absolute or not", () => {
    // Two rows inserted before sheet row 5.
    assert.equal(
      shiftFormula("SUM(A1:A10)+B5+$C$5+B4", "S", "S", "row", 4, 2),
      "SUM(A1:A12)+B7+$C$7+B4",
    )
  })

  test("only references to the changed sheet move", () => {
    assert.equal(shiftFormula("Other!A5+A5", "S", "S", "row", 4, 1), "Other!A5+A6")
    assert.equal(shiftFormula("'My Sheet'!A5+A5", "X", "My Sheet", "row", 4, 1), "'My Sheet'!A6+A5")
  })

  test("a deleted cell becomes #REF!, a range shrinks", () => {
    assert.equal(
      shiftFormula("A5+A7+SUM(A1:A10)+SUM(A5:A6)+SUM(A5:A9)", "S", "S", "row", 4, -2),
      "#REF!+A5+SUM(A1:A8)+SUM(#REF!)+SUM(A5:A7)",
    )
  })

  test("columns, whole-column and whole-row ranges", () => {
    assert.equal(shiftFormula("A1+B1+C:C+1:1", "S", "S", "col", 1, 1), "A1+C1+D:D+1:1")
  })

  test("strings, functions and structured references are left alone", () => {
    assert.equal(
      shiftFormula('LOG10(B2)&"B2"&T[B2]', "S", "S", "col", 1, 1),
      'LOG10(C2)&"B2"&T[B2]',
    )
  })

  test("untouched references keep their spelling", () => {
    assert.equal(shiftFormula("a1+b9", "S", "S", "row", 4, 1), "a1+B10")
  })
})

describe("translateFormula", () => {
  test("relative parts move, $ parts stay", () => {
    assert.equal(translateFormula("A1+$B$2+B$3+$C4", 2, 1), "B3+$B$2+C$3+$C6")
  })

  test("moving off the sheet gives #REF!", () => {
    assert.equal(translateFormula("A1", -1, 0), "#REF!")
  })
})

describe("renameSheetInFormula", () => {
  test("follows the new name and quotes it when needed", () => {
    assert.equal(
      renameSheetInFormula("Old!A1+'Old'!B2+other!C3", "Old", "New Name"),
      "'New Name'!A1+'New Name'!B2+other!C3",
    )
  })
})
