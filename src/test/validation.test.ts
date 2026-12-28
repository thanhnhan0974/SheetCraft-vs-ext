import { test, describe } from "node:test"
import assert from "node:assert/strict"

import { collapseListValidations, listSource, validationAt } from "../validation"

describe("list validation", () => {
  test("per-cell entries collapse into column runs", () => {
    const list = { type: "list", formulae: ['"a,b"'] }
    const runs = collapseListValidations({
      B2: list,
      B3: list,
      B5: list,
      C1: { type: "whole", formulae: [1] },
    })
    assert.deepEqual(runs, [
      { formula: '"a,b"', col: 1, top: 1, bottom: 2 },
      { formula: '"a,b"', col: 1, top: 4, bottom: 4 },
    ])
    assert.equal(validationAt(runs, 2, 1)?.top, 1)
    assert.equal(validationAt(runs, 3, 1), undefined)
  })

  test("sources: literal items, ranges on this or another sheet", () => {
    assert.deepEqual(listSource('"Yes, No,,Say ""hi"""'), ["Yes", "No", 'Say "hi"'])
    assert.deepEqual(listSource("$D$1:$D$3"), { sheet: undefined, top: 0, left: 3, bottom: 2, right: 3 })
    assert.deepEqual(listSource("'My Sheet'!A2"), { sheet: "My Sheet", top: 1, left: 0, bottom: 1, right: 0 })
    assert.equal(listSource("MyNamedRange"), undefined)
  })
})
