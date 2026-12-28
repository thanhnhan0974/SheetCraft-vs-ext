import { test, describe } from "node:test"
import assert from "node:assert/strict"

import { fillValue } from "../fill"

describe("fillValue", () => {
  test("two or more numbers continue their step, both ways", () => {
    assert.deepEqual(fillValue([1, 3], 2), { value: 5, index: 0 })
    assert.deepEqual(fillValue([1, 3], -1), { value: -1, index: 1 })
    assert.equal(fillValue([0.1, 0.2], 2).value, 0.3)
  })

  test("anything else repeats", () => {
    assert.deepEqual(fillValue([7], 3), { value: 7, index: 0 })
    assert.deepEqual(fillValue(["a", "b"], 3), { value: "b", index: 1 })
    assert.deepEqual(fillValue(["a", 1], -1), { value: 1, index: 1 })
  })
})
