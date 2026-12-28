// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import { test, describe } from "node:test"
import assert from "node:assert/strict"

import {
  StructuralOp,
  applyStructural,
  invertStructural,
  restoreRemoved,
  shiftDirtyKeys,
  splitsMerge,
} from "../structural"
import {
  CellStyle,
  CellValue,
  MergeRange,
  coveringMerge,
  emptyLayout,
  sheetRowNumber,
} from "../model"

function makeTarget() {
  return {
    colCount: 3,
    rows: [
      ["a0", "b0", "c0"],
      ["a1", "b1", "c1"],
      ["a2", "b2", "c2"],
    ] as CellValue[][],
    styles: new Map<string, CellStyle>([
      ["0,0", { bold: true }],
      ["2,2", { bgColor: "#ff0000" }],
    ]),
  }
}

function op(partial: Partial<StructuralOp>): StructuralOp {
  return { sheetIndex: 0, kind: "insertRows", at: 0, count: 1, ...partial }
}

describe("row insertion", () => {
  test("inserts blank rows and shifts the ones below", () => {
    const target = makeTarget()
    applyStructural(target, op({ kind: "insertRows", at: 1, count: 2 }))

    assert.equal(target.rows.length, 5)
    assert.equal(target.rows[0][0], "a0")
    assert.deepEqual(target.rows[1], [null, null, null])
    assert.deepEqual(target.rows[2], [null, null, null])
    assert.equal(target.rows[3][0], "a1")
  })

  test("moves styles down with their row", () => {
    const target = makeTarget()
    applyStructural(target, op({ kind: "insertRows", at: 1, count: 2 }))

    // Row 0 is above the insertion point and stays put.
    assert.deepEqual(target.styles.get("0,0"), { bold: true })
    // Row 2 was below it and moves to row 4.
    assert.equal(target.styles.get("2,2"), undefined)
    assert.deepEqual(target.styles.get("4,2"), { bgColor: "#ff0000" })
  })

  test("appending at the end works", () => {
    const target = makeTarget()
    applyStructural(target, op({ kind: "insertRows", at: 3, count: 1 }))
    assert.equal(target.rows.length, 4)
    assert.deepEqual(target.rows[3], [null, null, null])
  })
})

describe("row deletion", () => {
  test("removes rows and pulls the rest up", () => {
    const target = makeTarget()
    applyStructural(target, op({ kind: "deleteRows", at: 0, count: 2 }))

    assert.equal(target.rows.length, 1)
    assert.equal(target.rows[0][0], "a2")
  })

  test("drops styles inside the removed band and shifts the rest", () => {
    const target = makeTarget()
    applyStructural(target, op({ kind: "deleteRows", at: 0, count: 2 }))

    assert.equal(target.styles.get("0,0"), undefined, "removed with its row")
    assert.deepEqual(
      target.styles.get("0,2"),
      { bgColor: "#ff0000" },
      "row 2 moved up to row 0",
    )
  })

  test("captures what it removed for undo", () => {
    const target = makeTarget()
    const applied = applyStructural(
      target,
      op({ kind: "deleteRows", at: 0, count: 2 }),
    )

    assert.equal(applied.removedRows?.length, 2)
    assert.equal(applied.removedRows?.[0][0], "a0")
    assert.deepEqual(applied.removedStyles, [["0,0", { bold: true }]])
  })
})

describe("column insertion and deletion", () => {
  test("inserts a column into every row", () => {
    const target = makeTarget()
    applyStructural(target, op({ kind: "insertCols", at: 1, count: 1 }))

    assert.equal(target.colCount, 4)
    assert.equal(target.rows[0].length, 4)
    assert.equal(target.rows[0][0], "a0")
    assert.equal(target.rows[0][1], null)
    assert.equal(target.rows[0][2], "b0")
  })

  test("first-row text that looks like column letters is kept (was: renamed to letters on insert)", () => {
    const target = makeTarget()
    target.rows[0] = ["ID", "SKU", "C"]
    applyStructural(target, op({ kind: "insertCols", at: 0, count: 1 }))
    assert.deepEqual(target.rows[0], [null, "ID", "SKU", "C"])
  })

  test("deletes a column and shifts styles left", () => {
    const target = makeTarget()
    applyStructural(target, op({ kind: "deleteCols", at: 0, count: 1 }))

    assert.equal(target.colCount, 2)
    assert.equal(target.rows[0][0], "b0")
    assert.equal(target.styles.get("0,0"), undefined, "col 0 style removed")
    assert.deepEqual(target.styles.get("2,1"), { bgColor: "#ff0000" })
  })
})

describe("undo round trip", () => {
  test("insert then inverse restores the original", () => {
    const target = makeTarget()
    const before = JSON.stringify(target.rows)

    const operation = op({ kind: "insertRows", at: 1, count: 2 })
    applyStructural(target, operation)
    applyStructural(target, invertStructural(operation))

    assert.equal(JSON.stringify(target.rows), before)
    assert.deepEqual(target.styles.get("0,0"), { bold: true })
    assert.deepEqual(target.styles.get("2,2"), { bgColor: "#ff0000" })
  })

  test("delete then inverse plus restore returns the data and styles", () => {
    const target = makeTarget()
    const before = JSON.stringify(target.rows)

    const operation = op({ kind: "deleteRows", at: 0, count: 2 })
    const applied = applyStructural(target, operation)

    // Undo: make room again, then put the content back.
    applyStructural(target, invertStructural(applied))
    const restored = restoreRemoved(target, applied)

    assert.equal(JSON.stringify(target.rows), before)
    assert.deepEqual(target.styles.get("0,0"), { bold: true })
    assert.deepEqual(target.styles.get("2,2"), { bgColor: "#ff0000" })
    assert.equal(restored.cells.length, 6, "two rows of three cells")
    assert.deepEqual(restored.styles, [{ row: 0, col: 0 }])
  })

  test("column delete round trips the width and data", () => {
    const target = makeTarget()
    const before = JSON.stringify({ w: target.colCount, r: target.rows })

    const operation = op({ kind: "deleteCols", at: 1, count: 1 })
    const applied = applyStructural(target, operation)
    assert.equal(target.colCount, 2)

    applyStructural(target, invertStructural(applied))
    restoreRemoved(target, applied)

    assert.equal(JSON.stringify({ w: target.colCount, r: target.rows }), before)
  })
})

describe("dirty key shifting", () => {
  test("moves keys at or after the insertion point", () => {
    const keys = new Set(["0:0,0", "0:2,1", "0:5,3"])
    const next = shiftDirtyKeys(keys, 0, "row", 2, 1)
    assert.deepEqual([...next].sort(), ["0:0,0", "0:3,1", "0:6,3"])
  })

  test("drops keys inside a deleted band", () => {
    const keys = new Set(["0:0,0", "0:2,1", "0:3,1", "0:5,3"])
    const next = shiftDirtyKeys(keys, 0, "row", 2, -2)
    assert.deepEqual([...next].sort(), ["0:0,0", "0:3,3"])
  })

  test("leaves other sheets untouched", () => {
    const keys = new Set(["0:5,0", "1:5,0"])
    const next = shiftDirtyKeys(keys, 0, "row", 0, 1)
    assert.deepEqual([...next].sort(), ["0:6,0", "1:5,0"])
  })

  test("shifts along the column axis", () => {
    const keys = new Set(["0:1,0", "0:1,4"])
    const next = shiftDirtyKeys(keys, 0, "col", 2, 3)
    assert.deepEqual([...next].sort(), ["0:1,0", "0:1,7"])
  })
})

describe("merges", () => {
  // Rows 2-3, columns 1-2 (sheet B4:C5).
  const merge: MergeRange = { top: 2, left: 1, bottom: 3, right: 2 }

  test("only the master of a merge is writable", () => {
    assert.equal(coveringMerge([merge], 2, 1), undefined)
    assert.deepEqual(coveringMerge([merge], 2, 2), merge)
    assert.deepEqual(coveringMerge([merge], 3, 1), merge)
    assert.equal(coveringMerge([merge], 4, 1), undefined)
  })

  test("inserting or deleting through a merge is detected as a split", () => {
    assert.equal(splitsMerge([merge], "insertRows", 3, 1), true)
    assert.equal(splitsMerge([merge], "insertRows", 2, 1), false)
    assert.equal(splitsMerge([merge], "insertRows", 4, 1), false)
    assert.equal(splitsMerge([merge], "deleteRows", 0, 3), true)
    assert.equal(splitsMerge([merge], "deleteRows", 0, 2), false)
    // Deleting every row of a merge removes it whole; nothing is split.
    assert.equal(splitsMerge([merge], "deleteRows", 1, 4), false)
    assert.equal(splitsMerge([merge], "deleteCols", 2, 1), true)
    assert.equal(splitsMerge([merge], "insertCols", 3, 1), false)
  })

  test("merges move with the rows and columns around them, and back on undo", () => {
    const target = { ...makeTarget(), layout: { ...emptyLayout(), merges: [merge] } }
    const insert = op({ kind: "insertRows", at: 0, count: 2 })
    applyStructural(target, insert)
    assert.deepEqual(target.layout.merges, [{ top: 4, left: 1, bottom: 5, right: 2 }])
    applyStructural(target, invertStructural(insert))
    assert.deepEqual(target.layout.merges, [merge])

    applyStructural(target, op({ kind: "deleteCols", at: 0, count: 1 }))
    assert.deepEqual(target.layout.merges, [{ top: 2, left: 0, bottom: 3, right: 1 }])
  })

  test("a merge inside a deleted band goes with it", () => {
    const target = { ...makeTarget(), layout: { ...emptyLayout(), merges: [merge] } }
    applyStructural(target, op({ kind: "deleteRows", at: 2, count: 2 }))
    assert.deepEqual(target.layout.merges, [])
  })

  test("row 1 of the sheet is model row 0: there is no separate header row", () => {
    assert.equal(sheetRowNumber(0), 1)
  })
})

describe("layout shifting", () => {
  function layoutTarget() {
    const layout = emptyLayout()
    layout.rowLevels.set(1, 1).set(2, 1)
    layout.hiddenRows.add(1).add(2)
    layout.colLevels.set(2, 1)
    layout.filter = { top: 1, left: 0, right: 2 }
    return { ...makeTarget(), layout }
  }

  test("groups, hidden rows and the filter move down with inserted rows", () => {
    const target = layoutTarget()
    applyStructural(target, op({ kind: "insertRows", at: 0, count: 1 }))
    assert.deepEqual([...target.layout.rowLevels], [[2, 1], [3, 1]])
    assert.deepEqual([...target.layout.hiddenRows].sort(), [2, 3])
    assert.deepEqual(target.layout.filter, { top: 2, left: 0, right: 2 })
  })

  test("deleting the filter's header row removes the filter", () => {
    const target = layoutTarget()
    applyStructural(target, op({ kind: "deleteRows", at: 1, count: 1 }))
    assert.equal(target.layout.filter, null)
    assert.deepEqual([...target.layout.rowLevels], [[1, 1]])
  })

  test("column ops resize the filter range and move column groups", () => {
    const target = layoutTarget()
    applyStructural(target, op({ kind: "insertCols", at: 1, count: 2 }))
    assert.deepEqual(target.layout.filter, { top: 1, left: 0, right: 4 })
    assert.deepEqual([...target.layout.colLevels], [[4, 1]])
    applyStructural(target, op({ kind: "deleteCols", at: 0, count: 1 }))
    assert.deepEqual(target.layout.filter, { top: 1, left: 0, right: 3 })
  })
})
