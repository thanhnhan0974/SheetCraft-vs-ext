/**
 * Regression tests for the data-loss paths found in the Phase 0 audit
 * (docs/FEATURE_AUDIT.md): CSV headers (A7), merged cells (A3), shared
 * formulas (A6), formula text round trips and sheet row numbering (F6).
 */
import { test, describe, beforeEach, before, after } from "node:test"
import assert from "node:assert/strict"
import * as path from "path"
import ExcelJS from "exceljs"

import { ExcelDocument } from "../ExcelDocument"
import { ExcelPanel } from "../ExcelPanel"
import { parseFile } from "../fileParser"
import { dirtyKey, emptyDirtyState, writeFile } from "../fileWriter"
import { formatCellEdit } from "../model"
import { Uri, harness } from "./vscodeStub"
import { FakeWebviewPanel, flush } from "./fakePanel"
import { makeTempDir, readText, readWorkbook, removeDir, writeText } from "./helpers"

let dir: string
let counter = 0

before(() => {
  dir = makeTempDir("integrity")
})
after(() => {
  removeDir(dir)
})
beforeEach(() => {
  harness.reset()
})

async function open(make: (filePath: string) => Promise<void> | void, ext = ".xlsx") {
  const filePath = path.join(dir, `case-${counter++}${ext}`)
  await make(filePath)
  const document = await ExcelDocument.create(Uri.file(filePath) as never, undefined)
  const panel = new FakeWebviewPanel()
  new ExcelPanel(document, panel as never, Uri.file(path.join(dir, "ext")) as never)
  panel.send("ready")
  await flush()
  panel.send("requestWindow", { start: 0, count: 100 })
  await flush()
  return { document, panel, filePath }
}

function select(panel: FakeWebviewPanel, startRow: number, startCol: number, endRow = startRow, endCol = startCol) {
  panel.send("selection", { ranges: [{ startRow, startCol, endRow, endCol }] })
}

/** Title merged over A1:C1, a body merge over A3:B3, data around them. */
async function mergedWorkbook(filePath: string) {
  const workbook = new ExcelJS.Workbook()
  const sheet = workbook.addWorksheet("M")
  sheet.getCell("A1").value = "Title"
  sheet.mergeCells("A1:C1")
  sheet.getRow(2).values = ["x", "y", "z"]
  sheet.getCell("A3").value = "merged"
  sheet.mergeCells("A3:B3")
  sheet.getRow(4).values = ["p", "q", "r"]
  await workbook.xlsx.writeFile(filePath)
}

/** C2 is a shared-formula master; C3 and C4 are its clones. */
async function sharedFormulaWorkbook(filePath: string) {
  const workbook = new ExcelJS.Workbook()
  const sheet = workbook.addWorksheet("F")
  sheet.getRow(1).values = ["Name", "Qty", "Label"]
  sheet.getRow(2).values = ["a", 1]
  sheet.getRow(3).values = ["b", 2]
  sheet.getRow(4).values = ["c", 3]
  sheet.getCell("C2").value = {
    formula: 'A2&" - "&B2',
    result: "a - 1",
    shareType: "shared",
    ref: "C2:C4",
  } as ExcelJS.CellFormulaValue
  sheet.getCell("C3").value = { sharedFormula: "C2", result: "b - 2" } as ExcelJS.CellSharedFormulaValue
  sheet.getCell("C4").value = { sharedFormula: "C2", result: "c - 3" } as ExcelJS.CellSharedFormulaValue
  await workbook.xlsx.writeFile(filePath)
}

describe("CSV header line (was: blank headers saved as column letters)", () => {
  async function editOneCellAndSave(content: string, ext = ".csv"): Promise<string> {
    const { panel, document, filePath } = await open((p) => writeText(p, content), ext)
    // Row 0 is the file's first line; row 1 is the line after it.
    panel.send("edit", { row: 1, col: 0, value: "edited" })
    await flush()
    await document.save()
    return readText(filePath)
  }

  test("a blank header cell stays blank in the file", async () => {
    assert.equal(await editOneCellAndSave(",b\n1,2\n"), ",b\nedited,2\n")
  })

  test("a blank first line stays blank", async () => {
    assert.equal(await editOneCellAndSave("\nx,y\n"), "\nedited,y\n")
  })

  test("a short first line is not padded with delimiters", async () => {
    assert.equal(await editOneCellAndSave("a\n1,2\n"), "a\nedited,2\n")
  })

  test("the first line is an ordinary row; the grid labels columns by letter only", async () => {
    const { panel } = await open((p) => writeText(p, ",b,\n1,2,3\n"), ".csv")
    assert.equal(panel.last("init")?.payload.colCount, 3)
    assert.deepEqual(panel.last("window")?.payload.rows[0], ["", "b", ""])
  })

  test("editing the first line saves it in place", async () => {
    const { panel, document, filePath } = await open((p) => writeText(p, "a,b\n1,2\n"), ".csv")
    panel.send("edit", { row: 0, col: 1, value: "B" })
    await flush()
    await document.save()
    assert.equal(readText(filePath), "a,B\n1,2\n")
  })

  test("a header that looks like a column letter survives inserting a column", async () => {
    const { panel, document, filePath } = await open((p) => writeText(p, "ID,SKU\n1,2\n"), ".csv")
    panel.send("structural", { kind: "insertCols", at: 0, count: 1 })
    await flush()
    await document.save()
    assert.equal(readText(filePath), ",ID,SKU\n,1,2\n")
  })
})

describe("merged cells (was: covered cells showed and overwrote the master)", () => {
  test("covered cells read as empty; only the master holds the value", async () => {
    const src = path.join(dir, "merged-read.xlsx")
    await mergedWorkbook(src)
    const sheet = (await parseFile(src)).sheets[0]
    assert.deepEqual(sheet.rows[0], ["Title", null, null])
    assert.deepEqual(sheet.rows[2], ["merged", null, null])
    assert.deepEqual(sheet.layout.merges.sort((a, b) => a.top - b.top), [
      { top: 0, left: 0, bottom: 0, right: 2 },
      { top: 2, left: 0, bottom: 2, right: 1 },
    ])
  })

  test("clearing a selection over a merge keeps the master's value", async () => {
    const { panel, document, filePath } = await open(mergedWorkbook)
    select(panel, 2, 1) // B3, covered by A3:B3
    await flush()
    panel.send("clipboard", { action: "clear" })
    await flush()
    harness.clipboardText = "pasted"
    panel.send("clipboard", { action: "paste" })
    await flush()
    await document.save()

    const sheet = (await readWorkbook(filePath)).getWorksheet("M")!
    assert.equal(sheet.getCell("A3").value, "merged")
  })

  test("typing into a covered cell is refused and points at the master", async () => {
    const { panel, document } = await open(mergedWorkbook)
    panel.send("edit", { row: 2, col: 1, value: "nope" })
    await flush()
    assert.equal(document.hasUnsavedChanges, false)
    assert.match(harness.infoMessages.join("\n"), /A3/)
  })

  test("the writer never assigns through a covered cell", async () => {
    const src = path.join(dir, "merged-write.xlsx")
    const out = path.join(dir, "merged-write-out.xlsx")
    await mergedWorkbook(src)
    const model = await parseFile(src)
    model.sheets[0].rows[2][1] = "overwrite"
    const dirty = emptyDirtyState()
    dirty.cells.add(dirtyKey(0, 2, 1))
    await writeFile(out, model, dirty, src)
    assert.equal((await readWorkbook(out)).getWorksheet("M")!.getCell("A3").value, "merged")
  })

  test("a row insert or delete that would split a merge is refused", async () => {
    const { panel, document } = await open(async (p) => {
      const workbook = new ExcelJS.Workbook()
      const sheet = workbook.addWorksheet("M")
      sheet.getRow(1).values = ["h"]
      sheet.getCell("A2").value = "tall"
      sheet.mergeCells("A2:A4")
      await workbook.xlsx.writeFile(p)
    })
    panel.send("structural", { kind: "insertRows", at: 2, count: 1 })
    await flush()
    panel.send("structural", { kind: "deleteRows", at: 3, count: 1 })
    await flush()
    assert.equal(document.hasUnsavedChanges, false)
    assert.equal(harness.warningMessages.length, 2)
  })

  test("rows inserted and deleted above a merge move it in the model and the file alike", async () => {
    const { panel, document, filePath } = await open(mergedWorkbook)
    panel.send("structural", { kind: "insertRows", at: 1, count: 2 })
    await flush()
    panel.send("structural", { kind: "deleteRows", at: 1, count: 1 })
    await flush()
    assert.deepEqual(
      document.activeSheet!.layout.merges.find((m) => m.top > 0),
      { top: 3, left: 0, bottom: 3, right: 1 },
    )

    await document.save()
    const sheet = (await readWorkbook(filePath)).getWorksheet("M")!
    assert.equal(sheet.getCell("A4").value, "merged")
    assert.equal(sheet.getCell("B4").isMerged, true)
    assert.equal(sheet.getCell("B4").master.address, "A4")
    assert.equal(sheet.getCell("C1").master.address, "A1", "the header merge stays put")
    assert.equal(sheet.getCell("B3").isMerged, false, "no merge is left at the old position")
  })
})

describe("shared formulas (was: clones read as the master's address)", () => {
  test("a clone opens for editing as its own translated formula", async () => {
    const { panel } = await open(sharedFormulaWorkbook)
    panel.send("requestEditValue", { row: 2, col: 2 })
    await flush()
    assert.equal(panel.last("editValue")?.payload.text, '=A3&" - "&B3')
  })

  test("undoing a cut on a clone saves the clone's formula, not =C2", async () => {
    const { panel, document, filePath } = await open(sharedFormulaWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))
    select(panel, 3, 2)
    await flush()
    panel.send("clipboard", { action: "cut" })
    await flush()
    edits[0].undo()
    await document.save()

    const sheet = (await readWorkbook(filePath)).getWorksheet("F")!
    assert.equal(sheet.getCell("C4").formula, 'A4&" - "&B4')
    assert.equal(sheet.getCell("C3").formula, 'A3&" - "&B3')
  })
})

describe("formula text round trips exactly", () => {
  const formulas = [
    '="a"&B2',
    '=A2&" - "&B2',
    '="x""y"&A2',
    '=A2&"<b>&</b>"',
    "=CONCATENATE(A2,\" \",B2)&'Other Sheet'!A1",
  ]

  for (const formula of formulas) {
    test(formula, async () => {
      const { panel, document, filePath } = await open(sharedFormulaWorkbook)
      panel.send("edit", { row: 1, col: 1, value: formula })
      await flush()
      assert.equal(formatCellEdit(document.getCell(0, 1, 1)), formula)
      await document.save()

      const reopened = await parseFile(filePath)
      assert.equal(formatCellEdit(reopened.sheets[0].rows[1][1]), formula)
    })
  }
})

describe("sheet row numbers (was: gutter one lower than the formula bar)", () => {
  test("rows start at 1 and the formula bar names the row the gutter shows", async () => {
    const { panel } = await open(mergedWorkbook)
    select(panel, 0, 0)
    await flush()
    assert.equal(panel.last("activeCell")?.payload.ref, "A1")
    select(panel, 3, 2)
    await flush()
    assert.equal(panel.last("activeCell")?.payload.ref, "C4")
  })
})
