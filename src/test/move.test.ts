import { test } from "node:test"
import assert from "node:assert/strict"
import * as path from "path"
import ExcelJS from "exceljs"

import { invertMove, moveFormula, moveRange, moveSpans } from "../references"
import { ExcelDocument, emptyEdit } from "../ExcelDocument"
import { parseExcel } from "../fileParser"
import { StructuralOp } from "../structural"
import { ExcelPanel } from "../ExcelPanel"
import { FakeWebviewPanel, flush } from "./fakePanel"
import { Uri, harness } from "./vscodeStub"
import { makeTempDir, removeDir } from "./helpers"

const token = { isCancellationRequested: false } as never

test("moved ranges keep their cells, or behave as cut and insert", () => {
  const up = { at: 9, count: 1, to: 1 } // row 10 before row 2
  assert.deepEqual(moveSpans(0, 4, up), [[0, 0], [2, 5]])
  assert.deepEqual(moveRange(0, 4, up), [0, 5])
  assert.deepEqual(moveRange(0, 4, { at: 0, count: 1, to: 3 }), [0, 4])
  assert.deepEqual(moveRange(0, 4, { at: 0, count: 1, to: 10 }), [0, 3])
  assert.deepEqual(invertMove(invertMove(up)), up)
  assert.equal(
    moveFormula("=SUM(A1:A3)+A5+$A$1+S2!A1", "S", "S", "row", { at: 0, count: 1, to: 5 }),
    "=SUM(A1:A2)+A4+$A$5+S2!A1",
  )
})

test("dragging rows that cut through merged cells is refused; whole merges move", async () => {
  const dir = makeTempDir("move-merge")
  const source = path.join(dir, "in.xlsx")
  const workbook = new ExcelJS.Workbook()
  const sheet = workbook.addWorksheet("S")
  sheet.addRows([["a", "b"], ["c"], ["d"], ["e"]])
  sheet.mergeCells("A1:B1")
  sheet.mergeCells("B3:B4")
  await workbook.xlsx.writeFile(source)

  const document = await ExcelDocument.create(Uri.file(source) as never, undefined)
  const panel = new FakeWebviewPanel()
  new ExcelPanel(document, panel as never, Uri.file(path.join(dir, "ext")) as never)
  panel.send("ready")
  await flush()
  harness.errorMessages.length = 0
  const move = async (at: number, to: number) => {
    panel.send("structural", { kind: "moveRows", at, count: 1, to })
    await flush()
    return document.activeSheet!.rows.map((row) => row[0])
  }
  assert.deepEqual(await move(2, 0), ["a", "c", "d", "e"]) // cuts through B3:B4
  assert.deepEqual(await move(1, 3), ["a", "c", "d", "e"]) // lands inside it
  assert.equal(harness.errorMessages.length, 2)
  assert.deepEqual(await move(0, 2), ["c", "a", "d", "e"]) // holds the whole of A1:B1
  assert.deepEqual(document.activeSheet!.layout.merges[0], { top: 1, left: 0, bottom: 1, right: 1 })
  assert.equal(harness.errorMessages.length, 2)
  panel.dispose()
  document.dispose()
  removeDir(dir)
})

for (const kind of ["moveRows", "moveCols"] as const) {
  test(`${kind} carries values, formats, notes, links and dropdowns into the saved file`, async () => {
    const dir = makeTempDir("move")
    const source = path.join(dir, "in.xlsx")
    const saved = path.join(dir, "out.xlsx")
    const rows = kind === "moveRows"
    // Lines 1..4 along the moved axis; `cell` places them.
    const cell = (sheet: ExcelJS.Worksheet, line: number, cross: number) =>
      rows ? sheet.getCell(line, cross) : sheet.getCell(cross, line)
    const workbook = new ExcelJS.Workbook()
    const sheet = workbook.addWorksheet("S")
    for (let line = 1; line <= 4; line++) cell(sheet, line, 1).value = line * 10
    const styled = cell(sheet, 1, 2)
    styled.value = { text: "link", hyperlink: "https://example.com" }
    styled.font = { bold: true }
    styled.numFmt = "0.00"
    styled.note = "note"
    cell(sheet, 1, 3).value = { formula: rows ? "A1*2" : "A1*2", result: 20 }
    cell(sheet, 1, 4).dataValidation = { type: "list", formulae: ['"a,b"'] }
    const png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="
    sheet.addImage(workbook.addImage({ base64: png, extension: "png" }), rows ? "B1:C1" : "A2:A3")
    await workbook.xlsx.writeFile(source)

    const document = await ExcelDocument.create(Uri.file(source) as never, undefined)
    const edit = emptyEdit("Move")
    const op: StructuralOp = { sheetIndex: 0, kind, at: 0, count: 1, to: 3 }
    edit.structural.push(op)
    let undo = () => {}
    document.onDidChangeDocument((e) => (undo = e.undo))
    document.pushEdit(edit)
    assert.equal(document.model.sheets[0].images![0].from[rows ? "row" : "col"], 2, "picture on screen")
    await document.saveAs(Uri.file(saved) as never, token)

    const check = async (file: string, line: number, order: number[]) => {
      const out = new ExcelJS.Workbook()
      await out.xlsx.readFile(file)
      const s = out.worksheets[0]
      assert.deepEqual([1, 2, 3, 4].map((l) => cell(s, l, 1).value), order)
      const moved = cell(s, line, 2)
      assert.deepEqual(moved.value, { text: "link", hyperlink: "https://example.com" })
      assert.equal(moved.font?.bold, true)
      assert.equal(moved.numFmt, "0.00")
      assert.ok(moved.note, "note")
      assert.equal(cell(s, line, 4).dataValidation?.type, "list")
      assert.equal(cell(s, line === 1 ? 2 : 1, 2).note, undefined)
      const model = await parseExcel(file)
      assert.equal(model.sheets[0].validations?.length, 1)
      assert.equal(model.sheets[0].images?.[0].from[rows ? "row" : "col"], line - 1, "picture")
      return cell(s, line, 3).formula
    }
    const formula = await check(saved, 3, [20, 30, 10, 40])
    assert.equal(formula, rows ? "A3*2" : "C1*2")

    undo()
    await document.saveAs(Uri.file(saved) as never, token)
    assert.equal(await check(saved, 1, [10, 20, 30, 40]), "A1*2")
    document.dispose()
    removeDir(dir)
  })
}

test("cells inside a merge keep their own borders when rows are inserted", async () => {
  const dir = makeTempDir("merge-border")
  const source = path.join(dir, "in.xlsx")
  const saved = path.join(dir, "out.xlsx")
  const workbook = new ExcelJS.Workbook()
  const sheet = workbook.addWorksheet("S")
  sheet.addRow(["a"])
  sheet.mergeCells("A1:C1")
  sheet.getCell("C1").style = { border: { right: { style: "thin" } } }
  await workbook.xlsx.writeFile(source)

  const document = await ExcelDocument.create(Uri.file(source) as never, undefined)
  const edit = emptyEdit("Insert")
  edit.structural.push({ sheetIndex: 0, kind: "insertRows", at: 1, count: 1 })
  document.pushEdit(edit)
  await document.saveAs(Uri.file(saved) as never, token)
  const out = new ExcelJS.Workbook()
  await out.xlsx.readFile(saved)
  assert.equal(out.worksheets[0].getCell("C1").style.border?.right?.style, "thin")
  assert.equal(out.worksheets[0].getCell("A1").style.border?.right, undefined)
  document.dispose()
  removeDir(dir)
})

test("pictures follow inserted and deleted rows, and undo puts them back", async () => {
  const dir = makeTempDir("image-shift")
  const source = path.join(dir, "in.xlsx")
  const workbook = new ExcelJS.Workbook()
  const sheet = workbook.addWorksheet("S")
  sheet.addRows([["a"], ["b"], ["c"], ["d"], ["e"]])
  const png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="
  sheet.addImage(workbook.addImage({ base64: png, extension: "png" }), "B3:C4")
  await workbook.xlsx.writeFile(source)

  const document = await ExcelDocument.create(Uri.file(source) as never, undefined)
  let undo = () => {}
  document.onDidChangeDocument((e) => (undo = e.undo))
  const push = (kind: "insertRows" | "deleteRows", at: number, count: number) => {
    const edit = emptyEdit(kind)
    edit.structural.push({ sheetIndex: 0, kind, at, count })
    document.pushEdit(edit)
  }
  const rows = async () => {
    await document.save(token)
    const image = (await parseExcel(source)).sheets[0].images![0]
    assert.equal(document.model.sheets[0].images![0].from.row, image.from.row, "screen matches file")
    return [image.from.row, image.to!.row]
  }

  push("insertRows", 0, 2)
  assert.deepEqual(await rows(), [4, 6])
  push("deleteRows", 3, 3) // the picture's own row goes; it stays at the cut
  assert.deepEqual(await rows(), [3, 5])
  undo() // after a save, so the writer gets the inverse op
  assert.deepEqual(await rows(), [4, 6])
  push("deleteRows", 0, 7) // everything
  assert.equal((await rows())[0], 0)
  document.dispose()
  removeDir(dir)
})
