/**
 * Freeze, merge, group and filter: the Google Sheets-style toolbar features.
 * Each is one undo step, and what the grid shows is what the file gets.
 */
import { test, describe, beforeEach, before, after } from "node:test"
import assert from "node:assert/strict"
import * as path from "path"
import ExcelJS from "exceljs"

import { ExcelDocument } from "../ExcelDocument"
import { ExcelPanel } from "../ExcelPanel"
import { parseFile } from "../fileParser"
import { Uri, harness } from "./vscodeStub"
import { FakeWebviewPanel, flush } from "./fakePanel"
import { createRichWorkbook, makeTempDir, readText, readWorkbook, removeDir, writeText } from "./helpers"

let dir: string
let counter = 0

before(() => {
  dir = makeTempDir("layout")
})
after(() => {
  removeDir(dir)
})
beforeEach(() => {
  harness.reset()
})

async function open(make: (filePath: string) => Promise<void> | void = createRichWorkbook, ext = ".xlsx") {
  const filePath = path.join(dir, `layout-${counter++}${ext}`)
  await make(filePath)
  const document = await ExcelDocument.create(Uri.file(filePath) as never, undefined)
  const edits: { undo(): void; redo(): void }[] = []
  document.onDidChangeDocument((event: any) => edits.push(event))
  const panel = new FakeWebviewPanel()
  new ExcelPanel(document, panel as never, Uri.file(path.join(dir, "ext")) as never)
  panel.send("ready")
  await flush()
  panel.send("requestWindow", { start: 0, count: 100 })
  await flush()
  return { document, panel, filePath, edits }
}

async function send(panel: FakeWebviewPanel, type: string, payload: unknown) {
  panel.send(type, payload)
  await flush()
}

const select = (panel: FakeWebviewPanel, startRow: number, startCol: number, endRow = startRow, endCol = startCol) =>
  send(panel, "selection", { ranges: [{ startRow, startCol, endRow, endCol }] })

const layout = (panel: FakeWebviewPanel, payload: Record<string, unknown>) => send(panel, "layout", payload)

async function refetch(panel: FakeWebviewPanel) {
  await send(panel, "requestWindow", { start: 0, count: 100 })
  const payload = panel.last("window")!.payload
  return [...payload.frozenRows, ...payload.rows] as string[][]
}

describe("rows and filters by default", () => {
  test("sheet row 1 is an ordinary row, and nothing is filterable until a filter is created", async () => {
    const { panel } = await open()
    const init = panel.last("init")!.payload
    assert.equal(init.filter, null)
    const rows = await refetch(panel)
    assert.equal(rows[0][0], "Name")

    // Without a filter range a column filter has nothing to act on.
    await send(panel, "filter", { column: 0, filter: { kind: "values", values: ["Widget"] } })
    assert.equal(panel.last("init")!.payload.totalRows, 5)
  })
})

describe("filter toggle", () => {
  test("creating a filter uses the block around the cursor and saves as an autofilter", async () => {
    const { panel, document, filePath, edits } = await open()
    await select(panel, 2, 1)
    await layout(panel, { action: "filter" })
    assert.deepEqual(panel.last("init")!.payload.filter, { top: 0, left: 0, right: 7 })
    assert.equal(document.hasUnsavedChanges, true)

    await send(panel, "filter", { column: 0, filter: { kind: "values", values: ["Widget"] } })
    assert.deepEqual((await refetch(panel)).map((r) => r[0]), ["Name", "Widget"])

    await document.save()
    assert.equal((await readWorkbook(filePath)).getWorksheet("Data")!.autoFilter, "A1:H5")

    // Removing the filter shows every row again and is one undo step.
    await layout(panel, { action: "filter" })
    assert.equal(panel.last("init")!.payload.filter, null)
    assert.equal(panel.last("init")!.payload.totalRows, 5)
    edits[edits.length - 1].undo()
    assert.deepEqual(document.activeSheet!.layout.filter, { top: 0, left: 0, right: 7 })
  })

  test("a selected range becomes the filter range, header row first", async () => {
    const { panel } = await open()
    await select(panel, 1, 0, 4, 2)
    await layout(panel, { action: "filter" })
    assert.deepEqual(panel.last("init")!.payload.filter, { top: 1, left: 0, right: 2 })
  })

  test("an existing autofilter is read back as the filter range", async () => {
    const { panel } = await open(async (p) => {
      const workbook = new ExcelJS.Workbook()
      const sheet = workbook.addWorksheet("F")
      sheet.addRow(["Title"])
      sheet.addRow(["k", "v"])
      sheet.addRow(["a", 1])
      sheet.autoFilter = "A2:B3"
      await workbook.xlsx.writeFile(p)
    })
    assert.deepEqual(panel.last("init")!.payload.filter, { top: 1, left: 0, right: 1 })
  })
})

describe("freeze", () => {
  test("freezing rows and columns saves the pane and undoes in one step", async () => {
    const { panel, document, filePath, edits } = await open()
    // The fixture freezes row 1.
    assert.equal(panel.last("init")!.payload.frozenRows, 1)

    await layout(panel, { action: "freeze", rows: 2, cols: 1 })
    let init = panel.last("init")!.payload
    assert.equal(init.frozenRows, 2)
    assert.equal(init.frozenCols, 1)
    const window = panel.last("window")!.payload
    assert.deepEqual(window.frozenRows.map((r: string[]) => r[0]), ["Name", "Widget"])
    assert.equal(window.start, 2)

    await document.save()
    const view = (await readWorkbook(filePath)).getWorksheet("Data")!.views[0] as any
    assert.equal(view.state, "frozen")
    assert.equal(view.ySplit, 2)
    assert.equal(view.xSplit, 1)

    edits[0].undo()
    assert.equal(document.activeSheet!.layout.frozenRows, 1)
    assert.equal(document.activeSheet!.layout.frozenCols, 0)
    await layout(panel, { action: "freeze", rows: 0 })
    init = panel.last("init")!.payload
    assert.equal(init.frozenRows, 0)
  })

  test("freezing up to the selected row", async () => {
    const { panel } = await open()
    await select(panel, 2, 0)
    await layout(panel, { action: "freeze", toSelection: "rows" })
    assert.equal(panel.last("init")!.payload.frozenRowCount, 3)
  })

  test("a CSV can freeze for viewing without becoming dirty", async () => {
    const { panel, document } = await open((p) => writeText(p, "a,b\n1,2\n"), ".csv")
    await layout(panel, { action: "freeze", rows: 1 })
    assert.equal(panel.last("init")!.payload.frozenRows, 1)
    assert.equal(document.hasUnsavedChanges, false)
  })
})

describe("merge", () => {
  test("merging keeps the top-left value, after confirmation, and round-trips", async () => {
    const { panel, document, filePath, edits } = await open()
    harness.warningResponses.push("Merge")
    await select(panel, 1, 0, 2, 1) // A2:B3: Widget, 10, Gadget, 0
    await layout(panel, { action: "merge", mode: "all" })

    assert.match(harness.warningMessages[0], /only keeps the top-left value/)
    assert.deepEqual(document.activeSheet!.layout.merges.find((m) => m.top === 1), {
      top: 1, left: 0, bottom: 2, right: 1,
    })
    assert.equal(document.getCell(0, 2, 0), null)
    const merges = panel.last("window")!.payload.merges
    assert.ok(merges.some((m: any) => m.top === 1 && m.bottom === 2 && m.text === "Widget"))

    await document.save()
    const sheet = (await readWorkbook(filePath)).getWorksheet("Data")!
    assert.equal(sheet.getCell("B3").master.address, "A2")
    assert.equal(sheet.getCell("A2").value, "Widget")
    assert.equal(sheet.getCell("G1").master.address, "G1", "the existing G1:H1 merge stays")
    assert.equal(sheet.getCell("H1").master.address, "G1")

    edits[0].undo()
    assert.equal(document.getCell(0, 2, 0), "Gadget")
    assert.equal(document.getCell(0, 2, 1), 0)
    assert.equal(document.activeSheet!.layout.merges.some((m) => m.top === 1), false)
  })

  test("copy puts merges on the clipboard as HTML for Sheets and Excel", async () => {
    const { panel } = await open()
    await select(panel, 0, 5, 0, 7) // F1:H1, with the G1:H1 merge
    await send(panel, "clipboard", { action: "copy" })
    const html = panel.last("clipboardWrite")!.payload.html as string
    assert.match(html, /<td colspan="2"[ >]/)
    assert.equal(html.match(/<td/g)!.length, 2, "H1 is covered, so it has no cell")
    assert.equal(panel.last("clipboardWrite")!.payload.text, harness.clipboardText)
  })

  test("declining the confirmation changes nothing", async () => {
    const { panel, document } = await open()
    await select(panel, 1, 0, 2, 0)
    await layout(panel, { action: "merge", mode: "all" })
    assert.equal(document.hasUnsavedChanges, false)
    assert.equal(document.getCell(0, 2, 0), "Gadget")
  })

  test("merge horizontally makes one merge per row; unmerge removes them", async () => {
    const { panel, document } = await open()
    await select(panel, 3, 0, 3, 2) // the blank row: no confirmation needed
    await layout(panel, { action: "merge", mode: "horizontal" })
    assert.equal(harness.warningMessages.length, 0)
    assert.ok(document.activeSheet!.layout.merges.some((m) => m.top === 3 && m.right === 2))

    await layout(panel, { action: "merge", mode: "unmerge" })
    assert.equal(document.activeSheet!.layout.merges.some((m) => m.top === 3), false)
  })

  test("a merge across the frozen boundary is refused", async () => {
    const { panel, document } = await open()
    await select(panel, 0, 2, 1, 2)
    await layout(panel, { action: "merge", mode: "all" })
    assert.match(harness.warningMessages[0], /frozen/)
    assert.equal(document.hasUnsavedChanges, false)
  })

  test("CSV cannot store merges, so merging is refused", async () => {
    const { panel, document } = await open((p) => writeText(p, "a,b\n1,2\n"), ".csv")
    await select(panel, 0, 0, 0, 1)
    await layout(panel, { action: "merge", mode: "all" })
    assert.match(harness.warningMessages[0], /CSV/)
    assert.equal(document.hasUnsavedChanges, false)
  })
})

describe("group", () => {
  test("grouping rows saves an outline; collapsing hides them from the view", async () => {
    const { panel, document, filePath, edits } = await open()
    await select(panel, 2, 0, 3, 0) // rows 3-4
    await layout(panel, { action: "group", axis: "row" })
    assert.deepEqual([...document.activeSheet!.layout.rowLevels], [[2, 1], [3, 1]])

    // The toggle sits on the row after the group.
    const outline = panel.last("window")!.payload.outline
    assert.deepEqual(outline[4].toggle, { at: 4, start: 2, end: 3, collapsed: false })

    await layout(panel, { action: "toggleGroup", axis: "row", start: 2, end: 3 })
    assert.deepEqual((await refetch(panel)).map((r) => r[0]), ["Name", "Widget", "Doohickey"])

    await document.save()
    const sheet = (await readWorkbook(filePath)).getWorksheet("Data")!
    assert.equal(sheet.getRow(3).outlineLevel, 1)
    assert.equal(sheet.getRow(4).hidden, true)
    assert.equal(sheet.getRow(5).outlineLevel, 0)

    // Undo the collapse, then the group.
    edits[1].undo()
    assert.equal(panel.last("init")!.payload.totalRows, 5)
    edits[0].undo()
    assert.equal(document.activeSheet!.layout.rowLevels.size, 0)
  })

  test("grouping columns, then collapse all hides them", async () => {
    const { panel, document } = await open()
    await select(panel, 1, 1, 1, 2)
    await layout(panel, { action: "group", axis: "col" })
    await layout(panel, { action: "groupsAll", collapse: true })
    const init = panel.last("init")!.payload
    assert.deepEqual(init.hiddenCols, [1, 2])
    assert.deepEqual(init.colToggles, [{ at: 3, start: 1, end: 2, collapsed: true }])
    await layout(panel, { action: "groupsAll", collapse: false })
    assert.deepEqual(panel.last("init")!.payload.hiddenCols, [])
    assert.equal(document.activeSheet!.layout.colLevels.get(2), 1)
  })

  test("ungrouping to level 0 also unhides", async () => {
    const { panel, document } = await open()
    await select(panel, 2, 0, 3, 0)
    await layout(panel, { action: "group", axis: "row" })
    await layout(panel, { action: "toggleGroup", axis: "row", start: 2, end: 3 })
    await select(panel, 1, 0, 2, 0) // view rows: Widget, Doohickey (rows 3-4 are collapsed between)
    await layout(panel, { action: "ungroup", axis: "row" })
    assert.equal(document.activeSheet!.layout.rowLevels.size, 0)
    assert.equal(document.activeSheet!.layout.hiddenRows.size, 0)
  })
})

describe("structural edits carry the layout", () => {
  test("a row inserted above a group moves it, and undo puts the exact layout back", async () => {
    const { panel, document, filePath, edits } = await open()
    await select(panel, 2, 0, 3, 0)
    await layout(panel, { action: "group", axis: "row" })
    await send(panel, "structural", { kind: "insertRows", at: 1, count: 1 })
    assert.deepEqual([...document.activeSheet!.layout.rowLevels], [[3, 1], [4, 1]])

    await document.save()
    assert.equal((await readWorkbook(filePath)).getWorksheet("Data")!.getRow(4).outlineLevel, 1)

    edits[1].undo()
    assert.deepEqual([...document.activeSheet!.layout.rowLevels], [[2, 1], [3, 1]])
  })

  test("deleting the rows of a merge removes it; undo restores it", async () => {
    const { panel, document, edits } = await open()
    await select(panel, 3, 0, 3, 1)
    await layout(panel, { action: "merge", mode: "all" })
    await send(panel, "structural", { kind: "deleteRows", at: 3, count: 1 })
    assert.equal(document.activeSheet!.layout.merges.some((m) => m.top === 3), false)
    edits[1].undo()
    assert.ok(document.activeSheet!.layout.merges.some((m) => m.top === 3 && m.right === 1))
  })

  test("deleting a CSV row keeps the other lines' shape", async () => {
    const { panel, document, filePath } = await open((p) => writeText(p, "a\n1,2\n3\n"), ".csv")
    await send(panel, "structural", { kind: "deleteRows", at: 1, count: 1 })
    await document.save()
    assert.equal(readText(filePath), "a\n3\n")
  })
})

describe("parser", () => {
  test("reads groups, collapsed rows and freeze from a file", async () => {
    const src = path.join(dir, "outline.xlsx")
    const workbook = new ExcelJS.Workbook()
    const sheet = workbook.addWorksheet("O")
    for (let i = 1; i <= 5; i++) sheet.addRow([`r${i}`, i])
    sheet.getRow(2).outlineLevel = 1
    sheet.getRow(3).outlineLevel = 1
    sheet.getRow(3).hidden = true
    sheet.getColumn(2).outlineLevel = 2
    sheet.views = [{ state: "frozen", xSplit: 1, ySplit: 2 }]
    await workbook.xlsx.writeFile(src)

    const layout = (await parseFile(src)).sheets[0].layout
    assert.deepEqual([...layout.rowLevels], [[1, 1], [2, 1]])
    assert.deepEqual([...layout.hiddenRows], [2])
    assert.deepEqual([...layout.colLevels], [[1, 2]])
    assert.equal(layout.frozenRows, 2)
    assert.equal(layout.frozenCols, 1)
  })
})
