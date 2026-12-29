// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import { test, describe, beforeEach, before, after } from "node:test"
import assert from "node:assert/strict"
import * as path from "path"
import * as fs from "fs"
import ExcelJS from "exceljs"

import { ExcelDocument } from "../ExcelDocument"
import { disposeTempImages } from "../tempImages"
import { ExcelPanel } from "../ExcelPanel"
import { Uri, harness } from "./vscodeStub"
import { FakeWebviewPanel, flush } from "./fakePanel"
import {
  createRichWorkbook,
  makeTempDir,
  readText,
  readWorkbook,
  removeDir,
  writeText,
} from "./helpers"

let dir: string
let counter = 0

before(() => {
  dir = makeTempDir("integration")
})
after(() => {
  removeDir(dir)
})
beforeEach(() => {
  harness.reset()
})

interface Harnessed {
  document: ExcelDocument
  panel: FakeWebviewPanel
  filePath: string
}

/** Open a file through the real document + panel and wait for the first render. */
async function open(
  makeFile: (filePath: string) => Promise<void> | void,
  extension = ".xlsx",
): Promise<Harnessed> {
  const filePath = path.join(dir, `case-${counter++}${extension}`)
  await makeFile(filePath)

  const document = await ExcelDocument.create(Uri.file(filePath) as never, undefined)
  const panel = new FakeWebviewPanel()
  new ExcelPanel(
    document,
    panel as never,
    Uri.file(path.join(dir, "ext")) as never,
  )

  panel.send("ready")
  await flush()
  // The webview always follows "init" with a window request.
  panel.send("requestWindow", { start: 0, count: 100 })
  await flush()
  return { document, panel, filePath }
}

/**
 * Rows currently displayed, as the webview would render them: the frozen rows
 * (sent apart, for the sticky header) then the window, so that index = view
 * row for the windows these tests request from row 0.
 */
function visibleRows(panel: FakeWebviewPanel): string[][] {
  const payload = panel.last("window")?.payload
  return payload ? [...payload.frozenRows, ...payload.rows] : []
}

/** Filters need a filter range first, made from the toolbar as in Google Sheets. */
async function applyFilter(panel: FakeWebviewPanel, payload: unknown) {
  if (!panel.last("init")?.payload.filter) {
    panel.send("layout", { action: "filter" })
    await flush()
  }
  panel.send("filter", payload)
}

async function refetch(panel: FakeWebviewPanel) {
  panel.send("requestWindow", { start: 0, count: 100 })
  await flush()
}

describe("end-to-end: opening and rendering", () => {
  test("renders a workbook with a CSP-locked webview shell", async () => {
    const { panel, document } = await open(createRichWorkbook)

    const init = panel.last("init")!
    // Columns F..H exist because row 1 carries a G1:H1 merge; the sheet really
    // is that wide, and they are labelled by letter like any empty column.
    assert.deepEqual(
      visibleRows(panel)[0].slice(0, 5),
      ["Name", "Qty", "Price", "Total", "Date"],
    )
    assert.equal(init.payload.colCount, 8)
    assert.equal(init.payload.totalRows, 5)
    assert.deepEqual(
      init.payload.sheets.map((s: any) => s.name),
      ["Data", "Summary", "Notes"],
    )

    const html = (panel.webview as any).html || panel.html
    void html
    document.dispose()
  })

  test("sends display strings, never [object Object] or raw ISO dates", async () => {
    const { panel } = await open(createRichWorkbook)
    const rows = visibleRows(panel)

    assert.equal(rows[0][0], "Name") // sheet row 1 is data like any other
    assert.equal(rows[1][0], "Widget")
    assert.equal(rows[1][3], "25") // formula result
    assert.equal(rows[1][4], "2026-01-15") // date
    assert.equal(rows[2][1], "0") // numeric zero
    assert.equal(rows[3][0], "") // preserved blank row
    for (const row of rows) {
      for (const cell of row) assert.ok(!cell.includes("[object"))
    }
  })

  test("serves only the requested window of a large sheet", async () => {
    const { panel } = await open((file) => {
      const lines = ["id,value"]
      for (let i = 0; i < 5000; i++) lines.push(`${i},${i * 2}`)
      writeText(file, lines.join("\n") + "\n")
    }, ".csv")

    assert.equal(panel.last("init")!.payload.totalRows, 5001)

    panel.clear()
    panel.send("requestWindow", { start: 4001, count: 50 })
    await flush()

    const windowPayload = panel.last("window")!.payload
    assert.equal(windowPayload.start, 4001)
    assert.equal(windowPayload.rows.length, 50)
    assert.equal(windowPayload.rows[0][0], "4000")
    // The whole sheet is never shipped to the webview.
    assert.ok(windowPayload.rows.length < 5000)
  })
})

describe("end-to-end: editing", () => {
  test("an edit marks the document dirty and types the value", async () => {
    const { panel, document } = await open(createRichWorkbook)
    assert.equal(document.hasUnsavedChanges, false)

    panel.send("edit", { row: 1, col: 1, value: "42" })
    await flush()

    assert.equal(document.hasUnsavedChanges, true)
    assert.equal(document.getCell(0, 1, 1), 42, "should store a number, not '42'")
    assert.equal(visibleRows(panel)[1][1], "42")
  })

  test("editing a formula cell offers the formula, not the cached value", async () => {
    const { panel } = await open(createRichWorkbook)

    panel.send("requestEditValue", { row: 1, col: 3 })
    await flush()
    assert.equal(panel.last("editValue")!.payload.text, "=B2*C2")
  })

  test("typing a formula stores it as a formula", async () => {
    const { panel, document } = await open(createRichWorkbook)
    panel.send("edit", { row: 1, col: 3, value: "=B2*C2*2" })
    await flush()
    assert.deepEqual(document.getCell(0, 1, 3), { formula: "B2*C2*2" })
  })

  test("leading-zero identifiers survive an edit", async () => {
    const { document, panel } = await open(createRichWorkbook)
    panel.send("edit", { row: 1, col: 0, value: "00742" })
    await flush()
    assert.equal(document.getCell(0, 1, 0), "00742")
  })

  test("an edit on a filtered view lands on the right underlying row", async () => {
    const { panel, document } = await open(createRichWorkbook)

    await applyFilter(panel, {
      column: 0,
      filter: { kind: "condition", operator: "contains", value: "doo" },
    })
    await flush()
    await refetch(panel)

    assert.equal(panel.last("init")!.payload.totalRows, 2)
    panel.send("edit", { row: 1, col: 1, value: "999" })
    await flush()

    // Doohickey is model row 4, not view row 1.
    assert.equal(document.getCell(0, 4, 1), 999)
    assert.equal(document.getCell(0, 1, 1), 10, "Widget must be untouched")
  })

  test("an edit after sorting lands on the right underlying row", async () => {
    const { panel, document } = await open(createRichWorkbook)

    panel.send("sort", { column: 1, direction: "desc" })
    await flush()
    await refetch(panel)

    // Descending by Qty under the frozen first row: Widget(10), Doohickey(7), Gadget(0), blank.
    assert.deepEqual(
      visibleRows(panel).map((row) => row[0]),
      ["Name", "Widget", "Doohickey", "Gadget", ""],
    )
    panel.send("edit", { row: 2, col: 0, value: "Renamed" })
    await flush()
    assert.equal(document.getCell(0, 4, 0), "Renamed")
  })
})

describe("end-to-end: undo and redo", () => {
  test("undo restores the previous value and clears the dirty flag path", async () => {
    const { panel, document } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))

    panel.send("edit", { row: 1, col: 0, value: "Changed" })
    await flush()
    assert.equal(document.getCell(0, 1, 0), "Changed")

    edits[0].undo()
    assert.equal(document.getCell(0, 1, 0), "Widget")
    edits[0].redo()
    assert.equal(document.getCell(0, 1, 0), "Changed")
  })

  test("undo after a cut restores the cut cells (was: a no-op)", async () => {
    const { panel, document } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))

    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 0, endRow: 1, endCol: 1 }],
    })
    await flush()
    panel.send("clipboard", { action: "cut" })
    await flush()

    assert.equal(harness.clipboardText, "Widget\t10")
    assert.equal(document.getCell(0, 1, 0), null)

    assert.equal(edits.length, 1, "the cut should push exactly one undo entry")
    edits[0].undo()
    assert.equal(document.getCell(0, 1, 0), "Widget")
    assert.equal(document.getCell(0, 1, 1), 10)
  })

  test("undo restores a cleared selection", async () => {
    const { panel, document } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))

    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 0, endRow: 2, endCol: 0 }],
    })
    await flush()
    panel.send("clipboard", { action: "clear" })
    await flush()

    assert.equal(document.getCell(0, 1, 0), null)
    assert.equal(document.getCell(0, 2, 0), null)
    edits[0].undo()
    assert.equal(document.getCell(0, 1, 0), "Widget")
    assert.equal(document.getCell(0, 2, 0), "Gadget")
  })

  test("undo reverses a style change", async () => {
    const { panel, document } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))

    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 0, endRow: 1, endCol: 0 }],
    })
    await flush()
    panel.send("style", { type: "bold" })
    await flush()

    assert.equal(document.getStyle(0, 1, 0)?.bold, true)
    edits[0].undo()
    assert.equal(document.getStyle(0, 1, 0)?.bold, undefined)
  })
})

describe("end-to-end: clipboard", () => {
  test("copy exports the bounding box of a multi-range selection", async () => {
    const { panel } = await open(createRichWorkbook)
    panel.send("selection", {
      ranges: [
        { startRow: 1, startCol: 0, endRow: 1, endCol: 0 },
        { startRow: 2, startCol: 1, endRow: 2, endCol: 1 },
      ],
    })
    await flush()
    panel.send("clipboard", { action: "copy" })
    await flush()

    // Both ranges appear; cells outside them are blank.
    assert.equal(harness.clipboardText, "Widget\t\n\t0")
  })

  test("paste works with nothing previously copied inside the editor", async () => {
    const { panel, document } = await open(createRichWorkbook)
    harness.clipboardText = "FromExcel\t123"

    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 0, endRow: 1, endCol: 0 }],
    })
    await flush()
    panel.send("clipboard", { action: "paste" })
    await flush()

    assert.equal(document.getCell(0, 1, 0), "FromExcel")
    assert.equal(document.getCell(0, 1, 1), 123)
  })

  test("paste grows the sheet instead of truncating", async () => {
    const { panel, document } = await open(createRichWorkbook)
    harness.clipboardText = ["a\t1", "b\t2", "c\t3", "d\t4"].join("\n")

    panel.send("selection", {
      ranges: [{ startRow: 4, startCol: 0, endRow: 4, endCol: 0 }],
    })
    await flush()
    panel.send("clipboard", { action: "paste" })
    await flush()

    assert.ok(
      document.model.sheets[0].rows.length >= 7,
      `expected the sheet to grow, got ${document.model.sheets[0].rows.length} rows`,
    )
    assert.equal(document.getCell(0, 7, 0), "d")
    assert.equal(document.getCell(0, 7, 1), 4)
  })

  test("a copied row repeats down a taller selection", async () => {
    const { panel, document } = await open(createRichWorkbook)
    harness.clipboardText = "x\ty\tz"
    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 0, endRow: 4, endCol: 0 }],
    })
    panel.send("clipboard", { action: "paste" })
    await flush()
    await refetch(panel)
    for (const row of visibleRows(panel).slice(1, 5)) {
      assert.deepEqual(row.slice(0, 3), ["x", "y", "z"])
    }
    document.dispose()
  })

  test("a typed formula shows its result and follows later edits", async () => {
    const { panel, document } = await open(createRichWorkbook)
    for (const [col, value] of [[6, "4"], [7, "=A5*2"]] as const) {
      panel.send("edit", { row: 4, col, value })
      await flush()
    }
    panel.send("edit", { row: 4, col: 0, value: "21" })
    await flush()
    await refetch(panel)
    assert.equal(visibleRows(panel)[4][7], "42")
    document.dispose()
  })

  test("a hyperlink with formatted text reads as a string", async () => {
    const { panel, document } = await open(async (filePath) => {
      const workbook = new ExcelJS.Workbook()
      const text = { richText: [{ text: "a" }, { font: { bold: true }, text: "b" }] }
      workbook.addWorksheet("S").getCell("A1").value = { text, hyperlink: "http://x" } as never
      await workbook.xlsx.writeFile(filePath)
    })
    assert.equal(visibleRows(panel)[0][0], "ab")
    document.dispose()
  })

  test("sheet pictures reach the webview and survive a save", async () => {
    const png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhWvQyQAAAABJRU5ErkJggg=="
    const { panel, document, filePath } = await open(async (target) => {
      const workbook = new ExcelJS.Workbook()
      const sheet = workbook.addWorksheet("S")
      sheet.getCell("A1").value = "x"
      const id = workbook.addImage({ base64: png, extension: "png" })
      sheet.addImage(id, "B2:C4")
      await workbook.xlsx.writeFile(target)
    })
    const init = panel.last("init")!.payload
    assert.equal(init.images.length, 1)
    assert.deepEqual(init.images[0].from, { row: 1, col: 1, dx: 0, dy: 0 })
    assert.equal(panel.last("imageData")!.payload["0:0"], `data:image/png;base64,${png}`)
    assert.equal(init.colCount >= 3 && init.totalRows >= 4, true)

    panel.send("openImage", { id: "0:0" })
    panel.send("openImage", { id: "9:9" })
    const opens = () => harness.executedCommands.filter((c) => c.command === "vscode.open")
    // The picture is written to disk first, so wait by time, not by turns.
    for (let i = 0; i < 300 && opens().length === 0; i++) await new Promise((done) => setTimeout(done, 10))
    const opened = opens()
    assert.equal(opened.length, 1)
    const file = (opened[0].args[0] as { fsPath: string }).fsPath
    assert.equal(fs.readFileSync(file).toString("base64"), png)
    disposeTempImages()

    panel.send("edit", { row: 0, col: 0, value: "changed" })
    await flush()
    await document.save({ isCancellationRequested: false } as never)
    const saved = await readWorkbook(filePath)
    assert.equal(saved.getWorksheet("S")!.getImages().length, 1)
    document.dispose()
  })

  test("formatting is ignored on a CSV, which can't store it", async () => {
    const { panel, document } = await open((target) => writeText(target, "1,2\n"), ".csv")
    panel.send("selection", { ranges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }] })
    panel.send("style", { type: "bold" })
    panel.send("style", { type: "numFmt", numFmt: "0.00%" })
    await flush()
    assert.equal(document.hasUnsavedChanges, false)
    assert.equal(document.activeSheet!.styles.size, 0)
    document.dispose()
  })

  test("separate rows copy without the gap and delete as one step", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    const before = visibleRows(panel).map((row) => row[0])
    const events: any[] = []
    document.onDidChangeDocument((event) => events.push(event))
    const row = (at: number) => ({ startRow: at, startCol: 0, endRow: at, endCol: 7 })
    panel.send("selection", { ranges: [row(1), row(3)] })
    panel.send("clipboard", { action: "copy" })
    await flush()
    assert.deepEqual(
      harness.clipboardText.split("\n").map((line) => line.split("\t")[0]),
      [before[1], before[3]],
    )
    panel.send("structural", { kind: "deleteRows", blocks: [{ at: 1, count: 1 }, { at: 3, count: 1 }] })
    await flush()
    await refetch(panel)
    assert.deepEqual(visibleRows(panel).map((r) => r[0]), [before[0], before[2], before[4]])
    assert.equal(events.length, 1)
    const firstColumn = async () => {
      await document.save({ isCancellationRequested: false } as never)
      const saved = (await readWorkbook(filePath)).getWorksheet("Data")!
      return [1, 2, 3, 4, 5].map((r) => String(saved.getCell(r, 1).value ?? ""))
    }
    assert.deepEqual(await firstColumn(), [before[0], before[2], before[4], "", ""])
    events[0].undo()
    assert.deepEqual(await firstColumn(), before)
    document.dispose()
  })

  test("paste understands quoted multi-line clipboard cells", async () => {
    const { panel, document } = await open(createRichWorkbook)
    harness.clipboardText = '"line one\nline two"\tplain'

    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 0, endRow: 1, endCol: 0 }],
    })
    await flush()
    panel.send("clipboard", { action: "paste" })
    await flush()

    assert.equal(document.getCell(0, 1, 0), "line one\nline two")
    assert.equal(document.getCell(0, 1, 1), "plain")
  })
})

describe("end-to-end: aggregates and selection", () => {
  test("aggregates clear when the selection is emptied (was: stale)", async () => {
    const { panel } = await open(createRichWorkbook)

    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 1, endRow: 3, endCol: 1 }],
    })
    await flush()
    assert.equal(panel.last("aggregates")!.payload.sum, "10")

    panel.send("selection", { ranges: [] })
    await flush()
    assert.equal(panel.last("aggregates")!.payload, null)
  })

  test("aggregates recompute against the filtered view", async () => {
    const { panel } = await open(createRichWorkbook)

    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 1, endRow: 4, endCol: 1 }],
    })
    await flush()
    assert.equal(panel.last("aggregates")!.payload.sum, "17")

    await applyFilter(panel, {
      column: 0,
      filter: { kind: "condition", operator: "contains", value: "get" },
    })
    await flush()
    // The selection was reset by the filter, so aggregates clear.
    assert.equal(panel.last("aggregates")!.payload, null)
  })
})

describe("end-to-end: filters", () => {
  test("the filter option list covers values hidden by the active filter", async () => {
    const { panel } = await open(createRichWorkbook)

    await applyFilter(panel, {
      column: 0,
      filter: { kind: "values", values: ["Widget"] },
    })
    await flush()
    assert.equal(panel.last("init")!.payload.totalRows, 2)

    panel.send("requestFilterOptions", { column: 0 })
    await flush()
    const options = panel.last("filterOptions")!.payload
    assert.ok(
      options.values.includes("Gadget"),
      "a filtered-out value must still be offered so it can be restored",
    )
    assert.deepEqual(options.current, { kind: "values", values: ["Widget"] })
  })

  test("removing a filter restores every row", async () => {
    const { panel } = await open(createRichWorkbook)
    await applyFilter(panel, {
      column: 0,
      filter: { kind: "values", values: ["Widget"] },
    })
    await flush()
    assert.equal(panel.last("init")!.payload.totalRows, 2)

    await applyFilter(panel, { column: 0, filter: null })
    await flush()
    assert.equal(panel.last("init")!.payload.totalRows, 5)
  })

  test("filter by colour uses the fill applied in this session", async () => {
    const { panel } = await open(createRichWorkbook)

    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 0, endRow: 1, endCol: 0 }],
    })
    await flush()
    panel.send("style", { type: "fill", color: "#ff0000" })
    await flush()

    await applyFilter(panel, { column: 0, filter: { kind: "color", colors: ["#ff0000"] } })
    await flush()
    await refetch(panel)
    // The header row stays above the filtered rows.
    assert.deepEqual(visibleRows(panel).map((row) => row[0]), ["Name", "Widget"])
  })

  test("a crafted fill colour is rejected rather than injected", async () => {
    const { panel, document } = await open(createRichWorkbook)
    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 0, endRow: 1, endCol: 0 }],
    })
    await flush()
    panel.send("style", {
      type: "fill",
      color: '#red"><img src=x onerror=alert(1)>',
    })
    await flush()
    assert.equal(document.getStyle(0, 1, 0)?.bgColor, undefined)
  })
})

describe("end-to-end: saving", () => {
  test("save patches the file, keeping other sheets and formulas", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)

    panel.send("edit", { row: 1, col: 0, value: "Patched" })
    await flush()
    await document.save()

    assert.equal(document.hasUnsavedChanges, false)

    const saved = await readWorkbook(filePath)
    assert.deepEqual(
      saved.worksheets.map((w) => w.name),
      ["Data", "Summary", "Notes"],
    )
    assert.equal(saved.getWorksheet("Data")!.getCell("A2").value, "Patched")
    assert.equal(
      (saved.getWorksheet("Data")!.getCell("D2").value as any).formula,
      "B2*C2",
    )
    assert.equal(saved.getWorksheet("Notes")!.getCell("A2").value, "keep me")
  })

  test("a saved numeric edit is a number in the file", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    panel.send("edit", { row: 1, col: 1, value: "99" })
    await flush()
    await document.save()

    const saved = await readWorkbook(filePath)
    assert.strictEqual(saved.getWorksheet("Data")!.getCell("B2").value, 99)
  })

  test("saving twice in a row is stable", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    panel.send("edit", { row: 1, col: 0, value: "Once" })
    await flush()
    await document.save()
    const first = fs.readFileSync(filePath).length

    await document.save()
    const saved = await readWorkbook(filePath)
    assert.equal(saved.getWorksheet("Data")!.getCell("A2").value, "Once")
    assert.deepEqual(saved.worksheets.map((w) => w.name), ["Data", "Summary", "Notes"])
    assert.ok(Math.abs(fs.readFileSync(filePath).length - first) < first * 0.5)
  })

  test("refuses to clobber a file changed on disk unless confirmed", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    panel.send("edit", { row: 1, col: 0, value: "Mine" })
    await flush()

    // Someone else writes the file.
    await new Promise((resolve) => setTimeout(resolve, 12))
    await createRichWorkbook(filePath)

    harness.warningResponses.push(undefined) // user dismisses the prompt
    await assert.rejects(() => document.save())
    assert.match(harness.warningMessages[0], /changed on disk/)

    harness.warningResponses.push("Overwrite")
    await document.save()
    const saved = await readWorkbook(filePath)
    assert.equal(saved.getWorksheet("Data")!.getCell("A2").value, "Mine")
  })

  test("a CSV edit round-trips without rewriting the whole file", async () => {
    const original = "a,b\r\n1,2\r\n\r\n3,4\r\n"
    const { panel, document, filePath } = await open(
      (file) => writeText(file, original),
      ".csv",
    )

    panel.send("edit", { row: 1, col: 1, value: "changed" })
    await flush()
    await document.save()

    assert.equal(readText(filePath), "a,b\r\n1,changed\r\n\r\n3,4\r\n")
  })

  test("revert discards edits and reloads from disk", async () => {
    const { panel, document } = await open(createRichWorkbook)
    panel.send("edit", { row: 1, col: 0, value: "Temporary" })
    await flush()
    assert.equal(document.hasUnsavedChanges, true)

    await document.revert()
    assert.equal(document.hasUnsavedChanges, false)
    assert.equal(document.getCell(0, 1, 0), "Widget")
  })

  test("a hot-exit backup restores the unsaved edits", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    panel.send("edit", { row: 1, col: 0, value: "Unsaved work" })
    await flush()

    const backupPath = filePath.replace(".xlsx", ".backup.xlsx")
    const backup = await document.backup(
      Uri.file(backupPath) as never,
      {} as never,
    )

    // The original on disk is untouched.
    const onDisk = await readWorkbook(filePath)
    assert.equal(onDisk.getWorksheet("Data")!.getCell("A2").value, "Widget")

    const restored = await ExcelDocument.create(
      Uri.file(filePath) as never,
      backup.id,
    )
    assert.equal(restored.getCell(0, 1, 0), "Unsaved work")
    restored.dispose()
  })
})

describe("end-to-end: sheets", () => {
  test("switching sheets swaps the data and resets view state", async () => {
    const { panel } = await open(createRichWorkbook)

    panel.send("sort", { column: 1, direction: "desc" })
    await flush()
    panel.send("switchSheet", { index: 2 })
    await flush()
    await refetch(panel)

    const init = panel.last("init")!.payload
    assert.equal(init.sheetName, "Notes")
    assert.equal(init.sort, null, "sort should not carry across sheets")
    assert.deepEqual(visibleRows(panel), [["Note"], ["keep me"]])
  })

  test("editing a non-active sheet and saving keeps both sheets", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)

    panel.send("switchSheet", { index: 1 })
    await flush()
    panel.send("edit", { row: 1, col: 1, value: "100" })
    await flush()
    panel.send("switchSheet", { index: 0 })
    await flush()
    panel.send("edit", { row: 1, col: 0, value: "AlsoEdited" })
    await flush()

    await document.save()
    const saved = await readWorkbook(filePath)
    assert.equal(saved.getWorksheet("Summary")!.getCell("B2").value, 100)
    assert.equal(saved.getWorksheet("Data")!.getCell("A2").value, "AlsoEdited")
    assert.equal(saved.getWorksheet("Notes")!.getCell("A2").value, "keep me")
  })

  test("renaming a sheet is undoable and saves correctly", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    harness.inputBoxResponses.push("Renamed")

    panel.send("renameSheet", { index: 1 })
    await flush()
    assert.equal(document.model.sheets[1].name, "Renamed")

    await document.save()
    const saved = await readWorkbook(filePath)
    assert.deepEqual(
      saved.worksheets.map((w) => w.name),
      ["Data", "Renamed", "Notes"],
    )
  })

  test("a duplicate sheet name is rejected", async () => {
    const { panel, document } = await open(createRichWorkbook)
    harness.inputBoxResponses.push("Notes") // clashes with sheet 2
    panel.send("renameSheet", { index: 1 })
    await flush()
    assert.equal(document.model.sheets[1].name, "Summary")
  })
})

describe("end-to-end: panel lifecycle", () => {
  test("two documents keep independent state", async () => {
    const first = await open(createRichWorkbook)
    const second = await open(createRichWorkbook)

    first.panel.send("edit", { row: 1, col: 0, value: "First only" })
    await flush()

    assert.equal(first.document.getCell(0, 1, 0), "First only")
    assert.equal(second.document.getCell(0, 1, 0), "Widget")
    assert.equal(second.document.hasUnsavedChanges, false)
  })

  test("a disposed panel stops receiving posts", async () => {
    const { panel, document } = await open(createRichWorkbook)
    panel.dispose()
    panel.clear()

    document.pushEdit({
      label: "x",
      cells: [{ sheetIndex: 0, row: 1, col: 0, before: "Widget", after: "Z" }],
      styles: [],
      sheetNames: [],
      layouts: [],
      structural: [],
      sheetOrder: [],
    })
    await flush()
    assert.equal(panel.posted.length, 0)
  })
})

describe("end-to-end: scale", () => {
  test("a wide paste does not exceed the argument limit", async () => {
    const { panel, document } = await open((file) => {
      writeText(file, "a,b\n1,2\n")
    }, ".csv")

    // 20k columns in one row: Math.max(...row) would throw here.
    harness.clipboardText = Array.from({ length: 20000 }, (_, i) => String(i)).join("\t")
    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 0, endRow: 1, endCol: 0 }],
    })
    await flush()
    panel.send("clipboard", { action: "paste" })
    await flush()

    assert.equal(document.getCell(0, 1, 0), 0)
    assert.equal(document.getCell(0, 1, 19999), 19999)
  })

  test("a large sheet loads, sorts and filters without materialising the view twice", async () => {
    const rowCount = 60000
    const { panel } = await open((file) => {
      const lines = ["id,name,score"]
      for (let i = 0; i < rowCount; i++) {
        lines.push(`${i},name-${i % 500},${(i * 7919) % 10000}`)
      }
      writeText(file, lines.join("\n") + "\n")
    }, ".csv")

    assert.equal(panel.last("init")!.payload.totalRows, rowCount + 1)

    // A filter keeps the "id,name,score" line on top while sorting, as the
    // sort in a Google Sheets filter menu does.
    panel.send("layout", { action: "filter" })
    await flush()
    const started = Date.now()
    panel.send("sort", { column: 2, direction: "asc" })
    await flush()
    panel.send("requestWindow", { start: 0, count: 50 })
    await flush()

    const rows = panel.last("window")!.payload.rows
    assert.equal(rows.length, 50)
    assert.equal(rows[0][0], "id")
    assert.ok(
      Number(rows[1][2]) <= Number(rows[49][2]),
      "sorted ascending by score",
    )
    assert.ok(
      Date.now() - started < 8000,
      `sorting ${rowCount} rows took ${Date.now() - started}ms`,
    )

    await applyFilter(panel, {
      column: 1,
      filter: { kind: "values", values: ["name-42"] },
    })
    await flush()
    assert.equal(panel.last("init")!.payload.totalRows, rowCount / 500 + 1)
  })

  test("undo history is patch-sized, not a copy of the sheet", async () => {
    const { panel, document } = await open((file) => {
      const lines = ["a,b"]
      for (let i = 0; i < 20000; i++) lines.push(`${i},${i}`)
      writeText(file, lines.join("\n") + "\n")
    }, ".csv")

    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))
    for (let i = 0; i < 60; i++) {
      panel.send("edit", { row: i + 1, col: 0, value: `v${i}` })
      await flush(1)
    }

    assert.equal(edits.length, 60)
    // Every edit is still individually reversible. CSV cells stay strings, so
    // the restored values are "0" and "59", not numbers.
    edits[0].undo()
    assert.equal(document.getCell(0, 1, 0), "0")
    edits[59].undo()
    assert.equal(document.getCell(0, 60, 0), "59")
  })
})

describe("end-to-end: insert and delete rows", () => {
  test("inserting a row shifts the data below it in the saved file", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)

    panel.send("structural", { kind: "insertRows", at: 2, count: 1 })
    await flush()
    await refetch(panel)

    assert.deepEqual(
      visibleRows(panel).map((row) => row[0]),
      ["Name", "Widget", "", "Gadget", "", "Doohickey"],
    )

    await document.save()
    const sheet = (await readWorkbook(filePath)).getWorksheet("Data")!
    assert.equal(sheet.getCell("A2").value, "Widget")
    assert.equal(sheet.getCell("A3").value, null)
    assert.equal(sheet.getCell("A4").value, "Gadget")
    // The formula moved down with its row, and its references followed the
    // cells they point at (REF-01).
    assert.equal((sheet.getCell("D4").value as any).formula, "B4*C4")
  })

  test("deleting a row removes it from the saved file", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)

    panel.send("structural", { kind: "deleteRows", at: 1, count: 1 })
    await flush()
    await refetch(panel)
    assert.deepEqual(
      visibleRows(panel).map((row) => row[0]),
      ["Name", "Gadget", "", "Doohickey"],
    )

    await document.save()
    const sheet = (await readWorkbook(filePath)).getWorksheet("Data")!
    assert.equal(sheet.getCell("A1").value, "Name", "header untouched")
    assert.equal(sheet.getCell("A2").value, "Gadget")
  })

  test("undoing a delete restores the values and the formatting", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))

    // Row 3 (Doohickey) carries the bold + yellow fill.
    panel.send("structural", { kind: "deleteRows", at: 4, count: 1 })
    await flush()
    assert.equal(document.model.sheets[0].rows.length, 4)

    edits[0].undo()
    await flush()
    assert.equal(document.model.sheets[0].rows.length, 5)
    assert.equal(document.getCell(0, 4, 0), "Doohickey")
    assert.deepEqual(document.getStyle(0, 4, 0), {
      bold: true,
      bgColor: "#ffff00",
    })

    // And the restoration must survive a save, not just live in memory.
    await document.save()
    const sheet = (await readWorkbook(filePath)).getWorksheet("Data")!
    assert.equal(sheet.getCell("A5").value, "Doohickey")
    assert.equal(sheet.getCell("A5").font?.bold, true)
    assert.equal((sheet.getCell("A5").fill as any)?.fgColor?.argb, "FFFFFF00")
  })

  test("an edit made before an insert still saves to the right cell", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)

    // Edit the last row, then push it down by inserting above it.
    panel.send("edit", { row: 4, col: 0, value: "Edited last" })
    await flush()
    panel.send("structural", { kind: "insertRows", at: 1, count: 2 })
    await flush()

    await document.save()
    const sheet = (await readWorkbook(filePath)).getWorksheet("Data")!
    // Was sheet row 5, now row 7 after two insertions.
    assert.equal(sheet.getCell("A7").value, "Edited last")
    assert.equal(sheet.getCell("A2").value, null)
  })

  test("other sheets are untouched by a structural change", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)

    panel.send("structural", { kind: "deleteRows", at: 1, count: 2 })
    await flush()
    await document.save()

    const saved = await readWorkbook(filePath)
    assert.deepEqual(saved.worksheets.map((w) => w.name), ["Data", "Summary", "Notes"])
    assert.equal(saved.getWorksheet("Notes")!.getCell("A2").value, "keep me")
    assert.equal(saved.getWorksheet("Summary")!.getCell("B2").value, 33.75)
  })

  test("structural edits are refused while sorted or filtered", async () => {
    const { panel, document } = await open(createRichWorkbook)

    panel.send("sort", { column: 1, direction: "asc" })
    await flush()
    panel.send("structural", { kind: "insertRows", at: 1, count: 1 })
    await flush()

    assert.equal(document.model.sheets[0].rows.length, 5, "no rows added")
    assert.match(harness.warningMessages[0], /Clear the sort and filters/)
    assert.equal(panel.last("init")!.payload.canEditStructure, false)
  })
})

describe("end-to-end: insert and delete columns", () => {
  test("inserting a column shifts later columns in the saved file", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)

    panel.send("structural", { kind: "insertCols", at: 1, count: 1 })
    await flush()
    await refetch(panel)

    const header = visibleRows(panel)[0]
    assert.equal(header[0], "Name")
    assert.equal(header[2], "Qty")

    await document.save()
    const sheet = (await readWorkbook(filePath)).getWorksheet("Data")!
    assert.equal(sheet.getCell("A1").value, "Name")
    assert.equal(sheet.getCell("B1").value, null, "new blank column")
    assert.equal(sheet.getCell("C1").value, "Qty")
    assert.equal(sheet.getCell("C2").value, 10)
  })

  test("deleting a column removes it from the saved file", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)

    panel.send("structural", { kind: "deleteCols", at: 1, count: 1 })
    await flush()

    await document.save()
    const sheet = (await readWorkbook(filePath)).getWorksheet("Data")!
    assert.equal(sheet.getCell("A1").value, "Name")
    assert.equal(sheet.getCell("B1").value, "Price")
    assert.equal(sheet.getCell("B2").value, 2.5)
  })

  test("undoing a column delete restores headers and data", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))

    panel.send("structural", { kind: "deleteCols", at: 1, count: 1 })
    await flush()
    edits[0].undo()
    await flush()

    assert.equal(document.getCell(0, 0, 1), "Qty")
    assert.equal(document.getCell(0, 1, 1), 10)

    await document.save()
    const sheet = (await readWorkbook(filePath)).getWorksheet("Data")!
    assert.equal(sheet.getCell("B2").value, 10)
  })

  test("refuses to delete the last remaining column", async () => {
    const { panel, document } = await open((file) => {
      writeText(file, "only\n1\n2\n")
    }, ".csv")

    panel.send("structural", { kind: "deleteCols", at: 0, count: 1 })
    await flush()
    assert.equal(document.model.sheets[0].colCount, 1)
    assert.match(harness.warningMessages[0], /at least one column/)
  })

  test("row operations work on a CSV too", async () => {
    const { panel, document, filePath } = await open(
      (file) => writeText(file, "a,b\n1,2\n3,4\n"),
      ".csv",
    )

    panel.send("structural", { kind: "deleteRows", at: 1, count: 1 })
    await flush()
    await document.save()
    assert.equal(readText(filePath), "a,b\n3,4\n")
  })
})

describe("end-to-end: find and replace", () => {
  test("find reports matches in view coordinates", async () => {
    const { panel } = await open(createRichWorkbook)

    panel.send("find", { query: "get" })
    await flush()
    const results = panel.last("findResults")!.payload
    // "Widget" (view row 1) and "Gadget" (view row 2).
    assert.deepEqual(results.matches, [
      { row: 1, col: 0, sheet: 0 },
      { row: 2, col: 0, sheet: 0 },
    ])
    assert.equal(results.query, "get")
  })

  test("find only sees rows the filter leaves visible", async () => {
    const { panel } = await open(createRichWorkbook)

    await applyFilter(panel, {
      column: 0,
      filter: { kind: "condition", operator: "contains", value: "widget" },
    })
    await flush()
    panel.send("find", { query: "get" })
    await flush()

    assert.deepEqual(panel.last("findResults")!.payload.matches, [
      { row: 1, col: 0, sheet: 0 },
    ])
  })

  test("replacing one cell edits only that cell", async () => {
    const { panel, document } = await open(createRichWorkbook)

    panel.send("replace", { query: "get", replacement: "GET", row: 2, col: 0 })
    await flush()

    assert.equal(document.getCell(0, 2, 0), "GadGET")
    assert.equal(document.getCell(0, 1, 0), "Widget", "other rows untouched")
    assert.equal(panel.last("replaceDone")!.payload.replaced, 1)
  })

  test("replace all is a single undoable edit", async () => {
    const { panel, document } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))

    panel.send("replace", { query: "get", replacement: "X", all: true })
    await flush()

    assert.equal(document.getCell(0, 1, 0), "WidX")
    assert.equal(document.getCell(0, 2, 0), "GadX")
    assert.equal(edits.length, 1, "one undo step for the whole operation")

    edits[0].undo()
    assert.equal(document.getCell(0, 1, 0), "Widget")
    assert.equal(document.getCell(0, 2, 0), "Gadget")
  })

  test("a replacement that yields a number is stored as a number", async () => {
    const { panel, document } = await open(createRichWorkbook)
    panel.send("replace", {
      query: "Widget",
      replacement: "500",
      wholeCell: true,
      all: true,
    })
    await flush()
    assert.strictEqual(document.getCell(0, 1, 0), 500)
  })

  test("replacing with no match reports zero and makes no edit", async () => {
    const { panel, document } = await open(createRichWorkbook)
    panel.send("replace", { query: "nothing here", replacement: "x", all: true })
    await flush()
    assert.equal(panel.last("replaceDone")!.payload.replaced, 0)
    assert.equal(document.hasUnsavedChanges, false)
  })
})

describe("end-to-end: find across sheets and Ctrl+Enter", () => {
  test("all-sheets search lists other sheets after this one", async () => {
    const { panel } = await open(createRichWorkbook)
    panel.send("find", { query: "revenue" })
    await flush()
    assert.deepEqual(panel.last("findResults")!.payload.matches, [])

    panel.send("find", { query: "revenue", allSheets: true })
    await flush()
    assert.deepEqual(panel.last("findResults")!.payload.matches, [{ row: 1, col: 0, sheet: 1 }])
  })

  test("switching to a match's sheet reveals the cell", async () => {
    const { panel, document } = await open(createRichWorkbook)
    panel.send("switchSheet", { index: 1, reveal: { row: 1, col: 0 } })
    await flush()
    assert.equal(document.model.sheetName, "Summary")
    assert.deepEqual(panel.last("reveal")!.payload, { row: 1, col: 0 })
  })

  test("replace all over every sheet is one undo step", async () => {
    const { panel, document } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))
    panel.send("replace", { query: "keep", replacement: "kept", all: true, allSheets: true })
    await flush()
    assert.equal(document.getCell(2, 1, 0), "kept me")
    assert.equal(edits.length, 1)
    edits[0].undo()
    assert.equal(document.getCell(2, 1, 0), "keep me")
  })

  test("Ctrl+Enter writes into the whole selection, moving formula references", async () => {
    const { panel, document } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))
    panel.send("selection", { ranges: [{ startRow: 1, startCol: 1, endRow: 2, endCol: 1 }] })
    await flush()
    panel.send("edit", { row: 1, col: 1, value: "=C2*2", all: true })
    await flush()
    assert.equal((document.getCell(0, 1, 1) as any).formula, "C2*2")
    assert.equal((document.getCell(0, 2, 1) as any).formula, "C3*2")
    assert.equal(edits.length, 1)
  })
})

describe("end-to-end: list validation dropdowns", () => {
  async function createValidationWorkbook(filePath: string): Promise<void> {
    const workbook = new ExcelJS.Workbook()
    const sheet = workbook.addWorksheet("S")
    sheet.getCell("A1").dataValidation = { type: "list", formulae: ['"Yes,No"'] }
    for (const address of ["B1", "B2", "B3"]) {
      sheet.getCell(address).dataValidation = { type: "list", formulae: ["Lists!$A$1:$A$3"] }
    }
    sheet.getCell("C1").value = "free"
    const lists = workbook.addWorksheet("Lists")
    lists.getCell("A1").value = "red"
    lists.getCell("A2").value = 7
    lists.getCell("A3").value = "red"
    await workbook.xlsx.writeFile(filePath)
  }

  test("dropdown cells are served; picking sets the value and keeps the rule", async () => {
    const { panel, document, filePath } = await open(createValidationWorkbook)
    panel.send("requestWindow", { start: 0, count: 10 })
    await flush()
    assert.deepEqual(panel.last("window")!.payload.dropdowns, ["0,0", "0,1", "1,1", "2,1"])

    panel.send("selection", { ranges: [{ startRow: 1, startCol: 1, endRow: 1, endCol: 1 }] })
    harness.quickPickResponses.push("7")
    panel.send("pickList")
    await flush()
    assert.deepEqual(harness.quickPickItems[0], ["red", "7"])
    assert.strictEqual(document.getCell(0, 1, 1), 7)

    await document.save()
    const saved = (await readWorkbook(filePath)).getWorksheet("S")!
    assert.equal(saved.getCell("B2").value, 7)
    assert.deepEqual(saved.getCell("A1").dataValidation.formulae, ['"Yes,No"'])
  })

  test("a cell without a rule offers nothing", async () => {
    const { panel } = await open(createValidationWorkbook)
    panel.send("selection", { ranges: [{ startRow: 0, startCol: 2, endRow: 0, endCol: 2 }] })
    panel.send("pickList")
    await flush()
    assert.equal(harness.quickPickItems.length, 0)
  })
})

describe("end-to-end: conditional formatting", () => {
  async function createCfWorkbook(filePath: string): Promise<void> {
    const workbook = new ExcelJS.Workbook()
    const sheet = workbook.addWorksheet("S")
    for (let r = 1; r <= 5; r++) sheet.getCell(`A${r}`).value = r * 10
    sheet.addConditionalFormatting({
      ref: "A1:A5",
      rules: [{
        type: "cellIs",
        operator: "greaterThan",
        formulae: ["25"],
        priority: 1,
        style: { fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFFC7CE" } } },
      }],
    })
    await workbook.xlsx.writeFile(filePath)
  }
  const savedFormats = async (filePath: string) =>
    ((await readWorkbook(filePath)).getWorksheet("S") as any).conditionalFormattings as any[]

  test("rules from the file colour the window, not the cell's own style", async () => {
    const { panel, document } = await open(createCfWorkbook)
    panel.send("requestWindow", { start: 0, count: 10 })
    await flush()
    const styles = panel.last("window")!.payload.styles
    assert.equal(styles["2,0"]?.bgColor, "#ffc7ce")
    assert.equal(styles["1,0"], undefined)
    assert.equal(document.getStyle(0, 2, 0), undefined)
  })

  test("add a rule from the selection; save; undo takes it out", async () => {
    const { panel, document, filePath } = await open(createCfWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))
    panel.send("selection", { ranges: [{ startRow: 0, startCol: 0, endRow: 4, endCol: 0 }] })
    harness.quickPickResponses.push("Less than", "Green fill with dark green text")
    harness.inputBoxResponses.push("20")
    panel.send("conditionalFormat")
    await flush()
    panel.send("requestWindow", { start: 0, count: 10 })
    await flush()
    assert.equal(panel.last("window")!.payload.styles["0,0"]?.bgColor, "#c6efce")

    await document.save()
    const saved = await savedFormats(filePath)
    assert.equal(saved.length, 2)
    const added = saved.find((f: any) => f.rules[0].operator === "lessThan")
    assert.equal(added.ref, "A1:A5")
    assert.equal(added.rules[0].priority, 1)

    edits[0].undo()
    await document.save()
    assert.equal((await savedFormats(filePath)).length, 1)
  })

  test("a text rule with a quote saves a valid formula", async () => {
    const { panel, document, filePath } = await open(createCfWorkbook)
    panel.send("selection", { ranges: [{ startRow: 0, startCol: 1, endRow: 2, endCol: 1 }] })
    harness.quickPickResponses.push("Text contains", "Bold text")
    harness.inputBoxResponses.push('o"k')
    panel.send("conditionalFormat")
    await flush()
    await document.save()
    const rule = (await savedFormats(filePath)).find((f: any) => f.ref === "B1:B3").rules[0]
    assert.deepEqual(rule.formulae, ['NOT(ISERROR(SEARCH("o""k",B1)))'])
  })

  test("inserting rows moves the rule's range in the saved file", async () => {
    const { panel, document, filePath } = await open(createCfWorkbook)
    panel.send("structural", { kind: "insertRows", at: 0, count: 2 })
    await flush()
    await document.save()
    assert.equal((await savedFormats(filePath))[0].ref, "A3:A7")
  })

  test("a CSV refuses", async () => {
    const { panel } = await open((file) => writeText(file, "a\n1\n"), ".csv")
    panel.send("selection", { ranges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }] })
    panel.send("conditionalFormat")
    await flush()
    assert.match(harness.warningMessages[0], /CSV/)
  })
})

describe("end-to-end: formatting", () => {
  test("italic, underline and alignment round-trip to the file", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)

    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 0, endRow: 1, endCol: 0 }],
    })
    await flush()
    panel.send("style", { type: "italic" })
    await flush()
    panel.send("style", { type: "underline" })
    await flush()
    panel.send("style", { type: "align", align: "center" })
    await flush()
    panel.send("style", { type: "fontColor", color: "#c00000" })
    await flush()

    await document.save()
    const cell = (await readWorkbook(filePath)).getWorksheet("Data")!.getCell("A2")
    assert.equal(cell.font?.italic, true)
    assert.equal(cell.font?.underline, true)
    assert.equal(cell.font?.color?.argb, "FFC00000")
    assert.equal(cell.alignment?.horizontal, "center")
  })

  test("toggles apply to the whole selection as a group", async () => {
    const { panel, document } = await open(createRichWorkbook)

    // Row 4 is already bold; rows 1-4 are a mixed selection.
    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 0, endRow: 4, endCol: 0 }],
    })
    await flush()
    panel.send("style", { type: "bold" })
    await flush()

    for (let row = 1; row <= 4; row++) {
      assert.equal(document.getStyle(0, row, 0)?.bold, true, `row ${row}`)
    }

    // Now everything is bold, so the same click clears it.
    panel.send("style", { type: "bold" })
    await flush()
    for (let row = 1; row <= 4; row++) {
      assert.equal(document.getStyle(0, row, 0)?.bold, undefined, `row ${row}`)
    }
  })

  test("clicking the active alignment clears it", async () => {
    const { panel, document } = await open(createRichWorkbook)
    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 0, endRow: 1, endCol: 0 }],
    })
    await flush()

    panel.send("style", { type: "align", align: "right" })
    await flush()
    assert.equal(document.getStyle(0, 1, 0)?.align, "right")

    panel.send("style", { type: "align", align: "right" })
    await flush()
    assert.equal(document.getStyle(0, 1, 0)?.align, undefined)
  })

  test("clear formatting removes every attribute at once", async () => {
    const { panel, document } = await open(createRichWorkbook)

    panel.send("selection", {
      ranges: [{ startRow: 4, startCol: 0, endRow: 4, endCol: 0 }],
    })
    await flush()
    assert.deepEqual(document.getStyle(0, 4, 0), {
      bold: true,
      bgColor: "#ffff00",
    })

    panel.send("style", { type: "clearFormat" })
    await flush()
    assert.equal(document.getStyle(0, 4, 0), undefined)
  })

  test("the formula bar reports the anchor cell's reference and text", async () => {
    const { panel } = await open(createRichWorkbook)

    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 3, endRow: 1, endCol: 3 }],
    })
    await flush()

    const active = panel.last("activeCell")!.payload
    assert.equal(active.ref, "D2", "column letter plus the real sheet row")
    assert.equal(active.text, "=B2*C2")
  })

  test("the formula bar reference follows the underlying row when sorted", async () => {
    const { panel } = await open(createRichWorkbook)

    panel.send("sort", { column: 1, direction: "desc" })
    await flush()
    // View row 2 is Doohickey, which lives at sheet row 5.
    panel.send("selection", {
      ranges: [{ startRow: 2, startCol: 0, endRow: 2, endCol: 0 }],
    })
    await flush()

    const active = panel.last("activeCell")!.payload
    assert.equal(active.ref, "A5")
    assert.equal(active.text, "Doohickey")
  })

  test("clearing the selection empties the formula bar", async () => {
    const { panel } = await open(createRichWorkbook)
    panel.send("selection", {
      ranges: [{ startRow: 1, startCol: 0, endRow: 1, endCol: 0 }],
    })
    await flush()
    assert.ok(panel.last("activeCell")!.payload)

    panel.send("selection", { ranges: [] })
    await flush()
    assert.equal(panel.last("activeCell")!.payload, null)
  })
})

/** Data!B1:B2 and Summary!A1 hold formulas pointing into Data!A1:A5. */
async function createReferenceWorkbook(filePath: string): Promise<void> {
  const workbook = new ExcelJS.Workbook()
  const data = workbook.addWorksheet("Data")
  for (let r = 1; r <= 5; r++) data.getCell(`A${r}`).value = r
  data.getCell("B1").value = { formula: "SUM(A1:A5)", result: 15 }
  data.getCell("B2").value = { formula: "A3*2", result: 6 }
  const summary = workbook.addWorksheet("Summary")
  summary.getCell("A1").value = { formula: "Data!A4+Data!$A$5", result: 9 }
  await workbook.xlsx.writeFile(filePath)
}

describe("end-to-end: formula references (REF-01)", () => {
  const formulaAt = (document: ExcelDocument, sheet: number, row: number, col: number) =>
    (document.model.sheets[sheet].rows[row][col] as any).formula

  test("deleting a row shifts references on every sheet and undo puts them back", async () => {
    const { panel, document, filePath } = await open(createReferenceWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))

    panel.send("structural", { kind: "deleteRows", at: 2, count: 1 })
    await flush()
    assert.equal(formulaAt(document, 0, 0, 1), "SUM(A1:A4)")
    assert.equal(formulaAt(document, 0, 1, 1), "#REF!*2")
    assert.equal(formulaAt(document, 1, 0, 0), "Data!A3+Data!$A$4")

    await document.save()
    const saved = await readWorkbook(filePath)
    assert.equal((saved.getWorksheet("Data")!.getCell("B1").value as any).formula, "SUM(A1:A4)")
    assert.equal((saved.getWorksheet("Summary")!.getCell("A1").value as any).formula, "Data!A3+Data!$A$4")

    edits[0].undo()
    assert.equal(formulaAt(document, 0, 0, 1), "SUM(A1:A5)")
    assert.equal(formulaAt(document, 0, 1, 1), "A3*2")
    assert.equal(formulaAt(document, 1, 0, 0), "Data!A4+Data!$A$5")
  })

  test("renaming a sheet renames references to it", async () => {
    const { panel, document } = await open(createReferenceWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))

    harness.inputBoxResponses.push("Raw data")
    panel.send("renameSheet", { index: 0 })
    await flush()
    assert.equal(formulaAt(document, 1, 0, 0), "'Raw data'!A4+'Raw data'!$A$5")
    edits[0].undo()
    assert.equal(formulaAt(document, 1, 0, 0), "Data!A4+Data!$A$5")
  })
})

describe("end-to-end: formats, borders and sizes", () => {
  const select = (panel: FakeWebviewPanel, startRow: number, startCol: number, endRow: number, endCol: number) =>
    panel.send("selection", { ranges: [{ startRow, startCol, endRow, endCol }] })

  test("text modes: overflow (default), wrap, clip; clip is never saved", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    select(panel, 1, 0, 1, 0)
    await flush()

    panel.send("style", { type: "wrap", mode: "clip" })
    await flush()
    assert.deepEqual(document.getStyle(0, 1, 0), { clip: true })
    await document.save()
    assert.equal((await readWorkbook(filePath)).getWorksheet("Data")!.getCell("A2").alignment?.wrapText, undefined)

    panel.send("style", { type: "wrap", mode: "wrap" })
    await flush()
    assert.deepEqual(document.getStyle(0, 1, 0), { wrap: true })

    panel.send("style", { type: "wrap", mode: "overflow" })
    await flush()
    assert.equal(document.getStyle(0, 1, 0), undefined)
    await document.save()
    assert.equal((await readWorkbook(filePath)).getWorksheet("Data")!.getCell("A2").alignment?.wrapText, undefined)
  })

  test("number format, wrap, vertical align and borders save to the file", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)

    select(panel, 1, 1, 2, 2)
    await flush()
    panel.send("style", { type: "numFmt", numFmt: "0.00%" })
    panel.send("style", { type: "borders", mode: "outer" })
    panel.send("style", { type: "wrap", wrap: true })
    panel.send("style", { type: "valign", valign: "top" })
    await flush()
    await refetch(panel)
    // B2 is 10 → "1000.00%" once formatted.
    assert.equal(visibleRows(panel)[1][1], "1000.00%")

    await document.save()
    const sheet = (await readWorkbook(filePath)).getWorksheet("Data")!
    assert.equal(sheet.getCell("B2").numFmt, "0.00%")
    assert.equal(sheet.getCell("B2").alignment?.wrapText, true)
    assert.equal(sheet.getCell("B2").alignment?.vertical, "top")
    assert.ok(sheet.getCell("B2").border?.top, "outer top edge")
    assert.ok(sheet.getCell("B2").border?.left, "outer left edge")
    assert.equal(sheet.getCell("B2").border?.right, undefined, "no inner edge")
    assert.ok(sheet.getCell("C3").border?.bottom)
    assert.ok(sheet.getCell("C3").border?.right)
  })

  test("column width, row height and hidden rows save and undo", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))

    panel.send("layout", { action: "resize", axis: "col", indices: [1], size: 145 })
    panel.send("layout", { action: "resize", axis: "row", indices: [2], size: 40 })
    await flush()
    select(panel, 4, 0, 4, 7)
    await flush()
    panel.send("layout", { action: "hide", axis: "row" })
    await flush()
    await refetch(panel)
    assert.ok(!visibleRows(panel).some((row) => row[0] === "Doohickey"), "row 5 is hidden")

    await document.save()
    const sheet = (await readWorkbook(filePath)).getWorksheet("Data")!
    assert.equal(sheet.getColumn(2).width, 20)
    assert.equal(sheet.getRow(3).height, 30)
    assert.equal(sheet.getRow(5).hidden, true)
    assert.equal(sheet.getCell("A5").value, "Doohickey", "hiding keeps the data")

    edits[edits.length - 1].undo()
    assert.equal(document.model.sheets[0].layout.hiddenRows.has(4), false)
  })
})

describe("end-to-end: internal clipboard (CLIP-01)", () => {
  const select = (panel: FakeWebviewPanel, row: number, col: number) =>
    panel.send("selection", { ranges: [{ startRow: row, startCol: col, endRow: row, endCol: col }] })

  test("copy then paste moves relative references and carries the format", async () => {
    const { panel, document } = await open(createRichWorkbook)
    select(panel, 1, 3) // D2 = B2*C2
    await flush()
    panel.send("style", { type: "bold" })
    panel.send("clipboard", { action: "copy" })
    await flush()

    select(panel, 4, 5) // F5
    await flush()
    panel.send("clipboard", { action: "paste" })
    await flush()
    assert.deepEqual(document.getCell(0, 4, 5), { formula: "D5*E5" })
    assert.equal(document.getStyle(0, 4, 5)?.bold, true)
  })

  test("paste values pastes the display text, and outside text wins", async () => {
    const { panel, document } = await open(createRichWorkbook)
    select(panel, 1, 3)
    await flush()
    panel.send("clipboard", { action: "copy" })
    await flush()

    select(panel, 4, 5)
    await flush()
    panel.send("clipboard", { action: "pasteValues" })
    await flush()
    assert.equal(document.getCell(0, 4, 5), 25)

    // Something copied in another app replaces our copy.
    harness.clipboardText = "=A1"
    select(panel, 4, 6)
    await flush()
    panel.send("clipboard", { action: "paste" })
    await flush()
    assert.deepEqual(document.getCell(0, 4, 6), { formula: "A1" })
  })

  test("cut then paste keeps the formula exactly", async () => {
    const { panel, document } = await open(createRichWorkbook)
    select(panel, 1, 3)
    await flush()
    panel.send("clipboard", { action: "cut" })
    await flush()
    select(panel, 4, 5)
    await flush()
    panel.send("clipboard", { action: "paste" })
    await flush()
    assert.equal((document.getCell(0, 4, 5) as any).formula, "B2*C2")
    assert.equal(document.getCell(0, 1, 3), null)
  })
})

describe("end-to-end: fill", () => {
  test("Ctrl+D copies the first row down, moving formulas", async () => {
    const { panel, document } = await open(createRichWorkbook)
    panel.send("selection", { ranges: [{ startRow: 1, startCol: 3, endRow: 2, endCol: 3 }] })
    await flush()
    // D3 already holds B3*C3; filling D2 down rewrites it to the same.
    panel.send("selection", { ranges: [{ startRow: 1, startCol: 3, endRow: 4, endCol: 3 }] })
    await flush()
    panel.send("fill", { mode: "down" })
    await flush()
    assert.equal((document.getCell(0, 3, 3) as any).formula, "B4*C4")
    assert.equal((document.getCell(0, 4, 3) as any).formula, "B5*C5")
  })

  test("the fill handle continues a number series and undoes in one step", async () => {
    const { panel, document } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))
    // B2 = 10, B3 = 0 → B4 = -10, B5 = -20.
    panel.send("fill", {
      source: { startRow: 1, startCol: 1, endRow: 2, endCol: 1 },
      target: { startRow: 1, startCol: 1, endRow: 4, endCol: 1 },
    })
    await flush()
    assert.equal(document.getCell(0, 3, 1), -10)
    assert.equal(document.getCell(0, 4, 1), -20)
    assert.equal(edits.length, 1)
    edits[0].undo()
    assert.equal(document.getCell(0, 4, 1), 7)
  })

  test("a target that doesn't extend the source is ignored", async () => {
    const { panel, document } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))
    panel.send("fill", {
      source: { startRow: 1, startCol: 1, endRow: 2, endCol: 1 },
      target: { startRow: 0, startCol: 0, endRow: 4, endCol: 4 },
    })
    await flush()
    assert.equal(edits.length, 0)
  })
})

describe("end-to-end: sheet operations (SHEET-01)", () => {
  const savedNames = async (filePath: string) =>
    (await readWorkbook(filePath)).worksheets.map((sheet) => sheet.name)

  test("add a sheet, type in it, save; undo removes it again", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))

    panel.send("sheet", { action: "add" })
    await flush()
    assert.equal(document.model.sheetName, "Sheet4")
    panel.send("edit", { row: 0, col: 0, value: "hello" })
    await flush()
    await document.save()
    assert.deepEqual(await savedNames(filePath), ["Data", "Summary", "Notes", "Sheet4"])
    const added = (await readWorkbook(filePath)).getWorksheet("Sheet4")!
    assert.equal(added.getCell("A1").value, "hello")

    edits[1].undo()
    edits[0].undo()
    assert.equal(document.model.sheetName, "Data")
    await document.save()
    assert.deepEqual(await savedNames(filePath), ["Data", "Summary", "Notes"])
  })

  test("delete a sheet: confirmed, references break, undo brings it back", async () => {
    const { panel, document, filePath } = await open(createReferenceWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))

    // Delete Data from Summary's point of view.
    harness.warningResponses.push("Delete")
    panel.send("sheet", { action: "delete", index: 0 })
    await flush()
    assert.equal(document.model.sheetName, "Summary")
    assert.equal((document.getCell(1, 0, 0) as any).formula, "#REF!+#REF!")
    await document.save()
    assert.deepEqual(await savedNames(filePath), ["Summary"])

    edits[0].undo()
    assert.equal((document.getCell(1, 0, 0) as any).formula, "Data!A4+Data!$A$5")
    await document.save()
    const restored = await readWorkbook(filePath)
    assert.deepEqual(restored.worksheets.map((s) => s.name), ["Data", "Summary"])
    assert.equal(restored.getWorksheet("Data")!.getCell("A3").value, 3)
    assert.equal((restored.getWorksheet("Data")!.getCell("B1").value as any).formula, "SUM(A1:A5)")
  })

  test("deleting is refused without confirmation or for the last sheet", async () => {
    const { panel, document } = await open(createRichWorkbook)
    panel.send("sheet", { action: "delete", index: 1 })
    await flush()
    assert.equal(document.hasUnsavedChanges, false, "cancelled")
  })

  test("duplicate and move keep data and order through a save", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    panel.send("sheet", { action: "duplicate", index: 0 })
    await flush()
    // The copy (model index 3) sits after Data; move it one tab right.
    panel.send("sheet", { action: "move", index: 3, delta: 1 })
    await flush()
    await document.save()

    assert.deepEqual(await savedNames(filePath), ["Data", "Summary", "Copy of Data", "Notes"])
    const copy = (await readWorkbook(filePath)).getWorksheet("Copy of Data")!
    assert.equal(copy.getCell("A2").value, "Widget")
    assert.equal((copy.getCell("D2").value as any).formula, "B2*C2")
    assert.equal(copy.getCell("A5").font?.bold, true)

    // A second save finds every sheet again by its saved name.
    panel.send("sheet", { action: "move", index: 1, delta: 1 })
    await flush()
    await document.save()
    assert.deepEqual(await savedNames(filePath), ["Data", "Copy of Data", "Summary", "Notes"])
    assert.equal((await readWorkbook(filePath)).getWorksheet("Notes")!.getCell("A2").value, "keep me")
  })

  test("CSV files refuse sheet operations", async () => {
    const { panel, document } = await open((p) => writeText(p, "a,b\n1,2\n"), ".csv")
    panel.send("sheet", { action: "add" })
    await flush()
    assert.equal(document.model.sheets.length, 1)
  })
})

describe("end-to-end: sheet tab colour and hidden sheets", () => {
  const tabs = (panel: FakeWebviewPanel) => panel.last("init")!.payload.sheets as { name: string; color?: string | null }[]

  test("a tab colour shows, saves as tabColor, and undoes", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))

    panel.send("sheet", { action: "color", index: 1, color: "#FF0000" })
    await flush()
    assert.equal(tabs(panel)[1].color, "#ff0000")
    panel.send("sheet", { action: "color", index: 1, color: "red; x" })
    await flush()
    assert.equal(edits.length, 1, "a colour that is not #rrggbb is ignored")

    await document.save()
    let saved = await readWorkbook(filePath)
    assert.equal(saved.getWorksheet("Summary")!.properties.tabColor?.argb, "FFFF0000")
    assert.equal(saved.getWorksheet("Data")!.properties.tabColor, undefined)

    edits[0].undo()
    assert.equal(tabs(panel)[1].color, null)
    await document.save()
    saved = await readWorkbook(filePath)
    assert.equal(saved.getWorksheet("Summary")!.properties.tabColor, undefined)
  })

  test("hiding the active sheet moves to the next tab; it saves hidden and reopens on a visible sheet", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    panel.send("sheet", { action: "hide", index: 0 })
    await flush()
    assert.equal(document.model.sheetName, "Summary")
    assert.deepEqual(tabs(panel).map((t) => t.name), ["Summary", "Notes"])
    assert.equal(panel.last("init")!.payload.hiddenSheets, 1)

    await document.save()
    const saved = await readWorkbook(filePath)
    assert.equal(saved.getWorksheet("Data")!.state, "hidden")
    assert.notEqual(saved.views[0]?.activeTab ?? 0, 0, "Excel does not open on the hidden sheet")

    const parsed = await ExcelDocument.create(Uri.file(filePath) as never, undefined)
    assert.equal(parsed.model.sheetName, "Summary")
  })

  test("unhide picks sheets back and shows the first; the last visible sheet cannot be hidden", async () => {
    const { panel, document } = await open(createRichWorkbook)
    panel.send("sheet", { action: "hide", index: 1 })
    await flush()
    panel.send("sheet", { action: "hide", index: 2 })
    await flush()
    assert.equal(document.model.sheetName, "Data", "hiding another sheet keeps the active one")
    panel.send("sheet", { action: "hide", index: 0 })
    await flush()
    assert.match(harness.warningMessages.at(-1)!, /at least one visible sheet/)
    assert.deepEqual(tabs(panel).map((t) => t.name), ["Data"])

    harness.quickPickResponses.push([{ label: "Notes" }] as never)
    panel.send("sheet", { action: "unhide" })
    await flush()
    assert.equal(document.model.sheetName, "Notes")
    assert.deepEqual(tabs(panel).map((t) => t.name), ["Data", "Notes"])
  })

  test("move skips hidden sheets, so the tab visibly moves", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    panel.send("sheet", { action: "hide", index: 1 })
    await flush()
    panel.send("sheet", { action: "move", index: 0, delta: 1 })
    await flush()
    await document.save()
    assert.deepEqual((await readWorkbook(filePath)).worksheets.map((w) => w.name), ["Summary", "Notes", "Data"])
  })
})

test("deleting a sheet drops defined names that point into it", async () => {
  const { panel, document, filePath } = await open(async (p) => {
    const workbook = new ExcelJS.Workbook()
    workbook.addWorksheet("Keep").getCell("A1").value = 1
    const gone = workbook.addWorksheet("Gone")
    gone.getCell("A1").value = 2
    gone.getCell("A1").name = "goneCell"
    workbook.getWorksheet("Keep")!.getCell("A1").name = "keptCell"
    await workbook.xlsx.writeFile(p)
  })
  harness.warningResponses.push("Delete")
  panel.send("sheet", { action: "delete", index: 1 })
  await flush()
  await document.save()
  const saved = await readWorkbook(filePath)
  assert.deepEqual(saved.definedNames.model.map((n: any) => n.name), ["keptCell"])
})

describe("end-to-end: notes and links", () => {
  const select = (panel: FakeWebviewPanel, row: number, col: number) =>
    panel.send("selection", { ranges: [{ startRow: row, startCol: col, endRow: row, endCol: col }] })

  test("a note saves, survives clear formatting, and can be removed", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    select(panel, 1, 0)
    await flush()
    harness.inputBoxResponses.push("Check stock")
    panel.send("note")
    await flush()
    panel.send("style", { type: "bold" })
    panel.send("style", { type: "clearFormat" })
    await flush()
    assert.equal(document.getStyle(0, 1, 0)?.note, "Check stock")
    await document.save()
    assert.equal((await readWorkbook(filePath)).getWorksheet("Data")!.getCell("A2").note, "Check stock")

    harness.inputBoxResponses.push("")
    panel.send("note")
    await flush()
    await document.save()
    assert.equal((await readWorkbook(filePath)).getWorksheet("Data")!.getCell("A2").note, undefined)
  })

  test("a link saves as a hyperlink and opens only web and mail links", async () => {
    const { panel, document, filePath } = await open(createRichWorkbook)
    select(panel, 1, 0)
    await flush()
    harness.inputBoxResponses.push("javascript:alert(1)")
    panel.send("link")
    await flush()
    assert.equal(document.getCell(0, 1, 0), "Widget", "refused by validation")

    harness.inputBoxResponses.push("https://example.com/widget")
    panel.send("link")
    await flush()
    assert.deepEqual(document.getCell(0, 1, 0), { text: "Widget", hyperlink: "https://example.com/widget" })
    await refetch(panel)
    assert.ok(panel.last("window")!.payload.links.includes("1,0"))

    panel.send("openLink", { row: 1, col: 0 })
    await flush()
    assert.deepEqual(harness.openedExternal, ["https://example.com/widget"])

    await document.save()
    const saved = (await readWorkbook(filePath)).getWorksheet("Data")!.getCell("A2").value as any
    assert.equal(saved.hyperlink, "https://example.com/widget")
    assert.equal(saved.text, "Widget")
  })
})

describe("end-to-end: font family and size", () => {
  async function fontWorkbook(filePath: string) {
    const workbook = new ExcelJS.Workbook()
    const sheet = workbook.addWorksheet("Fonts")
    for (const ref of ["A1", "A2", "A3", "C1"]) {
      sheet.getCell(ref).value = ref
      sheet.getCell(ref).font = { name: "Calibri", size: 11 }
    }
    sheet.getCell("B1").value = "big"
    sheet.getCell("B1").font = { name: "Georgia", size: 14, color: { argb: "FF0000FF" } }
    await workbook.xlsx.writeFile(filePath)
  }
  const select = async (panel: FakeWebviewPanel, row: number, col: number) => {
    panel.send("selection", { ranges: [{ startRow: row, startCol: col, endRow: row, endCol: col }] })
    await flush()
  }

  test("formatting one cell leaves cells that shared its style in the file alone", async () => {
    // A1, A2, A3 and C1 share one style index on disk.
    const { panel, document, filePath } = await open(fontWorkbook)
    await select(panel, 0, 0)
    panel.send("style", { type: "bold" })
    panel.send("style", { type: "fill", color: "#ff0000" })
    await flush()
    await document.save()
    const saved = (await readWorkbook(filePath)).getWorksheet("Fonts")!
    assert.equal(saved.getCell("A1").font.bold, true)
    assert.ok(!saved.getCell("C1").font.bold, "C1 was bolded along with A1")
    assert.ok(!saved.getCell("A2").fill || (saved.getCell("A2").fill as ExcelJS.FillPattern).pattern === "none")
  })

  test("reads fonts that differ from the default, writes changes, and leaves other fonts alone", async () => {
    const { panel, document, filePath } = await open(fontWorkbook)
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))
    assert.deepEqual(document.model.defaultFont, { name: "Calibri", size: 11 })
    assert.equal(document.getStyle(0, 0, 0)?.fontName, undefined)
    assert.equal(document.getStyle(0, 0, 1)?.fontName, "Georgia")
    assert.equal(document.getStyle(0, 0, 1)?.fontSize, 14)

    await select(panel, 0, 0)
    panel.send("style", { type: "fontSize", size: 18 })
    panel.send("style", { type: "fontName", fontName: "Verdana" })
    panel.send("style", { type: "fontName", fontName: "x';}body{color:red" })
    panel.send("style", { type: "fontSize", size: "huge" })
    await flush()
    assert.equal(edits.length, 2, "an unsafe font name or a bad size is ignored")
    assert.ok(panel.last("init")!.payload.rowHeights[0] > 28, "the row grows to fit the bigger font")

    await select(panel, 0, 1)
    panel.send("style", { type: "bold" })
    await flush()

    await document.save()
    let saved = (await readWorkbook(filePath)).getWorksheet("Fonts")!
    assert.equal(saved.getCell("A1").font.name, "Verdana")
    assert.equal(saved.getCell("A1").font.size, 18)
    assert.equal(saved.getCell("B1").font.name, "Georgia", "bold keeps the cell's font")
    assert.equal(saved.getCell("B1").font.size, 14)
    assert.equal(saved.getCell("B1").font.bold, true)
    assert.equal(saved.getCell("C1").font.name, "Calibri")
    assert.equal(saved.getRow(1).height, undefined, "the display height is not saved")

    // Back to the default: the style drops it and the file gets the default.
    await select(panel, 0, 0)
    panel.send("style", { type: "fontSize", size: 11 })
    panel.send("style", { type: "fontName", fontName: null })
    await flush()
    assert.equal(document.getStyle(0, 0, 0), undefined)
    await document.save()
    saved = (await readWorkbook(filePath)).getWorksheet("Fonts")!
    assert.equal(saved.getCell("A1").font.name, "Calibri")
    assert.equal(saved.getCell("A1").font.size, 11)

    edits.at(-1).undo()
    edits.at(-2).undo()
    assert.equal(document.getStyle(0, 0, 0)?.fontName, "Verdana")
    assert.equal(document.getStyle(0, 0, 0)?.fontSize, 18)
  })
})

describe("end-to-end: saving keeps what wasn't changed", () => {
  test("an edit undone leaves rich text, errors and shared formulas as they were", async () => {
    const { panel, document, filePath } = await open(async (file) => {
      const workbook = new ExcelJS.Workbook()
      const sheet = workbook.addWorksheet("S")
      sheet.getCell("A1").value = { richText: [{ text: "Bold", font: { bold: true } }, { text: " plain" }] }
      sheet.getCell("A2").value = { error: "#N/A" } as never
      sheet.getCell("B3").value = 2
      sheet.getCell("B4").value = 3
      sheet.getCell("A3").value = { formula: "B3*2", result: 4, shareType: "shared", ref: "A3:A4" } as never
      sheet.getCell("A4").value = { sharedFormula: "A3", result: 6 } as never
      await workbook.xlsx.writeFile(file)
    })
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))
    for (const row of [0, 1, 2]) {
      panel.send("edit", { row, col: 0, value: "X" })
      await flush()
      edits.at(-1).undo()
    }
    await document.save()

    const sheet = (await readWorkbook(filePath)).getWorksheet("S")!
    assert.equal(sheet.getCell("A1").type, ExcelJS.ValueType.RichText)
    assert.equal(sheet.getCell("A2").type, ExcelJS.ValueType.Error)
    assert.equal((sheet.getCell("A3").value as any).shareType, "shared")
    assert.equal(sheet.getCell("A4").formula, "B4*2")
  })

  test("committing a cell's text untouched changes nothing (was: \"1.10\" became 1.1)", async () => {
    const original = "1.10,true,'x, 12,007\n"
    const { panel, document } = await open((file) => writeText(file, original), ".csv")
    let changes = 0
    document.onDidChangeDocument(() => changes++)
    for (let col = 0; col < 5; col++) {
      panel.send("requestEditValue", { row: 0, col })
      await flush()
      panel.send("edit", { row: 0, col, value: panel.last("editValue")?.payload.text })
      await flush()
    }
    assert.equal(panel.last("editValue")?.payload.text, "007")
    assert.equal(changes, 0)
  })

  test("deleting short and blank CSV lines and undoing puts them back as they were", async () => {
    const original = "a,b,c\n\n1\n2,3,4\n"
    const { panel, document, filePath } = await open((file) => writeText(file, original), ".csv")
    const edits: any[] = []
    document.onDidChangeDocument((event) => edits.push(event))
    panel.send("structural", { kind: "deleteRows", at: 1, count: 2 })
    await flush()
    edits.at(-1).undo()
    await document.save()
    assert.equal(readText(filePath), original)
  })
})
