import { test } from "node:test"
import assert from "node:assert/strict"
import * as fs from "fs"
import * as path from "path"
import ExcelJS from "exceljs"
import JSZip from "jszip"

import { parseExcel } from "../fileParser"
import { ExcelDocument } from "../ExcelDocument"
import { Uri } from "./vscodeStub"
import { makeTempDir, removeDir } from "./helpers"

/** A workbook laid out as openpyxl writes it: own part names, absolute paths, plain notes. */
async function openpyxlStyle(file: string) {
  const workbook = new ExcelJS.Workbook()
  const sheet = workbook.addWorksheet("S")
  sheet.addTable({ name: "T", ref: "C1", columns: [{ name: "h" }], rows: [["v"]] })
  sheet.getCell("A1").value = "x"
  sheet.getCell("A1").note = "my note"
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer())
  const text = (name: string) => zip.file(name)!.async("string")
  const move = async (from: string, to: string) => {
    zip.file(to, await zip.file(from)!.async("nodebuffer"))
    zip.remove(from)
  }
  const rels = "xl/worksheets/_rels/sheet1.xml.rels"
  zip.file(rels, (await text(rels))
    .replace("../comments1.xml", "/xl/comments/comment1.xml")
    .replace("../drawings/vmlDrawing1.vml", "/xl/drawings/commentsDrawing1.vml")
    .replace("../tables/", "/xl/tables/"))
  const comments = await text("xl/comments1.xml")
  zip.file("xl/comments1.xml", comments.replace(/<text>[\s\S]*<\/text>/, "<text><t>my note</t></text>"))
  await move("xl/comments1.xml", "xl/comments/comment1.xml")
  await move("xl/drawings/vmlDrawing1.vml", "xl/drawings/commentsDrawing1.vml")
  const core = await text("docProps/core.xml")
  zip.file("docProps/core.xml", core.replace(/(<dcterms:modified[^>]*>)[^<]*/, "$12026-12-29T04:30:11+00:00Z"))
  fs.writeFileSync(file, await zip.generateAsync({ type: "nodebuffer" }))
}

test("an openpyxl-style workbook opens with its notes and saves them", async () => {
  const dir = makeTempDir("openpyxl")
  const source = path.join(dir, "in.xlsx")
  const saved = path.join(dir, "out.xlsx")
  await openpyxlStyle(source)
  const bytes = fs.readFileSync(source)

  const model = await parseExcel(source)
  assert.equal(model.sheets[0].styles.get("0,0")?.note, "my note")
  const document = await ExcelDocument.create(Uri.file(source) as never, undefined)
  await document.saveAs(Uri.file(saved) as never, { isCancellationRequested: false } as never)
  document.dispose()
  assert.equal((await parseExcel(saved)).sheets[0].styles.get("0,0")?.note, "my note")
  assert.deepEqual(fs.readFileSync(source), bytes)
  removeDir(dir)
})
