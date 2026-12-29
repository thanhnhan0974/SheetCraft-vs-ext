/**
 * ExcelJS finds comments and tables only where Excel puts them, by relative
 * path. openpyxl and others write absolute paths and their own part names,
 * which made the whole workbook fail to open, so those are renamed in memory
 * first. The file itself is not touched.
 */
import * as fs from "fs"
import * as path from "path"
import type ExcelJS from "exceljs"
import JSZip from "jszip"

const RENAMES = [
  { type: "comments", standard: /^xl\/comments\d+\.xml$/, name: (n: number) => `xl/comments${n}.xml` },
  { type: "vmlDrawing", standard: /^xl\/drawings\/vmlDrawing\d+\.vml$/, name: (n: number) => `xl/drawings/vmlDrawing${n}.vml` },
  { type: "table", standard: /^xl\/tables\/table\d+\.xml$/, name: (n: number) => `xl/tables/table${n}.xml` },
]

/** The package with those parts where ExcelJS looks, or `data` as it was. */
export async function normalisePackage(data: Buffer): Promise<Buffer> {
  const zip = await JSZip.loadAsync(data)
  let next = 9000 // clear of the numbers a real package uses
  let changed = false
  for (const relsName of Object.keys(zip.files)) {
    if (!/^xl\/worksheets\/_rels\/[^/]+\.rels$/.test(relsName)) continue
    const xml = await zip.files[relsName].async("string")
    const moves: { from: string; to: string }[] = []
    const rewritten = xml.replace(/<Relationship\b[^>]*>/g, (tag) => {
      const kind = RENAMES.find((r) => new RegExp(`Type="[^"]*/${r.type}"`).test(tag))
      const target = /Target="([^"]*)"/.exec(tag)?.[1]
      if (!kind || !target) return tag
      const part = target.startsWith("/") ? target.slice(1) : path.posix.join("xl/worksheets", target)
      if (!zip.files[part]) return tag
      let to = part
      if (!kind.standard.test(part)) {
        to = kind.name(next++)
        moves.push({ from: part, to })
      }
      return tag.replace(`Target="${target}"`, `Target="${path.posix.relative("xl/worksheets", to)}"`)
    })
    for (const { from, to } of moves) zip.file(to, await zip.files[from].async("nodebuffer"))
    if (rewritten !== xml) {
      zip.file(relsName, rewritten)
      changed = true
    }
  }
  // ExcelJS reads a note only from rich-text runs; plain <t> came out empty.
  for (const name of Object.keys(zip.files)) {
    if (!/^xl\/comments\d+\.xml$/.test(name)) continue
    const xml = await zip.files[name].async("string")
    const wrapped = xml.replace(/<text>(<t\b[^>]*>[^<]*<\/t>)<\/text>/g, "<text><r>$1</r></text>")
    if (wrapped === xml) continue
    zip.file(name, wrapped)
    changed = true
  }
  return changed ? zip.generateAsync({ type: "nodebuffer" }) : data
}

export async function readXlsx(workbook: ExcelJS.Workbook, filePath: string): Promise<void> {
  const data = await normalisePackage(await fs.promises.readFile(filePath))
  await workbook.xlsx.load(data as never)
  // A date it couldn't read (openpyxl tools write "+00:00Z") makes saving throw.
  for (const key of ["created", "modified", "lastPrinted"] as const) {
    const date = workbook[key] as Date | undefined
    if (date && Number.isNaN(date.getTime())) delete (workbook as unknown as Record<string, unknown>)[key]
  }
}
