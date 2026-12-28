import { test } from "node:test"
import assert from "node:assert/strict"
import * as fs from "fs"
import * as path from "path"

import { disposeTempImages, openTempImage, sweepTempImages } from "../tempImages"
import { harness } from "./vscodeStub"
import { makeTempDir, removeDir } from "./helpers"

const lastOpened = () => (harness.executedCommands.at(-1)!.args[0] as { fsPath: string }).fsPath

test("a viewed picture is deleted when its tab closes, and the folder on stop", async () => {
  harness.reset()
  await openTempImage("a.png", Buffer.from("a"))
  const first = lastOpened()
  await openTempImage("b.png", Buffer.from("b"))
  const second = lastOpened()
  const tab = { input: { uri: { fsPath: first } } }

  harness.tabs = [tab] // moved, not closed
  harness.closeTabs([tab])
  assert.ok(fs.existsSync(first))
  harness.tabs = []
  harness.closeTabs([tab])
  assert.ok(!fs.existsSync(first))
  assert.ok(fs.existsSync(second))

  disposeTempImages()
  assert.ok(!fs.existsSync(path.dirname(second)))
})

test("only old leftover folders are swept", () => {
  const root = makeTempDir("sweep")
  for (const name of ["sheetcraft-view-old", "unrelated"]) fs.mkdirSync(path.join(root, name))
  sweepTempImages(root)
  assert.equal(fs.readdirSync(root).length, 2)
  sweepTempImages(root, Date.now() + 2 * 86400000)
  assert.deepEqual(fs.readdirSync(root), ["unrelated"])
  removeDir(root)
})
