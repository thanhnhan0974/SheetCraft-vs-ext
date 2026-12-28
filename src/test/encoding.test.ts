import { test, describe, after, beforeEach } from "node:test"
import assert from "node:assert/strict"
import * as fs from "fs"
import * as path from "path"

import { decodeBytes, encodeText, fromVscodeEncoding } from "../encoding"
import { parseFile } from "../fileParser"
import { writeCsv } from "../fileWriter"
import { activate } from "../extension"
import { ExcelDocument } from "../ExcelDocument"
import { TabInputCustom, TabInputText, Uri, harness, window } from "./vscodeStub"
import { makeTempDir, removeDir } from "./helpers"

const hex = (text: string) => Buffer.from(text.replace(/\s/g, ""), "hex")

// 名前,かな / 田中,あいう / ①,髙 — 髙 as FB FC, the copy Windows and WHATWG write.
const SHIFT_JIS = hex("96bc914f2c82a982c8 0d0a 936392862c82a082a282a4 0d0a 87402cfbfc 0d0a")
// Tên,Thành phố / An,Hà Nội — Windows 1258 keeps tone marks apart (ô + acute).
const WINDOWS_1258 = hex("54ea6e2c5468e06e68207068f4ec 0d0a 416e2c48e0204ef4f269 0d0a")
// Name,City / José,Zürich
const WINDOWS_1252 = hex("4e616d652c43697479 0d0a 4a6f73e92c5afc72696368 0d0a")

const dir = makeTempDir("encoding")
after(() => removeDir(dir))
beforeEach(() => harness.reset())

function file(name: string, bytes: Uint8Array): string {
  const filePath = path.join(dir, name)
  fs.writeFileSync(filePath, bytes)
  return filePath
}

describe("encoding detection", () => {
  test("UTF-8 stays UTF-8, and a BOM decides without guessing", () => {
    assert.deepEqual(
      { ...decodeBytes(Buffer.from("café")), text: undefined },
      { text: undefined, encoding: "utf-8", guessed: false, lossy: false },
    )
    const utf16 = decodeBytes(hex("fffe 6100 0900 4230"))
    assert.equal(utf16.encoding, "utf-16le")
    assert.equal(utf16.text, "\ufeffa\tあ")
  })

  test("non-UTF-8 is guessed: Japanese by its kana, else Windows 1252", () => {
    const japanese = decodeBytes(SHIFT_JIS)
    assert.equal(japanese.encoding, "shift_jis")
    assert.ok(japanese.guessed)
    assert.ok(japanese.text.startsWith("名前,かな"))

    const western = decodeBytes(WINDOWS_1252)
    assert.equal(western.encoding, "windows-1252")
    assert.ok(western.text.includes("José,Zürich"))
    assert.equal(western.lossy, false)
  })

  test("VS Code's files.encoding is used for files that aren't UTF-8", () => {
    assert.equal(fromVscodeEncoding("shiftjis"), "shift_jis")
    assert.equal(fromVscodeEncoding("windows1258"), "windows-1258")
    assert.equal(fromVscodeEncoding("iso88592"), "iso-8859-2")
    assert.equal(fromVscodeEncoding("nonsense"), undefined)
    assert.equal(decodeBytes(WINDOWS_1258, undefined, "windows-1258").encoding, "windows-1258")
    // A UTF-8 file stays UTF-8 whatever the setting says.
    assert.equal(decodeBytes(Buffer.from("Hà Nội"), undefined, "windows-1258").encoding, "utf-8")
  })

  test("a chosen encoding that doesn't fit the bytes is flagged lossy", () => {
    const wrong = decodeBytes(SHIFT_JIS, "utf-8")
    assert.equal(wrong.encoding, "utf-8")
    assert.ok(wrong.lossy)
  })
})

describe("encoding output", () => {
  test("decode then encode gives the same bytes", () => {
    for (const [bytes, encoding] of [
      [SHIFT_JIS, "shift_jis"],
      [WINDOWS_1258, "windows-1258"],
      [WINDOWS_1252, "windows-1252"],
      [hex("fffe 6100 4230"), "utf-16le"],
      [hex("feff 0061 3042"), "utf-16be"],
      // 十 卅 ═ ╞: Big5 lists each twice and these are the codes files use.
      [hex("a451 a4ca f9f9 f9e9"), "big5"],
      // 丂 from JIS X 0212, three bytes.
      [hex("8fb0a1"), "euc-jp"],
      // U+0080 and 😀, four bytes each in GB 18030.
      [hex("81308130 9439fc36"), "gb18030"],
    ] as const) {
      const { text } = decodeBytes(bytes, encoding)
      assert.deepEqual(Buffer.from(encodeText(text, encoding)), bytes, encoding)
    }
  })

  test("Windows 1258 reads tone marks composed, so typed text matches, and writes them apart", () => {
    const { text } = decodeBytes(WINDOWS_1258, "windows-1258")
    assert.ok(text.includes("H\u00e0 N\u1ed9i"), JSON.stringify(text))
    // Ä + dot below composes to Ạ + diaeresis: the marks cross letters, yet the bytes come back.
    const odd = hex("c4f2 41cc")
    assert.deepEqual(Buffer.from(encodeText(decodeBytes(odd, "windows-1258").text, "windows-1258")), hex("c4f2 c0"))
  })

  test("typed Vietnamese is split into letter plus tone mark for Windows 1258", () => {
    // ậ: NFD puts the dot below before the circumflex; 1258 wants â + dot below.
    assert.equal(Buffer.from(encodeText("Hồ ậ", "windows-1258")).toString("hex"), "48f4cc20e2f2")
  })

  test("a character the encoding lacks fails instead of being dropped", () => {
    assert.throws(() => encodeText("名前 😀", "shift_jis"), /U\+1F600.*Japanese \(Shift JIS\)/)
    assert.throws(() => encodeText("あ", "windows-1252"), /can't be saved as Western/)
  })
})

describe("CSV in other encodings", () => {
  test("a Shift JIS CSV opens, and saving one edit keeps the rest byte for byte", async () => {
    const filePath = file("japanese.csv", SHIFT_JIS)
    const model = await parseFile(filePath)
    assert.equal(model.csvDialect?.encoding, "shift_jis")
    assert.deepEqual(model.rows[1], ["田中", "あいう"])

    await writeCsv(filePath, model)
    assert.deepEqual(fs.readFileSync(filePath), SHIFT_JIS)

    model.rows[1][1] = "鈴木"
    await writeCsv(filePath, model)
    const saved = fs.readFileSync(filePath)
    assert.equal(new TextDecoder("shift_jis").decode(saved), "名前,かな\r\n田中,鈴木\r\n①,髙\r\n")
    assert.deepEqual(saved.subarray(0, 11), SHIFT_JIS.subarray(0, 11))
  })

  test("a UTF-16 TSV with a BOM round-trips", async () => {
    const bytes = hex("fffe 6100 0900 6200 0d00 0a00 4230 0900 6300 0d00 0a00")
    const filePath = file("unicode.tsv", bytes)
    const model = await parseFile(filePath)
    assert.deepEqual(model.rows, [["a", "b"], ["あ", "c"]])
    await writeCsv(filePath, model)
    assert.deepEqual(fs.readFileSync(filePath), bytes)
  })

  test("saving refuses a lossy read or an unencodable character, leaving the file alone", async () => {
    const lossyPath = file("lossy.csv", SHIFT_JIS)
    const lossy = await parseFile(lossyPath, { encoding: "utf-8" })
    await assert.rejects(writeCsv(lossyPath, lossy), /aren't valid UTF-8/)

    const westernPath = file("western.csv", WINDOWS_1252)
    const western = await parseFile(westernPath)
    western.rows[1][0] = "あ"
    await assert.rejects(writeCsv(westernPath, western), /can't be saved/)
    assert.deepEqual(fs.readFileSync(lossyPath), SHIFT_JIS)
    assert.deepEqual(fs.readFileSync(westernPath), WINDOWS_1252)
  })
})

describe("Reopen with Encoding", () => {
  function workspaceState() {
    const values = new Map<string, unknown>()
    return {
      get: (key: string) => values.get(key),
      update: async (key: string, value: unknown) => void values.set(key, value),
    }
  }

  test("a guessed encoding is reported, and a pick rereads and is remembered", async () => {
    const context = { subscriptions: [], extensionUri: Uri.file(dir), workspaceState: workspaceState() }
    activate(context as never)
    const provider = harness.customEditorProvider as {
      openCustomDocument(uri: unknown, open: unknown, token: unknown): Promise<ExcelDocument>
    }
    const uri = Uri.file(file("vietnamese.csv", WINDOWS_1258))

    const document = await provider.openCustomDocument(uri, {}, {})
    assert.equal(document.encoding, "windows-1252")
    assert.match(harness.infoMessages[0], /isn't UTF-8, so it was opened as Western \(Windows 1252\)/)

    harness.quickPickResponses.push({ id: "windows-1258" } as never)
    await harness.commandHandlers.get("sheetcraft.reopenWithEncoding")!(uri)
    assert.equal(document.encoding, "windows-1258")
    assert.equal(String(document.model.rows[1][1]).normalize("NFC"), "Hà Nội")
    assert.equal(context.workspaceState.get(`encoding:${uri.toString()}`), "windows-1258")

    // The pick sticks for the next open.
    document.dispose()
    const reopened = await provider.openCustomDocument(uri, {}, {})
    assert.equal(reopened.encoding, "windows-1258")
    reopened.dispose()
  })

  type Provider = {
    openCustomDocument(uri: unknown, open: unknown, token: unknown): Promise<ExcelDocument>
    backupCustomDocument(document: unknown, backup: unknown, token: unknown): Promise<{ id: string; delete(): unknown }>
  }

  test("a hot-exit backup restores as unsaved, in the document's encoding", async () => {
    const context = { subscriptions: [], extensionUri: Uri.file(dir), workspaceState: workspaceState() }
    activate(context as never)
    const provider = harness.customEditorProvider as Provider
    const uri = Uri.file(file("backup.csv", SHIFT_JIS))
    const document = await provider.openCustomDocument(uri, {}, {})
    assert.equal(document.encoding, "shift_jis") // found by its kana

    // Shaped like VS Code's: "<storage>/<hash><n>", no extension, no folder yet.
    const destination = Uri.file(path.join(dir, "storage", "123456780"))
    const backup = await provider.backupCustomDocument(document, { destination }, { isCancellationRequested: false })
    const { id } = backup
    document.dispose()
    assert.deepEqual(fs.readFileSync(id), SHIFT_JIS)
    // Stand-in for edits that removed every kana: 田中 alone would be guessed as Windows 1252.
    fs.writeFileSync(id, hex("93639286 0d0a"))

    const restored = await provider.openCustomDocument(uri, { backupId: id }, {})
    assert.equal(restored.encoding, "shift_jis")
    assert.equal(restored.model.rows[0][0], "田中")
    // Unsaved, so a change on disk asks before reloading and Reopen warns.
    assert.equal(restored.hasUnsavedChanges, true)

    // The file hasn't changed since: saving asks nothing (the stub would answer Cancel).
    await restored.save()
    assert.deepEqual(harness.warningMessages, [])
    assert.deepEqual(fs.readFileSync(uri.fsPath), hex("93639286 0d0a"))
    assert.equal(restored.hasUnsavedChanges, false)
    restored.dispose()

    // Every backup gets a new id, so its key goes with it.
    await backup.delete()
    assert.equal(context.workspaceState.get(`backupEncoding:${id}`), undefined)
  })

  test("reopening a file with changes reverts its own editor, never the active one", async () => {
    const context = { subscriptions: [], extensionUri: Uri.file(dir), workspaceState: workspaceState() }
    activate(context as never)
    const provider = harness.customEditorProvider as Provider
    const uri = Uri.file(file("dirty.csv", WINDOWS_1258))
    const backupId = file("dirty.backup.csv", WINDOWS_1258)
    const other = new TabInputText(Uri.file(path.join(dir, "other.ts")))
    const own = new TabInputCustom(uri, "sheetcraft.viewer")

    for (const [active, reverts] of [[other, false], [own, true]] as const) {
      // A restored backup is a document with unsaved changes.
      const document = await provider.openCustomDocument(uri, { backupId }, {})
      window.tabGroups.activeTabGroup.activeTab = { input: active }
      harness.executedCommands = []
      harness.quickPickResponses.push({ id: "windows-1258" } as never)
      harness.warningResponses.push("Discard Changes and Reopen")
      try {
        await harness.commandHandlers.get("sheetcraft.reopenWithEncoding")!(uri)
      } finally {
        window.tabGroups.activeTabGroup.activeTab = undefined
      }
      const ran = harness.executedCommands.some((c) => c.command === "workbench.action.files.revert")
      assert.equal(ran, reverts, active === other ? "another file is active" : "this file is active")
      assert.equal(document.encoding, "windows-1258")
      assert.equal(document.hasUnsavedChanges, false)
      document.dispose()
    }
  })
})
