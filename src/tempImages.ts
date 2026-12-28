/**
 * Copies of sheet pictures for VS Code's image preview, which reads files. A
 * copy goes when its last tab closes, the rest when the extension stops.
 */
import * as fs from "fs"
import * as os from "os"
import * as path from "path"
import * as vscode from "vscode"

const PREFIX = "sheetcraft-view-"
const DAY = 86400000
const files = new Set<string>()
let dir: string | undefined
let watcher: vscode.Disposable | undefined

const tabFile = (tab: vscode.Tab) => (tab.input as { uri?: vscode.Uri } | undefined)?.uri?.fsPath

function removeClosed(closed: readonly vscode.Tab[]) {
  for (const tab of closed) {
    const file = tabFile(tab)
    if (!file || !files.has(file)) continue
    // A tab moved to another group closes in one and is open in the other.
    if (vscode.window.tabGroups.all.some((group) => group.tabs.some((t) => tabFile(t) === file))) continue
    files.delete(file)
    fs.rmSync(file, { force: true })
  }
}

export async function openTempImage(name: string, bytes: Buffer): Promise<void> {
  // mkdtemp makes a folder only this user can read.
  dir ??= await fs.promises.mkdtemp(path.join(os.tmpdir(), PREFIX))
  const file = path.join(dir, name)
  await fs.promises.writeFile(file, bytes)
  files.add(file)
  watcher ??= vscode.window.tabGroups.onDidChangeTabs((event) => removeClosed(event.closed))
  await vscode.commands.executeCommand("vscode.open", vscode.Uri.file(file))
}

export function disposeTempImages(): void {
  watcher?.dispose()
  watcher = undefined
  if (dir) fs.rmSync(dir, { recursive: true, force: true })
  dir = undefined
  files.clear()
}

/** Remove folders a crashed session left; newer ones may be in use. */
export function sweepTempImages(root = os.tmpdir(), now = Date.now()): void {
  try {
    for (const entry of fs.readdirSync(root)) {
      if (!entry.startsWith(PREFIX)) continue
      const full = path.join(root, entry)
      try {
        if (now - fs.statSync(full).mtimeMs > DAY) fs.rmSync(full, { recursive: true, force: true })
      } catch {
        /* another user's, or already gone */
      }
    }
  } catch {
    /* no readable temp folder */
  }
}
