// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
import * as path from "path"
import * as vscode from "vscode"

import { disposeTempImages, sweepTempImages } from "./tempImages"
import { ExcelDocument } from "./ExcelDocument"
import { ExcelPanel } from "./ExcelPanel"
import { ENCODINGS, encodingLabel } from "./encoding"
import { UnsupportedLegacyXlsError } from "./fileParser"

const VIEW_TYPE = "sheetcraft.viewer"
const SUPPORTED_EXTENSIONS = [".xlsx", ".xlsm", ".csv", ".tsv"]

/**
 * Editable custom editor for spreadsheets.
 *
 * Implementing the full `CustomEditorProvider` (rather than the read-only
 * variant) is what gives the tab a dirty indicator, working Ctrl+S, native
 * undo/redo and hot exit — previously edits vanished silently on close.
 */
class ExcelEditorProvider implements vscode.CustomEditorProvider<ExcelDocument> {
  private readonly _onDidChangeCustomDocument = new vscode.EventEmitter<
    vscode.CustomDocumentEditEvent<ExcelDocument>
  >()
  public readonly onDidChangeCustomDocument =
    this._onDidChangeCustomDocument.event

  /** Open documents by URI, for commands that act on the active one. */
  public static readonly documents = new Map<string, ExcelDocument>()

  constructor(private readonly _context: vscode.ExtensionContext) {}

  public static register(context: vscode.ExtensionContext): vscode.Disposable {
    return vscode.window.registerCustomEditorProvider(
      VIEW_TYPE,
      new ExcelEditorProvider(context),
      {
        webviewOptions: { retainContextWhenHidden: false },
        supportsMultipleEditorsPerDocument: false,
      },
    )
  }

  public async openCustomDocument(
    uri: vscode.Uri,
    openContext: vscode.CustomDocumentOpenContext,
    _token: vscode.CancellationToken,
  ): Promise<ExcelDocument> {
    const { backupId } = openContext
    const state = this._context.workspaceState
    const document = await ExcelDocument.create(
      uri,
      backupId,
      (backupId && state.get<string>(backupEncodingKey(backupId))) || state.get<string>(encodingKey(uri)),
    )
    document.onDidChangeDocument((event) =>
      this._onDidChangeCustomDocument.fire(event),
    )
    const key = uri.toString()
    ExcelEditorProvider.documents.set(key, document)
    document.onDidDispose(() => {
      if (ExcelEditorProvider.documents.get(key) === document) ExcelEditorProvider.documents.delete(key)
    })
    if (!openContext.backupId) void reportEncoding(document)
    return document
  }

  public async resolveCustomEditor(
    document: ExcelDocument,
    webviewPanel: vscode.WebviewPanel,
    _token: vscode.CancellationToken,
  ): Promise<void> {
    new ExcelPanel(document, webviewPanel, this._context.extensionUri)
  }

  public saveCustomDocument(
    document: ExcelDocument,
    cancellation: vscode.CancellationToken,
  ): Thenable<void> {
    return document.save(cancellation)
  }

  public saveCustomDocumentAs(
    document: ExcelDocument,
    destination: vscode.Uri,
    cancellation: vscode.CancellationToken,
  ): Thenable<void> {
    return document.saveAs(destination, cancellation)
  }

  public revertCustomDocument(document: ExcelDocument): Thenable<void> {
    return document.revert()
  }

  public async backupCustomDocument(
    document: ExcelDocument,
    context: vscode.CustomDocumentBackupContext,
    cancellation: vscode.CancellationToken,
  ): Promise<vscode.CustomDocumentBackup> {
    const backup = await document.backup(context.destination, cancellation)
    // The backup is written in the document's encoding, which a fresh guess
    // could miss once the edits change the text (no kana left, say).
    const state = this._context.workspaceState
    const key = backupEncodingKey(backup.id)
    await state.update(key, document.encoding)
    // Every backup gets a new id, so drop the key with the backup.
    return { id: backup.id, delete: () => Promise.all([backup.delete(), state.update(key, undefined)]) }
  }
}

function isSupported(uri: vscode.Uri): boolean {
  return SUPPORTED_EXTENSIONS.includes(path.extname(uri.fsPath).toLowerCase())
}

/** Best guess at the spreadsheet the user means right now. */
function activeSpreadsheetUri(): vscode.Uri | undefined {
  const activeTabInput = vscode.window.tabGroups.activeTabGroup.activeTab?.input
  if (
    activeTabInput instanceof vscode.TabInputCustom &&
    activeTabInput.viewType === VIEW_TYPE
  ) {
    return activeTabInput.uri
  }
  if (activeTabInput instanceof vscode.TabInputText) {
    return isSupported(activeTabInput.uri) ? activeTabInput.uri : undefined
  }
  const editor = vscode.window.activeTextEditor
  if (editor && isSupported(editor.document.uri)) return editor.document.uri
  return undefined
}

function encodingKey(uri: vscode.Uri): string {
  return `encoding:${uri.toString()}`
}

/** A backup's id is its file path (`ExcelDocument.backup`). */
function backupEncodingKey(backupId: string): string {
  return `backupEncoding:${backupId}`
}

/** Say when a CSV's encoding was guessed, or when it doesn't fit the bytes. */
async function reportEncoding(document: ExcelDocument): Promise<void> {
  const dialect = document.model.csvDialect
  if (!dialect?.guessedEncoding && !dialect?.lossy) return
  const name = path.basename(document.uri.fsPath)
  const label = encodingLabel(document.encoding ?? "utf-8")
  const action = "Reopen with Encoding…"
  const choice = dialect.lossy
    ? await vscode.window.showWarningMessage(
      `Some bytes in ${name} aren't valid ${label}; they show as �. ` +
        "Saving is blocked until you reopen it with the right encoding.",
      action,
    )
    : await vscode.window.showInformationMessage(
      `${name} isn't UTF-8, so it was opened as ${label}.`,
      action,
    )
  if (choice === action) {
    await vscode.commands.executeCommand("sheetcraft.reopenWithEncoding", document.uri)
  }
}

/** Pick an encoding for a CSV/TSV, remember it for the file, and read it again. */
async function reopenWithEncoding(context: vscode.ExtensionContext, resource?: unknown) {
  const uri = resource instanceof vscode.Uri ? resource : activeSpreadsheetUri()
  const document = uri && ExcelEditorProvider.documents.get(uri.toString())
  if (!uri || !document) {
    vscode.window.showWarningMessage("Open a CSV or TSV file in SheetCraft first.")
    return
  }
  const current = document.encoding
  if (!current) {
    vscode.window.showInformationMessage("Excel workbooks have no text encoding to choose; this applies to CSV and TSV files.")
    return
  }
  const pick = await vscode.window.showQuickPick(
    [
      { label: "Auto-detect", description: "UTF-8 if valid, otherwise a guess", id: undefined as string | undefined },
      ...ENCODINGS.map((e) => ({ label: e.label, description: e.id === current ? `${e.id} · current` : e.id, id: e.id })),
    ],
    { title: "Reopen with Encoding", placeHolder: `Now: ${encodingLabel(current)}` },
  )
  if (!pick) return

  const wasDirty = document.hasUnsavedChanges
  if (wasDirty) {
    const discard = "Discard Changes and Reopen"
    const choice = await vscode.window.showWarningMessage(
      `Reopening ${path.basename(uri.fsPath)} in another encoding discards your unsaved changes.`,
      { modal: true },
      discard,
    )
    if (choice !== discard) return
  }
  await context.workspaceState.update(encodingKey(uri), pick.id)
  document.chooseEncoding(pick.id)
  if (wasDirty) {
    // VS Code's own revert also clears the tab's dirty mark and undo stack,
    // but it acts on the active editor, and the notification's button can run
    // while another file is active: bring this one forward and check.
    await vscode.commands.executeCommand("vscode.openWith", uri, VIEW_TYPE)
    const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input
    if (input instanceof vscode.TabInputCustom && input.uri.toString() === uri.toString()) {
      await vscode.commands.executeCommand("workbench.action.files.revert")
    }
  }
  if (!wasDirty || document.hasUnsavedChanges) await document.revert()
  await reportEncoding(document)
}

function reportOpenFailure(error: unknown, uri: vscode.Uri) {
  if (error instanceof UnsupportedLegacyXlsError) {
    vscode.window.showErrorMessage(error.message)
    return
  }
  const message = error instanceof Error ? error.message : "Unknown error"
  vscode.window.showErrorMessage(
    `SheetCraft could not open ${path.basename(uri.fsPath)}: ${message}`,
  )
}

export function activate(context: vscode.ExtensionContext) {
  context.subscriptions.push(ExcelEditorProvider.register(context))
  sweepTempImages()
  context.subscriptions.push({ dispose: disposeTempImages })

  context.subscriptions.push(
    vscode.commands.registerCommand(
      "sheetcraft.openViewer",
      async (resource?: vscode.Uri) => {
        let uri = resource instanceof vscode.Uri ? resource : activeSpreadsheetUri()

        if (!uri) {
          const picked = await vscode.window.showOpenDialog({
            canSelectFiles: true,
            canSelectMany: false,
            filters: {
              Spreadsheets: ["xlsx", "xlsm", "csv", "tsv"],
              "All Files": ["*"],
            },
            title: "Select a spreadsheet",
          })
          uri = picked?.[0]
        }
        if (!uri) return

        if (path.extname(uri.fsPath).toLowerCase() === ".xls") {
          vscode.window.showErrorMessage(
            new UnsupportedLegacyXlsError(uri.fsPath).message,
          )
          return
        }

        try {
          // Route through the custom editor so every file gets a real document
          // with its own undo stack, dirty state and save target.
          await vscode.commands.executeCommand("vscode.openWith", uri, VIEW_TYPE)
        } catch (error) {
          reportOpenFailure(error, uri)
        }
      },
    ),
  )

  context.subscriptions.push(
    vscode.commands.registerCommand("sheetcraft.reopenWithEncoding", (resource?: unknown) =>
      reopenWithEncoding(context, resource),
    ),
  )

  context.subscriptions.push(
    vscode.commands.registerCommand("sheetcraft.saveChanges", async () => {
      const uri = activeSpreadsheetUri()
      if (!uri) {
        vscode.window.showWarningMessage("No spreadsheet is currently open")
        return
      }
      await vscode.commands.executeCommand("workbench.action.files.save")
    }),
  )

  context.subscriptions.push(
    vscode.commands.registerCommand("sheetcraft.saveAs", async () => {
      const uri = activeSpreadsheetUri()
      if (!uri) {
        vscode.window.showWarningMessage("No spreadsheet is currently open")
        return
      }
      await vscode.commands.executeCommand("workbench.action.files.saveAs")
    }),
  )
}

export function deactivate() {
  /* nothing to tear down: all resources are registered as subscriptions */
}
