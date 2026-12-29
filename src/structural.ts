// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
/**
 * Row and column insertion/removal.
 *
 * Structural edits are the awkward case for patch-based saving: inserting a row
 * shifts every row below it, so cell coordinates recorded earlier stop pointing
 * at the same cell. The approach here is:
 *
 *   1. apply the operation to the in-memory sheet;
 *   2. shift every recorded style key and dirty-cell key by the same amount, so
 *      all outstanding coordinates stay in *current* model space;
 *   3. record the operation in an ordered log, replayed onto the real worksheet
 *      at save time before any cell patch is applied.
 *
 * Kept free of `vscode` so the index arithmetic can be unit tested directly.
 */

import type { SheetImage } from "./images"
import { CellStyle, CellValue, MergeRange, SheetLayout } from "./model"
import { mapConditionalFormats, shiftConditionalFormats } from "./conditionalFormat"
import { Move, invertMove, moveFormula, moveRange, movedIndex } from "./references"

export type StructuralKind =
  | "insertRows"
  | "deleteRows"
  | "insertCols"
  | "deleteCols"
  | "moveRows"
  | "moveCols"

export interface StructuralOp {
  sheetIndex: number
  kind: StructuralKind
  /** Zero-based model index: row 0 is sheet row 1, column 0 is column A. */
  at: number
  count: number
  /** Moves only: the block goes before this index, counted before the move. */
  to?: number
  /** Content removed by a delete, kept so undo can put it back. */
  removedRows?: CellValue[][]
  /** Removed styles, keyed "rowOffset,colOffset" within the removed block. */
  removedStyles?: [string, CellStyle][]
  /**
   * The sheet layout before the op first ran. Shifting can drop things (a
   * merge or group inside a deleted band), so undo restores this instead of
   * shifting back.
   */
  layoutBefore?: SheetLayout
  /** Picture positions before the op, restored by undo like the layout. */
  imagesBefore?: SheetImage[]
  /** Formulas the op rewrote, with their text before, in post-op positions. */
  formulasBefore?: { sheetIndex: number; row: number; col: number; before: CellValue }[]
}

export interface StructuralTarget {
  colCount: number
  rows: CellValue[][]
  styles: Map<string, CellStyle>
  layout?: SheetLayout
}

function parseStyleKey(key: string): { row: number; col: number } {
  const comma = key.indexOf(",")
  return {
    row: Number(key.slice(0, comma)),
    col: Number(key.slice(comma + 1)),
  }
}

/**
 * Rebuild a style map with row/column indices shifted.
 *
 * `axis` selects which index moves; entries inside a removed band are dropped.
 */
function shiftStyles(
  styles: Map<string, CellStyle>,
  axis: "row" | "col",
  at: number,
  delta: number,
): Map<string, CellStyle> {
  const next = new Map<string, CellStyle>()
  styles.forEach((style, key) => {
    const { row, col } = parseStyleKey(key)
    const index = axis === "row" ? row : col

    if (index < at) {
      next.set(key, style)
      return
    }
    // Deleting: entries within [at, at - delta) disappear with the band.
    if (delta < 0 && index < at - delta) return

    const moved = index + delta
    next.set(axis === "row" ? `${moved},${col}` : `${row},${moved}`, style)
  })
  return next
}

/** The same shift, for the `sheetIndex:row,col` keys used by dirty tracking. */
export function shiftDirtyKeys(
  keys: Set<string>,
  sheetIndex: number,
  axis: "row" | "col",
  at: number,
  delta: number,
): Set<string> {
  const next = new Set<string>()
  keys.forEach((key) => {
    const colon = key.indexOf(":")
    const keySheet = Number(key.slice(0, colon))
    if (keySheet !== sheetIndex) {
      next.add(key)
      return
    }

    const { row, col } = parseStyleKey(key.slice(colon + 1))
    const index = axis === "row" ? row : col

    if (index < at) {
      next.add(key)
      return
    }
    if (delta < 0 && index < at - delta) return

    const moved = index + delta
    next.add(
      axis === "row"
        ? `${sheetIndex}:${moved},${col}`
        : `${sheetIndex}:${row},${moved}`,
    )
  })
  return next
}

export const moveOf = (op: StructuralOp): Move => ({ at: op.at, count: op.count, to: op.to ?? op.at })

function moveItems<T>(items: T[], { at, count, to }: Move): void {
  const block = items.splice(at, count)
  items.splice(to < at ? to : to - count, 0, ...block)
}

/** Dirty-cell keys follow a move, like shiftDirtyKeys for an insert or delete. */
export function moveDirtyKeys(
  keys: Set<string>,
  sheetIndex: number,
  axis: "row" | "col",
  move: Move,
): Set<string> {
  const next = new Set<string>()
  keys.forEach((key) => {
    const colon = key.indexOf(":")
    if (Number(key.slice(0, colon)) !== sheetIndex) {
      next.add(key)
      return
    }
    const { row, col } = parseStyleKey(key.slice(colon + 1))
    next.add(
      axis === "row"
        ? `${sheetIndex}:${movedIndex(row, move)},${col}`
        : `${sheetIndex}:${row},${movedIndex(col, move)}`,
    )
  })
  return next
}

function moveLayout(layout: SheetLayout, axis: "row" | "col", move: Move): SheetLayout {
  const isRow = axis === "row"
  const set = (s: Set<number>) => new Set([...s].map((i) => movedIndex(i, move)))
  const map = (m: Map<number, number>) => new Map([...m].map(([i, v]) => [movedIndex(i, move), v]))
  let filter = layout.filter
  if (filter) {
    if (isRow) filter = { ...filter, top: movedIndex(filter.top, move) }
    else {
      const [left, right] = moveRange(filter.left, filter.right, move)
      filter = { ...filter, left, right }
    }
  }
  return {
    ...layout,
    filter,
    merges: layout.merges.map((merge) => {
      const [start, end] = moveRange(...mergeSpan(merge, isRow), move)
      return isRow ? { ...merge, top: start, bottom: end } : { ...merge, left: start, right: end }
    }),
    rowLevels: isRow ? map(layout.rowLevels) : layout.rowLevels,
    hiddenRows: isRow ? set(layout.hiddenRows) : layout.hiddenRows,
    rowHeights: isRow ? map(layout.rowHeights) : layout.rowHeights,
    colLevels: isRow ? layout.colLevels : map(layout.colLevels),
    hiddenCols: isRow ? layout.hiddenCols : set(layout.hiddenCols),
    colWidths: isRow ? layout.colWidths : map(layout.colWidths),
    conditionalFormats: mapConditionalFormats(layout.conditionalFormats, (text) =>
      moveFormula(text, "", "", axis, move),
    ),
  }
}

function blankRow(width: number): CellValue[] {
  return new Array(width).fill(null)
}

/**
 * Apply a structural operation in place.
 *
 * Deletes record what they removed onto the returned op, so the caller can
 * store it for undo.
 */
export function applyStructural(
  target: StructuralTarget,
  op: StructuralOp,
): StructuralOp {
  const width = target.colCount
  const result: StructuralOp = { ...op }

  if (op.kind === "moveRows" || op.kind === "moveCols") {
    const axis = op.kind === "moveRows" ? "row" : "col"
    const move = moveOf(op)
    if (axis === "row") moveItems(target.rows, move)
    else target.rows.forEach((row) => moveItems(row, move))
    target.styles = new Map(
      [...target.styles].map(([key, style]) => {
        const { row, col } = parseStyleKey(key)
        const moved = axis === "row" ? `${movedIndex(row, move)},${col}` : `${row},${movedIndex(col, move)}`
        return [moved, style]
      }),
    )
    if (target.layout) target.layout = moveLayout(target.layout, axis, move)
    return result
  }

  switch (op.kind) {
    case "insertRows": {
      const inserted = Array.from({ length: op.count }, () => blankRow(width))
      target.rows.splice(op.at, 0, ...inserted)
      target.styles = shiftStyles(target.styles, "row", op.at, op.count)
      break
    }

    case "deleteRows": {
      const removedRows = target.rows.slice(op.at, op.at + op.count)
      const removedStyles: [string, CellStyle][] = []
      target.styles.forEach((style, key) => {
        const { row, col } = parseStyleKey(key)
        if (row >= op.at && row < op.at + op.count) {
          removedStyles.push([`${row - op.at},${col}`, style])
        }
      })

      target.rows.splice(op.at, op.count)
      target.styles = shiftStyles(target.styles, "row", op.at, -op.count)
      result.removedRows = removedRows
      result.removedStyles = removedStyles
      break
    }

    case "insertCols": {
      target.colCount += op.count
      target.rows.forEach((row) =>
        row.splice(op.at, 0, ...new Array(op.count).fill(null)),
      )
      target.styles = shiftStyles(target.styles, "col", op.at, op.count)
      break
    }

    case "deleteCols": {
      const removedRows = target.rows.map((row) =>
        row.slice(op.at, op.at + op.count),
      )
      const removedStyles: [string, CellStyle][] = []
      target.styles.forEach((style, key) => {
        const { row, col } = parseStyleKey(key)
        if (col >= op.at && col < op.at + op.count) {
          removedStyles.push([`${row},${col - op.at}`, style])
        }
      })

      target.colCount -= op.count
      target.rows.forEach((row) => row.splice(op.at, op.count))
      target.styles = shiftStyles(target.styles, "col", op.at, -op.count)
      result.removedRows = removedRows
      result.removedStyles = removedStyles
      break
    }
  }

  if (target.layout) target.layout = shiftLayout(target.layout, op)

  return result
}

function shiftIndex(index: number, at: number, delta: number): number | undefined {
  if (index < at) return index
  if (delta < 0 && index < at - delta) return undefined
  return index + delta
}

function shiftSet(set: Set<number>, at: number, delta: number): Set<number> {
  const next = new Set<number>()
  set.forEach((index) => {
    const moved = shiftIndex(index, at, delta)
    if (moved !== undefined) next.add(moved)
  })
  return next
}

function shiftMap(map: Map<number, number>, at: number, delta: number): Map<number, number> {
  const next = new Map<number, number>()
  map.forEach((value, index) => {
    const moved = shiftIndex(index, at, delta)
    if (moved !== undefined) next.set(moved, value)
  })
  return next
}

/**
 * Move everything in the layout that sits at or after the operation point.
 * Merges and filters entirely inside a deleted band go with it; callers have
 * already refused ops that would cut through a merge.
 */
function shiftLayout(layout: SheetLayout, op: StructuralOp): SheetLayout {
  const isRowAxis = op.kind === "insertRows" || op.kind === "deleteRows"
  const delta =
    op.kind === "insertRows" || op.kind === "insertCols" ? op.count : -op.count

  const merges: MergeRange[] = []
  for (const merge of layout.merges) {
    const [start, end] = mergeSpan(merge, isRowAxis)
    const newStart = shiftIndex(start, op.at, delta)
    const newEnd = shiftIndex(end, op.at, delta)
    if (newStart === undefined || newEnd === undefined) continue
    merges.push(
      isRowAxis
        ? { ...merge, top: newStart, bottom: newEnd }
        : { ...merge, left: newStart, right: newEnd },
    )
  }

  let filter = layout.filter
  if (filter) {
    if (isRowAxis) {
      const top = shiftIndex(filter.top, op.at, delta)
      filter = top === undefined ? null : { ...filter, top }
    } else {
      // A deleted edge column pulls the range in rather than dropping it.
      const left = shiftIndex(filter.left, op.at, delta) ?? op.at
      const right = shiftIndex(filter.right, op.at, delta) ?? op.at - 1
      filter = right < left ? null : { ...filter, left, right }
    }
  }

  return {
    ...layout,
    merges,
    filter,
    rowLevels: isRowAxis ? shiftMap(layout.rowLevels, op.at, delta) : layout.rowLevels,
    hiddenRows: isRowAxis ? shiftSet(layout.hiddenRows, op.at, delta) : layout.hiddenRows,
    colLevels: isRowAxis ? layout.colLevels : shiftMap(layout.colLevels, op.at, delta),
    hiddenCols: isRowAxis ? layout.hiddenCols : shiftSet(layout.hiddenCols, op.at, delta),
    rowHeights: isRowAxis ? shiftMap(layout.rowHeights, op.at, delta) : layout.rowHeights,
    colWidths: isRowAxis ? layout.colWidths : shiftMap(layout.colWidths, op.at, delta),
    conditionalFormats: shiftConditionalFormats(
      layout.conditionalFormats,
      isRowAxis ? "row" : "col",
      op.at,
      delta,
    ),
  }
}

function mergeSpan(merge: MergeRange, isRowAxis: boolean): [number, number] {
  return isRowAxis ? [merge.top, merge.bottom] : [merge.left, merge.right]
}

/**
 * True when the operation would cut through a merge: an insert strictly
 * inside it, or a delete covering part (not all) of it. Such ops are refused.
 */
export function splitsMerge(
  merges: readonly MergeRange[],
  kind: StructuralKind,
  at: number,
  count: number,
): boolean {
  const isRowAxis = kind === "insertRows" || kind === "deleteRows"
  const isInsert = kind === "insertRows" || kind === "insertCols"
  return merges.some((merge) => {
    const [start, end] = mergeSpan(merge, isRowAxis)
    if (isInsert) return start < at && at <= end
    const overlaps = start < at + count && at <= end
    const inside = at <= start && end < at + count
    return overlaps && !inside
  })
}

/** The operation that reverses `op`, including restoring removed content. */
export function invertStructural(op: StructuralOp): StructuralOp {
  switch (op.kind) {
    case "moveRows":
    case "moveCols":
      return { ...op, ...invertMove(moveOf(op)) }
    case "insertRows":
      return { ...op, kind: "deleteRows" }
    case "deleteRows":
      return { ...op, kind: "insertRows" }
    case "insertCols":
      return { ...op, kind: "deleteCols" }
    case "deleteCols":
      return { ...op, kind: "insertCols" }
  }
}

/**
 * Put back what a delete removed, after its inverse insert has made room.
 *
 * Returns the coordinates written, so the caller can mark them dirty: the
 * re-inserted band is blank in the file until these are patched back in.
 */
export function restoreRemoved(
  target: StructuralTarget,
  op: StructuralOp,
): { cells: { row: number; col: number }[]; styles: { row: number; col: number }[] } {
  const cells: { row: number; col: number }[] = []
  const styles: { row: number; col: number }[] = []

  // Branch on the axis, not the direction: undo hands us the *inverted* op, so
  // a row deletion arrives here as "insertRows" carrying the removed content.
  const isRowAxis = op.kind === "insertRows" || op.kind === "deleteRows"

  if (isRowAxis && op.removedRows) {
    op.removedRows.forEach((rowData, offset) => {
      const row = op.at + offset
      if (!target.rows[row]) return
      rowData.forEach((value, col) => {
        target.rows[row][col] = value
        cells.push({ row, col })
      })
    })
  }

  if (!isRowAxis) {
    if (op.removedRows) {
      op.removedRows.forEach((rowSlice, row) => {
        if (!target.rows[row]) return
        rowSlice.forEach((value, offset) => {
          const col = op.at + offset
          target.rows[row][col] = value
          cells.push({ row, col })
        })
      })
    }
  }

  if (op.removedStyles) {
    for (const [key, style] of op.removedStyles) {
      const { row, col } = parseStyleKey(key)
      const targetRow = isRowAxis ? op.at + row : row
      const targetCol = isRowAxis ? col : op.at + col
      target.styles.set(`${targetRow},${targetCol}`, { ...style })
      styles.push({ row: targetRow, col: targetCol })
    }
  }

  return { cells, styles }
}
