/**
 * Fill: extend a block of cells along one axis, as the fill handle, Ctrl+D and
 * Ctrl+R do. Two or more numbers continue their step (1, 2 → 3, 4); anything
 * else repeats. The caller moves formulas (it knows the sheet positions) and
 * copies the format of `index`.
 */

import { CellValue } from "./model"

/**
 * The value at `offset` along a line whose source cells are `source`: offset 0
 * is the first source cell, negative offsets fill backwards. `index` is the
 * source cell it repeats.
 */
export function fillValue(source: CellValue[], offset: number): { value: CellValue; index: number } {
  const k = source.length
  const index = ((offset % k) + k) % k
  if (k >= 2 && source.every((v) => typeof v === "number")) {
    const first = source[0] as number
    const step = ((source[k - 1] as number) - first) / (k - 1)
    // Rounded so 0.1 steps don't print 0.30000000000000004.
    return { value: Number((first + offset * step).toPrecision(12)), index }
  }
  return { value: source[index], index }
}
