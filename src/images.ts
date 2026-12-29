/**
 * Pictures embedded in a sheet, for display. The file's own drawing is what
 * gets saved (ExcelJS carries it over); only its position is ever changed.
 */
import type ExcelJS from "exceljs"

export interface ImageAnchor {
  /** 0-based cell, and the offset into it in px. */
  row: number
  col: number
  dx: number
  dy: number
}

export interface SheetImage {
  /** Position among the worksheet's pictures, to find it again when saving. */
  index: number
  from: ImageAnchor
  /** Stretches to this anchor; without it, `width` x `height` applies. */
  to?: ImageAnchor
  width?: number
  height?: number
  src: string
}

const EMU_PER_PX = 9525
// Only formats the webview draws; the type is never taken from the file as is.
const MIME: Record<string, string> = { png: "image/png", jpeg: "image/jpeg", gif: "image/gif" }

type RawAnchor = { nativeRow: number; nativeCol: number; nativeRowOff: number; nativeColOff: number }

const anchor = (raw: RawAnchor): ImageAnchor => ({
  row: raw.nativeRow,
  col: raw.nativeCol,
  dx: Math.round(raw.nativeColOff / EMU_PER_PX),
  dy: Math.round(raw.nativeRowOff / EMU_PER_PX),
})

export function readImages(workbook: ExcelJS.Workbook, worksheet: ExcelJS.Worksheet): SheetImage[] {
  const images: SheetImage[] = []
  for (const [index, { imageId, range }] of worksheet.getImages().entries()) {
    const media = workbook.getImage(Number(imageId))
    const mime = media && MIME[media.extension]
    const { tl, br, ext } = range as unknown as {
      tl?: RawAnchor
      br?: RawAnchor
      ext?: { width: number; height: number }
    }
    if (!mime || !media.buffer || !tl || (!br && !ext)) continue
    images.push({
      index,
      from: anchor(tl),
      ...(br ? { to: anchor(br) } : { width: ext!.width, height: ext!.height }),
      src: `data:${mime};base64,${Buffer.from(media.buffer as ArrayBuffer).toString("base64")}`,
    })
  }
  return images
}

/**
 * A picture follows the line its top-left corner is on, and keeps its span.
 * `lineOf` says where that line went.
 */
export function shiftImages(images: SheetImage[], axis: "row" | "col", lineOf: (line: number) => number): SheetImage[] {
  return images.map((image) => {
    const at = lineOf(image.from[axis])
    const from = { ...image.from, [axis]: at }
    const to = image.to && { ...image.to, [axis]: at + image.to[axis] - image.from[axis] }
    return { ...image, from, to }
  })
}

/** Put the worksheet's own anchors, which are what gets saved, where the model has them. */
export function placeImages(worksheet: ExcelJS.Worksheet, images: SheetImage[]) {
  const media = worksheet.getImages()
  for (const { index, from, to } of images) {
    const { tl, br } = (media[index]?.range ?? {}) as unknown as { tl?: RawAnchor; br?: RawAnchor }
    if (!tl) continue
    tl.nativeRow = from.row
    tl.nativeCol = from.col
    if (br && to) {
      br.nativeRow = to.row
      br.nativeCol = to.col
    }
  }
}
