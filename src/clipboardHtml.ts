/**
 * The HTML flavour of a copy. Google Sheets and Excel read merges (colspan /
 * rowspan), fonts, colours, alignment, wrap, borders and sizes from an HTML
 * table on the clipboard; plain TSV carries values only.
 */
import { CellStyle, MergeRange, isSafeFontName } from "./model"

export interface HtmlCell {
  text: string
  style?: CellStyle
}

/** shortcut: bigger copies go out as TSV only, to keep the clipboard small; raise if whole-sheet copies to Sheets need formats. */
export const HTML_CELL_LIMIT = 100_000

const HEX = /^#[0-9a-f]{3,8}$/i

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
}

function styleCss(style: CellStyle | undefined): string {
  if (!style) return ""
  let css = ""
  // Checked again here: the name sits inside the style attribute.
  if (isSafeFontName(style.fontName)) css += `font-family:'${style.fontName}';`
  if (Number(style.fontSize) > 0) css += `font-size:${Number(style.fontSize)}pt;`
  if (style.bold) css += "font-weight:bold;"
  if (style.italic) css += "font-style:italic;"
  if (style.underline) css += "text-decoration:underline;"
  if (style.fontColor && HEX.test(style.fontColor)) css += `color:${style.fontColor};`
  if (style.bgColor && HEX.test(style.bgColor)) css += `background-color:${style.bgColor};`
  if (style.align) css += `text-align:${style.align};`
  if (style.valign) css += `vertical-align:${style.valign};`
  if (style.wrap) css += "white-space:normal;overflow-wrap:break-word;"
  const borders = style.borders
  if (borders) {
    for (const edge of ["top", "right", "bottom", "left"] as const) {
      if (borders[edge]) css += `border-${edge}:1px solid #000000;`
    }
  }
  return css
}

/**
 * A table for `cells` (rows of the copied box). `merges` are in box
 * coordinates and already clipped to it; covered cells are left out, as
 * colspan/rowspan expect. Sizes are px, undefined for the default.
 */
export function clipboardHtml(
  cells: HtmlCell[][],
  merges: MergeRange[],
  colWidths: (number | undefined)[] = [],
  rowHeights: (number | undefined)[] = [],
): string {
  const anchors = new Map<string, MergeRange>()
  const covered = new Set<string>()
  for (const merge of merges) {
    anchors.set(`${merge.top},${merge.left}`, merge)
    for (let r = merge.top; r <= merge.bottom; r++) {
      for (let c = merge.left; c <= merge.right; c++) {
        if (r !== merge.top || c !== merge.left) covered.add(`${r},${c}`)
      }
    }
  }

  const width = cells.reduce((max, row) => Math.max(max, row.length), 0)
  let html = '<meta charset="utf-8"><table style="border-collapse:collapse"><colgroup>'
  for (let c = 0; c < width; c++) {
    const w = colWidths[c]
    html += w ? `<col width="${Math.round(w)}">` : "<col>"
  }
  html += "</colgroup><tbody>"

  cells.forEach((row, r) => {
    const h = rowHeights[r]
    html += h ? `<tr style="height:${Math.round(h)}px">` : "<tr>"
    for (let c = 0; c < width; c++) {
      if (covered.has(`${r},${c}`)) continue
      const cell = row[c]
      const merge = anchors.get(`${r},${c}`)
      let attrs = ""
      if (merge && merge.right > merge.left) attrs += ` colspan="${merge.right - merge.left + 1}"`
      if (merge && merge.bottom > merge.top) attrs += ` rowspan="${merge.bottom - merge.top + 1}"`
      const css = styleCss(cell?.style)
      if (css) attrs += ` style="${css}"`
      html += `<td${attrs}>${escapeHtml(cell?.text ?? "").replace(/\r?\n/g, "<br>")}</td>`
    }
    html += "</tr>"
  })
  return html + "</tbody></table>"
}
