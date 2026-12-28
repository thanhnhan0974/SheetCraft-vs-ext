import { dom } from "./render"
import { rowTop, state } from "./state"
import type { ViewImage } from "./protocol"

const layer = document.createElement("div")
const sources = new Map<string, string>()
let images: ViewImage[] = []

export function addImageSources(added: Record<string, string>) {
  for (const [id, src] of Object.entries(added)) sources.set(id, src)
  drawImages()
}

export function setImages(next: ViewImage[]) {
  images = next
  layer.replaceChildren(
    ...images.map((image) => {
      const element = document.createElement("img")
      element.className = "sheet-image"
      element.alt = "Picture"
      element.dataset.id = image.id
      return element
    }),
  )
  if (!layer.isConnected) dom.grid.appendChild(layer)
}

/** The topmost picture under a point; they let clicks through, so hit-test. */
export function imageAt(x: number, y: number): string | undefined {
  const hit = [...layer.children].reverse().find((element) => {
    const box = element.getBoundingClientRect()
    return x >= box.left && x < box.right && y >= box.top && y < box.bottom
  })
  return (hit as HTMLElement | undefined)?.dataset.id
}

/** Left edge of a column; a hidden one collapses onto the next shown. */
function columnLeft(col: number): number {
  const headers = dom.head.querySelectorAll<HTMLElement>("th.col-letter")
  for (const th of headers) {
    if (Number(th.dataset.col) >= col) return th.offsetLeft
  }
  const last = headers[headers.length - 1]
  return last ? last.offsetLeft + last.offsetWidth : 0
}

export function drawImages() {
  const frozenTop = rowTop(state.frozenRows)
  const headHeight = dom.head.offsetHeight
  images.forEach((image, i) => {
    const element = layer.children[i] as HTMLImageElement
    const src = sources.get(image.id)
    if (src && element.getAttribute("src") !== src) element.src = src
    const { from, to } = image
    // Pictures on frozen rows stay put, above the sticky header.
    const pinned = from.row < state.frozenRows
    const top = (row: number) =>
      headHeight + rowTop(row) - frozenTop + (pinned ? dom.grid.scrollTop : 0)
    const x = columnLeft(from.col) + from.dx
    const y = top(from.row) + from.dy
    element.style.left = `${x}px`
    element.style.top = `${y}px`
    element.style.width = `${to ? columnLeft(to.col) + to.dx - x : image.width}px`
    element.style.height = `${to ? top(to.row) + to.dy - y : image.height}px`
    element.style.zIndex = pinned ? "31" : "8"
  })
}
