import { test, describe } from "node:test"
import assert from "node:assert/strict"

import { clipboardHtml } from "../clipboardHtml"

describe("clipboardHtml", () => {
  test("a merge becomes colspan/rowspan and its covered cells are left out", () => {
    const html = clipboardHtml(
      [
        [{ text: "Title" }, { text: "" }, { text: "x" }],
        [{ text: "" }, { text: "" }, { text: "y" }],
      ],
      [{ top: 0, left: 0, bottom: 1, right: 1 }],
    )
    assert.match(html, /<td colspan="2" rowspan="2">Title<\/td><td>x<\/td><\/tr><tr><td>y<\/td>/)
    assert.equal(html.match(/<td/g)!.length, 3)
  })

  test("formats, sizes and line breaks are carried; text is escaped", () => {
    const html = clipboardHtml(
      [[{ text: "<b>a&b</b>\nnext", style: { bold: true, bgColor: "#FFC7CE", fontColor: "#9C0006", align: "center", wrap: true, borders: { top: true } } }]],
      [],
      [120],
      [40],
    )
    assert.match(html, /<col width="120">/)
    assert.match(html, /<tr style="height:40px">/)
    assert.match(html, /font-weight:bold;color:#9C0006;background-color:#FFC7CE;text-align:center;white-space:normal;/)
    assert.match(html, /border-top:1px solid #000000;/)
    assert.match(html, />&lt;b&gt;a&amp;b&lt;\/b&gt;<br>next<\/td>/)
  })

  test("a colour that is not hex never reaches the style attribute", () => {
    const html = clipboardHtml([[{ text: "a", style: { bgColor: 'red;" onmouseover="x' } }]], [])
    assert.doesNotMatch(html, /onmouseover/)
  })

  test("a font name and size are carried in points; an unsafe name is dropped", () => {
    const html = clipboardHtml([[
      { text: "a", style: { fontName: "Times New Roman", fontSize: 18 } },
      { text: "b", style: { fontName: "x';}\" onclick=\"y" } },
    ]], [])
    assert.match(html, /font-family:'Times New Roman';font-size:18pt;/)
    assert.doesNotMatch(html, /onclick/)
  })
})
