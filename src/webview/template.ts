// Modified by the SheetCraft contributors in 2026 from Excel Lite 2.1.3 (Apache-2.0); see NOTICE.
/**
 * Static markup for the webview shell; all data arrives by postMessage.
 *
 * Icons are inline SVG rather than glyphs: the alignment controls in
 * particular are indistinguishable as unicode characters.
 */

const icon = (paths: string) =>
  `<svg class="ico" viewBox="0 0 16 16" width="15" height="15" aria-hidden="true">${paths}</svg>`

const bars = (widths: [number, number, number, number], anchor: "l" | "c" | "r") =>
  widths
    .map((width, index) => {
      const y = 3 + index * 3
      const x = anchor === "l" ? 2 : anchor === "r" ? 14 - width : (16 - width) / 2
      return `<rect x="${x}" y="${y}" width="${width}" height="1.6" rx="0.6"/>`
    })
    .join("")

const ICONS = {
  undo: icon(
    '<path d="M3.5 7.5h6a3 3 0 0 1 0 6H7" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/><path d="M6 4.5 3 7.5l3 3" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>',
  ),
  redo: icon(
    '<path d="M12.5 7.5h-6a3 3 0 0 0 0 6H9" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/><path d="M10 4.5l3 3-3 3" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>',
  ),
  alignLeft: icon(bars([12, 8, 12, 7], "l")),
  alignCenter: icon(bars([12, 8, 12, 7], "c")),
  alignRight: icon(bars([12, 8, 12, 7], "r")),
  clearFormat: icon(
    '<path d="M6 12.5h7" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/><path d="M9.2 3.2 4 8.4l2.6 2.6h2.2l4.4-4.4z" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/>',
  ),
  search: icon(
    '<circle cx="7" cy="7" r="4" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="m10.2 10.2 3 3" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/>',
  ),
  save: icon(
    '<path d="M3 3h8l2 2v8H3z" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/><path d="M5.5 3v3.5h5V3M5 13v-3.5h6V13" fill="none" stroke="currentColor" stroke-width="1.3"/>',
  ),
  more: icon(
    '<circle cx="3.5" cy="8" r="1.2"/><circle cx="8" cy="8" r="1.2"/><circle cx="12.5" cy="8" r="1.2"/>',
  ),
  merge: icon(
    '<path d="M2.5 3v10M13.5 3v10" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"/><path d="M4.5 8h7M6.5 6l-2 2 2 2M9.5 6l2 2-2 2" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/>',
  ),
  filter: icon('<path d="M2 3h12l-4.6 5.4V13l-2.8-1.4V8.4z" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/>'),
  freeze: icon(
    '<rect x="2.5" y="2.5" width="11" height="11" rx="1" fill="none" stroke="currentColor" stroke-width="1.3"/><path d="M2.5 6.5h11M6.5 2.5v11" stroke="currentColor" stroke-width="2"/>',
  ),
  group: icon(
    '<path d="M4 3H3v10h1" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"/><path d="M7 5h6M7 8h6M7 11h6" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"/>',
  ),
  borders: icon(
    '<rect x="2.5" y="2.5" width="11" height="11" fill="none" stroke="currentColor" stroke-width="1.3"/><path d="M2.5 8h11M8 2.5v11" stroke="currentColor" stroke-width="1" stroke-dasharray="1.5 1.2"/>',
  ),
  valign: icon(
    '<path d="M2.5 13.5h11" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/><path d="M8 2.5v8M5 7.5l3 3 3-3" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>',
  ),
  wrap: icon(
    '<path d="M2.5 3.5v9M13.5 3.5v9" stroke="currentColor" stroke-width="1.3" stroke-linecap="round"/><path d="M4.5 6h5a2 2 0 0 1 0 4H7M8.2 8.6 6.8 10l1.4 1.4" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/>',
  ),
  chevron: icon(
    '<path d="m5 6.5 3 3 3-3" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>',
  ),
}

export const bodyHtml = `
<div class="toolbar" role="toolbar" aria-label="Spreadsheet tools">
    <div class="group">
        <button id="undoBtn" class="icon-btn" title="Undo (Ctrl+Z)" aria-label="Undo">${ICONS.undo}</button>
        <button id="redoBtn" class="icon-btn" title="Redo (Ctrl+Y)" aria-label="Redo">${ICONS.redo}</button>
    </div>

    <span class="divider fmt-only"></span>

    <div class="group fmt-only">
        <button id="currencyBtn" class="icon-btn text-btn" title="Format as currency" aria-label="Format as currency">$</button>
        <button id="percentBtn" class="icon-btn text-btn" title="Format as percent" aria-label="Format as percent">%</button>
        <button id="decreaseDecimalsBtn" class="icon-btn text-btn small-text" title="Decrease decimal places" aria-label="Decrease decimal places">.0&#8592;</button>
        <button id="increaseDecimalsBtn" class="icon-btn text-btn small-text" title="Increase decimal places" aria-label="Increase decimal places">.00&#8594;</button>
        <button id="numFmtBtn" class="icon-btn menu-btn text-btn small-text" title="More formats" aria-label="More formats" aria-haspopup="menu">123${ICONS.chevron}</button>
    </div>

    <span class="divider fmt-only"></span>

    <div class="group font-group fmt-only">
        <input id="fontName" class="font-name" list="fontNames" spellcheck="false" maxlength="63" title="Font" aria-label="Font">
        <datalist id="fontNames">
            <option value="Arial"></option>
            <option value="Calibri"></option>
            <option value="Cambria"></option>
            <option value="Comic Sans MS"></option>
            <option value="Consolas"></option>
            <option value="Courier New"></option>
            <option value="Georgia"></option>
            <option value="Segoe UI"></option>
            <option value="Tahoma"></option>
            <option value="Times New Roman"></option>
            <option value="Trebuchet MS"></option>
            <option value="Verdana"></option>
        </datalist>
    </div>

    <span class="divider fmt-only"></span>

    <div class="group font-group fmt-only">
        <button id="fontSizeDownBtn" class="icon-btn" title="Decrease font size" aria-label="Decrease font size">&#8722;</button>
        <input id="fontSize" class="font-size" type="number" min="1" max="409" step="0.5" list="fontSizes" title="Font size" aria-label="Font size">
        <datalist id="fontSizes">
            ${[6, 7, 8, 9, 10, 11, 12, 14, 18, 24, 36].map((size) => `<option value="${size}"></option>`).join("")}
        </datalist>
        <button id="fontSizeUpBtn" class="icon-btn" title="Increase font size" aria-label="Increase font size">+</button>
    </div>

    <span class="divider fmt-only"></span>

    <div class="group fmt-only">
        <button id="boldBtn" class="icon-btn text-btn" title="Bold (Ctrl+B)" aria-label="Bold"><b>B</b></button>
        <button id="italicBtn" class="icon-btn text-btn" title="Italic (Ctrl+I)" aria-label="Italic"><i>I</i></button>
        <button id="underlineBtn" class="icon-btn text-btn" title="Underline (Ctrl+U)" aria-label="Underline"><u>U</u></button>
    </div>

    <span class="divider fmt-only"></span>

    <div class="group fmt-only">
        <div class="split" title="Text colour">
            <button id="fontColorBtn" class="icon-btn split-main" aria-label="Apply text colour">
                <span class="swatch-glyph">A</span>
                <span class="swatch-bar" id="fontColorBar"></span>
            </button>
            <label class="split-arrow" title="Choose text colour">
                ${ICONS.chevron}
                <input type="color" id="fontColor" value="#c00000" aria-label="Text colour">
            </label>
        </div>
        <div class="split" title="Fill colour">
            <button id="fillBtn" class="icon-btn split-main" aria-label="Apply fill colour">
                <span class="swatch-glyph fill-glyph"></span>
                <span class="swatch-bar" id="fillColorBar"></span>
            </button>
            <label class="split-arrow" title="Choose fill colour">
                ${ICONS.chevron}
                <input type="color" id="fillColor" value="#ffd966" aria-label="Fill colour">
            </label>
        </div>
    </div>

    <span class="divider fmt-only"></span>

    <div class="group fmt-only">
        <button id="alignLeftBtn" class="icon-btn" title="Align left" aria-label="Align left">${ICONS.alignLeft}</button>
        <button id="alignCenterBtn" class="icon-btn" title="Align centre" aria-label="Align centre">${ICONS.alignCenter}</button>
        <button id="alignRightBtn" class="icon-btn" title="Align right" aria-label="Align right">${ICONS.alignRight}</button>
        <button id="valignBtn" class="icon-btn menu-btn" title="Vertical align" aria-label="Vertical align" aria-haspopup="menu">${ICONS.valign}${ICONS.chevron}</button>
        <button id="wrapBtn" class="icon-btn menu-btn" title="Text wrapping" aria-label="Text wrapping" aria-haspopup="menu">${ICONS.wrap}${ICONS.chevron}</button>
    </div>

    <span class="divider"></span>

    <div class="group">
        <button id="bordersBtn" class="icon-btn menu-btn fmt-only" title="Borders" aria-label="Borders" aria-haspopup="menu">${ICONS.borders}${ICONS.chevron}</button>
        <div class="split fmt-only" title="Merge cells">
            <button id="mergeBtn" class="icon-btn split-main" aria-label="Merge cells">${ICONS.merge}</button>
            <button id="mergeMenuBtn" class="split-arrow" title="Merge options" aria-label="Merge options" aria-haspopup="menu">${ICONS.chevron}</button>
        </div>
        <button id="freezeBtn" class="icon-btn menu-btn" title="Freeze rows and columns" aria-label="Freeze" aria-haspopup="menu">${ICONS.freeze}${ICONS.chevron}</button>
        <button id="groupBtn" class="icon-btn menu-btn fmt-only" title="Group rows and columns" aria-label="Group" aria-haspopup="menu">${ICONS.group}${ICONS.chevron}</button>
        <button id="filterBtn" class="icon-btn" title="Create a filter" aria-label="Create a filter" aria-pressed="false">${ICONS.filter}</button>
    </div>

    <span class="divider"></span>

    <button id="clearFormatBtn" class="icon-btn fmt-only" title="Clear formatting from the selection" aria-label="Clear formatting">${ICONS.clearFormat}</button>
    <button id="findBtn" class="icon-btn" title="Find and replace (Ctrl+F)" aria-label="Find and replace">${ICONS.search}</button>

    <span class="spacer"></span>

    <button id="saveBtn" class="labelled" title="Save (Ctrl+S)">${ICONS.save}<span>Save</span></button>
    <label class="toggle" title="Save automatically after every change">
        <input type="checkbox" id="autoSaveToggle">
        <span class="track"><span class="thumb"></span></span>
        <span class="toggle-label">Auto</span>
    </label>
    <button id="moreBtn" class="icon-btn" title="More actions" aria-label="More actions" aria-haspopup="menu">${ICONS.more}</button>
</div>

<div class="formula-bar">
    <span class="cell-ref" id="cellRef"></span>
    <span class="fx" aria-hidden="true">fx</span>
    <textarea id="formulaInput" rows="1" spellcheck="false" aria-label="Cell contents"
           placeholder="Select a cell to see its contents" disabled></textarea>
</div>

<div class="find-panel hidden" id="findPanel" role="search">
    <div class="find-field">
        <input type="text" id="findInput" placeholder="Find" spellcheck="false" aria-label="Find">
        <button id="matchCase" class="chip" title="Match case" aria-pressed="false">Aa</button>
        <button id="wholeCell" class="chip" title="Match entire cell contents" aria-pressed="false">Cell</button>
        <button id="allSheets" class="chip" title="Search all sheets" aria-pressed="false">All sheets</button>
    </div>
    <span class="find-count" id="findCount"></span>
    <button id="findPrev" class="icon-btn" title="Previous match (Shift+Enter)" aria-label="Previous match">&#8593;</button>
    <button id="findNext" class="icon-btn" title="Next match (Enter)" aria-label="Next match">&#8595;</button>
    <input type="text" id="replaceInput" placeholder="Replace with" spellcheck="false" aria-label="Replace with">
    <button id="replaceOne" title="Replace this match">Replace</button>
    <button id="replaceAll" title="Replace every match">All</button>
    <span class="spacer"></span>
    <button id="findClose" class="icon-btn" title="Close (Escape)" aria-label="Close find">&#10005;</button>
</div>

<div class="grid-container" id="grid" tabindex="0">
    <table id="dataTable">
        <thead id="gridHead"></thead>
        <tbody id="gridBody"></tbody>
    </table>
    <div id="loading">Loading&#8230;</div>
</div>

<div class="sheet-tabs hidden" id="sheetTabs" role="tablist"></div>
<input type="color" id="tabColor" tabindex="-1" aria-label="Sheet tab colour">

<div class="status-bar">
    <span id="selInfo"></span>
    <span id="agg" class="hidden"></span>
    <span class="spacer"></span>
    <span id="sheetName" class="sheet-name hidden"></span>
    <span id="rowCount"></span>
</div>
`
