# XLSX Viewer

Live, read-only viewer for `.xlsx`, `.xlsm`, and `.csv` files inside Obsidian.

Open a spreadsheet in your vault and see it rendered as an HTML table with its original formatting. Edit the file in Excel, Numbers, or LibreOffice; the view auto-updates within milliseconds. Select cell ranges with the mouse and copy them with `Cmd+C` — paste outside Obsidian as TSV, paste inside an Obsidian note as a markdown table.

## Features

- Renders `.xlsx`, `.xlsm`, and `.csv` as a faithful HTML grid
- Preserves Excel formatting: currency, percent, dates, fills, font colors, bold, italic, underline, borders, alignment, merged cells
- **Live updates**: watches the source file on disk; when Excel saves, the view re-renders in place without losing scroll position
- **Cell-range selection**: drag to select a rectangle, shift-click to extend, click row/column headers to select whole rows/columns
- **Smart copy**: `Cmd+C` writes both tab-separated values (for external apps) and an HTML table (Obsidian converts it to a markdown table on paste)
- **Column / row resize**: drag from any cell edge near a column or row boundary; double-click to auto-fit
- Multi-sheet workbooks get tabs at the bottom for switching
- Renders empty / corrupt / password-protected files with a useful message instead of a blank pane
- **Never writes to disk.** The plugin is read-only at the OS level; your source file is untouched.

## What it does NOT do

- Editing cells (use Excel or Numbers — changes auto-refresh in the viewer)
- Charts, images, pivot tables, drawings, conditional formatting
- Cell comments / threaded comments
- Frozen column panes (the column header row is sticky; column-1 freezing is not)
- Mobile (desktop-only)

To edit a file, open it in Excel / Numbers / LibreOffice / etc. The viewer will pick up the change on save.

## Installation

### Manual

1. Download `main.js`, `manifest.json`, and `styles.css` from the [latest release](https://github.com/lucasfeuser/obsidian-xlsx-viewer/releases/latest)
2. Create a folder `xlsx-viewer` in your vault's `.obsidian/plugins/` directory
3. Drop the three files in
4. Restart Obsidian and enable the plugin in Settings → Community plugins

### Via BRAT

Add `lucasfeuser/obsidian-xlsx-viewer` as a beta plugin in [BRAT](https://github.com/TfTHacker/obsidian42-brat).

### Coexistence with the Univer plugin

The `dream-num/obsidian-univer` plugin also claims `.xlsx`. Obsidian can only route a file extension to one handler at a time. Disable Univer before enabling XLSX Viewer (or vice versa).

## Usage

Just open a spreadsheet file from the file explorer. Everything else is implicit:

- Drag-select cells → highlight a range
- Shift-click → extend the range
- Cmd+C → copy (TSV externally, markdown table in Obsidian)
- Click a row number → select the whole row
- Click a column letter (A, B, ...) → select the whole column
- Click the top-left corner cell → select everything
- Hover near a column or row boundary → cursor becomes `col-resize` / `row-resize`; drag to resize, double-click to auto-fit
- Multi-sheet file → click the tabs at the bottom to switch sheets
- Edit the file in Excel and save → view re-renders within ~150ms

## Architecture (for the curious)

- **Parser**: [ExcelJS](https://github.com/exceljs/exceljs) for `.xlsx`/`.xlsm`, plus [numfmt](https://github.com/borgar/numfmt) for applying Excel number-format codes. Inline CSV parser for `.csv`.
- **Renderer**: plain HTML `<table>` built from a normalized `SheetSnapshot[]`. On file changes, a row-level diff patches only the rows that actually changed, so scroll position survives small edits.
- **Selection**: native mouse events on the table with a body-level data attribute that controls cursor and selection state.
- **No React, no virtual DOM, no spreadsheet engine.** Just TypeScript and the DOM.

## Development

```bash
git clone https://github.com/lucasfeuser/obsidian-xlsx-viewer
cd obsidian-xlsx-viewer
npm install
npm run build
ln -s "$(pwd)" /path/to/your/vault/.obsidian/plugins/xlsx-viewer
```

Then enable the plugin in Settings → Community plugins.

### Test fixtures

Synthetic fixtures used for verification live in `fixtures/`. Regenerate them:

```bash
pip install xlsxwriter
python3 scripts/build-fixtures.py
```

## Known limitations

- **Large files (~5K+ rows)** can feel sluggish because every cell is rendered to the DOM. Virtualizing would break the "select across the whole sheet with native browser selection" feature, so it's an explicit trade-off.
- **Dates** display in the local timezone (matches what Excel itself displays).
- **Cell comments, charts, and conditional formatting** are silently ignored — cells render with their underlying values only.

## License

[MIT](./LICENSE)
