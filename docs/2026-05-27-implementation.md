# obsidian-xlsx-viewer Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Ship v0.1.0 of a live, read-only Obsidian plugin that renders `.xlsx`/`.xlsm`/`.csv` files as a faithful HTML table, re-rendering automatically when the source file changes on disk, with native text selection for copy/paste.

**Architecture:** Plain TypeScript Obsidian plugin extending `TextFileView`. SheetJS (`xlsx` package) parses bytes into normalized `SheetSnapshot[]`. A renderer builds an HTML `<table>` on first open, and on subsequent file changes performs a row-level diff to patch only changed `<tr>` nodes. A tab bar at the bottom switches between sheets. No save path, no edit handling. See [docs/2026-05-27-design.md](./2026-05-27-design.md) for the full spec.

**Tech Stack:** TypeScript, esbuild, SheetJS (`xlsx`), Obsidian Plugin API. Test fixtures generated via Python + xlsxwriter.

---

## Pre-flight

This plan executes inside `/Users/lucasfeuser/Projects/obsidian-plugins/xlsx-viewer/`. The directory already exists with:
- `.git/` — initialized, on `main` branch, one commit (the design spec)
- `docs/2026-05-27-design.md` — the approved spec
- `docs/2026-05-27-implementation.md` — this plan

The plugin templates Lucas keeps live at `/Users/lucasfeuser/Projects/obsidian-plugins/templates/`. They include `manifest.json`, `package.json`, `tsconfig.json`, `esbuild.config.mjs`, `versions.json`, `LICENSE`, `README.md`, `.gitignore`, and `src/main.ts` (stub).

The existing `univer` plugin in Lucas's `buy-biz` vault claims `.xlsx`. Lucas will disable it before testing this one. No code coordination needed.

---

## File Structure

```
xlsx-viewer/
├── manifest.json              ← from template, placeholders replaced
├── package.json               ← from template, placeholders replaced
├── tsconfig.json              ← from template, unchanged
├── esbuild.config.mjs         ← from template, unchanged
├── versions.json              ← from template, unchanged
├── .gitignore                 ← from template, unchanged
├── README.md                  ← written from scratch
├── LICENSE                    ← from template, year/name updated
├── styles.css                 ← new
├── main.js                    ← built output (gitignored)
├── docs/
│   ├── 2026-05-27-design.md          (exists)
│   └── 2026-05-27-implementation.md  (this file)
├── fixtures/                  ← committed test xlsx/csv files
│   ├── simple-single-sheet.xlsx
│   ├── currency-test.xlsx
│   ├── multi-sheet.xlsx
│   ├── merged-cells.xlsx
│   ├── large-5k-rows.xlsx
│   ├── formulas.xlsx
│   ├── dates-times.xlsx
│   ├── borders-colors-fonts.xlsx
│   ├── live-edit-test.xlsx
│   ├── inserted-row-test.xlsx
│   ├── empty.xlsx
│   ├── corrupt.xlsx
│   ├── simple.csv
│   └── utf8-csv.csv
├── scripts/
│   └── build-fixtures.py      ← Python generator for fixtures
└── src/
    ├── types.ts               ← shared types + VIEW_TYPE / SUPPORTED_EXTS constants
    ├── parser.ts              ← parseXlsx(bytes) → ParseResult
    ├── tabs.ts                ← renderTabs(container, sheets, activeIndex, onSwitch)
    ├── renderer.ts            ← build() and diff() — DOM construction + patching
    ├── view.ts                ← XlsxViewerView extends TextFileView
    └── main.ts                ← XlsxViewerPlugin extends Plugin
```

Source files are implemented bottom-up: `types` → `parser` → `tabs` → `renderer` → `view` → `main`. Each task ends with `npx tsc -noEmit` to verify types compile before committing.

---

## Task 1: Scaffold from templates

**Files:**
- Copy from `/Users/lucasfeuser/Projects/obsidian-plugins/templates/`:
  - `manifest.json`, `package.json`, `tsconfig.json`, `esbuild.config.mjs`, `versions.json`, `.gitignore`, `LICENSE`, `README.md`, `src/main.ts`

- [ ] **Step 1: Copy template files (preserve existing docs/ and .git/)**

```bash
cd /Users/lucasfeuser/Projects/obsidian-plugins/xlsx-viewer
cp ../templates/manifest.json .
cp ../templates/package.json .
cp ../templates/tsconfig.json .
cp ../templates/esbuild.config.mjs .
cp ../templates/versions.json .
cp ../templates/.gitignore .
cp ../templates/LICENSE .
cp ../templates/README.md .
mkdir -p src
cp ../templates/src/main.ts src/main.ts
ls -la
```

Expected: `manifest.json`, `package.json`, `tsconfig.json`, `esbuild.config.mjs`, `versions.json`, `.gitignore`, `LICENSE`, `README.md`, `src/`, `docs/`, `.git/` all visible.

- [ ] **Step 2: Rewrite manifest.json with real values**

```bash
cat > manifest.json << 'EOF'
{
  "id": "xlsx-viewer",
  "name": "XLSX Viewer",
  "version": "0.1.0",
  "minAppVersion": "1.1.0",
  "description": "Live, read-only viewer for .xlsx, .xlsm, and .csv files. Watches the source file for changes and re-renders in place. Cell text is selectable for copy and paste.",
  "author": "Lucas Feuser",
  "authorUrl": "https://github.com/lucasfeuser",
  "isDesktopOnly": true
}
EOF
```

- [ ] **Step 3: Rewrite package.json with real values + xlsx dep**

```bash
cat > package.json << 'EOF'
{
  "name": "xlsx-viewer",
  "version": "0.1.0",
  "description": "Live, read-only viewer for .xlsx, .xlsm, and .csv files in Obsidian.",
  "main": "main.js",
  "scripts": {
    "dev": "node esbuild.config.mjs",
    "build": "tsc -noEmit -skipLibCheck && node esbuild.config.mjs production",
    "typecheck": "tsc -noEmit -skipLibCheck"
  },
  "keywords": ["obsidian", "xlsx", "spreadsheet", "viewer"],
  "author": "Lucas Feuser",
  "license": "MIT",
  "devDependencies": {
    "@types/node": "^22.0.0",
    "builtin-modules": "^4.0.0",
    "esbuild": "^0.24.0",
    "obsidian": "latest",
    "tslib": "^2.7.0",
    "typescript": "^5.6.0"
  },
  "dependencies": {
    "xlsx": "^0.18.5"
  }
}
EOF
```

- [ ] **Step 4: Update LICENSE with current year + author**

```bash
sed -i.bak "s/\[year\]/2026/" LICENSE
sed -i.bak "s/\[fullname\]/Lucas Feuser/" LICENSE
rm LICENSE.bak
head -3 LICENSE
```

Expected: License header shows `Copyright (c) 2026 Lucas Feuser`.

- [ ] **Step 5: Commit scaffold**

```bash
git add manifest.json package.json tsconfig.json esbuild.config.mjs versions.json .gitignore LICENSE README.md src/main.ts
git commit -m "chore: scaffold plugin from templates"
git log --oneline
```

Expected: two commits — scaffold + earlier design spec commit.

---

## Task 2: Install dependencies

**Files:**
- Create: `node_modules/`, `package-lock.json` (gitignored except lockfile)

- [ ] **Step 1: Install npm deps**

```bash
cd /Users/lucasfeuser/Projects/obsidian-plugins/xlsx-viewer
npm install 2>&1 | tail -10
```

Expected: completes without errors. `node_modules/xlsx/` exists.

- [ ] **Step 2: Verify xlsx installed and importable**

```bash
node -e "const x = require('xlsx'); console.log('xlsx version:', x.version)"
```

Expected: prints something like `xlsx version: 0.18.5`.

- [ ] **Step 3: Commit lockfile**

```bash
git add package-lock.json
git commit -m "chore: lockfile for npm deps"
```

---

## Task 3: Verify scaffold builds with stub main.ts

This proves the build toolchain works before we write any real code.

- [ ] **Step 1: Replace PLUGIN_CLASS placeholder in src/main.ts with a real stub**

```bash
cat > src/main.ts << 'EOF'
import { Plugin } from 'obsidian'

export default class XlsxViewerPlugin extends Plugin {
  async onload() {
    console.log('xlsx-viewer: loaded (stub)')
  }

  onunload() {
    console.log('xlsx-viewer: unloaded (stub)')
  }
}
EOF
```

- [ ] **Step 2: Build**

```bash
npm run build 2>&1 | tail -10
```

Expected: produces `main.js` in the repo root. No type errors. Exit code 0.

- [ ] **Step 3: Verify main.js is tiny (no source files yet)**

```bash
ls -lh main.js
```

Expected: `main.js` is under 20 KB (only the obsidian-API stub + console.logs).

- [ ] **Step 4: Commit the stub**

```bash
git add src/main.ts
git commit -m "chore: working build with stub main.ts"
```

---

## Task 4: Implement src/types.ts

**Files:**
- Create: `src/types.ts`

- [ ] **Step 1: Write src/types.ts**

```typescript
export const VIEW_TYPE = 'xlsx-viewer'
export const SUPPORTED_EXTS = ['xlsx', 'xlsm', 'csv'] as const

export interface CellStyle {
  bg?: string
  fg?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  alignH?: 'left' | 'center' | 'right'
  alignV?: 'top' | 'middle' | 'bottom'
  borderTop?: string
  borderRight?: string
  borderBottom?: string
  borderLeft?: string
  fontFamily?: string
  fontSize?: number
}

export type CellType = 'n' | 's' | 'd' | 'b' | 'e' | 'z'

export interface CellSnapshot {
  text: string
  style?: CellStyle
  type: CellType
}

export interface RowSnapshot {
  cells: CellSnapshot[]
  height?: number
}

export interface ColMeta {
  width?: number
}

export interface MergeRange {
  s: { r: number, c: number }
  e: { r: number, c: number }
}

export interface SheetSnapshot {
  name: string
  rows: RowSnapshot[]
  cols: ColMeta[]
  merges: MergeRange[]
  maxCol: number
}

export type ParseErrorKind =
  | 'empty'
  | 'corrupt'
  | 'password-protected'
  | 'no-sheets'

export interface ParseError {
  kind: ParseErrorKind
  message?: string
}

export type ParseResult =
  | { ok: true, sheets: SheetSnapshot[] }
  | { ok: false, error: ParseError }
```

- [ ] **Step 2: Typecheck**

```bash
npm run typecheck 2>&1 | tail -5
```

Expected: exits 0 with no output.

- [ ] **Step 3: Commit**

```bash
git add src/types.ts
git commit -m "feat: shared types and constants"
```

---

## Task 5: Implement src/parser.ts

**Files:**
- Create: `src/parser.ts`

- [ ] **Step 1: Write src/parser.ts**

```typescript
import * as XLSX from 'xlsx'
import type {
  CellSnapshot,
  CellStyle,
  ParseResult,
  RowSnapshot,
  SheetSnapshot,
} from './types'

export function parseXlsx(bytes: ArrayBuffer | Uint8Array): ParseResult {
  const byteLen = bytes instanceof ArrayBuffer ? bytes.byteLength : bytes.byteLength
  if (byteLen === 0) {
    return { ok: false, error: { kind: 'empty' } }
  }

  let wb: XLSX.WorkBook
  try {
    const data = bytes instanceof ArrayBuffer ? new Uint8Array(bytes) : bytes
    wb = XLSX.read(data, {
      type: 'array',
      cellStyles: true,
      cellDates: true,
      cellNF: true,
    })
  }
  catch (err) {
    const msg = err instanceof Error ? err.message : String(err)
    if (/password|encrypt/i.test(msg)) {
      return { ok: false, error: { kind: 'password-protected', message: msg } }
    }
    return { ok: false, error: { kind: 'corrupt', message: msg } }
  }

  if (!wb.SheetNames || wb.SheetNames.length === 0) {
    return { ok: false, error: { kind: 'no-sheets' } }
  }

  const sheets: SheetSnapshot[] = wb.SheetNames.map(name =>
    wsToSnapshot(name, wb.Sheets[name]),
  )

  return { ok: true, sheets }
}

function wsToSnapshot(name: string, ws: XLSX.WorkSheet): SheetSnapshot {
  const ref = ws['!ref']
  if (!ref) {
    return { name, rows: [], cols: [], merges: [], maxCol: 0 }
  }

  const range = XLSX.utils.decode_range(ref)
  const rows: RowSnapshot[] = []

  for (let r = range.s.r; r <= range.e.r; r++) {
    const cells: CellSnapshot[] = []
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c })
      const cell = ws[addr] as XLSX.CellObject | undefined
      if (!cell) {
        cells[c - range.s.c] = { text: '', type: 'z' }
        continue
      }
      cells[c - range.s.c] = cellToSnapshot(cell)
    }
    rows.push({ cells })
  }

  const cols: ColMeta[] = []
  const wsCols = (ws['!cols'] as Array<{ wpx?: number, wch?: number } | undefined>) ?? []
  for (let c = range.s.c; c <= range.e.c; c++) {
    const meta = wsCols[c]
    cols.push({ width: meta?.wpx ?? (meta?.wch !== undefined ? meta.wch * 7 : undefined) })
  }

  const merges = ((ws['!merges'] as XLSX.Range[]) ?? []).map(m => ({
    s: { r: m.s.r, c: m.s.c },
    e: { r: m.e.r, c: m.e.c },
  }))

  return { name, rows, cols, merges, maxCol: range.e.c - range.s.c + 1 }
}

function cellToSnapshot(cell: XLSX.CellObject): CellSnapshot {
  const text = cell.w ?? (cell.v !== undefined ? String(cell.v) : '')
  return {
    text,
    style: extractStyle(cell),
    type: (cell.t as CellSnapshot['type']) ?? 'z',
  }
}

function extractStyle(cell: XLSX.CellObject): CellStyle | undefined {
  // SheetJS attaches style under `s` when cellStyles is true. The shape is
  // not fully typed in @types/xlsx — cast through `any` and read defensively.
  const s = (cell as unknown as { s?: Record<string, any> }).s
  if (!s)
    return undefined
  const style: CellStyle = {}

  // Fill / background
  const fillRgb = s.fgColor?.rgb ?? s.bgColor?.rgb
  if (fillRgb && fillRgb !== 'FFFFFF' && fillRgb !== 'FFFFFFFF')
    style.bg = rgbToCss(fillRgb)

  // Font
  if (s.font?.bold)
    style.bold = true
  if (s.font?.italic)
    style.italic = true
  if (s.font?.underline)
    style.underline = true
  if (s.font?.color?.rgb)
    style.fg = rgbToCss(s.font.color.rgb)
  if (s.font?.name)
    style.fontFamily = s.font.name
  if (typeof s.font?.sz === 'number')
    style.fontSize = s.font.sz

  // Alignment
  const h = s.alignment?.horizontal
  if (h === 'left' || h === 'center' || h === 'right')
    style.alignH = h
  const v = s.alignment?.vertical
  if (v === 'top' || v === 'middle' || v === 'bottom')
    style.alignV = v

  // Borders (simplified — any side present renders as a thin grey line)
  if (s.border?.top?.style)
    style.borderTop = '1px solid var(--background-modifier-border)'
  if (s.border?.bottom?.style)
    style.borderBottom = '1px solid var(--background-modifier-border)'
  if (s.border?.left?.style)
    style.borderLeft = '1px solid var(--background-modifier-border)'
  if (s.border?.right?.style)
    style.borderRight = '1px solid var(--background-modifier-border)'

  return Object.keys(style).length > 0 ? style : undefined
}

function rgbToCss(rgb: string): string {
  // SheetJS RGB is either "RRGGBB" or "AARRGGBB". Strip alpha if present.
  const hex = rgb.length === 8 ? rgb.slice(2) : rgb
  return `#${hex}`
}
```

- [ ] **Step 2: Typecheck**

```bash
npm run typecheck 2>&1 | tail -5
```

Expected: exits 0 with no output.

- [ ] **Step 3: Commit**

```bash
git add src/parser.ts
git commit -m "feat: SheetJS-based xlsx parser → SheetSnapshot[]"
```

---

## Task 6: Implement src/tabs.ts

**Files:**
- Create: `src/tabs.ts`

- [ ] **Step 1: Write src/tabs.ts**

```typescript
import type { SheetSnapshot } from './types'

export function renderTabs(
  container: HTMLElement,
  sheets: SheetSnapshot[],
  activeIndex: number,
  onSwitch: (index: number) => void,
): void {
  container.empty()
  container.classList.add('xlsx-viewer-tabs')

  sheets.forEach((sheet, i) => {
    const btn = container.createEl('button', {
      cls: 'xlsx-viewer-tab',
      text: sheet.name,
    })
    if (i === activeIndex) {
      btn.classList.add('is-active')
      btn.setAttribute('aria-current', 'true')
    }
    btn.addEventListener('click', () => {
      if (i !== activeIndex)
        onSwitch(i)
    })
  })
}
```

- [ ] **Step 2: Typecheck**

```bash
npm run typecheck 2>&1 | tail -5
```

Expected: exits 0 with no output.

- [ ] **Step 3: Commit**

```bash
git add src/tabs.ts
git commit -m "feat: bottom sheet-tab bar component"
```

---

## Task 7: Implement src/renderer.ts

**Files:**
- Create: `src/renderer.ts`

This is the largest file — DOM build for the initial render, plus row-level diff for live updates. Read carefully before writing.

- [ ] **Step 1: Write src/renderer.ts**

```typescript
import type { CellSnapshot, CellStyle, MergeRange, RowSnapshot, SheetSnapshot } from './types'

export interface RenderState {
  containerEl: HTMLElement
  scrollEl: HTMLElement | null
  tableEl: HTMLTableElement | null
  tbodyEl: HTMLTableSectionElement | null
  snapshots: SheetSnapshot[] | null
  activeSheetIndex: number
}

export function createRenderState(containerEl: HTMLElement): RenderState {
  return {
    containerEl,
    scrollEl: null,
    tableEl: null,
    tbodyEl: null,
    snapshots: null,
    activeSheetIndex: 0,
  }
}

/** Render the whole view from scratch. Clears the container first. */
export function build(
  state: RenderState,
  snapshots: SheetSnapshot[],
  activeSheetIndex: number,
): void {
  state.containerEl.empty()
  state.snapshots = snapshots
  state.activeSheetIndex = activeSheetIndex

  const root = state.containerEl.createDiv({ cls: 'xlsx-viewer' })
  state.scrollEl = root.createDiv({ cls: 'xlsx-viewer-scroll' })

  const sheet = snapshots[activeSheetIndex]
  if (!sheet) {
    state.scrollEl.createDiv({ cls: 'xlsx-viewer-empty', text: 'No sheets in this workbook.' })
    state.tableEl = null
    state.tbodyEl = null
    return
  }

  state.tableEl = renderTable(state.scrollEl, sheet)
  state.tbodyEl = state.tableEl.tBodies[0] ?? null
}

/**
 * Patch the existing DOM in place against a new snapshot set. If anything
 * structural changed (sheet count, active sheet's row count, column layout),
 * falls back to a full rebuild via build().
 */
export function diff(
  state: RenderState,
  newSnapshots: SheetSnapshot[],
  activeSheetIndex: number,
): void {
  const oldSnapshots = state.snapshots
  if (
    !state.tableEl
    || !state.tbodyEl
    || !oldSnapshots
    || activeSheetIndex !== state.activeSheetIndex
    || newSnapshots.length !== oldSnapshots.length
  ) {
    build(state, newSnapshots, activeSheetIndex)
    return
  }

  const oldSheet = oldSnapshots[activeSheetIndex]
  const newSheet = newSnapshots[activeSheetIndex]
  if (!oldSheet || !newSheet || oldSheet.maxCol !== newSheet.maxCol || !mergesEqual(oldSheet.merges, newSheet.merges)) {
    build(state, newSnapshots, activeSheetIndex)
    return
  }

  const tbody = state.tbodyEl
  const newRowCount = newSheet.rows.length
  const oldRowCount = oldSheet.rows.length

  // Trim excess rows
  while (tbody.rows.length > newRowCount)
    tbody.deleteRow(-1)

  // Walk new rows, patch or append
  for (let r = 0; r < newRowCount; r++) {
    const newRow = newSheet.rows[r]
    const oldRow = r < oldRowCount ? oldSheet.rows[r] : null

    if (r < tbody.rows.length) {
      if (!oldRow || !rowsEqual(oldRow, newRow)) {
        const tr = renderRow(newRow, r, newSheet)
        tbody.replaceChild(tr, tbody.rows[r])
      }
    }
    else {
      tbody.appendChild(renderRow(newRow, r, newSheet))
    }
  }

  state.snapshots = newSnapshots
}

// --- Internal helpers below this line ---

function renderTable(scrollEl: HTMLElement, sheet: SheetSnapshot): HTMLTableElement {
  const table = scrollEl.createEl('table', { cls: 'xlsx-viewer-table' })

  // Column header row: blank corner + A, B, C, ...
  const thead = table.createTHead()
  const headTr = thead.insertRow()
  headTr.classList.add('xlsx-viewer-col-header')
  headTr.appendChild(createHeaderCell(''))
  for (let c = 0; c < sheet.maxCol; c++)
    headTr.appendChild(createHeaderCell(colIndexToLetters(c)))

  const tbody = table.createTBody()
  for (let r = 0; r < sheet.rows.length; r++)
    tbody.appendChild(renderRow(sheet.rows[r], r, sheet))

  return table
}

function createHeaderCell(text: string): HTMLTableCellElement {
  const th = document.createElement('th')
  th.textContent = text
  th.className = 'xlsx-viewer-header-cell'
  return th
}

function renderRow(row: RowSnapshot, rowIndex: number, sheet: SheetSnapshot): HTMLTableRowElement {
  const tr = document.createElement('tr')
  tr.setAttribute('data-row-key', `row-${rowIndex}`)
  if (row.height !== undefined)
    tr.style.height = `${row.height}px`

  // Row number cell
  const rowNum = document.createElement('th')
  rowNum.className = 'xlsx-viewer-row-header'
  rowNum.textContent = String(rowIndex + 1)
  tr.appendChild(rowNum)

  const absorbed = absorbedSetForRow(sheet.merges, rowIndex)
  const anchors = anchorMapForRow(sheet.merges, rowIndex)

  for (let c = 0; c < sheet.maxCol; c++) {
    if (absorbed.has(c))
      continue

    const cellData = row.cells[c] ?? { text: '', type: 'z' as const }
    const td = renderCell(cellData)

    const anchor = anchors.get(c)
    if (anchor) {
      if (anchor.rs > 1)
        td.rowSpan = anchor.rs
      if (anchor.cs > 1)
        td.colSpan = anchor.cs
    }

    tr.appendChild(td)
  }

  return tr
}

function renderCell(cell: CellSnapshot): HTMLTableCellElement {
  const td = document.createElement('td')
  td.className = 'xlsx-viewer-cell'
  td.textContent = cell.text
  if (cell.type === 'n')
    td.classList.add('is-numeric')
  applyStyle(td, cell.style)
  return td
}

function applyStyle(el: HTMLElement, style: CellStyle | undefined): void {
  if (!style)
    return
  if (style.bg)
    el.style.backgroundColor = style.bg
  if (style.fg)
    el.style.color = style.fg
  if (style.bold)
    el.style.fontWeight = 'bold'
  if (style.italic)
    el.style.fontStyle = 'italic'
  if (style.underline)
    el.style.textDecoration = 'underline'
  if (style.alignH)
    el.style.textAlign = style.alignH
  if (style.alignV)
    el.style.verticalAlign = style.alignV
  if (style.borderTop)
    el.style.borderTop = style.borderTop
  if (style.borderRight)
    el.style.borderRight = style.borderRight
  if (style.borderBottom)
    el.style.borderBottom = style.borderBottom
  if (style.borderLeft)
    el.style.borderLeft = style.borderLeft
  if (style.fontFamily)
    el.style.fontFamily = style.fontFamily
  if (style.fontSize)
    el.style.fontSize = `${style.fontSize}px`
}

function absorbedSetForRow(merges: MergeRange[], rowIndex: number): Set<number> {
  const set = new Set<number>()
  for (const m of merges) {
    if (rowIndex < m.s.r || rowIndex > m.e.r)
      continue
    for (let c = m.s.c; c <= m.e.c; c++) {
      if (rowIndex === m.s.r && c === m.s.c)
        continue
      set.add(c)
    }
  }
  return set
}

function anchorMapForRow(
  merges: MergeRange[],
  rowIndex: number,
): Map<number, { rs: number, cs: number }> {
  const map = new Map<number, { rs: number, cs: number }>()
  for (const m of merges) {
    if (m.s.r !== rowIndex)
      continue
    map.set(m.s.c, {
      rs: m.e.r - m.s.r + 1,
      cs: m.e.c - m.s.c + 1,
    })
  }
  return map
}

function rowsEqual(a: RowSnapshot, b: RowSnapshot): boolean {
  if (a.height !== b.height)
    return false
  if (a.cells.length !== b.cells.length)
    return false
  for (let i = 0; i < a.cells.length; i++) {
    if (!cellsEqual(a.cells[i], b.cells[i]))
      return false
  }
  return true
}

function cellsEqual(a: CellSnapshot, b: CellSnapshot): boolean {
  if (a.text !== b.text || a.type !== b.type)
    return false
  return JSON.stringify(a.style ?? null) === JSON.stringify(b.style ?? null)
}

function mergesEqual(a: MergeRange[], b: MergeRange[]): boolean {
  if (a.length !== b.length)
    return false
  for (let i = 0; i < a.length; i++) {
    const x = a[i], y = b[i]
    if (x.s.r !== y.s.r || x.s.c !== y.s.c || x.e.r !== y.e.r || x.e.c !== y.e.c)
      return false
  }
  return true
}

function colIndexToLetters(col: number): string {
  let s = ''
  let n = col + 1
  while (n > 0) {
    const rem = (n - 1) % 26
    s = String.fromCharCode(65 + rem) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}
```

- [ ] **Step 2: Typecheck**

```bash
npm run typecheck 2>&1 | tail -5
```

Expected: exits 0 with no output.

- [ ] **Step 3: Commit**

```bash
git add src/renderer.ts
git commit -m "feat: DOM renderer with row-level diff/patch"
```

---

## Task 8: Implement src/view.ts

**Files:**
- Create: `src/view.ts`

- [ ] **Step 1: Write src/view.ts**

```typescript
import type { WorkspaceLeaf } from 'obsidian'
import type { SheetSnapshot } from './types'
import { TextFileView } from 'obsidian'
import { parseXlsx } from './parser'
import { build, createRenderState, diff, type RenderState } from './renderer'
import { renderTabs } from './tabs'
import { VIEW_TYPE } from './types'

export class XlsxViewerView extends TextFileView {
  private renderState: RenderState | null = null
  private tabsEl: HTMLElement | null = null
  private snapshots: SheetSnapshot[] | null = null
  private activeSheetIndex = 0
  private refreshTimer: number | null = null

  constructor(leaf: WorkspaceLeaf) {
    super(leaf)
  }

  getViewType(): string {
    return VIEW_TYPE
  }

  getDisplayText(): string {
    return this.file?.basename ?? 'XLSX'
  }

  getViewData(): string {
    return ''
  }

  async setViewData(_data: string, _clear: boolean): Promise<void> {
    await this.refresh(true)

    this.registerEvent(
      this.app.vault.on('modify', (f) => {
        if (f === this.file)
          this.scheduleRefresh()
      }),
    )
    this.registerEvent(
      this.app.vault.on('delete', (f) => {
        if (f === this.file)
          this.showMessage('File no longer exists; this view is stale.')
      }),
    )
  }

  clear(): void {
    this.contentEl.empty()
    this.renderState = null
    this.tabsEl = null
    this.snapshots = null
    this.activeSheetIndex = 0
  }

  async onClose(): Promise<void> {
    if (this.refreshTimer !== null) {
      window.clearTimeout(this.refreshTimer)
      this.refreshTimer = null
    }
    this.clear()
  }

  private scheduleRefresh(): void {
    if (this.refreshTimer !== null)
      window.clearTimeout(this.refreshTimer)
    this.refreshTimer = window.setTimeout(() => {
      this.refreshTimer = null
      void this.refresh(false)
    }, 150)
  }

  private async refresh(initial: boolean): Promise<void> {
    const file = this.file
    if (!file)
      return

    let bytes: ArrayBuffer
    try {
      bytes = await this.app.vault.readBinary(file)
    }
    catch (err) {
      this.showMessage(`Couldn't read file: ${err instanceof Error ? err.message : String(err)}`)
      return
    }

    const parsed = parseXlsx(bytes)
    if (!parsed.ok) {
      this.showError(parsed.error)
      return
    }

    if (initial || !this.renderState || !this.tabsEl) {
      this.contentEl.empty()
      const root = this.contentEl.createDiv({ cls: 'xlsx-viewer-root' })
      const viewerEl = root.createDiv()
      this.tabsEl = root.createDiv()
      this.renderState = createRenderState(viewerEl)
      build(this.renderState, parsed.sheets, this.activeSheetIndex)
      this.snapshots = parsed.sheets
      renderTabs(this.tabsEl, parsed.sheets, this.activeSheetIndex, i => this.switchSheet(i))
      return
    }

    // Live update — capture scroll, diff, restore
    const scrollEl = this.renderState.scrollEl
    const captureTop = scrollEl?.scrollTop ?? 0
    const captureLeft = scrollEl?.scrollLeft ?? 0

    diff(this.renderState, parsed.sheets, this.activeSheetIndex)
    this.snapshots = parsed.sheets

    if (scrollEl) {
      scrollEl.scrollTop = captureTop
      scrollEl.scrollLeft = captureLeft
    }

    // Rebuild tabs (handles sheet count/name changes; cheap to redo every time)
    renderTabs(this.tabsEl, parsed.sheets, this.activeSheetIndex, i => this.switchSheet(i))
  }

  private switchSheet(index: number): void {
    if (!this.renderState || !this.snapshots || !this.tabsEl)
      return
    this.activeSheetIndex = index
    build(this.renderState, this.snapshots, index)
    renderTabs(this.tabsEl, this.snapshots, index, i => this.switchSheet(i))
  }

  private showMessage(text: string): void {
    this.contentEl.empty()
    this.contentEl.createDiv({ cls: 'xlsx-viewer-empty', text })
    this.renderState = null
    this.tabsEl = null
  }

  private showError(error: { kind: string, message?: string }): void {
    const messages: Record<string, string> = {
      'empty': 'Empty workbook.',
      'corrupt': 'Couldn\'t read this file — it may be corrupt or use an unsupported feature.',
      'password-protected': 'This file is password-protected.',
      'no-sheets': 'No sheets in this workbook.',
    }
    const base = messages[error.kind] ?? 'Couldn\'t read this file.'
    const full = error.message ? `${base}\n\n${error.message}` : base
    this.showMessage(full)
  }
}
```

- [ ] **Step 2: Typecheck**

```bash
npm run typecheck 2>&1 | tail -5
```

Expected: exits 0 with no output.

- [ ] **Step 3: Commit**

```bash
git add src/view.ts
git commit -m "feat: XlsxViewerView with live-watch and tab switching"
```

---

## Task 9: Implement src/main.ts (replace stub)

**Files:**
- Modify: `src/main.ts`

- [ ] **Step 1: Write src/main.ts**

```typescript
import { Plugin } from 'obsidian'
import { XlsxViewerView } from './view'
import { SUPPORTED_EXTS, VIEW_TYPE } from './types'

export default class XlsxViewerPlugin extends Plugin {
  async onload(): Promise<void> {
    this.registerView(VIEW_TYPE, leaf => new XlsxViewerView(leaf))
    this.registerExtensions([...SUPPORTED_EXTS], VIEW_TYPE)
  }

  onunload(): void {
    // registerView and registerExtensions are auto-cleaned by Obsidian
  }
}
```

- [ ] **Step 2: Full build**

```bash
npm run build 2>&1 | tail -10
```

Expected: produces `main.js`. No errors. Bundle size around 500 KB - 1 MB (mostly SheetJS).

- [ ] **Step 3: Check bundle size**

```bash
ls -lh main.js
```

Expected: between 400 KB and 1.2 MB.

- [ ] **Step 4: Commit**

```bash
git add src/main.ts
git commit -m "feat: plugin entry point — registers view and extensions"
```

---

## Task 10: styles.css

**Files:**
- Create: `styles.css`

- [ ] **Step 1: Write styles.css**

```bash
cat > styles.css << 'EOF'
/* xlsx-viewer plugin styles */

.xlsx-viewer-root {
  display: flex;
  flex-direction: column;
  height: 100%;
  width: 100%;
  background: var(--background-primary);
}

.xlsx-viewer {
  display: flex;
  flex-direction: column;
  flex: 1 1 auto;
  min-height: 0;
}

.xlsx-viewer-scroll {
  flex: 1 1 auto;
  overflow: auto;
  background: var(--background-primary);
}

.xlsx-viewer-table {
  border-collapse: collapse;
  font-family: var(--font-text);
  font-size: 14px;
  color: var(--text-normal);
  table-layout: auto;
}

.xlsx-viewer-table th,
.xlsx-viewer-table td {
  border: 1px solid var(--background-modifier-border);
  padding: 4px 8px;
  white-space: nowrap;
  vertical-align: top;
  text-align: left;
  background: var(--background-primary);
}

.xlsx-viewer-table td.is-numeric {
  font-variant-numeric: tabular-nums;
  text-align: right;
}

/* Sticky column header (A B C ...) */
.xlsx-viewer-table thead .xlsx-viewer-header-cell {
  position: sticky;
  top: 0;
  z-index: 3;
  background: var(--background-secondary);
  color: var(--text-muted);
  font-weight: 600;
  font-size: 12px;
  text-align: center;
  padding: 4px 8px;
}

/* Sticky row header (1 2 3 ...) */
.xlsx-viewer-row-header {
  position: sticky;
  left: 0;
  z-index: 2;
  background: var(--background-secondary);
  color: var(--text-muted);
  font-weight: 500;
  font-size: 12px;
  text-align: right;
  min-width: 40px;
  user-select: none;
}

/* Top-left corner where the two stickies meet */
.xlsx-viewer-table thead .xlsx-viewer-header-cell:first-child {
  left: 0;
  z-index: 4;
  min-width: 40px;
}

/* Tab bar at the bottom */
.xlsx-viewer-tabs {
  display: flex;
  flex-direction: row;
  align-items: stretch;
  overflow-x: auto;
  background: var(--background-secondary);
  border-top: 1px solid var(--background-modifier-border);
  padding: 0;
  flex: 0 0 auto;
}

.xlsx-viewer-tab {
  background: transparent;
  border: none;
  border-right: 1px solid var(--background-modifier-border);
  color: var(--text-muted);
  padding: 6px 14px;
  font-size: 13px;
  cursor: pointer;
  white-space: nowrap;
  font-family: var(--font-ui-medium);
}

.xlsx-viewer-tab:hover {
  background: var(--background-modifier-hover);
  color: var(--text-normal);
}

.xlsx-viewer-tab.is-active {
  background: var(--background-primary);
  color: var(--text-normal);
  font-weight: 600;
  border-bottom: 2px solid var(--interactive-accent);
}

/* Empty / error state */
.xlsx-viewer-empty {
  padding: 32px;
  color: var(--text-muted);
  font-style: italic;
  white-space: pre-wrap;
  text-align: center;
}
EOF
```

- [ ] **Step 2: Re-build (esbuild does not copy css automatically, but Obsidian reads styles.css from the plugin folder directly)**

```bash
npm run build 2>&1 | tail -5
ls -lh styles.css main.js
```

Expected: both files present. styles.css around 2-3 KB.

- [ ] **Step 3: Commit**

```bash
git add styles.css
git commit -m "feat: plugin styles — table, sticky headers, tab bar, theme integration"
```

---

## Task 11: Symlink into buy-biz vault and first smoke test

**Files:**
- Create symlink: `/Users/lucasfeuser/Projects/buy-biz/.obsidian/plugins/xlsx-viewer/`

- [ ] **Step 1: Verify Obsidian is currently NOT loading the buy-biz vault, or close that vault if it is**

(Manual user step — ask user to confirm or close the vault. If user is in the buy-biz vault, plugin install needs Obsidian restart.)

- [ ] **Step 2: Symlink the plugin folder into the vault**

```bash
ln -s /Users/lucasfeuser/Projects/obsidian-plugins/xlsx-viewer \
  /Users/lucasfeuser/Projects/buy-biz/.obsidian/plugins/xlsx-viewer
ls -la /Users/lucasfeuser/Projects/buy-biz/.obsidian/plugins/ | grep xlsx
```

Expected: symlink visible, pointing to the plugin folder.

- [ ] **Step 3: Disable the univer plugin (conflicts on .xlsx extension)**

(Manual: ask user to open Obsidian on buy-biz vault, Settings → Community plugins, toggle Univer OFF.)

- [ ] **Step 4: Enable xlsx-viewer plugin**

After Obsidian sees the new plugin folder (may need restart), user enables it via Settings → Community plugins.

Verify via Obsidian CLI:

```bash
obsidian plugins | grep xlsx-viewer
obsidian plugin:enable id=xlsx-viewer
```

- [ ] **Step 5: Smoke test — open the existing test file**

Ask the user to open `/Users/lucasfeuser/Projects/buy-biz/currency-test-v3.xlsx` (if it still exists) or any xlsx file in the vault. Verify:

- A grid renders with Excel-like rows/columns
- Cells show formatted values (currency, percent if applicable)
- A tab bar is visible at the bottom
- No errors in dev console (`obsidian dev:errors`)

If anything looks broken, fix and rebuild before proceeding to fixtures.

---

## Task 12: Generate test fixtures

**Files:**
- Create: `scripts/build-fixtures.py`
- Create: `fixtures/*.xlsx`, `fixtures/*.csv`

- [ ] **Step 1: Write scripts/build-fixtures.py**

```bash
mkdir -p scripts fixtures
cat > scripts/build-fixtures.py << 'PYEOF'
"""Generate test fixtures for the xlsx-viewer plugin.

Run from the plugin root:
    python3 scripts/build-fixtures.py

Outputs to fixtures/. Idempotent — overwrites existing files.
"""
import os
import xlsxwriter

FIX_DIR = os.path.join(os.path.dirname(__file__), "..", "fixtures")
os.makedirs(FIX_DIR, exist_ok=True)


def write_simple_single_sheet():
    path = os.path.join(FIX_DIR, "simple-single-sheet.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Data")
    ws.write_row(0, 0, ["Name", "Age", "City"])
    ws.write_row(1, 0, ["Alice", 30, "Seattle"])
    ws.write_row(2, 0, ["Bob", 25, "Boston"])
    ws.write_row(3, 0, ["Carol", 41, "Chicago"])
    wb.close()
    print(f"wrote {path}")


def write_currency_test():
    path = os.path.join(FIX_DIR, "currency-test.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Projections")
    usd = wb.add_format({"num_format": '"$"#,##0.00'})
    pct = wb.add_format({"num_format": "0.0%"})
    bold = wb.add_format({"bold": True})
    ws.write_row(0, 0, ["Year", "Revenue", "Growth"], bold)
    ws.write(1, 0, "Year 1"); ws.write_number(1, 1, 1_200_000, usd); ws.write_number(1, 2, 0.15, pct)
    ws.write(2, 0, "Year 2"); ws.write_number(2, 1, 1_500_000, usd); ws.write_number(2, 2, 0.25, pct)
    ws.write(3, 0, "Year 3"); ws.write_number(3, 1, 1_900_000, usd); ws.write_number(3, 2, 0.27, pct)
    wb.close()
    print(f"wrote {path}")


def write_multi_sheet():
    path = os.path.join(FIX_DIR, "multi-sheet.xlsx")
    wb = xlsxwriter.Workbook(path)
    for name, data in [
        ("P&L", [["Revenue", 1000], ["COGS", 600], ["Gross", 400]]),
        ("BS", [["Cash", 500], ["AR", 200], ["Total Assets", 700]]),
        ("CF", [["Opening Cash", 100], ["Inflow", 500], ["Outflow", -300]]),
        ("Notes", [["Date", "Note"], ["2026-01-15", "Initial forecast"], ["2026-02-01", "Updated assumptions"]]),
    ]:
        ws = wb.add_worksheet(name)
        for r, row in enumerate(data):
            ws.write_row(r, 0, row)
    wb.close()
    print(f"wrote {path}")


def write_merged_cells():
    path = os.path.join(FIX_DIR, "merged-cells.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Merged")
    title = wb.add_format({"bold": True, "align": "center", "bg_color": "#1F4E79", "font_color": "white"})
    ws.merge_range("A1:D1", "Quarterly Report", title)
    ws.write_row(1, 0, ["Q1", "Q2", "Q3", "Q4"])
    ws.write_row(2, 0, [100, 200, 300, 400])
    ws.merge_range("A4:B4", "Totals (H1):")
    ws.write(3, 2, 300)
    wb.close()
    print(f"wrote {path}")


def write_large_5k_rows():
    path = os.path.join(FIX_DIR, "large-5k-rows.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Big")
    ws.write_row(0, 0, ["Index", "Value A", "Value B", "Value C"])
    for i in range(1, 5001):
        ws.write_row(i, 0, [i, i * 2, i * 3.14, f"row-{i}"])
    wb.close()
    print(f"wrote {path}")


def write_formulas():
    path = os.path.join(FIX_DIR, "formulas.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Formulas")
    ws.write_row(0, 0, ["A", "B", "Sum"])
    ws.write(1, 0, 10); ws.write(1, 1, 20); ws.write_formula(1, 2, "=A2+B2", None, 30)
    ws.write(2, 0, 7);  ws.write(2, 1, 3);  ws.write_formula(2, 2, "=A3*B3", None, 21)
    wb.close()
    print(f"wrote {path}")


def write_dates_times():
    path = os.path.join(FIX_DIR, "dates-times.xlsx")
    import datetime
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Dates")
    d_fmt = wb.add_format({"num_format": "yyyy-mm-dd"})
    t_fmt = wb.add_format({"num_format": "h:mm:ss AM/PM"})
    ws.write_row(0, 0, ["Event", "Date", "Time"])
    ws.write(1, 0, "Open");  ws.write_datetime(1, 1, datetime.datetime(2026, 5, 27), d_fmt); ws.write_datetime(1, 2, datetime.datetime(2026, 1, 1, 9, 30, 0), t_fmt)
    ws.write(2, 0, "Close"); ws.write_datetime(2, 1, datetime.datetime(2026, 6, 1),  d_fmt); ws.write_datetime(2, 2, datetime.datetime(2026, 1, 1, 17, 0, 0), t_fmt)
    wb.close()
    print(f"wrote {path}")


def write_borders_colors_fonts():
    path = os.path.join(FIX_DIR, "borders-colors-fonts.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Style")
    header = wb.add_format({"bold": True, "bg_color": "#1F4E79", "font_color": "white", "border": 1})
    yellow = wb.add_format({"bg_color": "#FFFF00", "border": 2})
    italic_red = wb.add_format({"italic": True, "font_color": "#FF0000"})
    ws.write_row(0, 0, ["Bold", "Yellow", "Italic Red"], header)
    ws.write(1, 0, "Heading", header)
    ws.write(1, 1, "Highlight", yellow)
    ws.write(1, 2, "Warning", italic_red)
    wb.close()
    print(f"wrote {path}")


def write_live_edit_test():
    path = os.path.join(FIX_DIR, "live-edit-test.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Live")
    ws.write_row(0, 0, ["Try editing me in Excel", "Then watch this view update"])
    ws.write_row(1, 0, ["Cell A2", "Cell B2"])
    wb.close()
    print(f"wrote {path}")


def write_inserted_row_test():
    path = os.path.join(FIX_DIR, "inserted-row-test.xlsx")
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Insert")
    for r in range(10):
        ws.write_row(r, 0, [f"Row {r+1}", r, r * 100])
    wb.close()
    print(f"wrote {path}")


def write_empty():
    path = os.path.join(FIX_DIR, "empty.xlsx")
    wb = xlsxwriter.Workbook(path)
    wb.add_worksheet("Empty")  # one empty sheet
    wb.close()
    print(f"wrote {path}")


def write_corrupt():
    path = os.path.join(FIX_DIR, "corrupt.xlsx")
    with open(path, "wb") as f:
        f.write(b"this is not a valid xlsx file at all")
    print(f"wrote {path}")


def write_simple_csv():
    path = os.path.join(FIX_DIR, "simple.csv")
    with open(path, "w", encoding="utf-8") as f:
        f.write("Name,Age,City\n")
        f.write("Alice,30,Seattle\n")
        f.write("Bob,25,Boston\n")
        f.write("Carol,41,Chicago\n")
    print(f"wrote {path}")


def write_utf8_csv():
    path = os.path.join(FIX_DIR, "utf8-csv.csv")
    with open(path, "w", encoding="utf-8-sig") as f:  # with BOM
        f.write("名前,年齢,都市\n")
        f.write("Аnна,30,Москва\n")
        f.write("Élodie,28,Montréal\n")
        f.write("José,45,Madrid\n")
    print(f"wrote {path}")


if __name__ == "__main__":
    write_simple_single_sheet()
    write_currency_test()
    write_multi_sheet()
    write_merged_cells()
    write_large_5k_rows()
    write_formulas()
    write_dates_times()
    write_borders_colors_fonts()
    write_live_edit_test()
    write_inserted_row_test()
    write_empty()
    write_corrupt()
    write_simple_csv()
    write_utf8_csv()
    print("all fixtures written.")
PYEOF
```

- [ ] **Step 2: Install xlsxwriter if not present**

```bash
python3 -c "import xlsxwriter" 2>&1 || pip3 install --quiet xlsxwriter
```

- [ ] **Step 3: Generate fixtures**

```bash
python3 scripts/build-fixtures.py
ls -la fixtures/
```

Expected: 14 files in `fixtures/`, varying sizes (the large one ~100KB+, others smaller).

- [ ] **Step 4: Commit fixtures and the generator script**

```bash
git add scripts/build-fixtures.py fixtures/
git commit -m "test: add 14 fixture files + Python generator"
```

---

## Task 13: Manual verification matrix

**Files:**
- None modified — verification only.

This is the actual quality gate. Run through every fixture and confirm expected behavior.

- [ ] **Step 1: Copy fixtures into the test vault for opening**

```bash
mkdir -p /Users/lucasfeuser/Projects/buy-biz/xlsx-fixtures
cp fixtures/* /Users/lucasfeuser/Projects/buy-biz/xlsx-fixtures/
```

- [ ] **Step 2: Reload the plugin in Obsidian**

```bash
obsidian plugin:reload id=xlsx-viewer
```

- [ ] **Step 3: Walk through the fixture matrix**

For each fixture, open it in Obsidian and confirm behavior. Mark each:

| Fixture | Expected | Pass? |
|---|---|---|
| `simple-single-sheet.xlsx` | 4 rows render. No formatting. Single "Data" tab. | |
| `currency-test.xlsx` | Revenue shown as `$1,200,000.00` etc. Growth as `15.0%`. Header bold. | |
| `multi-sheet.xlsx` | 4 tabs at bottom: P&L, BS, CF, Notes. Clicking each switches the visible grid. | |
| `merged-cells.xlsx` | First row spans 4 columns ("Quarterly Report"). A4:B4 merged. | |
| `large-5k-rows.xlsx` | Loads within ~3 seconds. Scroll feels reasonable. Header row stays visible while scrolling. | |
| `formulas.xlsx` | Sum column shows `30` and `21` (the evaluated values, not the formulas). | |
| `dates-times.xlsx` | Dates as `2026-05-27`, times as `9:30:00 AM`. Not raw Excel serials. | |
| `borders-colors-fonts.xlsx` | First row has blue background + white text. "Highlight" cell yellow with thicker border. "Warning" cell italic red. | |
| `live-edit-test.xlsx` | Open it. Open the same file in Excel/Numbers. Change "Cell A2" to "Edited". Save. Within ~500ms the viewer shows "Edited" without losing scroll position. | |
| `inserted-row-test.xlsx` | Open it. Insert a row in Excel between row 5 and row 6. Save. Viewer reflects the insertion (now 11 rows). | |
| `empty.xlsx` | Shows "Empty workbook" message (since workbook has one empty sheet) OR an empty grid — both acceptable. | |
| `corrupt.xlsx` | Shows "Couldn't read this file — it may be corrupt..." message. Does not crash. | |
| `simple.csv` | 4 rows render. CSV path works. | |
| `utf8-csv.csv` | Unicode characters render correctly (Japanese, Cyrillic, French accents, Spanish accents). | |

- [ ] **Step 4: Check dev console for unexpected errors**

```bash
obsidian dev:errors 2>&1 | tail -20
```

Expected: no errors related to `xlsx-viewer`. Warnings are OK.

- [ ] **Step 5: If any fixture fails, fix the underlying code, rebuild, reload, and retest before continuing**

```bash
npm run build && obsidian plugin:reload id=xlsx-viewer
```

- [ ] **Step 6: Once all fixtures pass, commit a verification record**

```bash
cat > docs/2026-05-27-verification.md << 'EOF'
# v0.1.0 verification

Date: 2026-05-27
Build: see `git rev-parse HEAD`

All 14 fixtures from `fixtures/` opened in Obsidian via xlsx-viewer plugin
on macOS. All rendered as expected per the spec.

Manual test matrix (from docs/2026-05-27-implementation.md Task 13)
was executed; all rows marked pass.
EOF
git add docs/2026-05-27-verification.md
git commit -m "docs: v0.1.0 verification record"
```

---

## Task 14: Write a real README + polish LICENSE

**Files:**
- Modify: `README.md` (overwrite the template)

- [ ] **Step 1: Write README.md**

```bash
cat > README.md << 'EOF'
# XLSX Viewer

Live, read-only viewer for `.xlsx`, `.xlsm`, and `.csv` files inside Obsidian.

Open a spreadsheet in your vault and see it rendered as an HTML table with
its original formatting. Edit the file in Excel, Numbers, or LibreOffice;
the view auto-updates within milliseconds. Select cells with the mouse and
copy them with Cmd+C (or Ctrl+C) just like any web page.

## What it does

- Renders `.xlsx`, `.xlsm`, and `.csv` files as a grid
- Preserves number/currency/percent/date formatting from the source file
- Preserves cell backgrounds, font colors, bold/italic, borders, merged cells
- Multi-sheet files get tabs at the bottom for switching
- **Live updates**: when the file changes on disk, the view re-renders in place
- **Native copy/paste**: select any range with your mouse, copy with the keyboard shortcut

## What it does NOT do

- Editing cells (read-only by design)
- Saving any changes back to disk (never modifies the source file)
- Charts, images, pivot tables, drawings, conditional formatting (silently ignored)
- Cell comments / threaded comments
- Frozen column panes (the column header row is sticky; column-1 freezing is not)
- Mobile (desktop-only for now)

To edit a file, open it in Excel or Numbers. The viewer will catch your changes
on save.

## Installation

### Manual

1. Download `main.js`, `manifest.json`, and `styles.css` from the
   [latest release](https://github.com/lucasfeuser/obsidian-xlsx-viewer/releases/latest)
2. Create a folder `xlsx-viewer` in your vault's `.obsidian/plugins/` directory
3. Copy the downloaded files into that folder
4. Restart Obsidian and enable the plugin in Settings → Community plugins

### Coexistence with other xlsx plugins

If you also have the [Univer plugin](https://github.com/dream-num/obsidian-univer)
installed, only one can handle `.xlsx` files at a time. Disable Univer before
enabling XLSX Viewer (or vice versa).

## Development

```bash
git clone https://github.com/lucasfeuser/obsidian-xlsx-viewer
cd obsidian-xlsx-viewer
npm install
npm run build
ln -s "$(pwd)" /path/to/your/vault/.obsidian/plugins/xlsx-viewer
```

Generate test fixtures (requires Python + xlsxwriter):

```bash
pip install xlsxwriter
python3 scripts/build-fixtures.py
```

## License

MIT — see [LICENSE](./LICENSE).
EOF
```

- [ ] **Step 2: Commit**

```bash
git add README.md
git commit -m "docs: real README with feature list, install, coexistence notes"
```

---

## Task 15: Create GitHub repo and push

**Files:**
- None modified.

- [ ] **Step 1: Verify gh CLI is authenticated**

```bash
gh auth status 2>&1 | head -3
```

Expected: shows `lucasfeuser` logged in.

- [ ] **Step 2: Create the public repo with the local code**

```bash
gh repo create obsidian-xlsx-viewer --public \
  --description "Live, read-only viewer for .xlsx, .xlsm, and .csv files in Obsidian." \
  --source=. --push
```

Expected: prints the URL `https://github.com/lucasfeuser/obsidian-xlsx-viewer`. Local `main` branch is now pushed.

- [ ] **Step 3: Verify pushed**

```bash
git log --oneline
git remote -v
gh repo view --json url --jq '.url'
```

Expected: remote URL points to `github.com/lucasfeuser/obsidian-xlsx-viewer`. `git log` shows the full commit history.

---

## Task 16: Tag v0.1.0 release with built assets

**Files:**
- None modified locally; creates GitHub release with `main.js`, `manifest.json`, `styles.css` attached.

- [ ] **Step 1: Ensure a clean production build is on disk**

```bash
npm run build
ls -lh main.js manifest.json styles.css
```

Expected: all three present.

- [ ] **Step 2: Tag and push the tag**

```bash
git tag -a 0.1.0 -m "v0.1.0 — initial release"
git push origin 0.1.0
```

Note: tag is bare `0.1.0`, no leading `v`, per Obsidian plugin conventions.

- [ ] **Step 3: Create the GitHub release with the three release artifacts**

```bash
gh release create 0.1.0 \
  --title "v0.1.0 — initial release" \
  --notes "First release.

Live, read-only viewer for .xlsx, .xlsm, and .csv files. Watches the
source file for changes and re-renders in place. Native text selection
for copy/paste.

See README for installation. Not submitted to Obsidian community
plugins; install manually." \
  main.js manifest.json styles.css
```

Expected: prints URL of new release; the three files are attached.

- [ ] **Step 4: Verify**

```bash
gh release view 0.1.0
```

Expected: release exists with the three assets.

---

## Done

After Task 16 completes:

- Plugin is built, installed (symlinked) in Lucas's buy-biz vault, and proven against 14 fixture files.
- Public GitHub repo exists at `lucasfeuser/obsidian-xlsx-viewer`.
- v0.1.0 is tagged with downloadable assets.
- README explains install + coexistence with `univer`.
- Total work product:
  - 6 TypeScript files (~700 LOC), 1 CSS file (~150 lines)
  - 1 Python fixture generator + 14 fixture files
  - Spec, implementation plan, verification record
  - 1 GitHub repo, 1 release

The 0.24-upgrade backlog item (task #14 in the main TodoWrite list) remains queued as a separate autonomous Phase 2 project on the original `obsidian-univer` fork.
