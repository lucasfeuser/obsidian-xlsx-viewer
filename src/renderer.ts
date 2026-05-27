import type { CellSnapshot, CellStyle, MergeRange, RowSnapshot, SheetSnapshot } from './types'

export interface RenderState {
  containerEl: HTMLElement
  scrollEl: HTMLElement | null
  tableEl: HTMLTableElement | null
  tbodyEl: HTMLTableSectionElement | null
  colgroupEl: HTMLTableColElement | null
  snapshots: SheetSnapshot[] | null
  activeSheetIndex: number
}

export function createRenderState(containerEl: HTMLElement): RenderState {
  return {
    containerEl,
    scrollEl: null,
    tableEl: null,
    tbodyEl: null,
    colgroupEl: null,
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
  state.colgroupEl = state.tableEl.querySelector('colgroup') as HTMLTableColElement | null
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

  // <colgroup> — one <col> per data column (plus the row-header col).
  // The resize handler sets widths on these elements so column widths apply
  // uniformly without needing to touch every <td> in the column.
  const colgroup = table.createEl('colgroup')
  // Row-header col (the "1 2 3..." sticky column)
  colgroup.createEl('col', { cls: 'xlsx-viewer-col-row-header' })
  for (let c = 0; c < sheet.maxCol; c++) {
    const col = colgroup.createEl('col')
    col.setAttribute('data-col-index', String(c))
    const colMeta = sheet.cols[c]
    if (colMeta?.width)
      col.style.width = `${colMeta.width}px`
  }

  // Column header row: blank corner + A, B, C, ...
  const thead = table.createTHead()
  const headTr = thead.insertRow()
  headTr.classList.add('xlsx-viewer-col-header')
  headTr.appendChild(createHeaderCell(''))  // corner — no data-row or data-col
  for (let c = 0; c < sheet.maxCol; c++) {
    const th = createHeaderCell(colIndexToLetters(c))
    th.setAttribute('data-col', String(c))
    headTr.appendChild(th)
  }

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
  rowNum.setAttribute('data-row', String(rowIndex))
  tr.appendChild(rowNum)

  const absorbed = absorbedSetForRow(sheet.merges, rowIndex)
  const anchors = anchorMapForRow(sheet.merges, rowIndex)

  for (let c = 0; c < sheet.maxCol; c++) {
    if (absorbed.has(c))
      continue

    const cellData = row.cells[c] ?? { text: '', type: 'z' as const }
    const td = renderCell(cellData)
    td.setAttribute('data-row', String(rowIndex))
    td.setAttribute('data-col', String(c))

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

/**
 * Apply (or clear) every styleable property on the element.
 *
 * We always write every property — not just the truthy ones — so that when a
 * cell transitions from "has fontFamily" to "no fontFamily" (e.g. the user
 * reverts a custom font back to the workbook default in Excel), the inline
 * style on a reused element is properly cleared rather than left stale.
 *
 * In practice, rows that change are replaced via replaceChild so the <td> is
 * always fresh. But writing explicit empty-strings is cheap and eliminates an
 * entire class of "stuck style" bugs defensively.
 */
function applyStyle(el: HTMLElement, style: CellStyle | undefined): void {
  el.style.backgroundColor = style?.bg ?? ''
  el.style.color = style?.fg ?? ''
  el.style.fontWeight = style?.bold ? 'bold' : ''
  el.style.fontStyle = style?.italic ? 'italic' : ''
  el.style.textDecoration = style?.underline ? 'underline' : ''
  el.style.textAlign = style?.alignH ?? ''
  el.style.verticalAlign = style?.alignV ?? ''
  el.style.borderTop = style?.borderTop ?? ''
  el.style.borderRight = style?.borderRight ?? ''
  el.style.borderBottom = style?.borderBottom ?? ''
  el.style.borderLeft = style?.borderLeft ?? ''
  el.style.fontFamily = style?.fontFamily ?? ''
  el.style.fontSize = style?.fontSize ? `${style.fontSize}px` : ''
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
