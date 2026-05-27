/**
 * Column and row resize for the xlsx-viewer table.
 *
 * Provides:
 *   - Hover near a column header's right edge (or row header's bottom edge)
 *     → cursor changes to col-resize / row-resize.
 *   - Click-drag to resize live.
 *   - Double-click to auto-fit using canvas.measureText.
 *
 * Column widths are applied to the <col> elements in the table's <colgroup>
 * so a single write covers the entire column without touching every <td>.
 * Row heights are applied directly to each <tr>.
 *
 * Resize state is ephemeral (session-only). Sheet switch / file reload resets
 * to natural widths.
 *
 * Returns a dispose() function — call it when the sheet switches or view closes.
 */

export interface ResizeHandle {
  dispose: () => void
}

/** Pixels from the right edge of a column header (or bottom of a row header)
 *  that count as "on the resize handle". */
const HANDLE_HIT = 6

/** Minimum column width in px. Prevents collapsing a column to zero. */
const MIN_COL_WIDTH = 20

/** Minimum row height in px. */
const MIN_ROW_HEIGHT = 16

/** Padding added on top of the natural measured content width during auto-fit. */
const AUTOFIT_PADDING = 18

/** Padding added on top of the measured content height during auto-fit. */
const AUTOFIT_ROW_PADDING = 8

type DragTarget =
  | { kind: 'col', colIndex: number, startX: number, startWidth: number }
  | { kind: 'row', rowIndex: number, startY: number, startHeight: number }

export function attachResize(
  tableEl: HTMLTableElement,
  getRowCount: () => number,
  getColCount: () => number,
  getCellText: (row: number, col: number) => string,
): ResizeHandle {
  let drag: DragTarget | null = null
  let hoverHandle: { kind: 'col' | 'row' } | null = null

  // -------------------------------------------------------------------------
  // Column <col> element lookup helpers
  // -------------------------------------------------------------------------

  function getColEl(colIndex: number): HTMLElement | null {
    return tableEl.querySelector(`col[data-col-index="${colIndex}"]`)
  }

  function getColWidth(colIndex: number): number {
    const colEl = getColEl(colIndex)
    if (!colEl)
      return 80
    const w = colEl.style.width
    if (w && w.endsWith('px'))
      return parseFloat(w)
    // If no explicit width set, measure the header cell's rendered width
    const th = tableEl.querySelector<HTMLElement>(`thead th[data-col="${colIndex}"]`)
    return th ? th.getBoundingClientRect().width : 80
  }

  function setColWidth(colIndex: number, width: number): void {
    const colEl = getColEl(colIndex)
    if (colEl)
      colEl.style.width = `${Math.max(MIN_COL_WIDTH, Math.round(width))}px`
  }

  // -------------------------------------------------------------------------
  // Row <tr> height helpers
  // -------------------------------------------------------------------------

  function getRowTr(rowIndex: number): HTMLTableRowElement | null {
    return tableEl.querySelector<HTMLTableRowElement>(`tr[data-row-key="row-${rowIndex}"]`)
  }

  function getRowHeight(rowIndex: number): number {
    const tr = getRowTr(rowIndex)
    if (!tr)
      return 24
    const h = tr.style.height
    if (h && h.endsWith('px'))
      return parseFloat(h)
    return tr.getBoundingClientRect().height
  }

  function setRowHeight(rowIndex: number, height: number): void {
    const tr = getRowTr(rowIndex)
    if (tr)
      tr.style.height = `${Math.max(MIN_ROW_HEIGHT, Math.round(height))}px`
  }

  // -------------------------------------------------------------------------
  // Hit testing — is (x,y) on a resize handle?
  // -------------------------------------------------------------------------

  interface ColHandle { kind: 'col', colIndex: number }
  interface RowHandle { kind: 'row', rowIndex: number }
  type HitResult = ColHandle | RowHandle | null

  function hitTest(e: MouseEvent): HitResult {
    const el = e.target as Element | null
    if (!el)
      return null

    // Walk up to find a table header
    let node: Element | null = el
    for (let i = 0; i < 4 && node; i++) {
      if (node.tagName === 'TH') {
        const th = node as HTMLTableCellElement
        const rect = th.getBoundingClientRect()

        // Check for column header right-edge handle
        if (th.classList.contains('xlsx-viewer-header-cell')) {
          const colAttr = th.getAttribute('data-col')
          if (colAttr !== null) {
            if (e.clientX >= rect.right - HANDLE_HIT) {
              return { kind: 'col', colIndex: Number(colAttr) }
            }
          }
        }

        // Check for row header bottom-edge handle
        if (th.classList.contains('xlsx-viewer-row-header')) {
          const rowAttr = th.getAttribute('data-row')
          if (rowAttr !== null) {
            if (e.clientY >= rect.bottom - HANDLE_HIT) {
              return { kind: 'row', rowIndex: Number(rowAttr) }
            }
          }
        }

        break
      }
      node = node.parentElement
    }
    return null
  }

  // -------------------------------------------------------------------------
  // Auto-fit via canvas.measureText
  // -------------------------------------------------------------------------

  function measureText(text: string, font: string): number {
    const canvas = document.createElement('canvas')
    const ctx = canvas.getContext('2d')
    if (!ctx)
      return 0
    ctx.font = font
    return ctx.measureText(text).width
  }

  function getTableFont(): string {
    const computed = getComputedStyle(tableEl)
    return computed.font || `${computed.fontSize} ${computed.fontFamily}`
  }

  function autoFitCol(colIndex: number): void {
    const font = getTableFont()
    const rowCount = getRowCount()
    // Also measure the column header label
    const headerTh = tableEl.querySelector<HTMLElement>(`thead th[data-col="${colIndex}"]`)
    let maxWidth = headerTh ? measureText(headerTh.textContent ?? '', font) : 0

    for (let r = 0; r < rowCount; r++) {
      const cellEl = tableEl.querySelector<HTMLElement>(`td[data-row="${r}"][data-col="${colIndex}"]`)
      const cellText = getCellText(r, colIndex)
      // Use cell's computed font in case the cell has a custom font set
      const cellFont = cellEl ? getComputedStyle(cellEl).font || font : font
      const w = measureText(cellText, cellFont)
      if (w > maxWidth)
        maxWidth = w
    }

    setColWidth(colIndex, maxWidth + AUTOFIT_PADDING)
  }

  function autoFitRow(rowIndex: number): void {
    const colCount = getColCount()
    const font = getTableFont()
    // Rows auto-fit to a single line + padding (multiline content is uncommon)
    // Use the font-size to estimate a good height
    const computedSize = parseFloat(getComputedStyle(tableEl).fontSize) || 14
    let maxHeight = 0

    for (let c = 0; c < colCount; c++) {
      const cellEl = tableEl.querySelector<HTMLElement>(`td[data-row="${rowIndex}"][data-col="${c}"]`)
      const cellFont = cellEl ? getComputedStyle(cellEl).font || font : font
      const lineH = parseFloat(getComputedStyle(cellEl ?? tableEl).lineHeight) || computedSize * 1.4
      if (lineH > maxHeight)
        maxHeight = lineH
    }

    setRowHeight(rowIndex, maxHeight + AUTOFIT_ROW_PADDING)
  }

  // -------------------------------------------------------------------------
  // Event handlers
  // -------------------------------------------------------------------------

  function onMousemove(e: MouseEvent): void {
    if (drag) {
      // Live resize in progress
      if (drag.kind === 'col') {
        const delta = e.clientX - drag.startX
        setColWidth(drag.colIndex, drag.startWidth + delta)
      }
      else {
        const delta = e.clientY - drag.startY
        setRowHeight(drag.rowIndex, drag.startHeight + delta)
      }
      return
    }

    const hit = hitTest(e)
    if (hit) {
      tableEl.style.cursor = hit.kind === 'col' ? 'col-resize' : 'row-resize'
      hoverHandle = { kind: hit.kind }
    }
    else {
      if (hoverHandle) {
        tableEl.style.cursor = ''
        hoverHandle = null
      }
    }
  }

  function onMousedown(e: MouseEvent): void {
    if (e.button !== 0)
      return
    const hit = hitTest(e)
    if (!hit)
      return

    e.preventDefault()
    e.stopPropagation()  // prevent selection handler from firing on header edges

    if (hit.kind === 'col') {
      drag = {
        kind: 'col',
        colIndex: hit.colIndex,
        startX: e.clientX,
        startWidth: getColWidth(hit.colIndex),
      }
    }
    else {
      drag = {
        kind: 'row',
        rowIndex: hit.rowIndex,
        startY: e.clientY,
        startHeight: getRowHeight(hit.rowIndex),
      }
    }
  }

  function onMouseup(_e: MouseEvent): void {
    drag = null
  }

  function onDblclick(e: MouseEvent): void {
    const hit = hitTest(e)
    if (!hit)
      return
    e.preventDefault()
    e.stopPropagation()
    if (hit.kind === 'col')
      autoFitCol(hit.colIndex)
    else
      autoFitRow(hit.rowIndex)
  }

  // -------------------------------------------------------------------------
  // Wire up
  // -------------------------------------------------------------------------

  // Use capture phase for mousedown so the resize handler fires BEFORE the
  // selection handler (which is registered in bubble phase). This lets us call
  // stopPropagation on handle hits and prevent selection from starting a drag
  // on column/row header resize zones.
  //
  // mousemove: register only on document so we don't call it twice for events
  // that originate inside the table (table events bubble to document anyway).
  tableEl.addEventListener('mousedown', onMousedown, true /* capture */)
  document.addEventListener('mousemove', onMousemove)
  document.addEventListener('mouseup', onMouseup)
  tableEl.addEventListener('dblclick', onDblclick, true /* capture */)

  return {
    dispose() {
      tableEl.removeEventListener('mousedown', onMousedown, true)
      document.removeEventListener('mousemove', onMousemove)
      document.removeEventListener('mouseup', onMouseup)
      tableEl.removeEventListener('dblclick', onDblclick, true)
      drag = null
      hoverHandle = null
      tableEl.style.cursor = ''
    },
  }
}
