/**
 * Column and row resize for the xlsx-viewer table.
 *
 * Provides:
 *   - Hover near ANY cell's right edge → cursor becomes col-resize.
 *   - Hover near ANY cell's bottom edge → cursor becomes row-resize.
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

  /**
   * Find the nearest <th> or <td> that carries data-row or data-col,
   * starting from the element under the cursor.
   * Uses elementFromPoint so it works even when the event target is a child
   * text node or inline element inside a cell.
   */
  function findCell(clientX: number, clientY: number): HTMLTableCellElement | null {
    // elementFromPoint gives us the topmost element at that coordinate, which
    // may be a <span> or text wrapper inside a cell — walk up to find the cell.
    const el = document.elementFromPoint(clientX, clientY)
    if (!el)
      return null
    let node: Element | null = el
    for (let i = 0; i < 5 && node && node !== tableEl; i++) {
      if (node.tagName === 'TD' || node.tagName === 'TH') {
        const cell = node as HTMLTableCellElement
        // Must belong to our table
        if (tableEl.contains(cell))
          return cell
      }
      node = node.parentElement
    }
    return null
  }

  function hitTest(clientX: number, clientY: number): HitResult {
    const cell = findCell(clientX, clientY)
    if (!cell)
      return null

    const rect = cell.getBoundingClientRect()

    // Near right edge → column resize.
    // For merged cells (colSpan > 1) the right edge belongs to the last column
    // in the merge, not the anchor data-col.
    const nearRight = clientX >= rect.right - HANDLE_HIT
    const nearBottom = clientY >= rect.bottom - HANDLE_HIT

    // Prefer col-resize when both edges are near (corner of cell), matching
    // Excel / Google Sheets behaviour.
    if (nearRight) {
      const colAttr = cell.getAttribute('data-col')
      if (colAttr !== null) {
        const anchorCol = Number(colAttr)
        const lastCol = anchorCol + (cell.colSpan > 1 ? cell.colSpan - 1 : 0)
        return { kind: 'col', colIndex: lastCol }
      }
    }

    if (nearBottom) {
      const rowAttr = cell.getAttribute('data-row')
      if (rowAttr !== null) {
        const anchorRow = Number(rowAttr)
        const lastRow = anchorRow + (cell.rowSpan > 1 ? cell.rowSpan - 1 : 0)
        return { kind: 'row', rowIndex: lastRow }
      }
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

    // Only show resize cursor when the pointer is inside the table bounds.
    // When the mouse is outside the table we don't want to interfere with
    // whatever element is underneath (document-level listener).
    if (!tableEl.matches(':hover')) {
      if (hoverHandle) {
        document.body.removeAttribute('data-xlsx-resize')
        hoverHandle = null
      }
      return
    }

    const hit = hitTest(e.clientX, e.clientY)
    if (hit) {
      document.body.setAttribute('data-xlsx-resize', hit.kind)
      hoverHandle = { kind: hit.kind }
    }
    else {
      if (hoverHandle) {
        document.body.removeAttribute('data-xlsx-resize')
        hoverHandle = null
      }
    }
  }

  function onMousedown(e: MouseEvent): void {
    if (e.button !== 0)
      return
    const hit = hitTest(e.clientX, e.clientY)
    if (!hit)
      return

    e.preventDefault()
    // Stop propagation so the selection handler (bubble phase) doesn't start
    // a drag-select when the user is intending to resize.
    e.stopPropagation()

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
    const hit = hitTest(e.clientX, e.clientY)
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
      document.body.removeAttribute('data-xlsx-resize')
    },
  }
}
