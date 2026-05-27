/**
 * Excel-style cell range selection for the xlsx-viewer table.
 *
 * attachSelection() wires up mouse events for drag-to-select and keyboard
 * copy (Cmd/Ctrl+C) that writes TSV. Returns a dispose() function that
 * removes all listeners — call it when the sheet is switched or the view closes.
 */

import type { MergeRange } from './types'

export interface SelectionHandle {
  dispose: () => void
}

interface Range {
  startRow: number
  startCol: number
  endRow: number
  endCol: number
}

/** Alias for the internal Range type, exposed via the SelectionRange name. */
export type SelectionRange = Range

/**
 * Expand a range to fully cover any merged cells it overlaps.
 * Iterates until the rectangle stabilises (expanding into one merge may
 * cause overlap with another).
 */
function expandForMerges(r: Range, merges: MergeRange[]): Range {
  let { startRow, startCol, endRow, endCol } = r
  let changed = true
  while (changed) {
    changed = false
    for (const m of merges) {
      const overlaps = !(m.e.r < startRow || m.s.r > endRow || m.e.c < startCol || m.s.c > endCol)
      if (overlaps) {
        const nsR = Math.min(startRow, m.s.r)
        const nsC = Math.min(startCol, m.s.c)
        const neR = Math.max(endRow, m.e.r)
        const neC = Math.max(endCol, m.e.c)
        if (nsR !== startRow || nsC !== startCol || neR !== endRow || neC !== endCol) {
          startRow = nsR
          startCol = nsC
          endRow = neR
          endCol = neC
          changed = true
        }
      }
    }
  }
  return { startRow, startCol, endRow, endCol }
}

export function attachSelection(
  tableEl: HTMLTableElement,
  getRowCount: () => number,
  getColCount: () => number,
  getCellText: (row: number, col: number) => string,
  getMerges: () => MergeRange[] = () => [],
): SelectionHandle {
  let currentRange: Range | null = null
  let dragging = false

  // ---------- helpers ----------

  function cellCoords(el: Element): { row: number, col: number } | null {
    const rowAttr = (el as HTMLElement).getAttribute('data-row')
    const colAttr = (el as HTMLElement).getAttribute('data-col')
    if (rowAttr === null || colAttr === null)
      return null
    return { row: Number(rowAttr), col: Number(colAttr) }
  }

  function colFromEl(el: Element): number | null {
    const attr = (el as HTMLElement).getAttribute('data-col')
    return attr !== null ? Number(attr) : null
  }

  function rowFromEl(el: Element): number | null {
    const attr = (el as HTMLElement).getAttribute('data-row')
    return attr !== null ? Number(attr) : null
  }

  function normalise(r: Range): Range {
    return {
      startRow: Math.min(r.startRow, r.endRow),
      startCol: Math.min(r.startCol, r.endCol),
      endRow: Math.max(r.startRow, r.endRow),
      endCol: Math.max(r.startCol, r.endCol),
    }
  }

  function applyHighlight(range: Range | null): void {
    // Clear all existing selections
    tableEl.querySelectorAll('.is-selected').forEach(el => el.classList.remove('is-selected'))

    if (!range)
      return

    const { startRow, startCol, endRow, endCol } = normalise(range)

    // Highlight data cells
    tableEl.querySelectorAll<HTMLElement>('[data-row][data-col]').forEach((el) => {
      const row = Number(el.getAttribute('data-row'))
      const col = Number(el.getAttribute('data-col'))
      if (row >= startRow && row <= endRow && col >= startCol && col <= endCol)
        el.classList.add('is-selected')
    })

    // Highlight row headers for fully-selected rows (col range covers everything)
    const colCount = getColCount()
    if (startCol === 0 && endCol === colCount - 1) {
      tableEl.querySelectorAll<HTMLElement>('[data-row]:not([data-col])').forEach((el) => {
        const row = Number(el.getAttribute('data-row'))
        if (row >= startRow && row <= endRow)
          el.classList.add('is-selected')
      })
    }

    // Highlight column headers for fully-selected cols (row range covers everything)
    const rowCount = getRowCount()
    if (startRow === 0 && endRow === rowCount - 1) {
      tableEl.querySelectorAll<HTMLElement>('[data-col]:not([data-row])').forEach((el) => {
        const col = Number(el.getAttribute('data-col'))
        if (col >= startCol && col <= endCol)
          el.classList.add('is-selected')
      })
    }
  }

  function setRange(range: Range): void {
    const expanded = expandForMerges(normalise(range), getMerges())
    currentRange = expanded
    applyHighlight(expanded)
  }

  /** Find the cell under a pointer position, even when mouse is between cells. */
  function cellAtPoint(x: number, y: number): { row: number, col: number } | null {
    const el = document.elementFromPoint(x, y)
    if (!el)
      return null
    // Walk up a few levels in case the event landed on a text node wrapper
    let node: Element | null = el
    for (let i = 0; i < 3 && node; i++) {
      const coords = cellCoords(node)
      if (coords)
        return coords
      node = node.parentElement
    }
    return null
  }

  // ---------- mousedown ----------

  function onMousedown(e: MouseEvent): void {
    if (e.button !== 0)
      return

    const target = e.target as Element

    // Walk up to find a meaningful cell
    let node: Element | null = target
    for (let i = 0; i < 3 && node; i++) {
      // Data cell
      const coords = cellCoords(node)
      if (coords) {
        e.preventDefault()
        dragging = true
        if (e.shiftKey && currentRange) {
          // Shift-click: extend the existing selection to include the new cell
          setRange({
            startRow: currentRange.startRow,
            startCol: currentRange.startCol,
            endRow: coords.row,
            endCol: coords.col,
          })
        }
        else {
          setRange({ startRow: coords.row, startCol: coords.col, endRow: coords.row, endCol: coords.col })
        }
        return
      }

      // Row header — select entire row
      if ((node as HTMLElement).classList.contains('xlsx-viewer-row-header')) {
        const row = rowFromEl(node)
        if (row !== null) {
          e.preventDefault()
          dragging = false
          setRange({ startRow: row, startCol: 0, endRow: row, endCol: getColCount() - 1 })
          return
        }
      }

      // Column header — select entire column (skip corner which has neither attr)
      if ((node as HTMLElement).classList.contains('xlsx-viewer-header-cell')) {
        const col = colFromEl(node)
        if (col !== null) {
          e.preventDefault()
          dragging = false
          setRange({ startRow: 0, startCol: col, endRow: getRowCount() - 1, endCol: col })
          return
        }
        else {
          // Corner cell — select all
          e.preventDefault()
          dragging = false
          setRange({ startRow: 0, startCol: 0, endRow: getRowCount() - 1, endCol: getColCount() - 1 })
          return
        }
      }

      node = node.parentElement
    }
  }

  // ---------- mousemove ----------

  function onMousemove(e: MouseEvent): void {
    if (!dragging || !currentRange)
      return

    const coords = cellAtPoint(e.clientX, e.clientY)
    if (!coords)
      return

    setRange({
      startRow: currentRange.startRow,
      startCol: currentRange.startCol,
      endRow: coords.row,
      endCol: coords.col,
    })
  }

  // ---------- mouseup ----------

  function onMouseup(_e: MouseEvent): void {
    dragging = false
  }

  // ---------- copy ----------

  function onCopy(e: ClipboardEvent): void {
    if (!currentRange)
      return

    // Only intercept if the event target is inside our table's container
    const target = e.target as Node | null
    if (!target || !tableEl.contains(target as Node)) {
      // Also check if the active element is inside the table container
      const active = document.activeElement
      if (!active || !tableEl.contains(active))
        return
    }

    const { startRow, startCol, endRow, endCol } = expandForMerges(normalise(currentRange), getMerges())
    const tsvLines: string[] = []
    const htmlRows: string[] = []
    for (let r = startRow; r <= endRow; r++) {
      const cells: string[] = []
      const htmlCells: string[] = []
      const tag = r === startRow ? 'th' : 'td'
      for (let c = startCol; c <= endCol; c++) {
        const text = getCellText(r, c)
        cells.push(text)
        htmlCells.push(`<${tag}>${escapeHtml(text)}</${tag}>`)
      }
      tsvLines.push(cells.join('\t'))
      htmlRows.push(`<tr>${htmlCells.join('')}</tr>`)
    }

    e.preventDefault()
    // text/plain → TSV for external apps (terminals, text editors, Excel)
    e.clipboardData?.setData('text/plain', tsvLines.join('\n'))
    // text/html → table that Obsidian's paste handler converts to a markdown table.
    // First row uses <th> so the markdown converter generates the header row.
    e.clipboardData?.setData('text/html', `<table>${htmlRows.join('')}</table>`)
  }

  function escapeHtml(s: string): string {
    return s
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
  }

  // ---------- wire up ----------

  // Make the table focusable so document.activeElement === tableEl after
  // a click. The copy handler uses this to know whether Cmd+C originated
  // inside our view.
  tableEl.tabIndex = 0
  tableEl.style.outline = 'none' // suppress default focus ring

  function onMousedownFocus(): void {
    tableEl.focus({ preventScroll: true })
  }

  tableEl.addEventListener('mousedown', onMousedownFocus)
  tableEl.addEventListener('mousedown', onMousedown)
  document.addEventListener('mousemove', onMousemove)
  document.addEventListener('mouseup', onMouseup)
  document.addEventListener('copy', onCopy)

  // ---------- dispose ----------

  return {
    dispose() {
      tableEl.removeEventListener('mousedown', onMousedownFocus)
      tableEl.removeEventListener('mousedown', onMousedown)
      document.removeEventListener('mousemove', onMousemove)
      document.removeEventListener('mouseup', onMouseup)
      document.removeEventListener('copy', onCopy)
      applyHighlight(null)
      currentRange = null
      dragging = false
    },
  }
}
