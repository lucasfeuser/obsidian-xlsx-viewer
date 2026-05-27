import * as XLSX from 'xlsx'
import type {
  CellSnapshot,
  CellStyle,
  ColMeta,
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
