import type {
  CellSnapshot,
  CellStyle,
  ColMeta,
  MergeRange,
  ParseResult,
  RowSnapshot,
  SheetSnapshot,
} from './types'
import * as ExcelJS from 'exceljs'
import * as numfmt from 'numfmt'

export async function parseXlsx(bytes: ArrayBuffer | Uint8Array): Promise<ParseResult> {
  const byteLen = bytes.byteLength
  if (byteLen === 0)
    return { ok: false, error: { kind: 'empty' } }

  const wb = new ExcelJS.Workbook()
  try {
    const buf = bytes instanceof ArrayBuffer
      ? bytes
      : bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer
    await wb.xlsx.load(buf)
  }
  catch (err) {
    const msg = err instanceof Error ? err.message : String(err)
    if (/password|encrypt/i.test(msg))
      return { ok: false, error: { kind: 'password-protected', message: msg } }
    return { ok: false, error: { kind: 'corrupt', message: msg } }
  }

  if (wb.worksheets.length === 0)
    return { ok: false, error: { kind: 'no-sheets' } }

  const sheets: SheetSnapshot[] = wb.worksheets.map((ws: ExcelJS.Worksheet) => wsToSnapshot(ws))
  return { ok: true, sheets }
}

function wsToSnapshot(ws: ExcelJS.Worksheet): SheetSnapshot {
  const maxCol = ws.columnCount || 0
  const maxRow = ws.rowCount || 0

  const rows: RowSnapshot[] = []
  for (let r = 1; r <= maxRow; r++) {
    const row = ws.getRow(r)
    const cells: CellSnapshot[] = []
    for (let c = 1; c <= maxCol; c++) {
      const cell = row.getCell(c)
      cells[c - 1] = cellToSnapshot(cell)
    }
    rows.push({ cells, height: row.height })
  }

  const cols: ColMeta[] = []
  for (let c = 1; c <= maxCol; c++) {
    const col = ws.getColumn(c)
    cols.push({ width: typeof col.width === 'number' ? col.width * 7 : undefined })
  }

  const merges: MergeRange[] = []
  const mergeStrs: string[] = (ws.model as unknown as { merges?: string[] }).merges ?? []
  for (const range of mergeStrs) {
    const parsed = parseRange(range)
    if (parsed)
      merges.push(parsed)
  }

  return {
    name: ws.name,
    rows,
    cols,
    merges,
    maxCol,
  }
}

function parseRange(range: string): MergeRange | null {
  // e.g. "A1:D1" -> { s: { r:0, c:0 }, e: { r:0, c:3 } }
  const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(range)
  if (!m)
    return null
  return {
    s: { r: Number(m[2]) - 1, c: colLettersToIndex(m[1]) },
    e: { r: Number(m[4]) - 1, c: colLettersToIndex(m[3]) },
  }
}

function colLettersToIndex(letters: string): number {
  let n = 0
  for (let i = 0; i < letters.length; i++)
    n = n * 26 + (letters.charCodeAt(i) - 64)
  return n - 1
}

function resolveRaw(value: ExcelJS.CellValue): Exclude<ExcelJS.CellValue, ExcelJS.CellFormulaValue | ExcelJS.CellSharedFormulaValue> {
  if (value === null || value === undefined)
    return null
  if (
    typeof value === 'object'
    && value !== null
    && ('formula' in value || 'sharedFormula' in value)
  ) {
    const fv = value as ExcelJS.CellFormulaValue
    return fv.result ?? null
  }
  return value as Exclude<ExcelJS.CellValue, ExcelJS.CellFormulaValue | ExcelJS.CellSharedFormulaValue>
}

function cellToSnapshot(cell: ExcelJS.Cell): CellSnapshot {
  const raw = resolveRaw(cell.value)
  let type: CellSnapshot['type'] = 'z'

  if (raw === null || raw === undefined) {
    type = 'z'
  }
  else if (typeof raw === 'number') {
    type = 'n'
  }
  else if (typeof raw === 'boolean') {
    type = 'b'
  }
  else if (raw instanceof Date) {
    type = 'd'
  }
  else if (typeof raw === 'string') {
    type = 's'
  }
  else if (typeof raw === 'object') {
    // CellRichTextValue, CellHyperlinkValue, CellErrorValue
    if ('error' in raw) {
      type = 'e'
    }
    else if ('richText' in raw || 'text' in raw) {
      type = 's'
    }
  }

  return {
    text: formatCellText(cell, raw),
    style: extractStyle(cell),
    type,
  }
}

type ResolvedValue = Exclude<ExcelJS.CellValue, ExcelJS.CellFormulaValue | ExcelJS.CellSharedFormulaValue>

function formatCellText(cell: ExcelJS.Cell, raw: ResolvedValue): string {
  if (raw === null || raw === undefined)
    return ''

  // Rich text — concatenate runs
  if (typeof raw === 'object' && 'richText' in raw) {
    return (raw as ExcelJS.CellRichTextValue).richText.map((r: ExcelJS.RichText) => r.text).join('')
  }

  // Hyperlink — display text
  if (typeof raw === 'object' && 'text' in raw && 'hyperlink' in raw) {
    return (raw as ExcelJS.CellHyperlinkValue).text
  }

  // Error value
  if (typeof raw === 'object' && 'error' in raw) {
    return (raw as ExcelJS.CellErrorValue).error
  }

  // Strings — as-is
  if (typeof raw === 'string')
    return raw

  // Booleans
  if (typeof raw === 'boolean')
    return raw ? 'TRUE' : 'FALSE'

  // Number or Date — apply number format if present.
  // Dates need TZ normalization: ExcelJS parses Excel's timezone-naive
  // date serials into Date objects whose UTC components match the
  // spreadsheet's intended display values. numfmt formats using local
  // components, so we shift the UTC parts into local-time so the
  // displayed date matches what Excel itself would show.
  const valueForFormat = raw instanceof Date ? localizeUtcDate(raw) : raw
  const fmtCode = cell.numFmt
  if (fmtCode && fmtCode !== 'General') {
    try {
      // numfmt.format(fmtCode, value) -> string
      const formatted = numfmt.format(fmtCode, valueForFormat as number | Date)
      if (typeof formatted === 'string')
        return formatted
    }
    catch {
      // Fall through to defaults
    }
  }

  // Fallbacks
  if (valueForFormat instanceof Date) {
    const d = valueForFormat
    const yyyy = d.getFullYear().toString().padStart(4, '0')
    const mm = (d.getMonth() + 1).toString().padStart(2, '0')
    const dd = d.getDate().toString().padStart(2, '0')
    return `${yyyy}-${mm}-${dd}`
  }
  if (typeof valueForFormat === 'number')
    return String(valueForFormat)

  return String(valueForFormat)
}

/**
 * Treat a Date whose UTC fields hold the intended display values as if those
 * fields were local-time fields. Required because Excel date serials are
 * timezone-naive but JavaScript Date is timezone-aware, and numfmt formats
 * Dates using their local components.
 */
function localizeUtcDate(d: Date): Date {
  return new Date(
    d.getUTCFullYear(),
    d.getUTCMonth(),
    d.getUTCDate(),
    d.getUTCHours(),
    d.getUTCMinutes(),
    d.getUTCSeconds(),
    d.getUTCMilliseconds(),
  )
}

function extractStyle(cell: ExcelJS.Cell): CellStyle | undefined {
  const style: CellStyle = {}

  // Fill (background)
  const fill = cell.fill
  if (fill && fill.type === 'pattern') {
    const patternFill = fill as ExcelJS.FillPattern
    if (patternFill.pattern === 'solid' && patternFill.fgColor) {
      const argb = patternFill.fgColor.argb
      if (argb) {
        const rgb = stripAlpha(argb)
        if (rgb.toUpperCase() !== 'FFFFFF')
          style.bg = `#${rgb}`
      }
    }
  }

  // Font
  const font = cell.font
  if (font) {
    if (font.bold)
      style.bold = true
    if (font.italic)
      style.italic = true
    if (font.underline)
      style.underline = true
    if (font.name)
      style.fontFamily = font.name
    if (typeof font.size === 'number')
      style.fontSize = font.size
    if (font.color?.argb) {
      const rgb = stripAlpha(font.color.argb)
      if (rgb.toUpperCase() !== '000000')
        style.fg = `#${rgb}`
    }
  }

  // Alignment
  const align = cell.alignment
  if (align) {
    const h = align.horizontal
    if (h === 'left' || h === 'center' || h === 'right')
      style.alignH = h
    const v = align.vertical
    if (v === 'top' || v === 'middle' || v === 'bottom')
      style.alignV = v
  }

  // Borders
  const border = cell.border
  if (border) {
    if (border.top?.style)
      style.borderTop = renderBorder(border.top)
    if (border.bottom?.style)
      style.borderBottom = renderBorder(border.bottom)
    if (border.left?.style)
      style.borderLeft = renderBorder(border.left)
    if (border.right?.style)
      style.borderRight = renderBorder(border.right)
  }

  return Object.keys(style).length > 0 ? style : undefined
}

function renderBorder(side: Partial<ExcelJS.Border>): string {
  const width = borderThickness(side.style)
  const color = side.color?.argb
    ? `#${stripAlpha(side.color.argb)}`
    : 'var(--background-modifier-border)'
  return `${width}px solid ${color}`
}

function borderThickness(style: ExcelJS.BorderStyle | undefined): number {
  switch (style) {
    case 'thick':
    case 'medium':
    case 'mediumDashed':
    case 'mediumDashDot':
    case 'mediumDashDotDot':
      return 2
    case 'double':
      return 3
    default:
      return 1
  }
}

function stripAlpha(argb: string): string {
  // ARGB is 8 chars (AARRGGBB) — drop the first two (alpha)
  return argb.length === 8 ? argb.slice(2) : argb
}
