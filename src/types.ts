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
