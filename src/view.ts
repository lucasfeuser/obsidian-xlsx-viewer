import type { WorkspaceLeaf } from 'obsidian'
import type { SheetSnapshot } from './types'
import { TextFileView } from 'obsidian'
import { parseXlsx } from './parser'
import { build, createRenderState, diff, type RenderState } from './renderer'
import { attachSelection } from './selection'
import { renderTabs } from './tabs'
import { VIEW_TYPE } from './types'

export class XlsxViewerView extends TextFileView {
  private renderState: RenderState | null = null
  private tabsEl: HTMLElement | null = null
  private snapshots: SheetSnapshot[] | null = null
  private activeSheetIndex = 0
  private refreshTimer: number | null = null
  private selectionDispose: (() => void) | null = null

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
    this.selectionDispose?.()
    this.selectionDispose = null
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
      this.selectionDispose?.()
      this.selectionDispose = null
      this.contentEl.empty()
      const root = this.contentEl.createDiv({ cls: 'xlsx-viewer-root' })
      const viewerEl = root.createDiv()
      this.tabsEl = root.createDiv()
      this.renderState = createRenderState(viewerEl)
      build(this.renderState, parsed.sheets, this.activeSheetIndex)
      this.snapshots = parsed.sheets
      renderTabs(this.tabsEl, parsed.sheets, this.activeSheetIndex, i => this.switchSheet(i))
      this.attachSelectionLayer()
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
    this.selectionDispose?.()
    this.selectionDispose = null
    this.activeSheetIndex = index
    build(this.renderState, this.snapshots, index)
    renderTabs(this.tabsEl, this.snapshots, index, i => this.switchSheet(i))
    this.attachSelectionLayer()
  }

  private attachSelectionLayer(): void {
    const rs = this.renderState
    if (!rs?.tableEl || !rs.snapshots)
      return
    const snapshots = rs.snapshots
    const activeIndex = rs.activeSheetIndex
    const handle = attachSelection(
      rs.tableEl,
      () => snapshots[activeIndex]?.rows.length ?? 0,
      () => snapshots[activeIndex]?.maxCol ?? 0,
      (row, col) => snapshots[activeIndex]?.rows[row]?.cells[col]?.text ?? '',
    )
    this.selectionDispose = handle.dispose
  }

  private showMessage(text: string): void {
    // Dispose any prior selection layer's document-level listeners before
    // clearing the DOM. Without this, opening a corrupt or empty file after
    // a successful one leaks event handlers that hold references to the
    // now-detached table and can interfere with other open xlsx views.
    this.clear()
    this.contentEl.createDiv({ cls: 'xlsx-viewer-empty', text })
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
