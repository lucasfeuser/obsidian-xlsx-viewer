import type { TFile, WorkspaceLeaf } from 'obsidian'
import type { SheetSnapshot } from './types'
import { FileView } from 'obsidian'
import { parseXlsx } from './parser'
import { build, createRenderState, diff, type RenderState } from './renderer'
import { attachResize } from './resize'
import { attachSelection } from './selection'
import { renderTabs } from './tabs'
import { VIEW_TYPE } from './types'

/**
 * Read-only viewer for xlsx/xlsm/csv files.
 *
 * IMPORTANT: We extend FileView (not TextFileView). TextFileView is for text
 * files like .md — it reads the file as a string into setViewData, expects
 * getViewData to return the current content, and writes that string back on
 * any dirty/save trigger. For binary files like xlsx, that round-trip turns
 * the file into either a mangled string or an empty string. We don't want
 * any writeback at all, so we use FileView's onLoadFile / onUnloadFile
 * lifecycle which never persists.
 */
export class XlsxViewerView extends FileView {
  private renderState: RenderState | null = null
  private tabsEl: HTMLElement | null = null
  private snapshots: SheetSnapshot[] | null = null
  private activeSheetIndex = 0
  private refreshTimer: number | null = null
  private selectionDispose: (() => void) | null = null
  private resizeDispose: (() => void) | null = null

  constructor(leaf: WorkspaceLeaf) {
    super(leaf)
    this.allowNoFile = false
    // navigation = true lets Obsidian reuse this tab when the user opens
    // a different xlsx from the file explorer, instead of opening a new tab.
    this.navigation = true
  }

  getViewType(): string {
    return VIEW_TYPE
  }

  getDisplayText(): string {
    return this.file?.basename ?? 'XLSX'
  }

  async onLoadFile(_file: TFile): Promise<void> {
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

  async onUnloadFile(_file: TFile): Promise<void> {
    this.disposeView()
  }

  async onClose(): Promise<void> {
    this.disposeView()
  }

  private disposeView(): void {
    if (this.refreshTimer !== null) {
      window.clearTimeout(this.refreshTimer)
      this.refreshTimer = null
    }
    this.selectionDispose?.()
    this.selectionDispose = null
    this.resizeDispose?.()
    this.resizeDispose = null
    this.contentEl.empty()
    this.renderState = null
    this.tabsEl = null
    this.snapshots = null
    this.activeSheetIndex = 0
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

    const parsed = await parseXlsx(bytes, this.file?.extension)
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
      this.attachResizeLayer()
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
    this.resizeDispose?.()
    this.resizeDispose = null
    this.activeSheetIndex = index
    build(this.renderState, this.snapshots, index)
    renderTabs(this.tabsEl, this.snapshots, index, i => this.switchSheet(i))
    this.attachSelectionLayer()
    this.attachResizeLayer()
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
      () => snapshots[activeIndex]?.merges ?? [],
    )
    this.selectionDispose = handle.dispose
  }

  private attachResizeLayer(): void {
    const rs = this.renderState
    if (!rs?.tableEl || !rs.snapshots)
      return
    const snapshots = rs.snapshots
    const activeIndex = rs.activeSheetIndex
    const handle = attachResize(
      rs.tableEl,
      () => snapshots[activeIndex]?.rows.length ?? 0,
      () => snapshots[activeIndex]?.maxCol ?? 0,
      (row, col) => snapshots[activeIndex]?.rows[row]?.cells[col]?.text ?? '',
    )
    this.resizeDispose = handle.dispose
  }

  private showMessage(text: string): void {
    // Dispose any prior selection layer's document-level listeners before
    // clearing the DOM. Without this, opening a corrupt or empty file after
    // a successful one leaks event handlers that hold references to the
    // now-detached table and can interfere with other open xlsx views.
    this.disposeView()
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
