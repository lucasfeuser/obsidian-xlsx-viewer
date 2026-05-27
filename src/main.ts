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
