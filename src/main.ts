import { Plugin } from 'obsidian'

export default class XlsxViewerPlugin extends Plugin {
  async onload() {
    console.log('xlsx-viewer: loaded (stub)')
  }

  onunload() {
    console.log('xlsx-viewer: unloaded (stub)')
  }
}
