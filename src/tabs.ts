import type { SheetSnapshot } from './types'

export function renderTabs(
  container: HTMLElement,
  sheets: SheetSnapshot[],
  activeIndex: number,
  onSwitch: (index: number) => void,
): void {
  container.empty()
  container.classList.add('xlsx-viewer-tabs')

  sheets.forEach((sheet, i) => {
    const btn = container.createEl('button', {
      cls: 'xlsx-viewer-tab',
      text: sheet.name,
    })
    if (i === activeIndex) {
      btn.classList.add('is-active')
      btn.setAttribute('aria-current', 'true')
    }
    btn.addEventListener('click', () => {
      if (i !== activeIndex)
        onSwitch(i)
    })
  })
}
