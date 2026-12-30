/** Forced colors (Windows high contrast): the states a background or a shadow says are said by a line too */
import { expect, test } from 'bun:test'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (src: string) => {
  const v = await viewer({ src: `samples/${src}`, onSave: true, editable: true })
  await v.page.emulateMedia({ forcedColors: 'active' })
  return v
}
/** the line around an element, and Highlight and GrayText as the browser has them */
const line = (v: Viewer, sel: string) =>
  v.page.locator(sel).first().evaluate((el) => {
    const s = getComputedStyle(el)
    return s.outlineStyle === 'none' ? 'none' : `${s.outlineStyle} ${s.outlineColor}`
  })
const system = (v: Viewer, name: string) =>
  v.page.evaluate((n) => {
    const el = document.body.appendChild(document.createElement('i'))
    el.style.color = n
    const c = getComputedStyle(el).color
    el.remove()
    return c
  }, name)
const color = (v: Viewer, sel: string, prop: 'color' | 'backgroundColor' | 'opacity') => v.page.locator(sel).first().evaluate((el, p) => getComputedStyle(el)[p], prop)

test('a document: pressed and disabled buttons, the focus, menus, colors to pick (#377)', async () => {
  const v = await open('sample.docx')
  const { page } = v
  const hi = await system(v, 'Highlight')
  const gray = await system(v, 'GrayText')
  await page.locator('.de-page-inner').getByText('bold', { exact: true }).first().dblclick()
  await page.locator('.de-tb[title^="Bold"][aria-pressed="true"]').waitFor()
  expect(await line(v, '.de-tb[title^="Bold"]')).toBe(`solid ${hi}`)
  expect(await line(v, '.de-tb[title^="Italic"]')).toBe('none')
  // nothing to undo: gray, not faint
  expect(await color(v, '.de-tb[title^="Undo"]', 'color')).toBe(gray)
  expect(await color(v, '.de-tb[title^="Undo"]', 'opacity')).toBe('1')
  // the size box, then a button, reached by the keyboard
  await page.locator('.de-size-input').focus()
  expect(await line(v, '.de-size-input')).toBe(`solid ${hi}`)
  // (one stop of Tab: the arrows go on in the toolbar, the first one ends the selection of the box's text)
  await page.keyboard.press('ArrowRight')
  await page.keyboard.press('ArrowRight')
  expect(await line(v, '.de-tb:focus')).toBe(`dashed ${hi}`)
  await page.locator('.de-tb[title^="Bold"]').focus()
  expect(await line(v, '.de-tb[title^="Bold"]')).toBe(`double ${hi}`)
  // a list: the option the keys are at
  await page.locator('.de-dd[title^="Styles"], .de-dd').nth(1).click()
  await page.keyboard.press('ArrowDown')
  expect(await page.locator('.de-dd-opt').evaluateAll((all) => all.filter((o) => getComputedStyle(o).outlineStyle === 'solid').length)).toBe(1)
  await page.keyboard.press('Escape')
  // the swatches and the page have their colors, the bar those of the system
  await page.locator('.de-tb-color .de-tb').first().click()
  expect(await color(v, '.de-tb-grid button[data-color="#ff0000"]', 'backgroundColor')).toBe('rgb(255, 0, 0)')
  expect(await page.locator('.de-page-inner').getByText('underlined red').first().evaluate((el) => getComputedStyle(el).color)).not.toBe(await system(v, 'CanvasText'))
  expect(v.errors).toEqual([])
})

test('the sheet and the slide shown are marked; cells and slides keep their colors (#377)', async () => {
  const x = await open('sample.xlsx')
  const hi = await system(x, 'Highlight')
  expect(await line(x, '.de-tab[aria-selected="true"]')).toBe(`solid ${hi}`)
  expect(await line(x, '.de-tab[aria-selected="false"]')).toBe('none')
  expect(await x.page.locator('.de-grid').evaluate((el) => getComputedStyle(el).forcedColorAdjust)).toBe('none')
  const p = await open('sample.pptx')
  expect(await line(p, '.de-thumb[aria-current="true"] .de-slide')).toBe(`solid ${hi}`)
  expect(await line(p, '.de-thumb:not([aria-current="true"]) .de-slide')).not.toContain(hi)
  expect(await p.page.locator('.de-slide').first().evaluate((el) => getComputedStyle(el).forcedColorAdjust)).toBe('none')
})

test('without forced colors nothing is changed', async () => {
  const v = await viewer({ src: 'samples/sample.docx', editable: true })
  await v.page.locator('.de-page-inner').getByText('bold', { exact: true }).first().dblclick()
  await v.page.locator('.de-tb[title^="Bold"][aria-pressed="true"]').waitFor()
  expect(await line(v, '.de-tb[title^="Bold"]')).toBe('none')
})
