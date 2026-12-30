/** #444: the keys of Word, Excel and PowerPoint that the browser acted on (Ctrl+R loaded the page again) */
import { describe, expect, test } from 'bun:test'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (file: string) => {
  const v = await viewer({ src: `samples/${file}`, editable: true, onSave: true }, { viewport: { width: 1600, height: 900 } })
  await v.page.locator('.de-ebar').waitFor()
  // every key press, and whether the browser was kept from it
  await v.page.evaluate(() => {
    const w = window as unknown as { __keys: [string, boolean][] }
    w.__keys = []
    window.addEventListener('keydown', (e) => void (e.key.length === 1 || /^(F|Page|Back)/.test(e.key) ? w.__keys.push([e.key, e.defaultPrevented]) : 0))
  })
  return v
}
const M = 'ControlOrMeta'
const apple = process.platform === 'darwin'
const press = async (v: Viewer, ...keys: string[]) => {
  for (const k of keys) {
    await v.page.keyboard.press(k)
    await v.page.waitForTimeout(120)
  }
}
const left = (v: Viewer) => v.page.evaluate(() => (window as unknown as { __keys: [string, boolean][] }).__keys.filter((k) => !k[1]).map((k) => k[0]))
const title = (v: Viewer) => v.page.locator('.de-page .de-p', { hasText: 'Quarterly Report' }).last()
const css = (v: Viewer, p: 'textAlign' | 'lineHeight' | 'paddingLeft' | 'fontSize') => title(v).evaluate((e, p) => getComputedStyle(p === 'fontSize' ? e.querySelector('span')! : e)[p], p)

describe('#444 keys of Word and Excel', () => {
  test('a document: alignment, indent, size, scripts, special spaces, Replace', async () => {
    const v = await open('sample.docx')
    await v.selectText('Quarterly Report')
    for (const [key, is] of [['e', 'center'], ['r', 'right'], ['j', 'justify'], ['j', 'left'], ['e', 'center'], ['l', 'left']]) {
      await press(v, `${M}+${key}`)
      expect(['start', 'left'].includes(await css(v, 'textAlign')) ? 'left' : await css(v, 'textAlign')).toBe(is)
    }
    const px = async () => parseFloat(await css(v, 'fontSize'))
    const was = await px()
    await press(v, `${M}+]`, `${M}+]`)
    expect(await px()).toBeGreaterThan(was)
    await press(v, `${M}+[`, `${M}+[`)
    expect(await px()).toBeCloseTo(was, 1)
    await press(v, `${M}+=`)
    expect(await title(v).evaluate((e) => getComputedStyle(e.querySelector('span')!).verticalAlign)).toBe('sub')
    await press(v, `${M}+=`)
    if (!apple) {
      const at = parseFloat(await css(v, 'paddingLeft')) || 0
      await press(v, 'Control+m')
      expect(parseFloat(await css(v, 'paddingLeft'))).toBeGreaterThan(at)
      await press(v, 'Control+Shift+m')
      expect(parseFloat(await css(v, 'paddingLeft')) || 0).toBeCloseTo(at, 1)
      await v.selectText('Quarterly Report', 'end')
      await press(v, 'Control+Shift+Space')
    } else await v.selectText('Quarterly Report', 'end')
    await press(v, `${M}+Shift+Minus`)
    await v.page.keyboard.type('x')
    await v.page.waitForTimeout(150)
    expect(await title(v).innerText()).toMatch(apple ? /Report\u2011x/ : /Report\u00a0\u2011x/)
    await press(v, 'Control+h')
    await v.page.locator('.de-find input').nth(1).waitFor()
    expect(await left(v)).toEqual(['x'])
    expect(v.errors).toEqual([])
  })

  test('the format of a text copied and given to others with the keyboard', async () => {
    const v = await open('sample.docx')
    await v.selectText('Quarterly Report')
    await press(v, `${M}+i`, `${M}+Alt+c`)
    await v.selectText('This document shows ')
    await press(v, `${M}+Alt+v`)
    const span = v.page.locator('.de-page .de-p span', { hasText: 'This document shows' }).last()
    expect(await span.evaluate((e) => getComputedStyle(e).fontStyle)).toBe('italic')
    await press(v, `${M}+z`)
    expect(await span.evaluate((e) => getComputedStyle(e).fontStyle)).toBe('normal')
    expect(v.errors).toEqual([])
  })

  test('a sheet: number formats, rows and columns, a new sheet, back to the cell', async () => {
    const v = await open('sample.xlsx')
    await v.page.keyboard.press('Control+Home')
    const heads = () => v.page.locator('.de-grid').first().innerText()
    const name = v.page.locator('.de-ebar button[aria-label^="Number format"]')
    await v.page.mouse.click(420, 420)
    for (const [key, is] of [['Digit5', 'Percent'], ['Digit4', 'Currency'], ['Digit1', 'Number']]) {
      await press(v, `Control+Shift+${key}`)
      await v.page.waitForTimeout(200)
      expect(await name.getAttribute('aria-label')).toBe(`Number format: ${is}`)
    }
    const before = await heads()
    await press(v, 'Shift+Space', 'Control+9')
    await v.page.waitForTimeout(200)
    expect(await heads()).not.toBe(before)
    await press(v, `${M}+z`)
    await v.page.waitForTimeout(200)
    // cells alone: the key stays the browser's zoom
    await v.page.mouse.click(420, 420)
    await v.page.evaluate(() => void ((window as unknown as { __keys: unknown[] }).__keys = []))
    await press(v, 'Control+-')
    expect(await left(v)).toEqual(['-'])
    await press(v, 'Shift+Space', 'Control+-')
    await v.page.waitForTimeout(200)
    expect((await left(v)).length).toBe(1)
    await press(v, `${M}+z`)

    await v.page.mouse.move(600, 500)
    await v.page.mouse.wheel(0, 4000)
    await v.page.waitForTimeout(300)
    await press(v, 'Control+Backspace', 'Alt+PageDown', 'Alt+PageUp')
    const tabs = await v.page.locator('.de-tabs [role=tab]').count()
    await press(v, 'Shift+F11')
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-tabs [role=tab]').count()).toBe(tabs + 1)
    expect((await left(v)).length).toBe(1)
    expect(v.errors).toEqual([])
  })

  test('Ctrl+R never loads the page again over a file being edited', async () => {
    const v = await open('sample.xlsx')
    await v.page.mouse.click(420, 420)
    await v.page.keyboard.type('typed')
    await press(v, `${M}+r`)
    expect(await v.page.evaluate(() => (document.activeElement as HTMLTextAreaElement).value)).toBe('typed')
    await press(v, 'Escape')
    await v.page.locator('.de-ebar button').first().focus()
    await press(v, `${M}+r`)
    const p = await open('sample.pptx')
    await p.page.locator('.de-slide-frame').first().click()
    await press(p, 'Escape', `${M}+r`)
    expect([...(await left(v)), ...(await left(p))]).toEqual([...'typed'])
    expect([...v.errors, ...p.errors]).toEqual([])
  })

  test('the text of a slide: alignment and size; with nothing edited the keys are the browser\'s', async () => {
    const v = await open('sample.pptx')
    await v.page.locator('.de-slide-frame').first().getByText('office-engine').first().click()
    await v.page.locator('.de-txt-edit').waitFor()
    await press(v, `${M}+a`)
    const at = () => v.page.locator('.de-txt-edit').getByText('office-engine').first().evaluate((e) => getComputedStyle(e).textAlign)
    await press(v, `${M}+r`)
    expect(await at()).toBe('right')
    await press(v, `${M}+e`)
    expect(await at()).toBe('center')
    await press(v, `${M}+]`, `${M}+[`, `${M}+j`)
    expect(await at()).toBe('justify')
    expect(await left(v)).toEqual([])

    const r = await viewer({ src: 'samples/sample.docx' })
    await r.page.locator('.de-page .de-p').last().click()
    const taken = (x: Viewer) => x.page.evaluate(() => {
      const e = new KeyboardEvent('keydown', { key: 'r', code: 'KeyR', ctrlKey: true, bubbles: true, cancelable: true })
      document.activeElement!.dispatchEvent(e)
      return e.defaultPrevented
    })
    expect(await taken(r)).toBe(false)

    // a file that cannot be edited, in a viewer that edits those that can
    const f = await viewer({ src: 'samples/sample.eml', editable: true })
    await f.page.locator('.de-page').first().click()
    expect(await f.page.evaluate(() => !!document.activeElement!.closest('.de-root'))).toBe(true)
    expect(await taken(f)).toBe(false)
    expect([...v.errors, ...r.errors, ...f.errors]).toEqual([])
  })
})
