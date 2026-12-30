/**
 * The keyboard alone: no surface keeps it (#370), the toolbar is one tab stop, the sheet keys of #376, and the focus is
 * somewhere and said (#375)
 */
import { describe, expect, test } from 'bun:test'
import { chartBook } from '../test/xlsx-chartsheet'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

/** where the focus is: the part of the viewer, and the control */
const at = (v: Viewer) =>
  v.page.evaluate(() => {
    let a = document.activeElement as HTMLElement | null
    while (a?.shadowRoot?.activeElement) a = a.shadowRoot.activeElement as HTMLElement
    const parts = ['.de-dd-pop', '.de-ctx', '.de-present', '.de-bar', '.de-ebar', '.de-find', '.de-cm-panel', '.de-tab-bar', '.de-zoom', '.de-pages', '.de-grid', '.de-scroll']
    return {
      part: parts.find((p) => a?.closest(p)) ?? (a?.closest('.de-root') ? 'viewer' : a === document.body || !a ? 'body' : 'host'),
      name: a?.getAttribute('aria-label') || a?.textContent?.trim().slice(0, 40) || a?.className || a?.tagName || '',
    }
  })
const part = async (v: Viewer) => (await at(v)).part
const name = async (v: Viewer) => (await at(v)).name
const press = async (v: Viewer, ...keys: string[]) => {
  for (const k of keys) {
    await v.page.keyboard.press(k)
    await v.page.waitForTimeout(60)
  }
}
const doc = async (props: Record<string, string | number | boolean> = {}) => {
  const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true, ...props })
  await v.page.locator('.de-ebar').waitFor()
  await v.selectText('Quarterly Report', 'end')
  return v
}
const sheet = async (editable = true, height = 1000) => {
  const v = await viewer({ src: 'samples/sample.xlsx', editable, onSave: true }, { viewport: { width: 1600, height } })
  if (editable) await v.page.locator('.de-ebar').waitFor()
  await v.page.locator('.de-fx[data-shown="A1"]').waitFor()
  await v.page.locator('.de-grid').focus()
  return v
}
const cell = (v: Viewer) => v.page.locator('.de-fx-ref').innerText()

describe('the toolbar is one tab stop (#370)', () => {
  test('one control of it is in the Tab order; arrows, Home and End move; disabled and hidden ones are passed', async () => {
    const v = await doc()
    const stops = () => v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-ebar button:not([disabled]), .de-ebar input:not([type=color])')].filter((x) => x.tabIndex >= 0).length)
    expect(await stops()).toBe(1)
    expect(await v.page.locator('.de-ebar').getAttribute('aria-label')).toBeTruthy()
    await press(v, 'Alt+F10')
    expect(await part(v)).toBe('.de-ebar')
    const first = await name(v)
    await press(v, 'ArrowRight')
    const second = await name(v)
    expect(second).not.toBe(first)
    await press(v, 'End')
    expect(await name(v)).not.toBe(first)
    await press(v, 'ArrowRight')
    expect(await name(v)).toBe(first)
    await press(v, 'ArrowLeft', 'Home')
    expect(await name(v)).toBe(first)
    // Undo and Redo are disabled in a document not changed yet: the first control is not one of them
    expect(first).not.toContain('Undo')
    expect(await stops()).toBe(1)
    // one press of Tab goes on to the document; the way back is to the control the keyboard was on
    await press(v, 'ArrowRight', 'Tab')
    expect(await part(v)).toBe('.de-pages')
    await press(v, 'Escape', 'Shift+Tab')
    expect(await part(v)).toBe('.de-ebar')
    expect(await name(v)).toBe(second)
    expect(v.errors).toEqual([])
  })

  test('the size box keeps the arrows that move its caret, and hands over at its edges', async () => {
    const v = await doc()
    await v.page.locator('input[aria-label="Font size"]').focus()
    await v.page.locator('input[aria-label="Font size"]').evaluate((x: HTMLInputElement) => x.setSelectionRange(1, 1))
    await press(v, 'ArrowLeft')
    expect(await name(v)).toBe('Font size')
    await press(v, 'ArrowLeft')
    expect(await name(v)).toContain('Decrease')
  })

  test('a command pressed in the toolbar works on the selection of the document; Escape goes back to it', async () => {
    const v = await doc()
    await v.selectText('Quarterly')
    await press(v, 'Alt+F10')
    for (let i = 0; i < 40 && !(await name(v)).startsWith('Bold'); i++) await press(v, 'ArrowRight')
    const was = await v.page.locator('button[aria-label^="Bold"]').getAttribute('aria-pressed')
    await press(v, 'Enter')
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('button[aria-label^="Bold"]').getAttribute('aria-pressed')).not.toBe(was)
    // (a command leaves the keyboard in the document, as it did)
    expect(await part(v)).toBe('.de-pages')
    await press(v, 'Alt+F10')
    expect(await name(v)).toStartWith('Bold')
    await press(v, 'Escape')
    expect(await part(v)).toBe('.de-pages')
    expect(await v.page.evaluate(() => getSelection()!.toString())).toBe('Quarterly')
    expect(v.errors).toEqual([])
  })

  test('a control that becomes disabled under the focus hands it to the one beside it', async () => {
    const v = await doc()
    await press(v, 'Alt+F10')
    const first = await name(v)
    await v.page.evaluate(() => ((document.activeElement as HTMLButtonElement).disabled = true))
    await v.page.waitForTimeout(150)
    expect(await part(v)).toBe('.de-ebar')
    expect(await name(v)).not.toBe(first)
  })

  test('a host’s own buttons and lists are in the one stop too', async () => {
    const v = await doc({ components: true })
    const stops = () => v.page.evaluate(() => [...document.querySelectorAll<HTMLButtonElement>('.de-ebar button, .de-ebar input:not([type=color])')].filter((x) => !x.disabled && x.tabIndex >= 0).length)
    await v.page.waitForTimeout(100)
    expect(await stops()).toBe(1)
    await press(v, 'Alt+F10')
    const first = await name(v)
    await press(v, 'ArrowRight', 'ArrowRight')
    expect(await name(v)).not.toBe(first)
    expect(await part(v)).toBe('.de-ebar')
    expect(await stops()).toBe(1)
  })

  test('right to left, the arrows are mirrored', async () => {
    const v = await doc()
    await v.page.evaluate(() => (document.querySelector<HTMLElement>('.de-ebar')!.style.direction = 'rtl'))
    await press(v, 'Alt+F10')
    const first = await name(v)
    await press(v, 'ArrowLeft')
    expect(await name(v)).not.toBe(first)
    await press(v, 'ArrowRight')
    expect(await name(v)).toBe(first)
  })

})

describe('a way out of every surface, and back (#370)', () => {
  test('document: Tab still types a tab; Escape then Tab leaves without changing the file, Escape then Shift+Tab too', async () => {
    const v = await doc()
    await press(v, 'Escape', 'Tab')
    expect(await part(v)).not.toBe('.de-pages')
    expect(await v.page.locator('.de-bar button.de-save-dirty').count()).toBe(0)
    await v.selectText('Quarterly Report', 'end')
    await press(v, 'Escape', 'Shift+Tab')
    expect(await part(v)).toBe('.de-ebar')
    await press(v, 'Escape')
    expect(await part(v)).toBe('.de-pages')
    await press(v, 'Tab')
    expect(await part(v)).toBe('.de-pages')
    await v.page.locator('.de-bar button.de-save-dirty').waitFor()
    // a key between the two: the Tab is the document's again
    await press(v, 'Escape', 'ArrowLeft', 'Tab')
    expect(await part(v)).toBe('.de-pages')
    expect(v.errors).toEqual([])
  })

  test('document: the Escape that ends format painting does not arm the way out', async () => {
    const v = await doc()
    await v.page.locator('button[aria-label^="Paint format"]').click()
    await press(v, 'Escape', 'Tab')
    expect(await part(v)).toBe('.de-pages')
    await press(v, 'Escape', 'Tab')
    expect(await part(v)).not.toBe('.de-pages')
  })

  test('Alt+F10, Alt+. and F6 / Ctrl+F6 go from the document to the toolbar and round the regions', async () => {
    const v = await doc({ comments: 1 })
    for (const key of ['Alt+F10', process.platform === 'darwin' ? 'Control+Period' : 'Alt+Period', 'Shift+F6', 'Control+Shift+F6']) {
      await v.selectText('Quarterly Report', 'end')
      await press(v, key)
      expect([key, await part(v)]).toEqual([key, '.de-ebar'])
    }
    await press(v, 'F6')
    expect(await part(v)).toBe('.de-pages')
    await press(v, 'Control+F6')
    expect(await part(v)).toBe('.de-zoom')
    await press(v, 'Shift+F6')
    expect(await part(v)).toBe('.de-pages')
    await press(v, 'Shift+F6', 'Shift+F6')
    expect(await part(v)).toBe('.de-bar')
  })

  test('editable sheet: Tab moves the cell; Escape then Tab leaves, and Escape then Shift+Tab reaches the toolbar', async () => {
    const v = await sheet()
    // (row 1 of the sample is one merged title)
    await press(v, 'ArrowDown', 'Tab')
    expect(await cell(v)).toBe('B2')
    await press(v, 'Escape', 'Tab')
    expect(await part(v)).toBe('.de-tab-bar')
    expect(await cell(v)).toBe('B2')
    await v.page.locator('.de-grid').focus()
    await press(v, 'Escape', 'Shift+Tab')
    expect(await part(v)).toBe('.de-ebar')
    await press(v, 'Escape')
    expect(await part(v)).toBe('.de-grid')
    await press(v, 'Shift+Tab')
    expect(await cell(v)).toBe('A2')
  })

  test('editable sheet: the Escape that cancels an entry does not arm the way out', async () => {
    const v = await sheet()
    await press(v, 'ArrowDown')
    await v.page.keyboard.type('x')
    await press(v, 'Escape', 'Tab')
    expect(await part(v)).toBe('.de-grid')
    expect(await cell(v)).toBe('B2')
  })

  test('read-only sheet: Tab and Shift+Tab leave the grid', async () => {
    const v = await sheet(false)
    await press(v, 'Tab')
    expect(await part(v)).not.toBe('.de-grid')
    await v.page.locator('.de-grid').focus()
    await press(v, 'Shift+Tab')
    expect(await part(v)).not.toBe('.de-grid')
    expect(await cell(v)).toBe('A1')
  })

  test('the source pane: F6 comes to its text, Escape then Tab leaves it, Tab alone indents', async () => {
    const v = await viewer({ src: 'samples/sample.md', editable: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.page.locator('[data-testid=de-code-toggle]').click()
    const source = v.page.locator('[data-testid=de-source-input]')
    await source.waitFor()
    await v.page.locator('.de-pages').focus()
    await press(v, 'Shift+F6')
    await v.page.waitForFunction(() => document.activeElement?.getAttribute('data-testid') === 'de-source-input')
    const was = await source.inputValue()
    await press(v, 'Tab')
    expect(await source.inputValue()).not.toBe(was)
    await press(v, 'Escape', 'Tab')
    expect(await v.page.evaluate(() => document.activeElement?.getAttribute('data-testid'))).not.toBe('de-source-input')
  })

  test('a viewer in a dialog of the page around it: the keys and Escape work as elsewhere', async () => {
    const v = await doc()
    await v.page.evaluate(() => document.querySelector('.de-root')!.parentElement!.setAttribute('role', 'dialog'))
    await press(v, 'Alt+F10')
    expect(await part(v)).toBe('.de-ebar')
    await press(v, 'Escape')
    expect(await part(v)).toBe('.de-pages')
  })

  test('one viewer’s keys stay in that viewer (shadow root, two on a page)', async () => {
    const v = await viewer({}, { page: 'embed.html', wait: false })
    await v.page.locator('#wc .de-pages').waitFor()
    await v.page.locator('#wc .de-scroll').focus()
    await press(v, 'F6')
    expect(await v.page.evaluate(() => document.activeElement?.id)).toBe('wc')
    expect(await part(v)).toBe('.de-zoom')
    await press(v, 'Shift+F6')
    expect(await part(v)).toBe('.de-scroll')
  })
})

describe('sheet keys (#376) and sheet tabs (#370)', () => {
  test('Ctrl+PageDown / Ctrl+PageUp and with Alt: the next and the previous sheet', async () => {
    const v = await sheet()
    const current = () => v.page.locator('.de-tab[aria-selected="true"]').innerText()
    const first = await current()
    await press(v, 'Control+PageDown')
    const second = await current()
    expect(second).not.toBe(first)
    expect(await part(v)).toBe('.de-grid')
    await press(v, 'Control+PageUp')
    expect(await current()).toBe(first)
    await press(v, 'Control+Alt+PageDown')
    expect(await current()).toBe(second)
    await press(v, 'Control+Alt+PageUp', 'Control+PageUp')
    expect(await current()).toBe(first)
    // PageDown alone still scrolls a screen of rows
    await press(v, 'PageDown')
    expect(await current()).toBe(first)
    expect(await cell(v)).not.toBe('A1')
  })

  test('the keys go over a chart sheet too, on it and off it, and F6 comes back to it', async () => {
    const body = Buffer.from(await (await chartBook()).arrayBuffer())
    for (const editable of [true, false]) {
      const v = await viewer({ src: 'gen/tabs.xlsx', name: 'tabs.xlsx', editable }, { setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
      const current = () => v.page.locator('.de-tab[aria-selected="true"]').innerText()
      await v.page.locator('.de-grid').focus()
      expect(await current()).toBe('Data')
      await press(v, 'Control+PageDown')
      expect([await current(), await name(v)]).toEqual(['Graph', 'Graph'])
      await press(v, 'F6')
      expect(await part(v)).toBe('.de-tab-bar')
      await press(v, 'Shift+F6', 'Control+PageDown')
      expect([await current(), await part(v)]).toEqual(['Notes', '.de-grid'])
      await press(v, 'Control+PageUp', 'Control+PageUp', 'Control+PageUp')
      expect([await current(), await part(v)]).toEqual(['Data', '.de-grid'])
      expect(v.errors).toEqual([])
    }
  })

  test('the Menu key opens the cell menu beside the active cell', async () => {
    // (tall enough for the menu to hang from the cell)
    const v = await sheet(true, 1600)
    await press(v, 'ArrowDown', 'ArrowDown', 'ArrowRight')
    await press(v, 'ContextMenu')
    const menu = (await v.page.locator('.de-ctx').boundingBox())!
    const sel = (await v.page.locator('.de-sel').first().boundingBox())!
    expect(Math.abs(menu.x - sel.x)).toBeLessThan(30)
    expect(Math.abs(menu.y - (sel.y + sel.height))).toBeLessThan(30)
    expect(await cell(v)).toBe('B3')
    // (the sheet at another zoom: the cell is elsewhere)
    await press(v, 'Escape')
    await v.page.evaluate(() => (document.querySelector('.de-zoom button:last-of-type') as HTMLElement).click())
    await press(v, 'ContextMenu')
    const far = (await v.page.locator('.de-ctx').boundingBox())!
    const box = (await v.page.locator('.de-sel').first().boundingBox())!
    expect(box.width).not.toBe(sel.width)
    expect(Math.abs(far.x - box.x)).toBeLessThan(30)
    expect(Math.abs(far.y - (box.y + box.height))).toBeLessThan(30)
  })

  test('the tab list is one stop; arrows move in it, Enter takes the sheet', async () => {
    const v = await sheet()
    const tabs = v.page.locator('.de-tabs [role=tab]')
    expect(await tabs.evaluateAll((x: HTMLElement[]) => x.filter((b) => b.tabIndex >= 0).length)).toBe(1)
    await tabs.first().focus()
    await press(v, 'ArrowRight')
    expect(await name(v)).toBe(await tabs.nth(1).innerText())
    await press(v, 'Home')
    expect(await name(v)).not.toBe(await tabs.nth(1).innerText())
    await press(v, 'End', 'Escape')
    expect(await part(v)).toBe('.de-grid')
    expect(await tabs.first().getAttribute('aria-selected')).toBe('true')
    await tabs.first().focus()
    await press(v, 'ArrowRight', 'Enter')
    expect(await tabs.nth(1).getAttribute('aria-selected')).toBe('true')
    // (the sheet opened has the keyboard)
    expect(await part(v)).toBe('.de-grid')
  })

  test('a sheet renamed by the keyboard or not: the focus is not left on the page', async () => {
    const v = await sheet()
    for (const key of ['Enter', 'Escape']) {
      await v.page.locator('.de-tabs [role=tab]').first().dblclick()
      await v.page.locator('.de-tab-input').waitFor()
      await press(v, key)
      expect(await part(v)).toBe('.de-grid')
    }
  })
})

describe('menus and lists (#375)', () => {
  const focusedOption = (v: Viewer) => v.page.evaluate(() => (document.activeElement?.getAttribute('role') === 'option' ? document.activeElement.textContent!.trim() : ''))

  test('a list opened by the keyboard has the focus on its option; Escape and a pick give it back to the button', async () => {
    const v = await doc()
    // (the name of the list, then the value: the font's name is in a language of its own)
    const font = v.page.locator('.de-ebar').getByRole('button', { name: /^Font (?!size)/ })
    await font.focus()
    await press(v, 'Enter')
    const first = await focusedOption(v)
    expect(first).toBeTruthy()
    await press(v, 'ArrowDown')
    expect(await focusedOption(v)).not.toBe(first)
    await press(v, 'Escape')
    expect(await font.evaluate((e) => e === document.activeElement)).toBe(true)
    // (a pick leaves the keyboard in the document, where the command puts it)
    await press(v, 'ArrowDown', 'Home', 'Enter')
    await v.page.locator('.de-ebar').getByRole('button', { name: 'Font Arial', exact: true }).waitFor()
    await v.page.waitForTimeout(200)
    expect(await part(v)).toBe('.de-pages')
    await font.focus()
    await press(v, 'Enter', 'Tab')
    await v.page.locator('.de-dd-pop').waitFor({ state: 'detached' })
    // (on from the button: the toolbar is one stop, so to the document)
    expect(await part(v)).toBe('.de-pages')
  })

  test('a list opened by the mouse takes no focus, and the selection stays', async () => {
    const v = await doc()
    await v.selectText('Quarterly')
    await v.page.locator('.de-ebar').getByRole('button', { name: /^Font (?!size)/ }).click()
    expect(await part(v)).toBe('.de-pages')
    await v.option('Arial').click()
    expect(await part(v)).toBe('.de-pages')
    expect(await v.page.evaluate(() => getSelection()!.toString())).toBe('Quarterly')
  })

  test('the context menu from the Menu key: its items have the focus, Escape gives the document back its selection', async () => {
    const v = await doc()
    await v.selectText('Quarterly')
    await press(v, 'ContextMenu')
    await v.page.locator('.de-ctx').waitFor()
    expect(await part(v)).toBe('.de-ctx')
    const first = await name(v)
    await press(v, 'ArrowDown')
    expect(await name(v)).not.toBe(first)
    await press(v, 'Escape')
    await v.page.locator('.de-ctx').waitFor({ state: 'detached' })
    expect(await part(v)).toBe('.de-pages')
    expect(await v.page.evaluate(() => getSelection()!.toString())).toBe('Quarterly')
    // and a command picked there works on that selection: Cut
    await press(v, 'ContextMenu')
    for (let i = 0; i < 12 && !(await name(v)).startsWith('Cut'); i++) await press(v, 'ArrowDown')
    await press(v, 'Enter')
    await v.page.waitForTimeout(300)
    expect(await part(v)).toBe('.de-pages')
    expect(await v.page.locator('.de-page-inner').first().innerText()).not.toContain('Quarterly Report')
  })

  test('the context menu from the mouse takes no focus', async () => {
    const v = await doc()
    await v.selectText('Quarterly')
    await v.page.locator('.de-pages [data-pa]').first().click({ button: 'right' })
    await v.page.locator('.de-ctx').waitFor()
    expect(await part(v)).toBe('.de-pages')
  })

  test('the values of a validated cell are said from the field: aria-activedescendant', async () => {
    const v = await sheet()
    await press(v, 'ControlOrMeta+a')
    await v.page.locator('button[aria-label^="Data validation"]').click()
    await v.page.locator('.de-dialog textarea').fill('one\ntwo')
    await press(v, 'Tab')
    await v.page.locator('.de-dialog .de-btn-primary').click()
    await v.page.locator('.de-list-btn').waitFor()
    await v.page.locator('.de-grid').focus()
    await press(v, 'Alt+ArrowDown')
    await v.page.locator('.de-listcard [role=option]').first().waitFor()
    await press(v, 'ArrowDown')
    const said = () =>
      v.page.evaluate(() => {
        const a = document.activeElement!
        const id = a.getAttribute('aria-activedescendant')
        return id && a.getAttribute('aria-controls') ? document.getElementById(id)?.textContent : null
      })
    expect(await said()).toBe('one')
    await press(v, 'ArrowDown')
    expect(await said()).toBe('two')
    await press(v, 'Escape')
    expect(await said()).toBe(null)
  })
})

describe('the focus comes back, and what changes is said (#375)', () => {
  test('the find count is a status; closing the bar gives the document the focus', async () => {
    const v = await doc()
    await press(v, 'ControlOrMeta+f')
    await v.page.keyboard.type('Report')
    await v.page.locator('.de-find [role=status]').filter({ hasText: '1 /' }).waitFor()
    await press(v, 'Escape')
    expect(await part(v)).toBe('.de-pages')
  })

  test('the comments panel closed by its button, by keyboard: back to the document', async () => {
    const v = await doc({ comments: 1 })
    await v.page.locator('[data-testid=de-comments-toggle]').click()
    if (!(await v.page.locator('.de-cm-panel').count())) await v.page.locator('[data-testid=de-comments-toggle]').click()
    await v.page.locator('.de-cm-panel button[aria-label="Close comments"]').focus()
    await press(v, 'Enter')
    await v.page.locator('.de-cm-panel').waitFor({ state: 'detached' })
    await v.page.waitForTimeout(100)
    expect(await part(v)).toBe('.de-pages')
  })

  test('Escape in the comments panel goes back to the document', async () => {
    const v = await doc({ comments: 1 })
    if (!(await v.page.locator('.de-cm-panel').count())) await v.page.locator('[data-testid=de-comments-toggle]').click()
    await v.page.locator('.de-cm-panel button[aria-label="Close comments"]').focus()
    await press(v, 'Escape')
    expect(await part(v)).toBe('.de-pages')
    expect(await v.page.locator('.de-cm-panel').count()).toBe(1)
  })

  test('Escape in a comment being written drops it and leaves the keyboard in the document', async () => {
    const v = await doc({ comments: 1 })
    await v.selectText('Quarterly')
    await press(v, 'ControlOrMeta+Alt+m')
    await v.page.locator('.de-cm-draft textarea:focus').waitFor()
    await press(v, 'Escape')
    await v.page.locator('.de-cm-draft').waitFor({ state: 'detached' })
    await v.page.waitForTimeout(100)
    expect(await part(v)).toBe('.de-pages')
  })

  test('the slide show is a named region that says its slide; Escape returns to the slides', async () => {
    for (const editable of [true, false]) {
      const v = await viewer({ src: 'samples/sample.pptx', editable })
      await v.page.locator('.de-thumb').first().waitFor()
      await v.page.locator('.de-scroll').first().focus()
      await press(v, 'F5')
      const show = v.page.locator('.de-present[role=region][aria-labelledby]')
      await show.waitFor()
      await show.locator('[role=status]').filter({ hasText: 'Slide 1 of 5' }).waitFor({ state: 'attached' })
      await press(v, 'ArrowRight')
      await show.locator('[role=status]').filter({ hasText: 'Slide 2 of 5' }).waitFor({ state: 'attached' })
      await press(v, 'Escape')
      await v.page.locator('.de-present').waitFor({ state: 'detached' })
      await v.page.waitForTimeout(200)
      expect([editable, await part(v)]).toEqual([editable, '.de-scroll'])
      await v.page.close()
    }
  })

  test('the show started from a button of the bar, and ended: the focus is not on the page', async () => {
    const v = await viewer({ src: 'samples/sample.pptx' })
    await v.page.locator('.de-thumb').first().waitFor()
    await v.page.locator('.de-present-btn').focus()
    await press(v, 'Enter')
    await v.page.locator('.de-present').waitFor()
    await press(v, 'Escape')
    await v.page.waitForTimeout(200)
    expect(await part(v)).not.toBe('body')
  })
})
