/** QA round 3: the keyboard after a dialog, a thumbnail, a sheet tab */
import { describe, expect, test } from 'bun:test'
import { docxParas, openFile, paraText, runsOf, useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

useBrowser()

const active = (v: Viewer) =>
  v.page.evaluate(() => {
    const a = document.activeElement as HTMLElement | null
    return { tag: a?.tagName ?? '', inDialog: !!a?.closest('.de-dialog'), inViewer: !!a?.closest('.de-root'), cls: a?.className ?? '' }
  })
const saves = async (v: Viewer) => (await v.events('save')).length

describe('QA 3: a dialog keeps the keyboard and gives it back', () => {
  test('Tab stays inside the dialog; Escape closes it; the document has the focus again and Ctrl+S saves', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.selectText('Quarterly Report')
    await v.page.keyboard.press('ControlOrMeta+k')
    await v.page.locator('.de-dialog').waitFor()
    for (let i = 0; i < 12; i++) {
      await v.page.keyboard.press(i % 3 === 2 ? 'Shift+Tab' : 'Tab')
      expect((await active(v)).inDialog).toBe(true)
    }
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-dialog').waitFor({ state: 'detached' })
    await v.page.waitForTimeout(100)
    const a = await active(v)
    expect(a.inViewer).toBe(true)
    expect(a.tag).not.toBe('BODY')
    const n = await saves(v)
    await v.page.keyboard.press('ControlOrMeta+s')
    await v.waitEvent('save', n + 1)
    // and typing goes on in the document
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.press('ControlOrMeta+k')
    await v.page.locator('.de-dialog').waitFor()
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-dialog').waitFor({ state: 'detached' })
    await v.page.waitForTimeout(100)
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(200)
    expect(await v.page.locator('.de-page-inner').first().innerText()).toContain('Quarterly Report!')
    expect(v.errors).toEqual([])
  })
})

type V = Viewer
/** 30 presses each way never leave the dialog */
async function trapped(v: V) {
  for (const key of ['Tab', 'Shift+Tab']) {
    for (let i = 0; i < 30; i++) {
      await v.page.keyboard.press(key)
      expect([key, i, (await active(v)).inDialog]).toEqual([key, i, true])
    }
  }
}
const editing = async (viewport?: { width: number; height: number }) => {
  const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true }, { viewport })
  await v.page.locator('.de-ebar').waitFor()
  await v.page.waitForTimeout(400)
  return v
}
/** a toolbar button by its label, under "More" where the toolbar is too narrow for it */
async function tool(v: V, label: string) {
  const b = v.page.locator(`button[aria-label^="${label}"]`)
  if (!(await b.first().isVisible())) await v.page.locator('button[aria-label="More tools"]').click()
  return b.first()
}
/** a letter typed with no click lands where the caret was: the keyboard is back in the text */
async function typesOn(v: V) {
  await v.page.keyboard.type('!')
  await v.page.waitForTimeout(200)
  expect(await v.page.locator('.de-page-inner').first().innerText()).toContain('Quarterly Report!')
}
const focused = (v: V, selector: string) => v.page.evaluate((q) => !!document.activeElement?.matches(q), selector)

describe('the dialogs of a document are the shared one (#371, #183, #449)', () => {
  for (const [button, name] of [['Page setup', 'Page setup'], ['Header & footer', 'Header and footer']]) {
    test(`${button}: from the keyboard the focus goes in, stays in, and comes back to the button`, async () => {
      const v = await editing()
      await (await tool(v, button)).focus()
      await v.page.keyboard.press('Enter')
      const dlg = v.page.getByRole('dialog', { name, exact: true })
      await dlg.waitFor()
      expect(await dlg.getAttribute('aria-modal')).toBe('true')
      expect((await active(v)).inDialog).toBe(true)
      // the first field, not a button
      expect(await focused(v, 'select, textarea, input')).toBe(true)
      await trapped(v)
      // a click on the box itself (its title) keeps the keyboard in it
      await dlg.locator('.de-dialog-title').click()
      await v.page.keyboard.press('Shift+Tab')
      expect((await active(v)).inDialog).toBe(true)
      await dlg.locator('.de-dialog-title').click()
      await v.page.keyboard.press('Escape')
      await dlg.waitFor({ state: 'detached' })
      await v.page.waitForTimeout(100)
      expect(await focused(v, `button[aria-label^="${button}"]`)).toBe(true)
      // the button has the keyboard: it opens the dialog again
      await v.page.keyboard.press('Enter')
      await dlg.waitFor()
      expect(v.errors).toEqual([])
    })

    test(`${button}: opened by the mouse and applied, the keyboard is back in the text`, async () => {
      const v = await editing()
      await v.selectText('Quarterly Report', 'end')
      await (await tool(v, button)).click()
      const dlg = v.page.getByRole('dialog', { name, exact: true })
      await dlg.getByRole('button', { name: 'Apply' }).click()
      await dlg.waitFor({ state: 'detached' })
      await v.page.waitForTimeout(100)
      expect(await focused(v, '.de-pages')).toBe(true)
      await typesOn(v)
    })

    test(`${button}: on a short screen Apply is scrolled into view and clicked`, async () => {
      const v = await editing({ width: 844, height: 390 })
      await (await tool(v, button)).click()
      const dlg = v.page.getByRole('dialog', { name, exact: true })
      const apply = dlg.getByRole('button', { name: 'Apply' })
      await apply.scrollIntoViewIfNeeded()
      const box = (await apply.boundingBox())!
      expect(box.y + box.height).toBeLessThanOrEqual(390)
      expect((await dlg.locator('.de-dialog-title').boundingBox())!.y).toBeGreaterThanOrEqual(0)
      await v.page.mouse.click(box.x + box.width / 2, box.y + box.height / 2)
      await dlg.waitFor({ state: 'detached' })
    })
  }

  test('a press beside a dialog with changes does not drop them; without changes it closes', async () => {
    const v = await editing()
    const dlg = v.page.getByRole('dialog', { name: 'Header and footer' })
    await (await tool(v, 'Header & footer')).click()
    await dlg.locator('textarea').fill('kept')
    await v.page.mouse.click(10, 990)
    expect(await dlg.locator('textarea').inputValue()).toBe('kept')
    expect((await active(v)).inDialog).toBe(true)
    await v.page.keyboard.press('Escape')
    await dlg.waitFor({ state: 'detached' })
    await (await tool(v, 'Header & footer')).click()
    await dlg.waitFor()
    await v.page.mouse.click(10, 990)
    await dlg.waitFor({ state: 'detached' })
  })

  test('a press closes only when it starts and ends beside the dialog', async () => {
    const v = await editing()
    await v.selectText('Quarterly Report')
    await v.page.keyboard.press('ControlOrMeta+k')
    const dlg = v.page.locator('.de-dialog')
    const field = (await dlg.locator('input').boundingBox())!
    const inField = [field.x + 10, field.y + field.height / 2] as const
    for (const [from, to] of [[inField, [10, 990]], [[10, 990], inField]] as const) {
      await v.page.mouse.move(...(from as [number, number]))
      await v.page.mouse.down()
      await v.page.mouse.move(...(to as [number, number]))
      await v.page.mouse.up()
      expect(await dlg.count()).toBe(1)
    }
    await v.page.mouse.click(10, 990)
    await dlg.waitFor({ state: 'detached' })
  })

  test('Document details: the focus goes in, stays in, and comes back', async () => {
    const v = await editing()
    await v.page.locator('.de-bar .de-file').focus()
    await v.page.keyboard.press('Enter')
    const highlighted = v.page.locator('.de-dd-hi .de-dd-text')
    for (let i = 0; i < 20 && (await highlighted.innerText()) !== 'Document details'; i++) await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.press('Enter')
    const dlg = v.page.getByRole('dialog', { name: 'Document details' })
    await dlg.waitFor()
    expect(await dlg.getAttribute('aria-modal')).toBe('true')
    expect((await active(v)).inDialog).toBe(true)
    await trapped(v)
    await v.page.keyboard.press('Escape')
    await dlg.waitFor({ state: 'detached' })
    await v.page.waitForTimeout(100)
    expect(await focused(v, '.de-file')).toBe(true)
    const n = await saves(v)
    await v.page.keyboard.press('ControlOrMeta+s')
    await v.waitEvent('save', n + 1)
    // opened by the mouse, from the text: back in the text, where typing goes on
    await v.selectText('Quarterly Report', 'end')
    await v.menu('Document details')
    await dlg.getByRole('button', { name: 'Close' }).click()
    await dlg.waitFor({ state: 'detached' })
    await v.page.waitForTimeout(100)
    expect(await focused(v, '.de-pages')).toBe(true)
    await typesOn(v)
    expect(v.errors).toEqual([])
  })
})

describe('QA 3: presentations', () => {
  test('after a click on a thumbnail the slides have the keyboard: Ctrl+S saves', async () => {
    const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.page.locator('.de-thumb').nth(2).click()
    await v.page.waitForTimeout(200)
    // (the slide list, which has keys of its own for the slide clicked and passes the others on: #226)
    expect((await active(v)).cls).toContain('de-thumbs')
    const n = await saves(v)
    await v.page.keyboard.press('ControlOrMeta+s')
    await v.waitEvent('save', n + 1)
    expect(v.errors).toEqual([])
  })

  test('a new text box takes what is typed next', async () => {
    const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.pick('Insert', 'Text box')
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.waitForTimeout(200)
    await v.page.keyboard.type('Hello box')
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(300)
    const { engine } = await openFile((await v.save()).bytes)
    const texts = ((await engine.call('pptx.slide', [0])) as any).els.map((e: any) => (e.text?.paras ?? []).map((p: any) => p.runs.map((r: any) => r.text).join('')).join('|'))
    expect(texts).toContain('Hello box')
    expect(v.errors).toEqual([])
  })
})

describe('QA 3: spreadsheets', () => {
  test('Ctrl+S saves with the focus on a sheet tab', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.typeCell('J10', 'x')
    await v.page.locator('.de-tab[role=tab]').first().focus()
    const n = await saves(v)
    await v.page.keyboard.press('ControlOrMeta+s')
    await v.waitEvent('save', n + 1)
    expect(v.errors).toEqual([])
  })
})

describe('a click on Save leaves the keyboard in the document', () => {
  test('a document: the caret stays, Ctrl/⌘+Z undoes the typing just saved', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.type('XYZ')
    await v.page.waitForTimeout(200)
    await v.save()
    expect((await active(v)).cls).toContain('de-pages')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(200)
    expect(await v.pagesText()).not.toContain('Quarterly ReportXYZ')
    expect(v.errors).toEqual([])
  })

  test('a document: a word an IME is still composing is in the file saved, and the typing goes on after it', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.type(' ab')
    await v.page.waitForTimeout(200)
    // Telex half way through a word: "việ" is still underlined when Save is clicked
    const cdp = await v.page.context().newCDPSession(v.page)
    await cdp.send('Input.imeSetComposition', { text: 'việ', selectionStart: 3, selectionEnd: 3 })
    await v.page.waitForTimeout(200)
    const lines = (await docxParas((await v.save()).bytes)).map(paraText)
    expect(lines).toContain('Quarterly Report abviệ')
    expect((await active(v)).cls).toContain('de-pages')
    await v.page.keyboard.type('t')
    await v.page.waitForTimeout(200)
    expect(await v.pagesText()).toContain('Quarterly Report abviệt')
    expect(v.errors).toEqual([])
  })

  test('a document: a font size typed in the toolbar, with no Enter, is in the file saved', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.selectText('Quarterly Report')
    const size = v.page.locator('.de-size-input')
    await size.click()
    await size.fill('31')
    const runs = (await docxParas((await v.save()).bytes)).flatMap(runsOf)
    expect(runs.find((r) => r.text.includes('Quarterly Report'))?.s.sz).toBe(31)
    expect(v.errors).toEqual([])
  })

  test('a sheet: the grid keeps the focus, Ctrl/⌘+Z takes the cell back', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.typeCell('J10', 'saved')
    await v.save()
    expect((await active(v)).inViewer).toBe(true)
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('')
    expect(v.errors).toEqual([])
  })

  test('a sheet: a cell still being typed in, in the cell or the formula bar, is written into the file saved', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    // no Enter: the edit is still open when Save is clicked
    await v.clickCell('J10')
    await v.page.keyboard.type('typed, then Save')
    expect((await xlsxSheet((await v.save()).bytes)).cell('J10')).toBe('typed, then Save')
    expect((await active(v)).inViewer).toBe(true)
    await v.clickCell('J11')
    await v.page.locator('.de-fx-input').click()
    await v.page.keyboard.type('in the bar, then Save')
    const s = await xlsxSheet((await v.save()).bytes)
    expect(s.cell('J10')).toBe('typed, then Save')
    expect(s.cell('J11')).toBe('in the bar, then Save')
    // the edit is closed: Ctrl/⌘+Z takes the last cell back
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J11')).toBe('')
    expect(v.errors).toEqual([])
  })

  test('a sheet: a sheet name still being typed is the one saved', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.page.locator('.de-tab').filter({ hasText: 'Sales' }).dblclick()
    await v.page.locator('.de-tab-input').waitFor()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.type('Renamed')
    expect((await xlsxSheet((await v.save()).bytes)).names).toEqual(['Renamed', 'Notes', 'Data'])
    expect(v.errors).toEqual([])
  })

  test('slides: Ctrl/⌘+Z takes back the text typed in a shape', async () => {
    const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    const slide = v.page.locator('.de-slide-frame').first()
    await slide.getByText('office-engine').first().click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.type('Saved title')
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(300)
    await v.save()
    expect((await active(v)).cls).toContain('de-scroll')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForFunction(() => !document.querySelector('.de-slide-frame')?.textContent?.includes('Saved title'))
    expect(await slide.innerText()).toContain('office-engine')
    expect(v.errors).toEqual([])
  })

  test('saving: the button is shown as busy but keeps a keyboard focus it had', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(200)
    const button = v.barButton('Save')
    await button.focus()
    const n = await saves(v)
    await v.page.keyboard.press('Enter')
    await v.waitEvent('save', n + 1)
    await v.page.waitForTimeout(100)
    const a = await active(v)
    expect(a.tag).toBe('BUTTON')
    expect(a.inViewer).toBe(true)
    expect(v.errors).toEqual([])
  })
})
