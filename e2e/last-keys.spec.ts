/** #444: the keys of Word, Excel and PowerPoint whose commands were missing: Repeat, Change case */
import { afterAll, beforeAll, describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const M = 'ControlOrMeta'
const open = async (file: string) => {
  const v = await viewer({ src: `samples/${file}`, editable: true, onSave: true }, { viewport: { width: 1600, height: 900 } })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
const press = async (v: Viewer, ...keys: string[]) => {
  for (const k of keys) {
    await v.page.keyboard.press(k)
    await v.page.waitForTimeout(200)
  }
}
const pressed = (v: Viewer, name: string) => v.page.locator(`.de-ebar button[aria-label^="${name}"]`).first().getAttribute('aria-pressed')

describe('#444 Repeat', () => {
  test('a document: F4 and Ctrl+Y format what is selected then; Ctrl+Y redoes first', async () => {
    const v = await open('sample.docx')
    const italic = (text: string) => v.page.locator('.de-page .de-p span', { hasText: text }).last().evaluate((e) => getComputedStyle(e).fontStyle)
    await v.selectText('Quarterly Report')
    await press(v, `${M}+i`)
    await v.selectText('This document shows ')
    await press(v, 'F4')
    expect(await italic('This document shows')).toBe('italic')
    await press(v, `${M}+z`)
    expect(await italic('This document shows')).toBe('normal')
    await press(v, `${M}+y`)
    expect(await italic('This document shows')).toBe('italic')
    await press(v, `${M}+z`, 'F4')
    expect(await italic('This document shows')).toBe('italic')
    expect(v.errors).toEqual([])
  })

  test('a sheet: a format and rows on other cells; in a formula F4 stays the $ of a reference', async () => {
    const v = await open('sample.xlsx')
    const grid = v.page.locator('.de-grid').first()
    await v.page.mouse.click(420, 420)
    await press(v, `${M}+b`, 'ArrowDown', 'ArrowDown')
    const was = await pressed(v, 'Bold')
    await press(v, 'F4')
    expect([was, await pressed(v, 'Bold')]).toEqual(['false', 'true'])
    await press(v, 'ArrowDown')
    await press(v, `${M}+y`)
    expect(await pressed(v, 'Bold')).toBe('true')
    // a number format, done again elsewhere
    const format = () => v.page.locator('.de-ebar button[aria-label^="Number format"]').getAttribute('aria-label')
    await press(v, 'Control+Shift+Digit5', 'ArrowRight', 'F4')
    expect(await format()).toBe('Number format: Percent')
    // a whole row hidden, then another
    const before = await grid.innerText()
    await press(v, 'Shift+Space', 'Control+9')
    const once = await grid.innerText()
    await press(v, 'ArrowDown', 'Shift+Space', 'F4')
    expect(await grid.innerText()).not.toBe(once)
    await press(v, `${M}+z`, `${M}+z`)
    expect(await grid.innerText()).toBe(before)
    // in a formula the key is the reference's
    await press(v, 'Escape', 'ArrowRight')
    await v.page.keyboard.type('=A1')
    await press(v, 'F4')
    expect(await v.page.evaluate(() => (document.activeElement as HTMLTextAreaElement).value)).toBe('=$A$1')
    await press(v, 'Escape')
    expect(v.errors).toEqual([])
  })

  test('a slide: the text of a box, then of a shape selected whole; a duplicate', async () => {
    const v = await open('sample.pptx')
    await v.page.locator('.de-slide-frame').first().getByText('office-engine').first().click()
    const box = v.page.locator('.de-txt-edit')
    await box.waitFor()
    await press(v, `${M}+a`, `${M}+i`)
    expect(await pressed(v, 'Italic')).toBe('true')
    await press(v, 'Escape')
    await press(v, `${M}+d`)
    const shapes = () => v.page.locator('.de-slide-frame').first().locator('[data-top]').count()
    const was = await shapes()
    await press(v, 'F4')
    await v.page.waitForTimeout(300)
    expect(await shapes()).toBe(was + 1)
    await press(v, `${M}+z`)
    await v.page.waitForTimeout(300)
    expect(await shapes()).toBe(was)
    await press(v, `${M}+y`)
    await v.page.waitForTimeout(300)
    expect(await shapes()).toBe(was + 1)
    expect(v.errors).toEqual([])
  })
})

describe('#444 Change case', () => {
  test('Shift+F3 in a document and in the text of a slide', async () => {
    const v = await open('sample.docx')
    const title = v.page.locator('.de-page .de-p', { hasText: /quarterly report/i }).last()
    await v.selectText('Quarterly Report')
    for (const want of ['QUARTERLY REPORT', 'quarterly report', 'Quarterly Report']) {
      await press(v, 'Shift+F3')
      expect(await title.innerText()).toContain(want)
    }
    // the word at the caret
    await v.selectText('Quarterly Report', 'end')
    await press(v, 'Shift+F3')
    expect(await title.innerText()).toContain('Quarterly REPORT')

    const p = await open('sample.pptx')
    await p.page.locator('.de-slide-frame').first().getByText('office-engine').first().click()
    const box = p.page.locator('.de-txt-edit')
    await box.waitFor()
    await press(p, `${M}+a`, 'Shift+F3')
    const once = await box.innerText()
    await press(p, 'Shift+F3')
    expect(await box.innerText()).not.toBe(once)
    await press(p, `${M}+z`)
    expect(await box.innerText()).toBe(once)
    expect([...v.errors, ...p.errors]).toEqual([])
  })
})

describe('#444 Show formulas', () => {
  test('a sheet: Ctrl+` shows the formulas in wider columns and back; nothing is edited', async () => {
    const v = await open('sample.xlsx')
    const grid = v.page.locator('.de-grid').first()
    await v.page.mouse.click(420, 420)
    const width = () => v.page.locator('.de-head-c').first().evaluate((e) => e.getBoundingClientRect().width)
    const [narrow, values] = [await width(), await grid.innerText()]
    await press(v, 'Control+Backquote')
    expect(await width()).toBeCloseTo(narrow * 2, 0)
    expect(await grid.innerText()).toMatch(/=[A-Z]/)
    expect(await v.page.locator('.de-ebar button[aria-label^="Undo"]').isDisabled()).toBe(true)
    await press(v, 'Control+Backquote')
    expect([await width(), await grid.innerText()]).toEqual([narrow, values])
    expect(v.errors).toEqual([])
  })
})

describe('#444 Format cells', () => {
  test('a sheet: Ctrl+1 shows the selection’s formats; OK sets only what was touched, as one step', async () => {
    const v = await open('sample.xlsx')
    await v.page.mouse.click(420, 420)
    await press(v, 'Shift+ArrowRight', 'Control+1')
    const dialog = v.page.getByRole('dialog', { name: 'Format cells' })
    await dialog.waitFor()
    expect(await v.page.evaluate(() => !!document.activeElement?.closest('.de-fc'))).toBe(true)
    await dialog.getByRole('tab', { name: 'Font' }).click()
    await dialog.getByLabel('Bold').check()
    // (a number is typed key by key)
    const size = dialog.getByLabel('Size')
    await size.selectText()
    await size.press('Backspace')
    await size.pressSequentially('24')
    expect(await size.inputValue()).toBe('24')
    await dialog.getByRole('tab', { name: 'Alignment' }).click()
    const angle = dialog.getByLabel('Angle (degrees)')
    await angle.selectText()
    await angle.pressSequentially('-45')
    expect(await angle.inputValue()).toBe('-45')
    await dialog.getByRole('tab', { name: 'Border' }).click()
    await dialog.getByRole('button', { name: 'Outline' }).click()
    expect(await dialog.getByRole('button', { name: 'Top', exact: true }).getAttribute('aria-pressed')).toBe('true')
    await dialog.getByRole('tab', { name: 'Number' }).click()
    await dialog.getByLabel('Category').selectOption('percent')
    await dialog.getByRole('button', { name: 'OK' }).click()
    await dialog.waitFor({ state: 'detached' })
    await v.page.waitForTimeout(500)
    expect(await pressed(v, 'Bold')).toBe('true')
    expect(await v.page.locator('.de-ebar button[aria-label^="Number format"]').getAttribute('aria-label')).toBe('Number format: Percent')
    // the keyboard is back in the grid; one Undo takes all of it back
    await press(v, `${M}+z`)
    expect(await pressed(v, 'Bold')).toBe('false')
    await press(v, 'Control+1', 'Escape')
    expect(await dialog.count()).toBe(0)
    await press(v, 'ArrowDown')
    expect(v.errors).toEqual([])
  })
})

describe('#444 Format cells, the boxes', () => {
  test('a font or a code is emptied and typed anew; a unit is no currency', async () => {
    const v = await open('sample.xlsx')
    await v.clickCell('J20')
    const dialog = v.page.getByRole('dialog', { name: 'Format cells' })
    await press(v, 'Control+1')
    await dialog.getByLabel('Category').selectOption('custom')
    const code = dialog.getByLabel('Format code')
    await code.fill('')
    expect([await code.inputValue(), await code.count()]).toEqual(['', 1])
    await code.pressSequentially('0 "kg"')
    expect(await code.inputValue()).toBe('0 "kg"')
    await dialog.getByRole('tab', { name: 'Font' }).click()
    const font = dialog.getByRole('combobox', { name: 'Font', exact: true })
    await font.fill('')
    expect(await font.inputValue()).toBe('')
    await font.pressSequentially('Arial')
    await dialog.getByRole('button', { name: 'OK' }).click()
    await press(v, 'Control+1')
    expect(await dialog.getByLabel('Category').inputValue()).toBe('custom')
    // money of a locale keeps its sign and locale when its places change
    await dialog.getByLabel('Format code').fill('[$€-407] #,##0.00')
    await dialog.getByRole('button', { name: 'OK' }).click()
    await press(v, 'Control+1')
    expect(await dialog.getByLabel('Category').inputValue()).toBe('currency')
    await dialog.getByLabel('Decimal places').fill('1')
    await dialog.getByLabel('Category').selectOption('custom')
    expect(await dialog.getByLabel('Format code').inputValue()).toBe('[$€-407] #,##0.0')
    await press(v, 'Escape')
    expect(v.errors).toEqual([])
  })
})

describe('#444 Repeat and Show formulas, what they leave alone', () => {
  test('a sheet added leaves nothing to repeat', async () => {
    const v = await open('sample.xlsx')
    await v.clickCell('J20')
    await press(v, `${M}+b`)
    await v.page.getByRole('button', { name: 'Add sheet' }).click()
    await v.page.waitForTimeout(600)
    await press(v, 'F4')
    expect(await pressed(v, 'Bold')).toBe('false')
    expect(v.errors).toEqual([])
  })

  test('a row fitted while formulas show is as high as its values need', async () => {
    const v = await open('sample.xlsx')
    await v.typeCell('J20', `=LEN("${'word '.repeat(30)}")`)
    await v.clickCell('J20')
    await v.page.locator('.de-ebar button[aria-label^="Wrap text"]').click()
    await v.page.waitForTimeout(500)
    const height = () => v.page.locator('.de-head-r[data-row="19"]').evaluate((e) => e.getBoundingClientRect().height)
    const fit = async () => {
      await v.page.locator('[data-grip-row="19"]').dblclick()
      await v.page.waitForTimeout(500)
    }
    // (what the fit makes of the value, without the mode)
    await fit()
    const was = await height()
    expect(was).toBeLessThan(30)
    await press(v, 'Control+Backquote')
    await fit()
    await press(v, 'Control+Backquote')
    expect(await height()).toBe(was)
    expect(v.errors).toEqual([])
  })
})

describe('#444 Format cells in a room', () => {
  const PORT = 19_000 + Math.floor(Math.random() * 1000)
  let server: ReturnType<typeof Bun.spawn> | null = null
  beforeAll(async () => {
    server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
    for (let i = 0; i < 100; i++) {
      try {
        if ((await fetch(`http://localhost:${PORT}`)).ok) return
      } catch {
        // not listening yet
      }
      await Bun.sleep(50)
    }
    throw new Error('collab server did not start')
  })
  afterAll(() => server?.kill())

  test('F4 after what another did meanwhile does your own last command', async () => {
    const id = 'lk-' + Math.random().toString(36).slice(2, 8)
    await fetch(`http://localhost:${PORT}/rooms/${id}/file`, { method: 'PUT', body: readFileSync(`${SAMPLES}/sample.xlsx`), headers: { 'X-File-Name': 'sample.xlsx' } })
    const join = (user: string) => viewer({ src: `http://localhost:${PORT}/rooms/${id}/file?seq=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true })
    const [a, b] = [await join('Ann'), await join('Bob')]
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    await a.clickCell('J12')
    await press(a, `${M}+b`)
    await b.typeCell('J14', 'theirs')
    await a.page.waitForFunction(() => document.body.innerText.includes('theirs'), null, { timeout: 20_000 })
    await a.clickCell('J14')
    await press(a, 'F4')
    expect([await a.shown('J14'), await pressed(a, 'Bold')]).toEqual(['theirs', 'true'])
    expect([a.errors, b.errors]).toEqual([[], []])
  }, 90_000)

  test('rows a collaborator inserts meanwhile: the format goes to the cells the dialog was opened for', async () => {
    const id = 'lk-' + Math.random().toString(36).slice(2, 8)
    await fetch(`http://localhost:${PORT}/rooms/${id}/file`, { method: 'PUT', body: readFileSync(`${SAMPLES}/sample.xlsx`), headers: { 'X-File-Name': 'sample.xlsx' } })
    const join = (user: string) => viewer({ src: `http://localhost:${PORT}/rooms/${id}/file?seq=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true })
    const [a, b] = [await join('Ann'), await join('Bob')]
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    await a.typeCell('J12', 'mark')
    await b.page.waitForFunction(() => document.body.innerText.includes('mark'), null, { timeout: 20_000 })
    await a.clickCell('J12')
    await a.page.keyboard.press('Control+1')
    const dialog = a.page.getByRole('dialog', { name: 'Format cells' })
    await dialog.getByRole('tab', { name: 'Font' }).click()
    await dialog.getByLabel('Bold').check()
    await b.clickCell('A3')
    await b.pick('Insert, delete or hide rows & columns', 'Insert row above')
    await a.page.waitForTimeout(1500)
    await dialog.getByRole('button', { name: 'OK' }).click()
    await a.page.waitForTimeout(800)
    await a.clickCell('J13')
    expect([await a.shown('J13'), await pressed(a, 'Bold')]).toEqual(['mark', 'true'])
    await a.clickCell('J12')
    expect(await pressed(a, 'Bold')).toBe('false')
    expect([a.errors, b.errors]).toEqual([[], []])
  }, 90_000)
})


describe('#444 Repeat does only what the button would', () => {
  test('a row command is not done again on whole columns, a column command not on whole rows', async () => {
    const v = await open('sample.xlsx')
    const kept = await (async () => (await v.clickCell('A1'), v.formula('A1')))()
    await v.clickCell('A20')
    await press(v, 'Shift+Space', 'Control+-')
    await v.page.locator('.de-head-c', { hasText: /^B$/ }).click()
    await press(v, 'F4')
    expect(await v.formula('A1')).toBe(kept)
    // (and a column command on a whole row)
    await v.clickCell('J20')
    await press(v, 'Control+Space', 'Control+-')
    await v.clickCell('A20')
    await press(v, 'Shift+Space', 'F4')
    expect(await v.formula('A1')).toBe(kept)
    // the toolbar's menu has them off there
    await v.clickCell('A20')
    await press(v, 'Shift+Space')
    await v.page.locator('button[aria-label^="Insert, delete or hide rows & columns"]').click()
    expect(await v.option('Delete column(s)').getAttribute('aria-disabled')).toBe('true')
    expect(await v.option('Delete row(s)').getAttribute('aria-disabled')).toBe(null)
    expect(v.errors).toEqual([])
  })

  test('nothing is done again once editing is off, and Format cells goes with it', async () => {
    const v = await open('sample.xlsx')
    await v.clickCell('J20')
    await press(v, `${M}+b`, 'ArrowDown', 'Control+1')
    const dialog = v.page.getByRole('dialog', { name: 'Format cells' })
    await dialog.waitFor()
    await v.page.evaluate(() => window.__setProps({ editable: false }))
    await dialog.waitFor({ state: 'detached' })
    await press(v, 'F4', `${M}+y`)
    await v.page.evaluate(() => window.__setProps({ editable: true }))
    await v.page.locator('.de-ebar').waitFor()
    expect(await dialog.count()).toBe(0)
    await v.clickCell('J21')
    expect(await pressed(v, 'Bold')).toBe('false')
    expect(v.errors).toEqual([])
  })

  test('a comment written since leaves nothing to repeat', async () => {
    const v = await open('sample.docx')
    const italic = (text: string) => v.page.locator('.de-page .de-p span', { hasText: text }).last().evaluate((e) => getComputedStyle(e).fontStyle)
    await v.selectText('Quarterly Report')
    await press(v, `${M}+i`, `${M}+Alt+KeyM`)
    await v.page.locator('.de-cm-draft textarea').waitFor()
    await v.page.keyboard.type('note')
    await press(v, `${M}+Enter`)
    await v.selectText('This document shows ')
    await press(v, 'F4')
    expect(await italic('This document shows')).toBe('normal')
    expect(v.errors).toEqual([])
  })

  test('a slide: a shape command is not done again with a text open', async () => {
    const v = await open('sample.pptx')
    const frame = v.page.locator('.de-slide-frame').first()
    await frame.getByText('office-engine').first().click()
    await v.page.locator('.de-txt-edit').waitFor()
    await press(v, 'Escape', `${M}+d`)
    const shapes = () => frame.locator('[data-top]').count()
    const was = await shapes()
    // (the copy is selected: F2 opens its text)
    await press(v, 'F2')
    await v.page.locator('.de-txt-edit').waitFor()
    await press(v, 'F4')
    await press(v, 'Escape')
    expect(await shapes()).toBe(was)
    expect(v.errors).toEqual([])
  })
})

describe('#444 Show formulas is how the sheet is drawn, not what it holds', () => {
  test('copy, the name said of a cell and Cut give the values, with formulas shown or not', async () => {
    const v = await open('sample.xlsx')
    await v.typeCell('J20', '1/2/2026')
    await v.typeCell('K20', '=2*21')
    const read = async (kind: 'copy' | 'cut') => {
      await v.selectRange('J20', 'K20')
      const clip = await v.page.evaluate((k) => {
        const data = new DataTransfer()
        document.activeElement!.dispatchEvent(new ClipboardEvent(k, { clipboardData: data, bubbles: true, cancelable: true }))
        return { text: data.getData('text/plain'), html: data.getData('text/html').replace(/data-oe-copy="[^"]*"/, '') }
      }, kind)
      await v.clickCell('K20')
      await v.page.waitForTimeout(800)
      return { ...clip, said: (await v.page.locator('[aria-live]').allInnerTexts()).filter((x) => !x.startsWith('Sum')) }
    }
    const off = [await read('copy'), await read('cut')]
    await press(v, 'Escape', 'Control+Backquote')
    await v.page.waitForTimeout(500)
    expect(await v.page.locator('.de-grid').first().innerText()).toContain('=2*21')
    const on = [await read('copy'), await read('cut')]
    expect(on.map((x) => x.text)).toEqual(off.map((x) => x.text))
    expect(on[0].text).toContain('42')
    expect(on[0].html).not.toContain('=2*21')
    expect(on[0].said).toEqual(off[0].said)
    expect(v.errors).toEqual([])
  })
})

describe('#444 Format cells, currencies in the languages of the viewer', () => {
  test.each(['en-US', 'de-DE', 'zh-CN'])('%s: a currency is chosen and read back', async (locale) => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, locale }, { viewport: { width: 1600, height: 900 }, locale })
    await v.page.locator('.de-ebar').waitFor()
    await v.clickCell('J20')
    await press(v, 'Control+1')
    const dialog = v.page.getByRole('dialog')
    await dialog.locator('select').first().selectOption('currency')
    await dialog.locator('select').nth(1).selectOption('€')
    await dialog.locator('button').filter({ hasText: /^(OK|确定)$/ }).click()
    await press(v, 'Control+1')
    expect(await dialog.locator('select').first().inputValue()).toBe('currency')
    expect(await dialog.locator('select').nth(1).inputValue()).toBe('€')
    expect(v.errors).toEqual([])
  })
})
