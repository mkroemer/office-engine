/**
 * Shortcuts as other keyboards and platforms send them: the page is told it runs on Windows or on a Mac, whatever the
 * host is, and the key presses carry the `key`, `code` and modifiers of a real layout (sent through the DevTools protocol:
 * Playwright's keyboard knows the US layout only).
 */
import { describe, expect, test } from 'bun:test'
import type { CDPSession } from 'playwright-core'
import type { Paragraph } from '../src/core/docx/types'
import { docxBlocks, paraText, runsOf, useBrowser, viewer, type Params, type Viewer } from './harness'

useBrowser()

const open = (platform: 'Win32' | 'MacIntel', params: Params = { src: 'samples/sample.docx', editable: true, onSave: true }) =>
  viewer(params, {
    setup: (v) =>
      v.page.addInitScript((p) => {
        Object.defineProperty(Navigator.prototype, 'platform', { get: () => p })
        Object.defineProperty(Navigator.prototype, 'userAgentData', { get: () => ({ platform: p === 'Win32' ? 'Windows' : 'macOS' }) })
      }, platform),
  })

/** a new, empty document with the caret in it */
async function blank(platform: 'Win32' | 'MacIntel') {
  const v = await open(platform)
  await v.menu('Document')
  await v.page.locator('.de-ebar').waitFor()
  await v.page.locator('.de-page-inner').first().click()
  return v
}

const ALT = 1
const CTRL = 2
const META = 4
/** AltGr, as Windows sends it */
const ALTGR = CTRL | ALT

const sessions = new WeakMap<Viewer, CDPSession>()
/**
 * One press. `text`: what it types, unless the page takes the key. `commands`: what the system does with it by itself
 * (the text keys of a Mac), which a key sent this way does on no host unless said.
 */
async function press(v: Viewer, key: string, code: string, modifiers: number, o: { text?: string; commands?: string[] } = {}) {
  let cdp = sessions.get(v)
  if (!cdp) sessions.set(v, (cdp = await v.ctx.newCDPSession(v.page)))
  await v.page.evaluate(() => {
    const w = window as unknown as { __taken?: boolean }
    window.addEventListener('keydown', (e) => (w.__taken = e.defaultPrevented), { once: true })
  })
  await cdp.send('Input.dispatchKeyEvent', { type: 'rawKeyDown', key, code, modifiers, commands: o.commands })
  const taken = await v.page.evaluate(() => (window as unknown as { __taken?: boolean }).__taken)
  // (the character comes after the key, and only when the page left the key alone)
  if (o.text && !taken) await cdp.send('Input.insertText', { text: o.text })
  await cdp.send('Input.dispatchKeyEvent', { type: 'keyUp', key, code, modifiers })
  await v.page.waitForTimeout(150)
  return taken
}

const type = async (v: Viewer, text: string) => {
  await v.page.keyboard.insertText(text)
  await v.page.waitForTimeout(200)
}
const saved = async (v: Viewer) => (await docxBlocks((await v.save()).bytes)).filter((b): b is Paragraph => b.t === 'p')
const texts = async (v: Viewer) => (await saved(v)).map(paraText).filter(Boolean)

describe('Windows: AltGr types its character', () => {
  test('French AltGr+3 types # and German AltGr+Q types @: no heading, no style', async () => {
    const v = await blank('Win32')
    await type(v, 'Item ')
    await press(v, '#', 'Digit3', ALTGR, { text: '#' })
    await press(v, '@', 'KeyQ', ALTGR, { text: '@' })
    await press(v, '{', 'Digit4', ALTGR, { text: '{' })
    await press(v, '\\', 'Minus', ALTGR, { text: '\\' })
    const ps = (await saved(v)).filter((p) => paraText(p))
    expect(ps.map(paraText)).toEqual(['Item #@{\\'])
    expect(ps[0].sid ?? '').not.toContain('Heading')
    expect(v.errors).toEqual([])
  })

  test('German AltGr+M types µ and opens no comment box', async () => {
    const v = await blank('Win32')
    await type(v, '5 ')
    expect(await press(v, 'µ', 'KeyM', ALTGR, { text: 'µ' })).toBe(false)
    expect(await v.page.locator('.de-cm-panel').count()).toBe(0)
    expect(await texts(v)).toEqual(['5 µ'])
    expect(v.errors).toEqual([])
  })

  test('Ctrl+Alt+1 on a US layout still makes a heading, Ctrl+Alt+M still comments, Ctrl+B is bold', async () => {
    const v = await blank('Win32')
    await type(v, 'Title')
    await press(v, '1', 'Digit1', CTRL | ALT)
    await press(v, 'b', 'KeyB', CTRL)
    await type(v, 'bold')
    const [p] = (await saved(v)).filter((p) => paraText(p))
    expect(p.sid).toBe('Heading1')
    expect(runsOf(p).at(-1)!.text).toBe('bold')
    await press(v, 'm', 'KeyM', CTRL | ALT)
    await v.page.locator('.de-cm-panel').waitFor()
    expect(v.errors).toEqual([])
  })
})

describe('Windows: a Russian layout', () => {
  test('a document: Ctrl+я undoes, Ctrl+ы saves (and the browser does not)', async () => {
    const v = await blank('Win32')
    await type(v, 'one')
    await v.page.keyboard.press('Enter')
    await type(v, 'two')
    expect(await press(v, 'я', 'KeyZ', CTRL)).toBe(true)
    expect(await v.pagesText()).not.toContain('two')
    const n = (await v.events('save')).length
    expect(await press(v, 'ы', 'KeyS', CTRL)).toBe(true)
    await v.waitEvent('save', n + 1)
    expect(v.errors).toEqual([])
  })

  test('a sheet: Ctrl+я undoes, Ctrl+ы saves (and the browser does not)', async () => {
    const v = await open('Win32', { src: 'samples/sample.xlsx', editable: true, onSave: true })
    await v.clickCell('A1')
    const before = await v.shown('A1')
    await v.typeCell('A1', 'typed')
    await v.waitShown('A1', 'typed')
    await v.clickCell('A1')
    expect(await press(v, 'я', 'KeyZ', CTRL)).toBe(true)
    await v.waitShown('A1', before)
    expect(await press(v, 'ы', 'KeyS', CTRL)).toBe(true)
    await v.waitEvent('save', 1)
    expect(v.errors).toEqual([])
  })
})

describe('Find in a document, by the same rule as the other keys (#442)', () => {
  const findBar = (v: Viewer) => v.page.locator('.de-find')

  test('a Russian layout: Ctrl+а (the F key) opens Find while typing, and while reading', async () => {
    const v = await blank('Win32')
    await type(v, 'text')
    expect(await press(v, 'а', 'KeyF', CTRL)).toBe(true)
    await findBar(v).waitFor()
    const r = await open('Win32', { src: 'samples/sample.docx' })
    await r.page.locator('.de-page-inner').first().click()
    expect(await press(r, 'а', 'KeyF', CTRL)).toBe(true)
    await findBar(r).waitFor()
    expect(v.errors).toEqual([])
  })

  test('a Mac: Ctrl+F is the system\'s "one character forward" and opens nothing, Cmd+F opens Find', async () => {
    for (const params of [undefined, { src: 'samples/sample.docx' }]) {
      const v = await open('MacIntel', params)
      await v.page.locator('.de-page-inner').first().click()
      expect(await press(v, 'f', 'KeyF', CTRL)).toBe(false)
      await v.page.waitForTimeout(200)
      expect(await findBar(v).count()).toBe(0)
      expect(await press(v, 'f', 'KeyF', META)).toBe(true)
      await findBar(v).waitFor()
    }
  })
})

describe('Mac: Ctrl+letter is a text key, Cmd the command key', () => {
  test('Ctrl+A selects nothing: the next letter replaces nothing', async () => {
    const v = await blank('MacIntel')
    await type(v, 'keep this')
    expect(await press(v, 'a', 'KeyA', CTRL)).toBe(false)
    expect(await v.page.evaluate(() => String(getSelection()))).toBe('')
    await type(v, 'X')
    expect((await texts(v)).join('')).toContain('keep this')
    expect(v.errors).toEqual([])
  })

  test('the caret the system moves (Ctrl+A, Ctrl+E) is where the next letter goes', async () => {
    const v = await blank('MacIntel')
    await type(v, 'middle')
    await press(v, 'a', 'KeyA', CTRL, { commands: ['moveToBeginningOfLine'] })
    await type(v, '[')
    await press(v, 'e', 'KeyE', CTRL, { commands: ['moveToEndOfLine'] })
    await type(v, ']')
    expect(await texts(v)).toEqual(['[middle]'])
    expect(v.errors).toEqual([])
  })

  test('Ctrl+K deletes to the end of the line, in the saved document too', async () => {
    const v = await blank('MacIntel')
    await type(v, 'stay gone')
    for (let i = 0; i < 5; i++) await v.page.keyboard.press('ArrowLeft')
    expect(await press(v, 'k', 'KeyK', CTRL, { commands: ['deleteToEndOfParagraph'] })).toBe(false)
    expect(await v.page.locator('.de-dialog').count()).toBe(0)
    expect(await texts(v)).toEqual(['stay'])
    expect(v.errors).toEqual([])
  })

  test('Ctrl+B does not make bold, Cmd+B does', async () => {
    const v = await blank('MacIntel')
    await type(v, 'plain ')
    await press(v, 'b', 'KeyB', CTRL)
    await type(v, 'still ')
    await press(v, 'b', 'KeyB', META)
    await type(v, 'bold')
    const runs = (await saved(v)).flatMap(runsOf)
    expect(runs.filter((r) => r.s.b).map((r) => r.text)).toEqual(['bold'])
    expect(v.errors).toEqual([])
  })
})

describe('labels', () => {
  test.each([
    ['Win32', 'Strikethrough (Ctrl+Shift+X)', 'Filter (Ctrl+Shift+L)'],
    ['MacIntel', 'Strikethrough (⌘⇧X)', 'Filter (⌘⇧L)'],
  ] as const)('%s: one way of writing the keys', async (platform, strike, filter) => {
    const v = await open(platform, { src: 'samples/sample.xlsx', editable: true })
    await v.page.locator('.de-ebar').waitFor()
    expect(await v.page.locator(`button[aria-label="${strike}"]`).count()).toBe(1)
    expect(await v.page.locator(`button[aria-label="${filter}"]`).count()).toBe(1)
    expect(v.errors).toEqual([])
  })
})
