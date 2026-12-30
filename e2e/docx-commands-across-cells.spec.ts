/** Bold, Delete and typing over cells selected with the mouse, and over text and cells together (#215) */
import { expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { bareDocx, para, table } from '../test/docx-builder'
import { docxBlocks, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (body = para('top') + table([['aaaa', 'bbbb'], ['cccc', 'dddd']]) + para('bottom')) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 900 } })
}
/** the middle of the text `text` on the page */
const middle = (v: Viewer, text: string) =>
  v.page.evaluate((t) => {
    const el = [...document.querySelectorAll('.de-page-inner [data-pa]')].find((e) => e.textContent === t)!
    const r = document.createRange()
    r.selectNodeContents(el)
    const b = r.getBoundingClientRect()
    return { x: b.x + b.width / 2, y: b.y + b.height / 2 }
  }, text)
const drag = async (v: Viewer, from: string, to: string, tinted: string[]) => {
  const [a, b] = [await middle(v, from), await middle(v, to)]
  await v.page.mouse.move(a.x, a.y)
  await v.page.mouse.down()
  await v.page.mouse.move(b.x, b.y, { steps: 8 })
  await v.page.mouse.up()
  await v.page.waitForFunction((w) => JSON.stringify([...document.querySelectorAll('td.de-cell-sel')].map((e) => e.textContent)) === w, JSON.stringify(tinted))
}
/** the paragraphs on the page: `*` those that are bold to the end */
const lines = (v: Viewer, want: string[]) =>
  v.page.waitForFunction((w) => {
    const bold = (e: Element) => [...e.querySelectorAll('span')].some((s) => s.textContent && Number(getComputedStyle(s).fontWeight) > 500)
    return JSON.stringify([...document.querySelectorAll('.de-page-inner [data-pa]')].map((e) => (e.textContent ?? '').replace(/[\u200b\ufeff]/g, '') + (bold(e) ? '*' : ''))) === w
  }, JSON.stringify(want))
const saved = async (v: Viewer) => {
  const texts = (bs: Block[]): string[] => bs.flatMap((b) => (b.t === 'p' ? [paraText(b)] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => texts(c.blocks))) : []))
  return texts(await docxBlocks((await v.save()).bytes))
}

test('cells selected with the mouse: Bold, Delete, and typing', async () => {
  const v = await open()
  await drag(v, 'aaaa', 'dddd', ['aaaa', 'bbbb', 'cccc', 'dddd'])
  await v.page.keyboard.press('ControlOrMeta+b')
  await lines(v, ['top', 'aaaa*', 'bbbb*', 'cccc*', 'dddd*', 'bottom'])
  await v.page.keyboard.press('Delete')
  await lines(v, ['top', '', '', '', '', 'bottom'])
  await v.page.keyboard.type('new')
  await lines(v, ['top', 'new*', '', '', '', 'bottom'])
  expect(await saved(v)).toEqual(['top', 'new', '', '', '', 'bottom'])
  expect(v.errors).toEqual([])
})

test('from a paragraph into a table: the cells taken are tinted, and Bold and typing go to what is shown selected', async () => {
  const v = await open()
  await v.selectText('top', 'start')
  const to = await middle(v, 'bbbb')
  await v.page.keyboard.down('Shift')
  await v.page.mouse.click(to.x, to.y)
  await v.page.keyboard.up('Shift')
  await v.page.waitForFunction(() => document.querySelectorAll('td.de-cell-sel').length === 2)
  await v.btn('Bold').click()
  await lines(v, ['top*', 'aaaa*', 'bbbb*', 'cccc', 'dddd', 'bottom'])
  await v.page.keyboard.press('X')
  await lines(v, ['X*', '', '', 'cccc', 'dddd', 'bottom'])
  expect(await saved(v)).toEqual(['X', '', '', 'cccc', 'dddd', 'bottom'])
  expect(v.errors).toEqual([])
})

test('Cut over text and cells takes them out; the line above a table, chosen with Shift+Down, is the line alone', async () => {
  const v = await open()
  await v.selectText('top', 'start')
  const to = await middle(v, 'aaaa')
  await v.page.keyboard.down('Shift')
  await v.page.mouse.click(to.x, to.y)
  await v.page.keyboard.up('Shift')
  await v.page.waitForFunction(() => document.querySelectorAll('td.de-cell-sel').length === 1)
  await v.page.keyboard.press('ControlOrMeta+x')
  await lines(v, ['', '', 'bbbb', 'cccc', 'dddd', 'bottom'])
  await v.page.keyboard.press('ControlOrMeta+z')
  await lines(v, ['top', 'aaaa', 'bbbb', 'cccc', 'dddd', 'bottom'])
  await v.selectText('top', 'start')
  await v.page.keyboard.press('Shift+ArrowDown')
  await v.page.waitForFunction(() => getSelection()!.toString().includes('top'))
  expect(await v.page.locator('td.de-cell-sel').count()).toBe(0)
  await v.page.keyboard.press('Delete')
  await lines(v, ['', 'aaaa', 'bbbb', 'cccc', 'dddd', 'bottom'])
  expect(v.errors).toEqual([])
})

test('with Suggesting on, Delete from a table over another into a third strikes the text out and saves it so', async () => {
  const v = await open(table([['aaaa']]) + table([['between']]) + table([['cccc']]) + para('bottom'))
  await v.btn('Track changes').click()
  await drag(v, 'aaaa', 'cccc', ['aaaa', 'cccc'])
  await v.page.keyboard.press('Delete')
  await lines(v, ['aaaa', 'between', 'cccc', 'bottom'])
  const { bytes } = await v.save()
  const w = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(bytes).toString('base64')}`, name: 'case.docx', editable: true, onSave: true })
  await lines(w, ['aaaa', 'between', 'cccc', 'bottom'])
  expect(await w.page.locator('.de-page-inner').first().evaluate((el) => [...el.querySelectorAll('span')].filter((s) => s.textContent && !s.children.length && [s, s.parentElement!].some((x) => getComputedStyle(x).textDecorationLine.includes('line-through'))).map((s) => s.textContent))).toEqual(['aaaa', 'between', 'cccc'])
  expect(v.errors).toEqual([])
})
