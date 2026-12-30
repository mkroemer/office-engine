/** The borders of paragraphs on the page: one box for paragraphs with the same ones, where its lines stand (#324) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const side = (k: string, space: number) => `<w:${k} w:val="single" w:sz="16" w:space="${space}" w:color="FF0000"/>`
const box = (space: number, more = '') => `<w:pBdr>${['top', 'left', 'bottom', 'right'].map((k) => side(k, space)).join('')}${more}</w:pBdr>`
const p = (text: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
const AFTER = '<w:spacing w:before="0" w:after="240"/>'

const serve = async (body: string, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  const v = await viewer({ onSave: true, ...params }, { wait: false, viewport: { width: 1200, height: 1100 } })
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'case.docx', zoom: 1 }), b64)
  await v.ready('docx')
  await v.page.locator('.de-page .de-p').first().waitFor()
  await v.page.waitForTimeout(300)
  return v
}
/**
 * The paragraphs of the first page in pt from the top left of its text: the block, its text's lines, and its box: the
 * outer edges, and the lines it has (t, r, b, l)
 */
const read = (v: Viewer) =>
  v.page.evaluate(() => {
    const page = document.querySelector('.de-page')!.getBoundingClientRect()
    const body = document.querySelector('.de-page-body')!.getBoundingClientRect()
    const k = 612 / page.width
    const pt = (n: number) => Math.round(n * k * 10) / 10
    return [...document.querySelectorAll<HTMLElement>('.de-page-body .de-p')].map((e) => {
      const b = e.getBoundingClientRect()
      const range = document.createRange()
      range.selectNodeContents(e)
      const r = range.getBoundingClientRect()
      const s = getComputedStyle(e, '::before')
      const own = parseFloat(getComputedStyle(e).width) / b.width
      const has = e.classList.contains('de-boxed')
      const w = (x: string) => (parseFloat(x) / own) * k
      return {
        text: e.innerText,
        top: pt(b.top - body.top),
        bottom: pt(b.bottom - body.top),
        ink: [pt(r.top - body.top), pt(r.bottom - body.top), pt(r.left - body.left)],
        box: has ? [pt(b.top - body.top + parseFloat(s.top) / own), pt(b.right - body.left - parseFloat(s.right) / own), pt(b.bottom - body.top - parseFloat(s.bottom) / own), pt(b.left - body.left + parseFloat(s.left) / own)] : undefined,
        lines: has ? (['Top', 'Right', 'Bottom', 'Left'] as const).filter((x) => s[`border${x}Style`] !== 'none' && w(s[`border${x}Width`]) > 0).map((x) => x[0]).join('') : '',
      }
    })
  })
const near = (a: number, b: number, by = 1) => expect(Math.abs(a - b)).toBeLessThanOrEqual(by)

test('paragraphs with the same borders are one box; the space after is behind it, the distance inside (#324)', async () => {
  const v = await serve(p('one', box(6) + AFTER) + p('two', box(6) + AFTER) + p('three', box(6) + AFTER) + p('behind'))
  const [one, two, three, behind] = await read(v)
  expect([one, two, three, behind].map((x) => x.lines)).toEqual(['TRL', 'RL', 'RBL', ''])
  // text and lines: 6 pt apart, the lines 2 pt wide outside the text's own place
  near(one.box![0], 0)
  near(one.ink[0], 8)
  near(one.ink[2], 0)
  near(one.box![3], -8)
  near(one.box![1], 468 + 8)
  // no gap in the sides: each goes on where the one above ends
  near(one.box![2], two.box![0], 0.3)
  near(two.box![2], three.box![0], 0.3)
  near(two.ink[0] - one.ink[1], 12)
  // the last one closes it under its text, and the 12 pt are behind the line
  near(three.box![2] - three.ink[1], 8)
  near(behind.ink[0] - three.box![2], 12)
  expect(v.errors).toEqual([])
})

test('a rule under a heading is just under its text; a line between the paragraphs of a box (#324)', async () => {
  const v = await serve(p('Heading', `<w:pBdr>${side('bottom', 1)}</w:pBdr><w:spacing w:after="480"/>`) + p('text') + p('a', box(4, side('between', 4))) + p('b', box(4, side('between', 4))) + p('c', box(4, side('between', 4)) + '<w:ind w:left="720"/>'))
  const [head, text, a, b, c] = await read(v)
  expect(head.lines).toBe('B')
  near(head.box![2] - head.ink[1], 3)
  near(text.ink[0] - head.box![2], 24)
  expect([a.lines, b.lines, c.lines]).toEqual(['TRL', 'TRBL', 'TRBL'])
  near(b.box![0] - a.ink[1], 4)
  near(b.ink[0] - b.box![0], 6)
  // (another indent: a box of its own, at its indent)
  near(c.box![3], 36 - 6)
  expect(v.errors).toEqual([])
})

test('a paragraph that comes into a box or leaves it changes the lines of its neighbours; undone (#324)', async () => {
  const v = await serve(p('one', box(6)) + p('two', box(6)) + p('Z', box(6)) + p('behind'), { editable: true })
  const before = await read(v)
  expect(before.map((x) => x.lines)).toEqual(['TRL', 'RL', 'RBL', ''])
  // the last one deleted: the one above closes the box, and what is behind stands where the box ends
  await v.selectText('Z', 'end')
  await v.page.keyboard.press('Backspace')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForTimeout(300)
  const after = await read(v)
  expect(after.map((x) => [x.text, x.lines])).toEqual([['one', 'TRL'], ['two', 'RBL'], ['behind', '']])
  near(after[2].top, after[1].bottom, 0.3)
  near(after[1].box![2] - after[1].ink[1], 8)
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(300)
  expect((await read(v)).map((x) => x.lines)).toEqual(['TRL', 'RL', 'RBL', ''])
  // Enter in the box: the new paragraph is in it
  await v.selectText('one', 'end')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('new')
  await v.page.waitForTimeout(300)
  expect((await read(v)).map((x) => [x.text, x.lines])).toEqual([['one', 'TRL'], ['new', 'RL'], ['two', 'RL'], ['Z', 'RBL'], ['behind', '']])
  expect(v.errors).toEqual([])
})

test('the box of a right-to-left paragraph has its first indent at the right, with a first line that hangs out (#324)', async () => {
  const v = await serve(p('שלום', `${box(6)}<w:bidi/><w:ind w:left="1440" w:right="360" w:hanging="360"/>`) + p('behind'))
  const [one] = await read(v)
  expect(one.lines).toBe('TRBL')
  // 18 pt at the left; at the right 72 pt, less the 18 the first line goes out by
  near(one.box![3], 18 - 8)
  near(one.box![1], 468 - 72 + 18 + 8)
  expect(v.errors).toEqual([])
})

test('pages of bordered paragraphs are cut where their boxes end: measured with their lines (#324)', async () => {
  const v = await serve(Array.from({ length: 80 }, (_, i) => p(`${i + 1}`, box(6, i % 2 ? side('between', 6) : '') + '<w:spacing w:before="0" w:after="0"/>')).join(''))
  const pages = await v.page.evaluate(() =>
    [...document.querySelectorAll('.de-page')].slice(0, 2).map((e) => {
      const page = e.getBoundingClientRect()
      return Math.max(...[...e.querySelectorAll('.de-page-body .de-p')].map((x) => x.getBoundingClientRect().bottom - page.top)) / page.height
    }),
  )
  expect(pages.length).toBe(2)
  // (the text ends an inch above the end of a page of eleven)
  for (const at of pages) expect(at).toBeLessThanOrEqual(10 / 11 + 0.012)
  expect(pages[0]).toBeGreaterThan(0.8)
  expect(v.errors).toEqual([])
})
