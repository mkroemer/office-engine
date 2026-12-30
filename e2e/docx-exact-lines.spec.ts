/** Lines of an exact height are that high on the page, whatever font and size their text has (#769) */
import { expect, test } from 'bun:test'
import { bareDocx, listParts, table, para, type DocxParts } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const TNR = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
const ARIAL = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>'
/** a document set in Times New Roman 10 pt */
const open = async (body: string, parts: DocxParts = {}, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, { rPrDefault: `${TNR}<w:sz w:val="20"/>`, ...parts })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', onSave: true, ...params }, { viewport: { width: 1400, height: 1000 } })
}
const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const exact = (pt: number, runs: string, more = '') => `<w:p><w:pPr>${more}<w:spacing w:line="${pt * 20}" w:lineRule="exact"/></w:pPr>${runs}</w:p>`
const sz = (pt: number) => `<w:sz w:val="${pt * 2}"/>`
/** the height of each paragraph of the page, pt */
const heights = (v: Viewer, sel = '.de-page .de-p') => v.page.evaluate((sel) => [...document.querySelectorAll<HTMLElement>(sel)].map((p) => +((parseFloat(getComputedStyle(p).height) * 72) / 96).toFixed(1)), sel)
const near = (got: number[], want: number[]) => {
  expect(got.length).toBe(want.length)
  got.forEach((h, i) => expect([i, Math.abs(h - want[i]) < 0.15 ? want[i] : h]).toEqual([i, want[i]]))
}

test('as many lines on the first page as the height gives: 43 of 15 pt, 32 of 20 pt (#769)', async () => {
  for (const [look, pt, n] of [[ARIAL + sz(11), 15, 43], [sz(11), 15, 43], [sz(14), 20, 32]] as const) {
    const v = await open(Array.from({ length: 60 }, (_, i) => exact(pt, run(`Line ${i + 1}`, look))).join(''))
    expect(await v.page.evaluate(() => document.querySelectorAll('.de-page[data-page="1"] .de-p').length)).toBe(n)
    expect(v.errors).toEqual([])
    await v.ctx.close()
  }
})

test('mixed text, raised text, numbers, links, large text, empty paragraphs (#769)', async () => {
  const words = 'some words of text that go on over the line '.repeat(3)
  const num = (rPr: string, jc = 'left') => `<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="${jc}"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}`
  const listed = (lvl: number, runs: string) => exact(15, runs, `<w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="1"/></w:numPr>`)
  const v = await open(
    [
      exact(15, run('no look of its own')),
      exact(15, run('large ', ARIAL + sz(18)) + run('small ', sz(8)) + run('plain')),
      exact(15, run('E = mc', ARIAL + sz(12)) + run('2', ARIAL + sz(12) + '<w:vertAlign w:val="superscript"/>') + run(' H', ARIAL + sz(12)) + run('2', ARIAL + sz(12) + '<w:vertAlign w:val="subscript"/>')),
      exact(15, run('very large', sz(40))),
      exact(15, run('very large ', sz(40)) + run('and small', sz(10))),
      listed(0, run('item', ARIAL + sz(11))),
      listed(1, run('item', ARIAL + sz(11))),
      listed(2, run('item', ARIAL + sz(11))),
      exact(15, `<w:hyperlink w:anchor="x">${run('a link', ARIAL + sz(11))}</w:hyperlink>`),
      exact(15, ''),
      exact(15, run(words, ARIAL + sz(14)) + run(words, sz(9))),
    ].join(''),
    listParts(num(''), num(ARIAL + sz(16)), num('', 'right')),
  )
  const got = await heights(v)
  near(got.slice(0, 10), Array(10).fill(15))
  // (several lines: a whole number of them)
  expect(got[10]).toBeGreaterThan(25)
  expect(Math.abs(got[10] / 15 - Math.round(got[10] / 15))).toBeLessThan(0.02)
  // text without a size is still set in the document's, beside text of another
  const size = await v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].slice(0, 2).map((p) => [...p.querySelectorAll('[data-o]')].map((r) => Math.round((parseFloat(getComputedStyle(r).fontSize) * 72) / 96))))
  expect(size).toEqual([[10], [18, 8, 10]])
  expect(v.errors).toEqual([])
})

test('in a cell, and while typing: the height stays, the caret goes on (#769)', async () => {
  const look = ARIAL + sz(11)
  const v = await open(table([['x']]).replace(para('x'), exact(15, run('in a cell', look))) + exact(15, run('Typed', look)) + exact(15, run('Other', look)), {}, { editable: true })
  near(await heights(v), [15, 15, 15])
  await v.selectText('Typed', 'end')
  await v.page.keyboard.type(' more')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('new')
  await v.page.waitForTimeout(300)
  near(await heights(v), [15, 15, 15, 15])
  expect(await v.page.evaluate(() => [...document.querySelectorAll('.de-page .de-p')].map((p) => p.textContent))).toEqual(['in a cell', 'Typed more', 'new', 'Other'])
  expect(v.errors).toEqual([])
})
