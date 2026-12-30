/** A list item that begins with a word longer than a line: it begins beside its number (#861) */
import { expect, test } from 'bun:test'
import { bareDocx, item, listParts, para, table } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const level = (n: number, text: string, more = '', jc = 'left', ind = '<w:ind w:left="720" w:hanging="360"/>') => `<w:numFmt w:val="decimal"/>${more}<w:lvlText w:val="${text}%${n}."/><w:lvlJc w:val="${jc}"/><w:pPr>${ind}</w:pPr>`
const URL = `https://docs.example.com/${'abcdefghij'.repeat(12)}`
const serve = async (body: string, levels: string[], params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, listParts(...levels))).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', onSave: true, ...params }, { viewport: { width: 1400, height: 1000 } })
}
/** each paragraph: how many lines below its number the text begins (0: beside it), how many lines it has, where the text begins (px from the paragraph) */
const paras = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].map((p) => {
      const r = document.createRange()
      r.selectNodeContents(p.querySelector('[data-o]')!)
      const t = r.getClientRects()[0]
      const m = p.querySelector('.de-marker')?.getBoundingClientRect()
      const line = p.getBoundingClientRect().height / Math.max(1, Math.round(p.offsetHeight / parseFloat(getComputedStyle(p).lineHeight)))
      return { below: m ? Math.abs(Math.round((t.top - m.top) / line)) : 0, lines: Math.round(p.offsetHeight / parseFloat(getComputedStyle(p).lineHeight)), x: Math.round(t.left - p.getBoundingClientRect().left) }
    }))

test('the text begins beside the number, in as many lines as without one (#861)', async () => {
  const v = await serve(
    [item(URL), item('Item'), item(URL, 1), item(URL, 2), item(URL, 3), para(URL, '<w:ind w:left="720"/>'), item(`see ${URL}`), para(`see ${URL}`, '<w:ind w:left="720"/>')].join(''),
    [level(1, ''), level(2, '', '', 'right'), level(3, '', '', 'center'), level(4, '', '<w:suff w:val="space"/>')],
  )
  const got = await paras(v)
  expect(got.map((x) => x.below)).toEqual(Array(8).fill(0))
  const alone = got[5].lines
  expect(got.map((x) => x.lines)).toEqual([alone, 1, alone, alone, alone, alone, got[7].lines, got[7].lines])
  // the text stands where that of the other items stands
  for (const k of [0, 2, 3]) expect(Math.abs(got[k].x - got[1].x)).toBeLessThanOrEqual(1)
  expect(v.errors).toEqual([])
})

test('a long word in runs that meet where the line ends (#861)', async () => {
  // (each run as wide as a line: no run is cut itself)
  const wide = (n: number) => `<w:r><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/>${n ? '<w:b/>' : ''}<w:sz w:val="24"/></w:rPr><w:t>${'a'.repeat(20)}</w:t></w:r>`
  const p = `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${wide(0)}${wide(1)}${wide(0)}</w:p>`
  // 20 characters and a half in the cell
  const v = await serve(table([['x']], { widths: [216 + 720 + 20 * 144 + 72] }).replace(para('x'), p), [level(1, '')])
  expect((await paras(v))[0].below).toBe(0)
  expect(v.errors).toEqual([])
})

test('in a table cell too; a word that has room on the line below a wide number goes there whole, as before (#861)', async () => {
  const cell = (body: string) => table([['x']], { widths: [2900] }).replace(para('x'), body)
  const v = await serve(cell(item('abcdefghij'.repeat(4))) + para('and') + cell(item('Responsibilities', 1)), [level(1, ''), level(2, 'Article number ')])
  const got = await paras(v)
  expect(got[0].below).toBe(0)
  expect(got[2]).toMatchObject({ below: 1, lines: 2 })
  expect(v.errors).toEqual([])
})

test('editing: a word that grows past the line begins beside its number, and is as any other once it is short again (#861)', async () => {
  const v = await serve(item('abc') + item('def'), [level(1, '')], { editable: true })
  await v.selectText('abc', 'end')
  await v.page.keyboard.insertText('abcdefghij'.repeat(14))
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page .de-marker[data-keep]').length === 1)
  expect((await paras(v)).map((x) => x.below)).toEqual([0, 0])
  await v.selectText('abc', 'start')
  await v.page.keyboard.insertText('a word ')
  await v.page.waitForFunction(() => !document.querySelector('.de-page .de-marker[data-keep]'))
  expect((await paras(v)).map((x) => x.below)).toEqual([0, 0])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page .de-marker[data-keep]').length === 1)
  expect(v.errors).toEqual([])
})
