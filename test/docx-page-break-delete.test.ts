/** Delete over a table where a page break inside a paragraph stands beside the selection: the paragraph is written whole (#167) */
import { expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { opBackspace, opDelete, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { docxRoom } from './docx-room'
import { load, textOf } from './docx-table-harness'

const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const cut = (...texts: string[]) => `<w:p>${texts.map((t, i) => `${i ? '<w:r><w:br w:type="page"/></w:r>' : ''}${run(t)}`).join('')}</w:p>`
const ENDS = '<w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>'
/** the paragraph, the last one of its section */
const ends = (p: string) => p.replace('<w:p>', `<w:p>${ENDS}`)
const field = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`
/** a table of contents, which is only shown here */
const TOC = `<w:p>${field('begin')}<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>${field('separate')}${run('one')}</w:p><w:p>${run('two')}${field('end')}</w:p>`
const T = table([['a', 'b']])
/** the blocks as text: `^` before what a page break puts on a new page, `§` the end of a section */
const shown = (blocks: Block[]) => blocks.map((b) => (b.t === 'p' ? (b.pb ? '^' : '') + textOf(b) : b.t === 'tbl' ? '[table]' : '§'))
const range = (a: string, o: number, f: string, e: number): Sel => ({ a: { pa: a, o }, f: { pa: f, o: e } })

const BESIDE = [
  ['from the part after a break', cut('First', 'Second') + T + para('Two') + para('End'), range('1', 3, '3', 2), ['First', '^Seco', 'End']],
  ['to the part before a break', para('One') + T + cut('First', 'Second') + para('End'), range('0', 2, '2', 3), ['Onst', '^Second', 'End']],
  ['both', cut('A', 'B', 'C') + T + para('x') + T + cut('D', 'E', 'F') + para('End'), range('1', 1, '7', 0), ['A', '^BE', '^F', 'End']],
  ['over another one a page break cuts', para('One') + T + cut('x', 'y') + T + cut('First', 'Second'), range('0', 2, '5', 3), ['Onst', '^Second']],
  ['the last paragraph ends a section', cut('A', 'B') + T + ends(cut('C', 'D')) + para('End'), range('1', 1, '3', 1), ['A', '^B', '^D', '§', 'End']],
] as const
for (const [name, body, sel, want] of BESIDE)
  test(`${name}: deleted, saved, taken back and done again`, async () => {
    const d = await load(await bareDocx(body))
    const start = shown(d.blocks)
    const same = async (want: readonly string[]) => {
      await d.settle()
      expect(shown(d.blocks)).toEqual([...want])
      const again = await d.reopen()
      expect(shown(again.blocks)).toEqual([...want])
      again.close()
    }
    d.ed.input.lastSel = sel
    opDelete(d.ed, sel)
    await same(want)
    d.ed.undo()
    await same(start)
    d.ed.redo()
    await same(want)
    d.close()
  })

test('typing over such a selection, and Backspace at the break afterwards', async () => {
  const d = await load(await bareDocx(cut('First', 'Second') + T + cut('Third', 'Fourth')))
  opInsert(d.ed, range('1', 3, '3', 2), 'X')
  await d.settle()
  expect(shown(d.blocks)).toEqual(['First', '^SecXird', '^Fourth'])
  opBackspace(d.ed, range('1', 0, '1', 0))
  await d.settle()
  expect(shown(d.blocks)).toEqual(['FirstSecXird', '^Fourth'])
  expect(new Set(d.blocks.map((b) => (b as Paragraph).pid)).size).toBe(1)
  const again = await d.reopen()
  expect(shown(again.blocks)).toEqual(['FirstSecXird', '^Fourth'])
  d.close(), again.close()
})

test('the bookmarks of the paragraph that is joined on stay in the file', async () => {
  const marked = cut('Third', 'Fourth').replace('<w:p>', '<w:p><w:bookmarkStart w:id="7" w:name="here"/>').replace('</w:p>', '<w:bookmarkEnd w:id="7"/></w:p>')
  const d = await load(await bareDocx(cut('First', 'Second') + T + marked + para('End')))
  opDelete(d.ed, range('1', 3, '3', 2))
  expect(await d.xml()).toContain('w:name="here"')
  d.close()
})

test('with changes tracked the text is struck out, in the table too, and all of it comes back when that is rejected', async () => {
  const d = await load(await bareDocx(cut('First', 'Second') + T + para('Two') + T + cut('Third', 'Fourth')))
  const start = shown(d.blocks)
  d.ed.tracking = true
  opDelete(d.ed, range('1', 3, '5', 2))
  await d.settle()
  expect(shown(d.blocks)).toEqual(start)
  expect([...(await d.xml()).matchAll(/<w:delText[^>]*>([^<]*)/g)].map((m) => m[1])).toEqual(['ond', 'a', 'b', 'Two', 'a', 'b', 'Th'])
  const again = await d.reopen()
  again.ed.review(false, true)
  await again.settle()
  expect(shown(again.blocks)).toEqual(start)
  expect(await again.xml()).not.toContain('w:del')
  d.ed.undo()
  expect(await d.xml()).not.toContain('w:del')
  d.close(), again.close()
})

for (const [name, body, sel, want] of BESIDE.slice(0, 4))
  test(`${name}, with changes tracked: accepted, the same is left; rejected, nothing went`, async () => {
    const d = await load(await bareDocx(body))
    const start = shown(d.blocks)
    d.ed.tracking = true
    opDelete(d.ed, sel)
    for (const [accept, left] of [[true, want], [false, start]] as const) {
      const again = await d.reopen()
      await again.ed.reviewAll(accept)
      await again.settle()
      expect(shown(again.blocks)).toEqual([...left])
      expect(await again.xml()).not.toMatch(/<w:(ins|del) /)
      again.close()
    }
    d.close()
  })

for (const [name, body, sel] of [
  ['the end of a section', ends(cut('AAA', 'BBB')) + cut('CCC', 'DDD'), range('0', 1, '3', 1)],
  ['the end of a section, and a table', cut('AAA', 'BBB') + ends(para('CCC')) + T + cut('EEE', 'FFF') + para('End'), range('1', 1, '5', 1)],
  ['a table of contents, and a table', cut('AAA', 'BBB') + T + TOC + para('End'), range('1', 1, '5', 1)],
] as const)
  test(`a page break beside it, and ${name} between: nothing is deleted, and nothing half`, async () => {
    const d = await load(await bareDocx(body))
    const start = shown(d.blocks)
    d.ed.input.lastSel = sel
    opDelete(d.ed, sel)
    opInsert(d.ed, sel, 'X')
    await d.settle()
    expect(shown(d.blocks)).toEqual(start)
    expect(d.ed.canUndo).toBe(false)
    expect(d.ed.input.lastSel).toEqual(sel)
    const again = await d.reopen()
    expect(shown(again.blocks)).toEqual(start)
    d.close(), again.close()
  })

test('in a room: the other person types in the rest of the paragraph meanwhile', async () => {
  const { a, b, shows } = await docxRoom(cut('First', 'Second') + T + cut('Third', 'Fourth') + para('End'), shown)
  opDelete(a.ed, range('1', 3, '3', 2))
  opInsert(b.ed, range('0', 5, '0', 5), '!')
  opInsert(b.ed, range('4', 6, '4', 6), '?')
  opInsert(b.ed, range('5', 3, '5', 3), '.')
  expect(await shows()).toEqual(['First!', '^Secird', '^Fourth?', 'End.'])
  a.ed.undo()
  await shows()
  a.ed.redo()
  await shows()
})
