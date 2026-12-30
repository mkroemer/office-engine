/** Splitting a merged cell: the new cells have the format its paragraph has now, not the one of the file (#171) */
import { expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { bareDocx, para } from './docx-builder'
import { caret, load, textOf } from './docx-table-harness'

const STYLES = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style>'
const LOOK = '<w:pStyle w:val="Heading1"/><w:jc w:val="right"/>'
const cells = (blocks: Block[]): Paragraph[] => blocks.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks as Paragraph[])) : []))
const looks = (blocks: Block[]) => cells(blocks).map((p) => `${textOf(p)}:${p.sid === 'Heading1' ? 'H1' : ''} ${p.ps.align ?? 'left'}${p.lst ? ` ${p.lst}` : ''}`)

/** the cells of `rows` merged, `change` made to them, and split again */
async function split(rows: string[][], look: string, change: (ed: any) => void, end = '0.0.1.0') {
  const cell = (t: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${para(t, look)}</w:tc>`
  const t = `<w:tbl><w:tblPr/><w:tblGrid>${rows[0].map(() => '<w:gridCol w:w="2000"/>').join('')}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map(cell).join('')}</w:tr>`).join('')}</w:tbl>`
  const d = await load(await bareDocx(t + para('x'), { styles: STYLES }))
  d.ed.input.lastSel = { a: { pa: '0.0.0.0', o: 0 }, f: { pa: end, o: 0 } }
  d.ed.mergeCells()
  await d.settle()
  d.ed.input.lastSel = caret('0.0.0.0')
  change(d.ed)
  await d.settle()
  d.ed.input.lastSel = caret('0.0.0.0')
  expect(d.ed.unmergeCell()).toBe(true)
  await d.settle()
  const again = await d.reopen()
  const saved = looks(again.blocks)
  again.close()
  expect(looks(d.blocks)).toEqual(saved)
  d.close()
  return saved
}

test('the style taken off: the new cell is no heading', async () => {
  expect(await split([['m', '']], LOOK, (ed) => ed.setPara({ style: '' }))).toEqual(['m: right', ': right'])
})
test('a style, an alignment, a list given: the new cell has them', async () => {
  expect(await split([['m', '']], '', (ed) => ed.setPara({ style: 'Heading1' }))).toEqual(['m:H1 left', ':H1 left'])
  expect(await split([['m', '']], '', (ed) => ed.setPara({ align: 'center' }, { align: 'center' }))).toEqual(['m: center', ': center'])
  expect(await split([['m', '']], '', (ed) => ed.toggleList('bullet'))).toEqual(['m: left bullet', ': left bullet'])
})
test('cells merged over two rows and columns: all three new ones', async () => {
  expect(await split([['m', ''], ['', '']], LOOK, (ed) => ed.setPara({ style: '', align: 'center' }, { align: 'center' }), '0.1.1.0')).toEqual(['m: center', ': center', ': center', ': center'])
})
test('nothing changed: the new cell has what the file says', async () => {
  expect(await split([['m', '']], LOOK, () => {})).toEqual(['m:H1 right', ':H1 right'])
})
