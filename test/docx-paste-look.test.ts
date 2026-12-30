/** Formatted text pasted into a paragraph looks at once as it does in the saved file: with what its style gives it (#751) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { opInsert } from '../src/react/edit/input'
import { bareDocx, item, listParts, para, table } from './docx-builder'
import { closeAll, type Doc, open } from './odt-check'

afterEach(closeAll)

const styles =
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="32"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:i/><w:caps/></w:rPr></w:style>'
const HEAD = '<w:pStyle w:val="Heading1"/>'
const docx = async (body: string, parts = {}) => open(await bareDocx(body, { styles, ...parts }), {}, 'x.docx')
const paste = async (d: Doc, pa: string, o: number, html = '<p>one <b>two</b> <span style="color:#c00000">three</span></p>') => {
  const at = { pa, o }
  d.ed.pasteRich((d.ed.input.lastSel = { a: at, f: at }), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
  await Bun.sleep(2)
  await d.settle()
}
const look = (bs: Block[]): string[] =>
  bs.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => look(c.blocks))) : b.t === 'p' ? (b as Paragraph).runs.map((r) => (r.t === 'text' ? [r.text, r.s.sz, r.s.color, r.s.b ? 'b' : '', r.s.i ? 'i' : '', r.s.caps ? 'caps' : '', r.s.font].join(' ') : r.t)) : []))
/** what is shown is what the saved file says, read again */
const same = async (d: Doc) => {
  const now = look(d.st.blocks)
  expect(now).toEqual(look((await open((await d.client.call('save')) as Blob, {}, 'again.docx')).st.blocks))
  return now
}

describe('formatted text pasted into a paragraph', () => {
  test('of a style with a size and a colour: it has them, and its own on top', async () => {
    const d = await docx(para('Chapter ', HEAD) + para('End'))
    await paste(d, '0', 8)
    const now = await same(d)
    expect(now.filter((x) => /^(Chapter|two|three)/.test(x)).map((x) => x.trim())).toEqual(['Chapter one  16 #2f5496 b', 'two 16 #2f5496 b', 'three 16 #c00000 b'])
    // typed after it: the same
    const end = { pa: '0', o: 20 }
    opInsert(d.ed, { a: end, f: end }, '!')
    await d.settle()
    await same(d)
    d.ed.undo()
    d.ed.undo()
    await d.settle()
    expect((await same(d)).length).toBe(2)
    d.ed.redo()
    await d.settle()
    expect(await same(d)).toEqual(now)
  })
  test('in the middle of a word, over a selection, in a cell, a list item, another font and capitals', async () => {
    const d = await docx(para('Chapter', HEAD) + para('Quoted', '<w:pStyle w:val="Quote"/>') + table([['cell']]).replace('<w:p>', `<w:p><w:pPr>${HEAD}</w:pPr>`) + item('Item', 0, '') + para('End'), listParts('<w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>'))
    await paste(d, '0', 4)
    await paste(d, '1', 6)
    await paste(d, '2.0.0.0', 4)
    await paste(d, '3', 4)
    const now = await same(d)
    expect(now.find((x) => x.startsWith('Quoted'))).toContain('caps')
    expect(now.filter((x) => x.startsWith('three')).map((x) => x.split(' ')[1])).toEqual(['16', '11', '16', '11'])
  })
  test('typed on at once, before the answer is there', async () => {
    const d = await docx(para('Chapter ', HEAD) + para('End'))
    const at = { pa: '0', o: 8 }
    d.ed.pasteRich((d.ed.input.lastSel = { a: at, f: at }), { files: [], getData: (t: string) => (t === 'text/html' ? '<p>one <b>two</b></p>' : '') } as unknown as DataTransfer)
    await Promise.resolve()
    for (let i = 0; !d.ed.pendingSel && i < 50; i++) await Promise.resolve()
    const sel = d.ed.pendingSel!
    opInsert(d.ed, sel, '!')
    await d.settle()
    expect((await same(d))[1]).toBe('two! 16 #2f5496 b   ')
  })
  test('cells pasted into cells of a style', async () => {
    const d = await docx(table([['a', 'b']]).replaceAll('<w:p>', `<w:p><w:pPr>${HEAD}</w:pPr>`) + para('End'))
    await paste(d, '0.0.0.0', 0, '<table><tr><td>one <i>two</i></td><td>three</td></tr></table>')
    expect((await same(d))[0]).toContain('16 #2f5496 b')
  })
})
