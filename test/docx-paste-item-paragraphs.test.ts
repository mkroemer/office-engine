/** A list item of several paragraphs, pasted: the first is the item, the others stand under its text (#339) */
import { afterEach, describe, expect, test } from 'bun:test'
import { htmlToParas } from '../src/core/html'
import { saveMarkdown } from '../src/core/markdown/save'
import type { Paragraph } from '../src/core/docx/types'
import { bareDocx, item, listParts, para, table } from './docx-builder'
import { problems } from './docx-valid'
import { closeAll, type Doc, open, textOf, zipOf } from './odt-check'

afterEach(closeAll)

const paste = async (d: Doc, html: string, pa: string, o = 0) => {
  const at = { pa, o }
  d.ed.pasteRich((d.ed.input.lastSel = { a: at, f: at }), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
  await Bun.sleep(2)
  await d.settle()
}
/** each paragraph: its marker, its indent in points, its text */
const kind = (p: Paragraph) => `${p.marker?.text ?? ''}${p.ps.indL ? `>${p.ps.indL}` : ''} ${textOf(p)}`.trim()
const shown = (d: Doc) => d.st.blocks.flatMap((b) => (b.t === 'p' ? [kind(b)] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.map((c) => `[${c.blocks.map((x) => kind(x as Paragraph)).join('/')}]`)) : []))
/** what is shown, and the saved file read again shows it too */
const both = async (d: Doc) => {
  const blob = (await d.client.call('save')) as Blob
  expect(problems(await (await zipOf(blob)).text('word/document.xml'))).toEqual([])
  expect(shown(await open(blob, {}, 'again.docx'))).toEqual(shown(d))
  return shown(d)
}
const THREE = para('Above') + para('') + para('Below')

describe('pasted into an empty paragraph', () => {
  for (const [name, html, want] of [
    ['each item one paragraph', '<ul><li><p>one</p></li><li><p>two</p></li></ul>', ['•>36 one', '•>36 two']],
    ['numbers, in Google’s wrapper', '<b style="font-weight:normal"><ol><li dir="ltr"><p>one</p></li><li><p>two</p></li></ol></b>', ['1.>36 one', '2.>36 two']],
    ['two paragraphs in an item, the list goes on', '<ol><li><p>one</p><p>more</p></li><li><p>two</p><p>x</p><p>y</p></li></ol>', ['1.>36 one', '>36 more', '2.>36 two', '>36 x', '>36 y']],
    ['text, then a block', '<ul><li>one<div>more</div></li></ul>', ['•>36 one', '>36 more']],
    ['a list in the item, and text after it', '<ol><li><p>one</p><ul><li><p>in</p><p>under in</p></li></ul><p>after</p></li><li>two</li></ol>', ['1.>36 one', '◦>72 in', '>72 under in', '>36 after', '2.>36 two']],
    ['what follows the list stands where it stood', '<ul><li><p>one</p><p>more</p></li></ul><p>c</p><p>d</p>', ['•>36 one', '>36 more', 'c', 'd']],
    ['an item after one of two paragraphs has the indent of its own level', '<ul><li><p>a</p><p>b</p><ul><li>c</li></ul></li></ul>', ['•>36 a', '>36 b', '◦>72 c']],
    ['an item that is a heading, first: no list, no indent', '<ul><li><h2>Head</h2><p>text</p></li></ul>', ['Head', 'text']],
    ['no item', '<div><p>a</p><p>b</p></div>', ['a', 'b']],
  ] as const)
    test(name, async () => {
      const d = await open(await bareDocx(THREE), {}, 'x.docx')
      await paste(d, html, '1')
      expect(await both(d)).toEqual(['Above', ...want, 'Below'])
      d.ed.undo()
      await d.settle()
      expect([shown(d), d.ed.canUndo]).toEqual([['Above', '', 'Below'], false])
    })
})

const TWO = '<ul><li><p>one</p><p>more</p></li></ul>'

test('into a paragraph with an indent, a table cell, and an item of another list', async () => {
  const d = await open(await bareDocx(para('', '<w:ind w:left="1440"/>') + table([['', 'b']]) + item('Bread') + item('') + para('Below'), listParts('<w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>')), {}, 'x.docx')
  await paste(d, '<p>x</p>' + TWO + '<p>c</p>', '0')
  expect(await both(d)).toEqual(['>72 x', '•>72 one', '>36 more', '>72 c', '[]', '[b]', '•>36 Bread', '•>36', 'Below'])
  await paste(d, TWO, '4.0.0.0')
  await paste(d, TWO, '6')
  expect((await both(d)).slice(4)).toEqual(['[•>36 one/>36 more]', '[b]', '•>36 Bread', '•>36 one', '>36 more', 'Below'])
})

test('in a Markdown file the paragraph is saved as one of the item', async () => {
  const d = await open(new Blob(['Above\n\nBelow\n']), {}, 'x.md')
  await paste(d, '<ol><li><p>one</p><p>more</p></li><li><p>two</p></li></ol><p>c</p>', '0', 5)
  const { text } = saveMarkdown((await d.client.call('plain.source')) as string, d.st.blocks)
  const again = await open(new Blob([text]), {}, 'x.md')
  expect(shown(again)).toEqual(shown(d))
  expect(shown(d).slice(1)).toEqual(['>36 more', '2.>36 two', 'c', 'Below'])
})

test('a mail is read as before', () => {
  expect(htmlToParas(TWO, false, { tables: true, layout: true }).some((p) => p.under)).toBe(false)
})
