/** One list item or heading pasted alone: what it is in an empty paragraph, its text anywhere else (#865) */
import { afterEach, describe, expect, test } from 'bun:test'
import { isPartOfPara } from '../src/core/html'
import type { Paragraph, StyleInfo } from '../src/core/docx/types'
import { bareDocx, item, listParts, para, table } from './docx-builder'
import { problems } from './docx-valid'
import { closeAll, type Doc, open, textOf, zipOf } from './odt-check'

afterEach(closeAll)

const heading = (n: number) => `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:pPr><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:sz w:val="${40 - 4 * n}"/></w:rPr></w:style>`
const PARTS = { styles: heading(1) + heading(2) }
const lvl = (t: string) => `<w:numFmt w:val="bullet"/><w:lvlText w:val="${t}"/>`
const docx = async (body: string, parts = {}) => {
  const d = await open(await bareDocx(body, { ...PARTS, ...parts }), {}, 'x.docx')
  d.ed.styles = [1, 2].map((n) => ({ id: `Heading${n}`, name: `heading ${n}`, outline: n - 1 })) as StyleInfo[]
  return d
}
const THREE = para('Above') + para('') + para('Below')
const settled = async (d: Doc) => {
  await Bun.sleep(2)
  await d.settle()
}
const paste = async (d: Doc, html: string, pa = '1', o = 0, f = pa, fo = o) => {
  const sel = (d.ed.input.lastSel = { a: { pa, o }, f: { pa: f, o: fo } })
  d.ed.pasteRich(sel, { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
  await settled(d)
}
const kind = (p: Paragraph) => `${p.marker ? `${p.marker.text}${p.ilvl ? p.ilvl : ''} ` : ''}${p.sid && p.sid !== 'Normal' ? `${p.sid}: ` : ''}${textOf(p)}`
const shown = (d: Doc) => d.st.blocks.map((b) => (b.t === 'p' ? kind(b) : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => c.blocks.map((x) => kind(x as Paragraph)).join('/')).join('|')).join(';')}]` : b.t))
/** what the saved file says, read again; it is what is shown */
const both = async (d: Doc) => {
  const blob = (await d.client.call('save')) as Blob
  expect(problems(await (await zipOf(blob)).text('word/document.xml'))).toEqual([])
  expect(shown(await open(blob, {}, 'again.docx'))).toEqual(shown(d))
  return shown(d)
}
const word = (text: string, level = 1) => `<p class=MsoListParagraph style='mso-list:l0 level${level} lfo1'><span style='mso-list:Ignore'>·</span>${text}</p>`

describe('pasted alone into an empty paragraph', () => {
  for (const [name, html, want] of [
    ['a bullet', '<ul><li>Item</li></ul>', '• Item'],
    ['a number', '<ol><li>Item</li></ol>', '1. Item'],
    ['a heading', '<h2>Head</h2>', 'Heading2: Head'],
    ['a heading with bold text and a link', '<h1>He<b>a</b><a href="https://example.com/">d</a></h1>', 'Heading1: Head'],
    ['a Word item', word('Item'), '• Item'],
    ['a Word item of the second level', word('Item', 2), '◦1 Item'],
    ['a paragraph', '<p>text</p>', 'text'],
  ] as const)
    test(name, async () => {
      const d = await docx(THREE)
      await paste(d, html)
      expect(await both(d)).toEqual(['Above', want, 'Below'])
      d.ed.undo()
      await d.settle()
      expect([shown(d), d.ed.canUndo]).toEqual([['Above', '', 'Below'], false])
    })
  test('over all the text of a paragraph too, and in a table cell', async () => {
    const d = await docx(para('Above') + para('Old') + table([['', 'b']]))
    await paste(d, '<h2>Head</h2>', '1', 0, '1', 3)
    await paste(d, '<ul><li>Item</li></ul>', '2.0.0.0')
    expect(await both(d)).toEqual(['Above', 'Heading2: Head', '[• Item|b]'])
  })
  test('the caret is after it, and Enter goes on with the list', async () => {
    const d = await docx(THREE)
    await paste(d, '<ul><li>Item</li></ul>')
    expect(d.ed.pendingSel).toEqual({ a: { pa: '1', o: 4 }, f: { pa: '1', o: 4 } })
  })
})

describe('its text only', () => {
  test('in the middle of a line, at its end, over a part of it', async () => {
    const d = await docx(para('one two') + para('three'))
    await paste(d, '<h2>Head</h2>', '0', 4)
    await paste(d, '<ul><li>Item</li></ul>', '1', 5)
    await paste(d, '<ul><li>Item</li></ul>', '0', 0, '0', 3)
    expect(await both(d)).toEqual(['Item Headtwo', 'threeItem'])
  })
  test('into an empty item: it stays one of its own list; an empty heading takes no bullet, another heading it does', async () => {
    const d = await docx(item('Bread') + item('') + para('', '<w:pStyle w:val="Heading1"/>'), listParts(lvl('–')))
    await paste(d, '<ol><li>Item</li></ol>')
    await paste(d, '<ul><li>Item</li></ul>', '2')
    expect(await both(d)).toEqual(['– Bread', '– Item', 'Heading1: Item'])
    d.ed.undo()
    await d.settle()
    await paste(d, '<h2>Head</h2>', '2')
    d.ed.undo()
    d.ed.undo()
    await d.settle()
    await paste(d, '<h2>Head</h2>', '1')
    expect(await both(d)).toEqual(['– Bread', '– Head', 'Heading1: '])
  })
  test('into the empty line after a page break: the text before the break is of the same paragraph', async () => {
    const d = await docx('<w:p><w:r><w:t>Before</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>' + para('Below'))
    const at = d.st.blocks.length - 2
    expect(at).toBe(1)
    await paste(d, '<h2>Head</h2>', String(at))
    expect(shown(d)).toEqual(['Before', 'Head', 'Below'])
  })
  test('over text that Track changes keeps, struck out', async () => {
    const d = await docx(THREE)
    d.ed.setTracking(true)
    await paste(d, '<h2>Head</h2>', '0', 0, '0', 5)
    expect(shown(d)[0]).toBe('AboveHead')
    await paste(d, '<h2>Head</h2>')
    expect(shown(d)[1]).toBe('Heading2: Head')
  })
})

describe('a word copied out of an item or a heading is a word', () => {
  const copied = (d: Doc, a: number, b: number) => {
    const data: Record<string, string> = {}
    d.ed.copy({ a: { pa: '0', o: a }, f: { pa: '0', o: b } }, { setData: (t: string, x: string) => (data[t] = x) } as unknown as DataTransfer, false)
    return data['text/html']
  }
  test('in the editor; all of its text is the heading', async () => {
    for (const [body, whole] of [
      [para('Head line', '<w:pStyle w:val="Heading2"/>'), 'Heading2: Head line'],
      [item('Head line'), '• Head line'],
    ]) {
      const d = await docx(body + para(''), listParts(lvl('•')))
      const [part, all] = [copied(d, 0, 4), copied(d, 0, 9)]
      await paste(d, part)
      expect(shown(d)[1]).toBe('Head')
      d.ed.undo()
      await d.settle()
      await paste(d, all)
      expect(shown(d)[1]).toBe(whole)
    }
  })
  test('in Word, where what was copied begins inside the paragraph', () => {
    const page = (x: string) => `<html><head><style><!-- p.MsoNormal {margin:0} --></style></head><body lang=EN-US>${x}</body></html>`
    for (const [html, part] of [
      [page('<h2><!--StartFragment-->Head<!--EndFragment--><o:p></o:p></h2>'), true],
      [page(`<p class=MsoListParagraph style='mso-list:l0 level1 lfo1'><![if !supportLists]><span>·</span><![endif]><!--StartFragment-->Head<!--EndFragment--></p>`), true],
      [page('<!--StartFragment-->\n<h2>Head<o:p></o:p></h2>\n<!--EndFragment-->'), false],
      [page('<p>a</p><!--StartFragment--><ul><li>Item</li></ul><!--EndFragment-->'), false],
      ['<ul><li>Item</li></ul>', false],
      ['<h2 data-oe-part style="x">Head</h2>', true],
      ['<p>&lt;h2 data-oe-part&gt; data-oe-part</p>', false],
    ] as const) expect([html, isPartOfPara(html)]).toEqual([html, part])
  })
})

describe('what ends with a line break, as a slide copies it (#379)', () => {
  for (const [name, html, one] of [
    ['a paragraph', '<p>one</p>\n<p><br></p>', 'one'],
    ['a list item', '<ul>\n<li>one</li>\n</ul>\n<p><br></p>', '• one'],
  ] as const)
    test(name, async () => {
      const inside = await docx(para('XY') + para('next'))
      await paste(inside, html, '0', 1)
      expect(await both(inside)).toEqual([`${name === 'a list item' ? '• ' : ''}Xone`, 'Y', 'next'])
      // (over a paragraph selected whole, as a triple click does: the paragraph after it is there already)
      const over = await docx(para('Above') + para('Old') + para('Below'))
      await paste(over, html, '1', 0, '2', 0)
      expect(await both(over)).toEqual(['Above', one, 'Below'])
    })
})
