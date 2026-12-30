/** A nested list pasted into a document whose list defines one level: the inner items get their bullets (#864) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { bareDocx, item, listParts, para } from './docx-builder'
import { problems } from './docx-valid'
import { closeAll, type Doc, open, textOf, zipOf } from './odt-check'

afterEach(closeAll)

const bullet = '<w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
const number = '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
const docx = async (body: string, parts = {}) => open(await bareDocx(body, parts), {}, 'x.docx')
/** pastes at the start of the paragraph that starts with `text`, or of the last one */
const paste = async (d: Doc, html: string, pa = String(d.st.blocks.length - 1)) => {
  const at = { pa, o: 0 }
  d.ed.pasteRich({ a: at, f: at }, { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
  await Bun.sleep(2)
  await d.settle()
}
const shown = (d: Doc) => (d.st.blocks as Paragraph[]).map((p) => `${p.marker?.text ?? '-'} ${textOf(p)} ${p.ps.indL ?? 0}`)
const saved = async (d: Doc) => {
  const blob = (await d.client.call('save')) as Blob
  expect(problems(await (await zipOf(blob)).text('word/document.xml'))).toEqual([])
  return { shown: shown(await open(blob, {}, 'again.docx')), numbering: await (await zipOf(blob)).text('word/numbering.xml') }
}
const NESTED = '<ul><li>Fruit<ul><li>Apple</li><li>Pear</li></ul></li><li>Tea</li></ul>'
const ITEMS = item('Bread') + item('Milk') + item('')

describe('a nested list pasted where the list has one level', () => {
  test('the inner items have their bullet and indent, shown and saved', async () => {
    const d = await docx(ITEMS, listParts(bullet))
    await paste(d, NESTED)
    const want = ['• Bread 36', '• Milk 36', '• Fruit 36', '◦ Apple 72', '◦ Pear 72', '• Tea 36']
    expect(shown(d)).toEqual(want)
    const file = await saved(d)
    expect(file.shown).toEqual(want)
    expect([...file.numbering.matchAll(/w:ilvl="(\d)"/g)].map((m) => m[1]).join('')).toBe('012345678')
  })
  test('numbers, three levels, and a document without a list', async () => {
    const html = '<ol><li>One<ol><li>Two<ol><li>Three</li></ol></li></ol></li><li>Four</li></ol>'
    const want = ['1. One 36', 'a. Two 72', 'i. Three 108', '2. Four 36']
    const d = await docx(para('Text') + para(''), listParts(number))
    await paste(d, html)
    expect(shown(d).slice(1)).toEqual(want)
    expect((await saved(d)).shown.slice(1)).toEqual(want)
    const e = await docx(para('Text') + para(''))
    await paste(e, html)
    expect(shown(e).slice(1)).toEqual(want)
  })
  test('numbers inside bullets: each list has its levels', async () => {
    const d = await docx(ITEMS, listParts(bullet))
    await paste(d, '<ul><li>Fruit<ol><li>Apple</li></ol></li></ul>')
    expect(shown(d).slice(2)).toEqual(['• Fruit 36', 'a. Apple 72'])
    expect((await saved(d)).shown).toEqual(shown(d))
  })
  test('a list with two levels keeps them as they are, and gets the third when an item needs it', async () => {
    const level = (t: string, left: number) => `<w:numFmt w:val="bullet"/><w:lvlText w:val="${t}"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr>`
    const d = await docx(ITEMS, listParts(level('•', 720), level('–', 1000)))
    const before = await (await zipOf((await d.client.call('save')) as Blob)).text('word/numbering.xml')
    await paste(d, NESTED)
    expect(shown(d).slice(3, 5)).toEqual(['– Apple 50', '– Pear 50'])
    expect((await saved(d)).numbering).toBe(before)
    await paste(d, '<ul><li>a<ul><li>b<ul><li>c</li></ul></li></ul></li></ul>')
    expect(shown(d).slice(-3)).toEqual(['• a 36', '– b 50', '▪ cTea 108'])
  })
  test('deeper than a document’s nine levels: the ninth', async () => {
    const d = await docx(ITEMS, listParts(bullet))
    await paste(d, '<ul><li>x'.repeat(11) + '</li></ul>'.repeat(11))
    expect(shown(d).slice(-3).map((x) => x[0])).toEqual(['▪', '▪', '▪'])
    expect((await saved(d)).shown).toEqual(shown(d))
  })
})

test('a paragraph made an item and moved in before it is saved has its bullet too', async () => {
  const d = await docx(item('Bread') + para('Milk'), listParts(bullet))
  const sel = d.select('Milk', 0)
  d.ed.toggleList('bullet')
  d.ed.indent(1, sel)
  await d.settle()
  expect(shown(d)).toEqual(['• Bread 36', '◦ Milk 72'])
  expect((await saved(d)).shown).toEqual(shown(d))
})
