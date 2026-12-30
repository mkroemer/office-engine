/** What a block of a document is (`docx/structure.ts`), asked by the view, the downloads and the PDF (#374 #405 #335). */
import { describe, expect, test } from 'bun:test'
import { headerRows, headingLevel, listPlaces, spoken } from '../src/core/docx/structure'
import type { Block, ListMarker, Paragraph } from '../src/core/docx/types'
import { DocxDocument } from '../src/core/docx/parser'
import { readDocx } from '../src/core/docx/layout'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { bareDocx } from './docx-builder'

const p = (outline?: number): Paragraph => ({ t: 'p', ps: outline === undefined ? {} : { outline }, runs: [] })
const item = (level = 0, n?: number, list = '1'): Paragraph => ({
  t: 'p',
  ps: { indL: 36 + 36 * level },
  runs: [],
  lst: n === undefined ? 'bullet' : 'number',
  marker: { text: n === undefined ? '•' : `${n}.`, s: {}, tab: true, list, ...(n === undefined ? {} : { num: { n, fmt: 'decimal' } }) },
})
const places = (blocks: Block[]) => {
  const at = listPlaces(blocks)
  return blocks.map((b) => {
    const x = b.t === 'p' && b.marker ? at.get(b.marker as ListMarker) : undefined
    return x ? `${x.level}:${x.pos}/${x.size}` : '-'
  })
}

describe('what a block is', () => {
  test('a heading has the level of its outline level; 9 is body text', () => {
    expect([0, 2, 5, 8, 9, undefined].map((o) => headingLevel(p(o)))).toEqual([1, 3, 6, 9, undefined, undefined])
  })

  test('the items of a list are counted by level, over paragraphs between them', () => {
    expect(places([item(0, 1), item(1, 1), item(1, 2), p(), item(0, 2), item(1, 1)])).toEqual(['1:1/2', '2:1/2', '2:2/2', '-', '1:2/2', '2:1/1'])
  })

  test('a number that starts over is another set; a heading ends the sets of bullets, not of numbers', () => {
    expect(places([item(0, 1), item(0, 2), item(0, 1)])).toEqual(['1:1/2', '1:2/2', '1:1/1'])
    expect(places([item(0), p(0), item(0)])).toEqual(['1:1/1', '-', '1:1/1'])
    expect(places([item(0, 1), p(0), item(0, 2)])).toEqual(['1:1/2', '-', '1:2/2'])
  })

  test('two lists between each other keep their own sets', () => {
    expect(places([item(0, undefined, '1'), item(0, undefined, '2'), item(0, undefined, '1')])).toEqual(['1:1/2', '1:1/1', '1:2/2'])
  })

  test('a heading ends the bullet sets of every list, also of one looked at much later', () => {
    const blocks = [item(0, undefined, '1'), item(0, undefined, '2'), p(0), item(0, undefined, '1'), p(0), p(0), item(0, undefined, '2'), item(0, undefined, '1')]
    expect(places(blocks)).toEqual(['1:1/1', '1:1/1', '-', '1:1/1', '-', '-', '1:1/1', '1:1/1'])
  })

  test('header rows are the leading rows marked as such', () => {
    expect(headerRows([{ header: true }, { header: true }, {}, { header: true }])).toBe(2)
    expect(headerRows([{}, { header: true }])).toBe(0)
  })

  test('a run says the language of the script it is written in, where that is not the document\'s', () => {
    const doc = { lang: 'en-US' }
    expect(spoken({ lang: 'en-US', langEa: 'zh-CN' }, 'word', doc)).toEqual({})
    expect(spoken({ lang: 'fr-FR' }, 'mot', doc)).toEqual({ lang: 'fr-FR' })
    expect(spoken({ lang: 'en-US', langEa: 'zh-CN' }, '中文', doc)).toEqual({ lang: 'zh-CN' })
    expect(spoken({ lang: 'en-US', langBidi: 'ar-SA' }, 'مرحبا', doc)).toEqual({ lang: 'ar-SA' })
    // (what is no language tag goes into no attribute)
    expect(spoken({ lang: '"><script>' }, 'x', doc)).toEqual({})
    const plain = { b: true }
    expect(spoken(plain, 'x', doc)).toBe(plain)
  })

  test('the parser keeps the language of a run that differs, from the run or its style', async () => {
    const run = (t: string, lang = '') => `<w:r>${lang ? `<w:rPr><w:lang ${lang}/></w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`
    const blob = await bareDocx(
      `<w:p>${run('one ')}${run('deux', 'w:val="fr-FR"')}${run(' 中文', 'w:eastAsia="ja-JP"')}</w:p><w:p><w:pPr><w:pStyle w:val="De"/></w:pPr>${run('drei')}</w:p>`,
      { rPrDefault: '<w:lang w:val="en-US" w:eastAsia="zh-CN"/>', styles: '<w:style w:type="paragraph" w:styleId="De"><w:name w:val="De"/><w:rPr><w:lang w:val="de-DE"/></w:rPr></w:style>' },
    )
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
    const input = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
    const runs = input.blocks.flatMap((b) => (b.t === 'p' ? b.runs : []))
    expect(runs.map((r) => (r.t === 'text' ? [r.text, r.s.lang, r.s.langEa] : r.t))).toEqual([
      ['one ', undefined, undefined],
      ['deux', 'fr-FR', undefined],
      [' 中文', 'ja-JP', undefined],
      ['drei', 'de-DE', undefined],
    ])
  })
})
