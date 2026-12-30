/** Right-to-left tables (w:bidiVisual) and tab stops of right-to-left paragraphs in the page layout of the PDF (#211) */
import { describe, expect, test } from 'bun:test'
import { dressTable, shownCell, tableSide } from '../src/core/docx/table-look'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { Table } from '../src/core/docx/types'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'
import { testFont } from './font-builder'

/** characters one em wide: at 12 pt, 16 px */
const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em" w:cs="Test Em"/><w:sz w:val="24"/><w:szCs w:val="24"/>'
/** a page whose text is from 96 to 384 px */
const SECT = '<w:pgSz w:w="7200" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'

async function layout(body: string) {
  const blob = await bareDocx(body, { rPrDefault: RPR, sectPr: SECT })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const input = await readDocx(doc)
  const [page] = await docxPages(input, { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async () => null })
  const chars: { ch: string; x: number }[] = []
  const lines: number[] = []
  const walk = (items: DrawItem[]) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items)
      else if (it.t === 'path') lines.push(...(it.d.length === 2 && 'x' in it.d[0] && 'x' in it.d[1] && it.d[0].x === it.d[1].x ? [it.d[0].x] : []))
      else if (it.t === 'text') {
        let x = it.x
        it.glyphs.forEach((_, i) => {
          chars.push({ ch: it.text[it.clusters[i]], x })
          x += it.advances[i]
        })
      }
    }
  }
  walk(page.items)
  return { at: (ch: string) => Math.round(chars.find((c) => c.ch === ch)!.x), lines: lines.map(Math.round), input }
}

const rtlP = (text: string, pPr = '') => `<w:p><w:pPr><w:bidi/>${pPr}</w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
const LEFT_LINE = '<w:tcBorders><w:left w:val="single" w:sz="8" w:color="000000"/></w:tcBorders>'
const NO_PAD = '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>'
/** two columns of 1000 and 2000 twips: 66⅔ and 133⅓ px */
const table = (tblPr: string, first = '') =>
  `<w:tbl><w:tblPr>${tblPr}<w:tblW w:w="3000" w:type="dxa"/>${NO_PAD}</w:tblPr><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/>${first}</w:tcPr>${rtlP('a')}</w:tc><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${rtlP('b')}</w:tc></w:tr></w:tbl>`

describe('a right-to-left table in the page layout', () => {
  test('has its first column at the right, is at the right of the text, and has the left of a cell on its right', async () => {
    const p = await layout(table('<w:bidiVisual/>', LEFT_LINE))
    // the table is 200 px wide at 184 … 384: the first column 317⅓ … 384, the second 184 … 317⅓
    expect([p.at('a'), p.at('b')]).toEqual([368, 301])
    expect(p.lines).toContain(384)
    expect(p.lines).not.toContain(317)
    expect((p.input.blocks.find((b) => b.t === 'tbl') as Table).bidi).toBe(true)
  })

  test('its indent is from the right; aligned to the end it is at the left', async () => {
    const indented = await layout(table('<w:bidiVisual/><w:tblInd w:w="300" w:type="dxa"/>'))
    expect(indented.at('a')).toBe(348)
    const end = await layout(table('<w:bidiVisual/><w:jc w:val="end"/>'))
    expect([end.at('a'), end.at('b')]).toEqual([280, 213])
    const centred = await layout(table('<w:bidiVisual/><w:jc w:val="center"/>'))
    expect(centred.at('a')).toBe(324)
  })

  test('a table that is not one is as it was', async () => {
    const p = await layout(table('<w:bidiVisual w:val="0"/>', LEFT_LINE))
    expect([p.at('a'), p.at('b')]).toEqual([147, 280])
    expect(p.lines).toContain(96)
    const t = p.input.blocks.find((b) => b.t === 'tbl') as Table
    expect(t.bidi).toBeUndefined()
    expect(shownCell(t, t.rows[0].cells[0])).toBe(t.rows[0].cells[0])
    expect([tableSide(t), tableSide({ ...t, bidi: true }), tableSide({ ...t, align: 'right' }), tableSide(dressTable({ ...t, bidi: true, align: 'right' }))]).toEqual(['left', 'right', 'right', 'left'])
  })
})

describe('tab stops of a right-to-left paragraph in the page layout', () => {
  test('are counted from the right', async () => {
    const p = await layout(`<w:p><w:pPr><w:bidi/><w:tabs><w:tab w:val="left" w:pos="1500"/></w:tabs></w:pPr><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r></w:p>`)
    // a stop 100 px from the start of the line, which is at 384
    expect([p.at('a'), p.at('b')]).toEqual([368, 268])
  })

  test('part right-to-left text of one run too', async () => {
    // (the letters have no glyph in the test font: their widths are those of the fallback, their order is what counts)
    const p = await layout(`<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:t>א</w:t><w:tab/><w:t>ב</w:t></w:r></w:p>`)
    expect(p.at('א')).toBeGreaterThan(p.at('ב'))
  })
})
