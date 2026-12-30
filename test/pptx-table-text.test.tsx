/** Vertical text and diagonal lines of a table's cells (#387) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DrawItem } from '../src/core/draw/types'
import type { SlideEl, SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { slidePage } from '../src/core/pptx/draw'
import { FontBook } from '../src/core/font'
import { SlideView } from '../src/react/pptx/Slide'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const e = (px: number) => px * 9525
const line = (tag: string, color: string) => `<a:${tag} w="19050"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:${tag}>`
const cell = (text: string, attrs = '', kids = '') => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r></a:p></a:txBody><a:tcPr${attrs}>${kids}</a:tcPr></a:tc>`
const TABLE =
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="${e(300)}" cy="${e(100)}"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>${`<a:gridCol w="${e(100)}"/>`.repeat(3)}</a:tblGrid><a:tr h="${e(100)}">` +
  cell('Upwards along the cell', ' vert="vert270"') +
  cell('Downwards', ' vert="vert"') +
  cell('x', '', line('lnTlToBr', 'FF0000') + line('lnBlToTr', '0000FF')) +
  '</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>'

async function open() {
  const z = { ...SAMPLE }
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + TABLE + xml.slice(xml.indexOf('</p:spTree>')))
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  return { z, model, table: model.els.find((el): el is Extract<SlideEl, { t: 'table' }> => el.t === 'table')! }
}

test('a cell has its own direction of text and its diagonal lines (#387)', async () => {
  const { table } = await open()
  const [up, down, crossed] = table.rows[0].cells
  expect([up.text!.vert, down.text!.vert, crossed.text!.vert]).toEqual(['vert270', 'vert', undefined])
  expect([crossed.tlbr?.c, crossed.bltr?.c, up.tlbr]).toEqual(['#ff0000', '#0000ff', undefined])
})

test('the screen turns the text of the cell and draws the lines (#387)', async () => {
  const { model } = await open()
  const html = renderToStaticMarkup(<SlideView model={model} client={{} as DocumentClient} scale={1} live={false} />)
  expect(html).toContain('writing-mode:sideways-lr')
  expect(html).toContain('writing-mode:vertical-rl')
  expect(html).toContain('stroke="#ff0000"')
  expect(html).toContain('stroke="#0000ff"')
})

test('the PDF turns the text of the cell and draws the lines, and the row is no higher for it (#387)', async () => {
  const { z, model } = await open()
  const page = await slidePage(model, { fonts: new FontBook([]), part: async (n) => z[n] ?? null, onWarning: () => undefined })
  const turned: number[][] = []
  const lines: string[] = []
  const walk = (items: DrawItem[]) => {
    for (const it of items) {
      if (it.t === 'group') {
        if (it.transform && it.transform[1]) turned.push(it.transform.slice(0, 4))
        walk(it.items)
      } else if (it.t === 'path' && it.stroke) {
        lines.push(it.d.map((s) => (s.k === 'Z' ? 'Z' : `${s.k}${s.x},${s.y}`)).join(' '))
      }
    }
  }
  walk(page.items)
  expect(turned).toEqual([[0, -1, 1, 0], [0, 1, -1, 0]])
  expect(lines).toContain('M200,0 L300,100')
  expect(lines).toContain('M200,100 L300,0')
})
