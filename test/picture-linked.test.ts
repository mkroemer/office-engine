/** A linked picture leaves a frame that says what belongs there, and alternative texts reach the views (#440). */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import type { SlideEl, SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { docxToHtml, slidesToText } from '../src/react/file/text'
import { bareDocx } from './docx-builder'
import { png } from './picture-bytes'

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const URL_ = 'https://example.com/a/chart.png'
const external = (id: string, at: string) => `<Relationship Id="${id}" Type="${R}/image" Target="${at}" TargetMode="External"/>`
const linked = (rid: string, descr: string, extra = '') =>
  `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1905000" cy="952500"/><wp:docPr id="1" name="p"${descr}/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:link="${rid}"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="1905000" cy="952500"/></a:xfrm>${extra}</pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`

async function doc(body: string, rels: string) {
  const blocks: Block[] = []
  const engine = new Engine((event, data) => event === 'docx:blocks' && blocks.push(...(data as Block[])))
  await engine.open(await bareDocx(body, { rels }), { name: 'a.docx' })
  await engine.call('docx.start', [])
  return { engine, blocks }
}
const objects = (b: Block) => (b as Paragraph).runs.filter((r) => r.t === 'shape') as Extract<Inline, { t: 'shape' }>[]

test('in a document: a frame of its size with its description and address, kept as it is in the file', async () => {
  const d = await doc(linked('rIdL', ' descr="Sales chart"') + linked('rIdF', ''), external('rIdL', URL_) + external('rIdF', 'file:///C:/Users/someone/Pictures/photo.png'))
  const [web] = objects(d.blocks[0])
  expect(web).toMatchObject({ w: 150, h: 75, alt: `Sales chart, ${URL_}` })
  expect(web.diagram!.els).toMatchObject([{ t: 'shape', linked: URL_, box: { w: 200, h: 100 } }])
  // of a file on a machine, its name and no path
  expect(objects(d.blocks[1])[0].alt).toBe('photo.png')
  const html = docxToHtml(d.blocks)
  expect(html).toContain(`<a href="${URL_}"><span style="display:inline-block;box-sizing:border-box;width:200px;min-height:100px`)
  expect(html).not.toContain('<img')
  expect(html).not.toContain('file:')
  const pdf = new TextDecoder('latin1').decode(new Uint8Array(await ((await d.engine.call('pdf', [])) as Blob).arrayBuffer()))
  expect(pdf).not.toContain('/Subtype/Image')
  const xml = await (await ZipArchive.open(new BlobSource((await d.engine.call('save', [])) as Blob))).text('word/document.xml')
  expect(xml).toContain('<a:blip r:link="rIdL"/>')
})

test('alternative texts of a document: a chart, a table; a decorative picture has none', async () => {
  const table = `<w:tbl><w:tblPr><w:tblCaption w:val="Caption"/><w:tblDescription w:val="Figures by region"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>`
  const chart = `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1905000" cy="952500"/><wp:docPr id="2" name="c" descr="Sales by region"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdNone"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
  const decorative = linked('rIdL', ' title="left over"', '').replace('<wp:docPr id="1" name="p" title="left over"/>', '<wp:docPr id="1" name="p" title="left over"><a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="urn:x" val="1"/></a:ext></a:extLst></wp:docPr>')
  const d = await doc(table + chart + decorative, external('rIdL', URL_))
  expect(d.blocks[0]).toMatchObject({ t: 'tbl', alt: 'Figures by region' })
  expect(objects(d.blocks[1])[0].alt).toBe('Sales by region')
  expect(objects(d.blocks[2])[0].alt).toBe(URL_)
})

test('on a slide: the frame of a linked picture, and the alternative texts', async () => {
  const z = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
  z['ppt/media/p.png'] = png(10, 10)
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', `<Relationship Id="rIdFb" Type="${R}/image" Target="../media/p.png"/>${external('rIdL', URL_)}</Relationships>`))
  const xfrm = '<a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm>'
  const pic = (id: number, blip: string, descr: string) => `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="p" descr="${descr}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip ${blip}/></p:blipFill><p:spPr>${xfrm}<a:prstGeom prst="rect"/></p:spPr></p:pic>`
  const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="t" descr="Figures"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblGrid><a:gridCol w="1905000"/></a:tblGrid><a:tr h="952500"><a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="g" descr="A group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${pic(6, 'r:embed="rIdFb"', '')}${pic(7, 'r:embed="rIdFb"', 'Its own')}</p:grpSp>`
  const slide = 'ppt/slides/slide1.xml'
  z[slide] = strToU8(strFromU8(z[slide]).replace(/<p:spTree>[\s\S]*<\/p:spTree>/, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${pic(2, 'r:link="rIdL"', 'Sales chart')}${pic(3, 'r:embed="rIdFb"', 'Sales &amp; costs')}${table}${group}</p:spTree>`))
  const engine = new Engine(() => {})
  await engine.open(new Blob([zipSync(z) as BlobPart]), { name: 'a.pptx' })
  const els = ((await engine.call('pptx.slide', [0])) as SlideModel).els
  expect(els.map((e: SlideEl) => [e.t, e.alt])).toEqual([['shape', `Sales chart, ${URL_}`], ['pic', 'Sales & costs'], ['table', 'Figures'], ['pic', 'A group'], ['pic', 'Its own']])
  expect(els[0]).toMatchObject({ linked: URL_, box: { w: 200, h: 100 } })
  expect(els[0].t === 'shape' && els[0].sid).toBeUndefined()
  expect(slidesToText([{ index: 0, els } as unknown as SlideModel])).not.toContain('Sales chart')
  await engine.call('pptx.shapes', [0, [{ op: 'xfrm', top: 2, box: { x: 10, y: 10, w: 100, h: 50 } }]])
  const xml = await (await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))).text(slide)
  expect(xml).toContain('<a:blip r:link="rIdL"/>')
})
