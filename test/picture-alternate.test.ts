/**
 * `mc:AlternateContent` is read by what a reader implements, else its Fallback (#435): ink, the newer charts, 3-D
 * models, zooms and embedded objects show their picture, and what is done to them is done to both branches.
 */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { paraSpec } from '../src/core/docx/spec'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { takes } from '../src/core/pptx/targets'
import type { SlideEl, SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'
import { png } from './picture-bytes'
import { book } from './xlsx-builder'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'

const alt = (requires: string, choice: string, fallback: string) => `<mc:AlternateContent ${MC}><mc:Choice Requires="${requires}" xmlns:${requires}="urn:x-${requires}">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`
const xfrm = (p: string, x: number) => `<${p}:xfrm><a:off x="${x}" y="0"/><a:ext cx="952500" cy="952500"/></${p}:xfrm>`
const nv = (tag: string, id: number) => `<p:nv${tag}Pr><p:cNvPr id="${id}" name="o${id}"/><p:cNv${tag}Pr/><p:nvPr/></p:nv${tag}Pr>`
const pic = (id: number) => `<p:pic>${nv('Pic', id)}<p:blipFill><a:blip r:embed="rIdFb"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm('a', 0)}<a:prstGeom prst="rect"/></p:spPr></p:pic>`
const frame = (id: number, data: string) => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="o${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm('p', 0)}<a:graphic><a:graphicData uri="urn:x">${data}</a:graphicData></a:graphic></p:graphicFrame>`
const ink = (id: number) => `<p:contentPart xmlns:p14="urn:x-p14" r:id="rIdInk"><p14:nvContentPartPr><p14:cNvPr id="${id}" name="o${id}"/><p14:cNvContentPartPr/><p14:nvPr/></p14:nvContentPartPr>${xfrm('p14', 0)}</p:contentPart>`
const oleData = (inner: string) => `<p:oleObj r:id="rIdInk" name="w">${inner}<p:embed/></p:oleObj>`

async function deck(objects: string) {
  const z = { ...SAMPLE }
  z['ppt/media/fallback.png'] = png(10, 10)
  z['ppt/ink/ink1.xml'] = strToU8('<ink xmlns="http://www.w3.org/2003/InkML"/>')
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', `<Relationship Id="rIdFb" Type="${R}/image" Target="../media/fallback.png"/><Relationship Id="rIdInk" Type="${R}/customXml" Target="../ink/ink1.xml"/></Relationships>`))
  z['[Content_Types].xml'] = strToU8(strFromU8(z['[Content_Types].xml']).replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.replace(/<p:spTree>[\s\S]*<\/p:spTree>/, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${objects}</p:spTree>`))
  const engine = new Engine(() => {})
  await engine.open(new Blob([zipSync(z) as BlobPart]), { name: 'a.pptx' })
  const slide = async () => (await engine.call('pptx.slide', [0])) as SlideModel
  const saved = async () => (await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))).text('ppt/slides/slide1.xml')
  return { engine, slide, saved }
}
const kinds = (els: SlideEl[]) => els.map((e) => (e.t === 'placeholder' ? e.label : e.t === 'pic' ? `pic ${e.target}` : e.t))
const SHOWN = 'pic ppt/media/fallback.png'

test('a Choice this reader does not implement gives way to its Fallback, for each thing PowerPoint writes so', async () => {
  const d = await deck(
    alt('p14', ink(2), pic(2)) +
      alt('cx1', frame(3, '<cx:chart xmlns:cx="urn:x-cx" r:id="rIdInk"/>'), pic(3)) +
      alt('am3d', frame(4, '<am3d:model3d xmlns:am3d="urn:x-am3d"/>'), pic(4)) +
      alt('pslz', frame(5, '<pslz:sldZm xmlns:pslz="urn:x-pslz"/>'), pic(5)) +
      alt('psez', frame(6, '<psez:sectionZm xmlns:psez="urn:x-psez"/>'), pic(6)) +
      alt('psuz', frame(7, '<psuz:summaryZm xmlns:psuz="urn:x-psuz"/>'), pic(7)) +
      // an embedded object as current PowerPoint writes it: the AlternateContent inside its frame
      frame(8, alt('v', oleData('').replace('name="w"', 'name="w" spid="_x0000_s1026"'), oleData(pic(0)))),
  )
  expect(kinds((await d.slide()).els)).toEqual(Array(7).fill(SHOWN))
})

test('what is read stays a Choice: an a14 box with its equation', async () => {
  const box = (id: number, text: string) => `<p:sp>${nv('Sp', id)}<p:spPr>${xfrm('a', 0)}</p:spPr><p:txBody><a:bodyPr/><a:p>${text}</a:p></p:txBody></p:sp>`
  const math = '<a14:m xmlns:a14="urn:x-a14"><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath></a14:m>'
  const d = await deck(alt('a14', box(2, math), pic(2)) + box(3, alt('a14', math, '<a:r><a:t>?</a:t></a:r>')))
  const els = (await d.slide()).els
  expect(kinds(els)).toEqual(['shape', 'shape'])
  expect(els.map((e) => e.t === 'shape' && e.sid)).toEqual([2, 3])
  expect(JSON.stringify(els)).not.toContain('"?"')
})

test('moving, styling and deleting such an object acts on both branches and loses neither', async () => {
  const d = await deck(alt('p14', ink(2), pic(2)))
  const box = { x: 200, y: 0, w: 100, h: 100 }
  await d.engine.call('pptx.shapes', [0, [{ op: 'xfrm', top: 2, box }]])
  let xml = await d.saved()
  expect(xml.match(/<a:off x="1905000" y="0"\/>/g)).toHaveLength(2)
  expect(xml).toContain('<p:contentPart')
  // an outline is nothing ink takes: the picture that stands for it gets it
  await d.engine.call('pptx.shapes', [0, [{ op: 'line', top: 2, color: '#ff0000' }]])
  expect(await d.saved()).toContain('<mc:Fallback>')
  expect(kinds((await d.slide()).els)).toEqual([SHOWN])
  expect((await d.slide()).els[0]).toMatchObject({ stroke: { c: '#ff0000' } })
  await d.engine.call('pptx.shapes', [0, [{ op: 'delete', top: 2 }]])
  xml = await d.saved()
  expect(xml).not.toContain('AlternateContent')
})

test('a fill and an outline go to the shape that is shown from a Fallback, and to the one the Choice has (#435)', async () => {
  const sp = (fill: string) => `<p:sp>${nv('Sp', 2)}<p:spPr>${xfrm('a', 0)}<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></p:spPr></p:sp>`
  const d = await deck(alt('p99', sp('00FF00'), sp('0000FF')))
  await d.engine.call('pptx.shapes', [0, [{ op: 'fill', top: 2, color: '#ff0000' }, { op: 'line', top: 2, color: '#ff0000' }]])
  expect((await d.slide()).els[0]).toMatchObject({ t: 'shape', fill: { c: '#ff0000' }, stroke: { c: '#ff0000' } })
  const xml = await d.saved()
  expect(xml.match(/<a:srgbClr val="FF0000"/gi)).toHaveLength(4)
  expect(xml).toContain('<mc:Fallback>')
  // (a frame in both: the model says it takes neither a fill nor an outline)
  const f = await deck(alt('p99', frame(2, ''), frame(2, '')))
  expect(takes(await f.slide(), 2)).toMatchObject({ fill: false, line: false })
})

test('a text shape of a Fallback is shown, not typed in', async () => {
  const note = `<p:sp>${nv('Sp', 2)}<p:spPr>${xfrm('a', 0)}</p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Not available</a:t></a:r></a:p></p:txBody></p:sp>`
  const d = await deck(alt('cx1', frame(2, '<cx:chart xmlns:cx="urn:x-cx"/>'), note))
  const [el] = (await d.slide()).els
  expect(el).toMatchObject({ t: 'shape' })
  expect(el.t === 'shape' && el.sid).toBeUndefined()
})

const drawing = (inner: string, id: number) => `<w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><wp:docPr id="${id}" name="d"/><a:graphic><a:graphicData uri="urn:x">${inner}</a:graphicData></a:graphic></wp:inline></w:drawing>`
const INK = alt(
  'wpi',
  drawing('<w14:contentPart xmlns:w14="urn:x-w14" r:id="rIdInk"><w14:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></w14:xfrm></w14:contentPart>', 1),
  drawing('<pic:pic><pic:blipFill><a:blip r:embed="rIdFb"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="952500" cy="952500"/></a:xfrm></pic:spPr></pic:pic>', 1),
)

test('a document shows the picture of ink, and a new size goes to the ink too', async () => {
  const blob = await bareDocx(`<w:p><w:r>${INK}</w:r><w:r><w:t>x</w:t></w:r></w:p>`, {
    files: { 'word/media/i.png': png(10, 10), 'word/ink/ink1.xml': '<ink xmlns="http://www.w3.org/2003/InkML"/>' },
    rels: `<Relationship Id="rIdFb" Type="${R}/image" Target="media/i.png"/><Relationship Id="rIdInk" Type="${R}/customXml" Target="ink/ink1.xml"/>`,
    types: '<Default Extension="png" ContentType="image/png"/>',
  })
  const blocks: Block[] = []
  const engine = new Engine((event, data) => event === 'docx:blocks' && blocks.push(...(data as Block[])))
  await engine.open(blob, { name: 'a.docx' })
  await engine.call('docx.start', [])
  const p = blocks[0] as Paragraph
  const img = p.runs.find((r) => r.t === 'img') as Extract<Inline, { t: 'img' }>
  expect(img).toMatchObject({ target: 'word/media/i.png', w: 75 })
  await engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, runs: p.runs.map((r) => (r === img ? { ...img, w: 150, h: 150, resized: true } : r)), edited: true }])] }])
  const xml = await (await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))).text('word/document.xml')
  expect(xml).toContain('<w14:contentPart')
  expect([...xml.matchAll(/ cx="(\d+)"/g)].map((m) => m[1])).toEqual(Array(4).fill('1905000'))
})

test('a sheet shows the picture of ink, and keeps its box for a newer chart', async () => {
  const anchor = (inner: string) => `<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${inner}<xdr:clientData/></xdr:twoCellAnchor>`
  const inkAnchor = anchor(alt('xdr14', '<xdr:contentPart r:id="rIdInk"/>', '<xdr:pic><xdr:blipFill><a:blip r:embed="rIdFb"/></xdr:blipFill></xdr:pic>'))
  const chartex = anchor(alt('cx1', '<xdr:graphicFrame><a:graphic><a:graphicData uri="urn:x-cx"><cx:chart xmlns:cx="urn:x-cx" r:id="rIdInk"/></a:graphicData></a:graphic></xdr:graphicFrame>', '<xdr:sp><xdr:txBody/></xdr:sp>'))
  const z = unzipSync(new Uint8Array(await (await book({ sheets: [{ name: 'S', tail: '<drawing r:id="rIdD"/>' }] })).arrayBuffer()))
  z['xl/media/i.png'] = png(10, 10)
  z['xl/worksheets/_rels/sheet1.xml.rels'] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdD" Type="${R}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`)
  z['xl/drawings/drawing1.xml'] = strToU8(`<xdr:wsDr xmlns:xdr="urn:x-xdr" xmlns:a="urn:x-a" xmlns:r="${R}">${inkAnchor}${chartex}</xdr:wsDr>`)
  z['xl/drawings/_rels/drawing1.xml.rels'] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdFb" Type="${R}/image" Target="../media/i.png"/></Relationships>`)
  const engine = new Engine(() => {})
  await engine.open(new Blob([zipSync(z) as BlobPart]), { name: 'a.xlsx' })
  await engine.call('xlsx.load', [0])
  expect(await engine.call('xlsx.drawings', [0])).toMatchObject([{ kind: 'picture', target: 'xl/media/i.png' }, { kind: 'chart' }])
})
