import { expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { rowsToXlsx } from '../src/core/convert'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { rebuildZip } from '../src/core/zipwrite'
import { sheetShapes } from '../src/core/xlsx/drawing-el'
import type { SheetDrawing } from '../src/core/xlsx/drawings'
import { workbookPages } from '../src/core/xlsx/draw'
import type { SlideEl } from '../src/core/pptx/types'
import type { DrawItem } from '../src/core/draw/types'
import { drawingBox } from '../src/react/xlsx/drawings'
import { Axis } from '../src/react/xlsx/axis'
import { png } from './picture-bytes'

// Text boxes, shapes, connectors and groups on a sheet (#254, #255)

const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const XDR = `xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${R}" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"`
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const EMU = 9525

const corner = (tag: string, c: number, r: number, dx = 0, dy = 0) =>
  `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>${dx * EMU}</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>${dy * EMU}</xdr:rowOff></xdr:${tag}>`
const anchor = (body: string, from: [number, number, number?, number?], to: [number, number, number?, number?], client = '') =>
  `<xdr:twoCellAnchor>${corner('from', ...(from as [number, number]))}${corner('to', ...(to as [number, number]))}${body}<xdr:clientData${client}/></xdr:twoCellAnchor>`
const xfrm = (x: number, y: number, w: number, h: number, more = '', attrs = '') => `<a:xfrm${attrs}><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/>${more}</a:xfrm>`
const fill = (rgb: string) => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`
const nv = (name: string, extra = '') => `<xdr:nvSpPr><xdr:cNvPr id="${name.length + 2}" name="${name}"${extra}/><xdr:cNvSpPr/></xdr:nvSpPr>`
const sp = (name: string, spPr: string, text?: string, extra = '', attrs = '') =>
  `<xdr:sp macro="" textlink=""${attrs}>${nv(name, extra)}<xdr:spPr>${spPr}</xdr:spPr>${text !== undefined ? `<xdr:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></xdr:txBody>` : ''}</xdr:sp>`
const geom = (prst: string) => `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`
const cxn = (spPr: string) => `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="9" name="Line 1"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr>${spPr}</xdr:spPr></xdr:cxnSp>`
const pic = (rid: string, x: number, y: number, w: number, h: number, extra = '', spExtra = '') =>
  `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="4" name="p" ${extra}/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>${xfrm(x, y, w, h)}${geom('rect')}${spExtra}</xdr:spPr></xdr:pic>`
const group = (spPr: string, members: string, name = 'Group 1') => `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="20" name="${name}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>${spPr}</xdr:grpSpPr>${members}</xdr:grpSp>`
const chartFrame = (rid: string, x: number, y: number, w: number, h: number) =>
  `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="30" name="Chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame>`

const column = (title: string) => `${HEAD}<c:chartSpace ${XDR}><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>`

async function book(anchors: string): Promise<Blob> {
  const base = await rowsToXlsx([['a', 'b'], ['c', 'd']], 'Data')
  const zip = await ZipArchive.open(new BlobSource(base))
  const files = new Map<string, string | Uint8Array>()
  const rel = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`
  files.set('xl/worksheets/_rels/sheet1.xml.rels', `${HEAD}<Relationships xmlns="${RELS}">${rel('rId1', 'drawing', '../drawings/drawing1.xml')}</Relationships>`)
  files.set('xl/drawings/_rels/drawing1.xml.rels', `${HEAD}<Relationships xmlns="${RELS}">${rel('rId1', 'image', '../media/image1.png')}${rel('rId2', 'chart', '../charts/chart1.xml')}${rel('rId3', 'chart', '../charts/chart2.xml')}</Relationships>`)
  files.set('xl/drawings/drawing1.xml', `${HEAD}<xdr:wsDr ${XDR}>${anchors}</xdr:wsDr>`)
  files.set('xl/charts/chart1.xml', column('Left'))
  files.set('xl/charts/chart2.xml', column('Right'))
  files.set('xl/media/image1.png', png(8, 8))
  const sheet = await zip.text('xl/worksheets/sheet1.xml')
  files.set('xl/worksheets/sheet1.xml', sheet.replace('</worksheet>', `<drawing xmlns:r="${R}" r:id="rId1"/></worksheet>`))
  const ct = (await zip.text('[Content_Types].xml')).replace('</Types>', '<Default Extension="png" ContentType="image/png"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
  files.set('[Content_Types].xml', ct)
  return rebuildZip(zip, files as Map<string, string>, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
}

async function drawingsOf(anchors: string) {
  const engine = new Engine(() => {})
  await engine.open(await book(anchors), {})
  return { engine, list: (await engine.call('xlsx.drawings', [0])) as SheetDrawing[] }
}

const textOf = (el: SlideEl) => (el.t === 'shape' ? (el.text?.paras.flatMap((p) => p.runs.map((r) => r.text)).join('') ?? '') : '')
/** the boxes of what a drawing holds, rounded */
const boxes = (d: SheetDrawing) => d.els!.map((e) => ({ t: e.t, x: Math.round(e.box.x), y: Math.round(e.box.y), w: Math.round(e.box.w), h: Math.round(e.box.h) }))

test('a text box is read with its text, fill and line, at the size of its anchor (#255)', async () => {
  // columns are 64 px and rows 20 px wide and high: two columns, three rows
  const { list } = await drawingsOf(anchor(sp('TextBox 1', `${xfrm(1, 1, 1, 1)}${geom('rect')}${fill('FFFF00')}<a:ln w="9525">${fill('000000')}</a:ln>`, 'figures are provisional'), [1, 1], [3, 4]))
  expect(list.length).toBe(1)
  const [d] = list
  expect(d).toMatchObject({ kind: 'shapes', from: { c: 1, r: 1 }, to: { c: 3, r: 4 }, w: 128, h: 60 })
  // (the box is the anchor's, not the one the shape repeats)
  expect(boxes(d)).toEqual([{ t: 'shape', x: 0, y: 0, w: 128, h: 60 }])
  const el = d.els![0] as Extract<SlideEl, { t: 'shape' }>
  expect(textOf(el)).toBe('figures are provisional')
  expect(el.fill).toEqual({ t: 'solid', c: '#ffff00' })
  expect(el.stroke).toMatchObject({ c: '#000000', w: 1 })
  // Excel's text of a shape: 11 pt in the theme's minor font, dark
  expect(el.text!.paras[0].runs[0]).toMatchObject({ sz: 11, color: '#000000' })
  expect(el.text!.paras[0].runs[0].font).toMatch(/Calibri|Aptos/)
  // nothing of it is selected or typed in as a slide's shape is
  expect(el.sid).toBeUndefined()
  expect(el.top).toBeUndefined()
})

test('a shape without a frame of its own, and one of a style, are drawn (#255)', async () => {
  const style = `<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style>`
  const body = sp('Oval 2', geom('ellipse'), 'styled').replace('</xdr:spPr>', `</xdr:spPr>${style}`)
  const { list } = await drawingsOf(anchor(body, [0, 0], [2, 2]))
  const el = list[0].els![0] as Extract<SlideEl, { t: 'shape' }>
  expect(el).toMatchObject({ geom: 'ellipse', box: { x: 0, y: 0, w: 128, h: 40 } })
  expect(el.fill?.t).toBe('solid')
  expect(el.stroke).toBeDefined()
  // (the style's text color over the sheet's)
  expect(el.text!.paras[0].runs[0].color).toBe('#ffffff')
})

test('a connector along a row has no height and is still drawn, on screen and on paper (#255)', async () => {
  const line = `${xfrm(0, 0, 10, 0, '', ' flipH="true"')}${geom('straightConnector1')}<a:ln w="19050">${fill('FF0000')}<a:tailEnd type="triangle"/></a:ln>`
  const { engine, list } = await drawingsOf(anchor(cxn(line), [0, 1, 0, 10], [3, 1, 0, 10]))
  const [d] = list
  expect(d).toMatchObject({ kind: 'shapes', flat: true, w: 192, h: 0 })
  expect(d.els![0]).toMatchObject({ t: 'shape', box: { x: 0, y: 0, w: 192, h: 0, flipH: true }, stroke: { c: '#ff0000', tail: 'triangle' } })
  expect(drawingBox(d, new Axis(64), new Axis(20))).toEqual({ x: 0, y: 30, w: 192, h: 0 })
  expect(red((await pages(engine))[0])).toBeGreaterThan(0)
})

test('a turned shape is read in its unturned box (#254)', async () => {
  // turned a quarter: Excel anchors it at the box with the sides exchanged, about the same centre
  const { list } = await drawingsOf(anchor(sp('Arrow', `${xfrm(0, 0, 1, 1, '', ' rot="5400000"')}${geom('rightArrow')}${fill('00FF00')}`), [0, 0], [1, 6]))
  expect(list[0].els![0].box).toMatchObject({ x: -28, y: 28, w: 120, h: 64, rot: 90 })
})

test('a group draws each of its members where it is, and leaves out the hidden ones (#254)', async () => {
  // a group of 200 × 100 in a space of its own that is twice as large, over an anchor of 128 × 40
  const space = `<a:chOff x="0" y="0"/><a:chExt cx="${400 * EMU}" cy="${200 * EMU}"/>`
  const members = pic('rId1', 0, 0, 200, 200, 'descr="one"') + pic('rId1', 200, 0, 200, 200, 'descr="two"') + pic('rId1', 0, 0, 400, 200, 'descr="gone" hidden="1"') + sp('t', `${xfrm(100, 50, 200, 100)}${geom('rect')}`, 'inside')
  const { list } = await drawingsOf(anchor(group(xfrm(10, 10, 200, 100, space), members), [0, 0], [2, 2]))
  expect(list.length).toBe(1)
  expect(boxes(list[0])).toEqual([
    { t: 'pic', x: 0, y: 0, w: 64, h: 40 },
    { t: 'pic', x: 64, y: 0, w: 64, h: 40 },
    { t: 'shape', x: 32, y: 10, w: 64, h: 20 },
  ])
  expect(list[0].els!.map((e) => e.alt)).toEqual(['one', 'two', undefined])
})

test('a hidden group, and a hidden shape, are not shown (#254)', async () => {
  const hidden = group(xfrm(0, 0, 10, 10), pic('rId1', 0, 0, 10, 10)).replace('name="Group 1"', 'name="Group 1" hidden="1"')
  const { list } = await drawingsOf(anchor(hidden, [0, 0], [1, 1]) + anchor(sp('s', geom('rect') + fill('FF0000'), 'x', ' hidden="1"'), [0, 0], [1, 1]))
  expect(list).toEqual([])
})

test('two charts in a group are two charts, each with its own data (#254)', async () => {
  const space = `<a:chOff x="0" y="0"/><a:chExt cx="${200 * EMU}" cy="${100 * EMU}"/>`
  const members = chartFrame('rId2', 0, 0, 100, 100) + chartFrame('rId3', 100, 0, 100, 100)
  const { list } = await drawingsOf(anchor(group(xfrm(0, 0, 200, 100, space), members), [0, 0], [4, 5]))
  expect(list.length).toBe(1)
  const charts = list[0].els!.filter((e) => e.t === 'chart') as Extract<SlideEl, { t: 'chart' }>[]
  expect(charts.map((c) => [c.model.title?.text, Math.round(c.box.x), Math.round(c.box.w)])).toEqual([['Left', 0, 128], ['Right', 128, 128]])
})

test('what a newer Excel wraps in mc:AlternateContent is read once, by the choice that is understood (#255)', async () => {
  const choice = anchor(sp('new', geom('rect') + fill('FF0000'), 'new'), [0, 0], [1, 1])
  const fallback = anchor(sp('old', geom('rect') + fill('FF0000'), 'old'), [0, 0], [1, 1])
  const { list } = await drawingsOf(`<mc:AlternateContent><mc:Choice Requires="a14">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`)
  expect(list.map((d) => textOf(d.els![0]))).toEqual(['new'])
})

test('a picture with an outline or a shape keeps them (#254)', async () => {
  const line = `<a:ln w="28575">${fill('0000FF')}</a:ln>`
  const round = pic('rId1', 0, 0, 64, 20, 'descr="logo"', line).replace(geom('rect'), geom('ellipse'))
  const { list } = await drawingsOf(anchor(round, [0, 0], [1, 1]) + anchor(pic('rId1', 0, 0, 64, 20), [0, 2], [1, 3]))
  expect(list[0]).toMatchObject({ kind: 'picture', title: 'logo', look: { geom: 'ellipse', stroke: { c: '#0000ff', w: 3 } } })
  // (a plain one stays a picture and no more)
  expect(list[1].look).toBeUndefined()
})

test('a view that sizes the cells otherwise stretches the shapes, not their text (#255)', async () => {
  const custom = `<a:custGeom><a:avLst/><a:gdLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst><a:path w="10" h="10"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="10" y="10"/></a:lnTo></a:path></a:pathLst></a:custGeom>`
  const { list } = await drawingsOf(anchor(sp('free', `${custom}<a:ln>${fill('000000')}</a:ln>`, 'note'), [0, 0], [2, 2]))
  const same = sheetShapes(list[0], 128, 40)
  expect(same.els).toEqual(list[0].els!)
  const twice = sheetShapes(list[0], 256, 80).els[0] as Extract<SlideEl, { t: 'shape' }>
  expect(twice.box).toMatchObject({ x: 0, y: 0, w: 256, h: 80 })
  expect(twice.path).toContain('256')
  expect(twice.text).toEqual((list[0].els![0] as typeof twice).text)
})

// ------------------------------------------------------------------ paper

async function pages(engine: Engine) {
  const e = engine as unknown as { need(x: unknown): never; xlsx: unknown; sheetDrawOptions(): never }
  return (await workbookPages(e.need(e.xlsx), [0], e.sheetDrawOptions())).pages
}
const walk = (items: DrawItem[], out: DrawItem[] = []): DrawItem[] => {
  for (const i of items) {
    out.push(i)
    if (i.t === 'group') walk(i.items, out)
  }
  return out
}
/** the lines and fills of pure red on a page */
const red = (page: { items: DrawItem[] }) =>
  walk(page.items).filter((i) => i.t === 'path' && [i.fill, i.stroke?.paint].some((p) => p?.t === 'color' && p.color.r === 255 && p.color.g === 0 && p.color.b === 0)).length
const words = (page: { items: DrawItem[] }) => walk(page.items).flatMap((i) => (i.t === 'text' ? [i.text] : [])).join('')

test('a page has the text boxes, groups and shapes of the sheet, and not what says it is not printed (#255)', async () => {
  const space = `<a:chOff x="0" y="0"/><a:chExt cx="${100 * EMU}" cy="${100 * EMU}"/>`
  const { engine } = await drawingsOf(
    anchor(sp('TextBox 1', geom('rect') + fill('FF0000'), 'provisional'), [3, 6], [5, 9]) +
      anchor(group(xfrm(0, 0, 100, 100, space), sp('g', `${xfrm(0, 0, 100, 100)}${geom('rect')}`, 'grouped')), [0, 6], [2, 9]) +
      anchor(sp('Button', geom('rect'), 'press me'), [0, 0], [1, 1], ' fPrintsWithSheet="0"'),
  )
  const [page] = await pages(engine)
  // (a shape past the filled cells is in what is printed)
  expect(words(page).replace(/\s/g, '')).toContain('provisional')
  expect(words(page)).toContain('grouped')
  expect(words(page)).not.toContain('press')
  expect(red(page)).toBeGreaterThan(0)
})

test('rows put in above a shape move it, and the saved drawing keeps all the rest of it (#255)', async () => {
  const body = sp('TextBox 1', `${xfrm(0, 0, 1, 1)}${geom('rect')}${fill('FF0000')}<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>`, 'kept', '', ' fLocksText="0"')
  const { engine } = await drawingsOf(anchor(body, [1, 2], [3, 5]))
  await engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 2 }])
  const [d] = (await engine.call('xlsx.drawings', [0])) as SheetDrawing[]
  expect([d.from!.r, d.to!.r]).toEqual([4, 7])
  const saved = (await engine.call('save', [])) as { data: Uint8Array }
  const zip = await ZipArchive.open(new BlobSource(new Blob([(saved.data ?? saved) as unknown as ArrayBuffer])))
  const xml = await zip.text('xl/drawings/drawing1.xml')
  expect(xml).toContain('<xdr:row>4</xdr:row>')
  expect(xml).toContain('<a:scene3d>')
  expect(xml).toContain('fLocksText="0"')
})

test('what an understood choice holds and nobody draws falls back to the box the file says (#255)', async () => {
  const slicer = `<mc:AlternateContent><mc:Choice Requires="a14"><xdr:graphicFrame macro=""><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"/></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback>${sp('Fallback', `${xfrm(0, 0, 10, 10)}${geom('rect')}`, 'this shape stands for a slicer')}</mc:Fallback></mc:AlternateContent>`
  const { list } = await drawingsOf(anchor(slicer, [1, 1], [3, 4]))
  expect(list.map((d) => textOf(d.els![0]))).toEqual(['this shape stands for a slicer'])
})

test('a line on a hidden row goes with it (#255)', () => {
  const flat = { flat: true as const, from: { c: 0, r: 2, dx: 0, dy: 0 }, to: { c: 3, r: 2, dx: 0, dy: 0 }, w: 192, h: 0 }
  const rows = new Axis(20)
  expect(drawingBox(flat, new Axis(64), rows)).not.toBeNull()
  rows.set(2, 0)
  expect(drawingBox(flat, new Axis(64), rows)).toBeNull()
})
