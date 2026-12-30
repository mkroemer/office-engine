import { expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { rowsToXlsx } from '../src/core/convert'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { rebuildZip } from '../src/core/zipwrite'
import { type SheetDrawing } from '../src/core/xlsx/drawings'
import { sheetPicture } from '../src/core/xlsx/drawing-el'
import { workbookPages } from '../src/core/xlsx/draw'
import type { DrawItem } from '../src/core/draw/types'
import { png } from './picture-bytes'
import { drawingBox, drawingExtent } from '../src/react/xlsx/drawings'
import { Axis } from '../src/react/xlsx/axis'
import { MAX_COL, MAX_ROWS, MAX_SHEET_HEIGHT_PX, MAX_SHEET_WIDTH_PX } from '../src/core/xlsx/limits'

const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const XDR = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const EMU = 9525

const corner = (tag: string, c: number, r: number, dx = 0, dy = 0) =>
  `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>${dx * EMU}</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>${dy * EMU}</xdr:rowOff></xdr:${tag}>`
const pic = (rid: string, descr: string) =>
  `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1" descr="${descr}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${rid}"/></xdr:blipFill><xdr:spPr/></xdr:pic>`

/** a workbook whose sheet has a picture between two cells, a column chart by one cell and a size, an EMF picture at a position, and a text box */
async function withDrawings(anchors?: string, parts: Record<string, string | Uint8Array> = {}): Promise<Blob> {
  const base = await rowsToXlsx([['a', 'b'], ['c', 'd']], 'Data')
  const zip = await ZipArchive.open(new BlobSource(base))
  const files = new Map<string, string | Uint8Array>()
  files.set('xl/worksheets/_rels/sheet1.xml.rels', `${HEAD}<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${R}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`)
  files.set(
    'xl/drawings/_rels/drawing1.xml.rels',
    `${HEAD}<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${R}/image" Target="../media/image1.png"/><Relationship Id="rId2" Type="${R}/chart" Target="../charts/chart1.xml"/><Relationship Id="rId3" Type="${R}/image" Target="../media/image2.emf"/></Relationships>`,
  )
  files.set(
    'xl/drawings/drawing1.xml',
    `${HEAD}<xdr:wsDr ${XDR}>` +
      (anchors ?? (`<xdr:twoCellAnchor>${corner('from', 1, 2, 10, 5)}${corner('to', 4, 8)}${pic('rId1', 'Logo')}<xdr:clientData/></xdr:twoCellAnchor>` +
      `<xdr:oneCellAnchor>${corner('from', 6, 1)}<xdr:ext cx="${300 * EMU}" cy="${200 * EMU}"/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId2"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>` +
      `<xdr:absoluteAnchor><xdr:pos x="${50 * EMU}" y="${600 * EMU}"/><xdr:ext cx="${80 * EMU}" cy="${40 * EMU}"/>${pic('rId3', '')}<xdr:clientData/></xdr:absoluteAnchor>` +
      `<xdr:twoCellAnchor>${corner('from', 0, 0)}${corner('to', 1, 1)}<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="5" name="TextBox 1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`)) +
      `</xdr:wsDr>`,
  )
  files.set(
    'xl/charts/chart1.xml',
    `${HEAD}<c:chartSpace ${XDR}><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Sales </a:t></a:r><a:r><a:t>2026</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/></c:barChart></c:plotArea></c:chart></c:chartSpace>`,
  )
  files.set('xl/media/image1.png', new Uint8Array([0x89, 0x50, 0x4e, 0x47]))
  files.set('xl/media/image2.emf', new Uint8Array([1, 0, 0, 0]))
  const ct = (await zip.text('[Content_Types].xml')).replace(
    '</Types>',
    '<Default Extension="png" ContentType="image/png"/><Default Extension="emf" ContentType="image/x-emf"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>',
  )
  files.set('[Content_Types].xml', ct)
  for (const [path, body] of Object.entries(parts)) files.set(path, body)
  return rebuildZip(zip, files as Map<string, string>, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
}

test('a sheet lists its pictures and charts with their anchors, leaving shapes out', async () => {
  const engine = new Engine(() => {})
  await engine.open(await withDrawings(), {})
  const list = (await engine.call('xlsx.drawings', [0])) as SheetDrawing[]
  expect(list.length).toBe(3)
  const [logo, chart, emf] = list
  expect(logo).toMatchObject({ kind: 'picture', title: 'Logo', target: 'xl/media/image1.png', from: { c: 1, r: 2, dx: 10, dy: 5 }, to: { c: 4, r: 8, dx: 0, dy: 0 } })
  expect(chart).toMatchObject({ kind: 'chart', chart: 'column', title: 'Sales 2026', from: { c: 6, r: 1 }, size: { w: 300, h: 200 } })
  // a format the browser cannot draw keeps its place but no picture
  expect(emf).toMatchObject({ kind: 'picture', at: { x: 50, y: 600 }, size: { w: 80, h: 40 } })
  expect(emf.target).toBeUndefined()
  expect(await engine.call('xlsx.drawings', [5])).toEqual([])
})

test("a chart's theme override or style parts that cannot be read leave the sheet its charts and pictures", async () => {
  const rels = (type: string, target: string, mode = '') => `${HEAD}<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${type}" Target="${target}"${mode}/></Relationships>`
  const at = 'xl/charts/_rels/chart1.xml.rels'
  const theme = `${R}/themeOverride`
  const own = (body: string) => ({ [at]: rels(theme, '../theme/themeOverride1.xml'), 'xl/theme/themeOverride1.xml': body })
  const cases: [string, Record<string, string>][] = [
    ['truncated', own('<a:themeOverride xmlns:a="x"><a:clrScheme')],
    ['empty', own('')],
    ['junk', own('\u0000\u0001garbage')],
    ['missing', { [at]: rels(theme, '../theme/none.xml') }],
    ['outside', { [at]: rels(theme, '../../../../etc/passwd') }],
    ['external', { [at]: rels(theme, 'https://example.invalid/theme.xml', ' TargetMode="External"') }],
    ['broken rels', { [at]: '<Relationships' }],
    ['broken style', { [at]: rels('http://schemas.microsoft.com/office/2011/relationships/chartStyle', 'style1.xml'), 'xl/charts/style1.xml': '<cs:chartStyle' }],
    ['broken colors', { [at]: rels('http://schemas.microsoft.com/office/2011/relationships/chartColorStyle', 'colors1.xml'), 'xl/charts/colors1.xml': '<cs:colorStyle' }],
  ]
  const column = `${HEAD}<c:chartSpace ${XDR}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>`
  for (const [name, parts] of cases) {
    const engine = new Engine(() => {})
    await engine.open(await withDrawings(undefined, { 'xl/charts/chart1.xml': column, ...parts }), {})
    const list = (await engine.call('xlsx.drawings', [0])) as SheetDrawing[]
    expect([name, list.map((d) => d.kind), !!list[1]?.model]).toEqual([name, ['picture', 'chart', 'picture'], true])
  }
})

test('a chart part that cannot be read leaves the sheet its pictures', async () => {
  for (const body of ['<c:chartSpace xmlns:c="x"><c:chart', '', '\u0000\u0001garbage']) {
    const engine = new Engine(() => {})
    await engine.open(await withDrawings(undefined, { 'xl/charts/chart1.xml': body }), {})
    const list = (await engine.call('xlsx.drawings', [0])) as SheetDrawing[]
    expect([body, list.map((d) => d.kind), !!list[1]?.model]).toEqual([body, ['picture', 'chart', 'picture'], false])
  }
})

test('a drawing is placed by its cells, so it moves and grows with them', () => {
  const cols = new Axis(64)
  const rows = new Axis(20)
  cols.count = rows.count = 50
  const d: SheetDrawing = { kind: 'picture', title: '', from: { c: 1, r: 2, dx: 10, dy: 5 }, to: { c: 4, r: 8, dx: 0, dy: 0 } }
  expect(drawingBox(d, cols, rows)).toEqual({ x: 74, y: 45, w: 182, h: 115 })
  cols.set(2, 100)
  rows.set(3, 0)
  expect(drawingBox(d, cols, rows)).toEqual({ x: 74, y: 45, w: 218, h: 95 })
  // by one cell and a size: the size stays
  expect(drawingBox({ kind: 'chart', title: '', from: { c: 6, r: 1, dx: 0, dy: 0 }, size: { w: 300, h: 200 } }, cols, rows)).toMatchObject({ w: 300, h: 200 })
  // the sheet reaches past its last drawing
  expect(drawingExtent([d, { kind: 'chart', title: '', at: { x: 0, y: 600 }, size: { w: 80, h: 40 } }], new Axis(64), new Axis(20))).toEqual({ rows: 33, cols: 5 })
})

test('an anchor corner without its offsets is at the cell\'s own corner', async () => {
  const bare = (name: string, c: number, r: number) => `<xdr:${name}><xdr:col>${c}</xdr:col><xdr:row>${r}</xdr:row></xdr:${name}>`
  const engine = new Engine(() => {})
  await engine.open(await withDrawings(`<xdr:twoCellAnchor>${bare('from', 1, 1)}${bare('to', 3, 6)}${pic('rId1', 'loose')}</xdr:twoCellAnchor>`), {})
  const list = await engine.call('xlsx.drawings', [0]) as SheetDrawing[]
  expect(list).toHaveLength(1)
  expect(list[0].from).toEqual({ c: 1, r: 1, dx: 0, dy: 0 })
  expect(list[0].to).toEqual({ c: 3, r: 6, dx: 0, dy: 0 })
})

test('invalid drawing coordinates discard the anchor without stretching the sheet', async () => {
  const two = (from: string, to = corner('to', 2, 3)) => `<xdr:twoCellAnchor>${from}${to}${pic('rId1', 'bad')}</xdr:twoCellAnchor>`
  const invalid: string[] = []
  for (const r of [-1, 0.5, MAX_ROWS, 3_999_999_998, NaN, Infinity]) invalid.push(two(corner('from', 0, r)))
  for (const c of [-1, 0.5, MAX_COL, 4_000_000_000, NaN, Infinity]) invalid.push(two(corner('from', c, 0)))
  invalid.push(two(corner('from', 0, 0), corner('to', 0, 4_000_000_000)))
  for (const offset of [NaN, Infinity, Number.MAX_SAFE_INTEGER, MAX_SHEET_HEIGHT_PX + 1]) {
    invalid.push(two(corner('from', 0, 0, 0, offset)))
  }
  invalid.push(two(corner('from', 0, 0).replace('<xdr:row>0</xdr:row>', '')))
  invalid.push(two(corner('from', 0, 0).replace('<xdr:colOff>0</xdr:colOff>', '<xdr:colOff>0.5</xdr:colOff>')))
  invalid.push(two(corner('from', 0, 0), ''))
  for (const [cx, cy] of [['NaN', '9525'], ['9525', 'Infinity'], ['-1', '9525'], ['0.5', '9525'], ['9007199254740992', '9525'], [String((MAX_SHEET_WIDTH_PX + 1) * EMU), '9525']]) {
    invalid.push(`<xdr:oneCellAnchor>${corner('from', 0, 0)}<xdr:ext cx="${cx}" cy="${cy}"/>${pic('rId1', 'bad')}</xdr:oneCellAnchor>`)
  }
  for (const x of ['NaN', 'Infinity', '0.5', '9007199254740992', String((MAX_SHEET_WIDTH_PX + 1) * EMU)]) {
    invalid.push(`<xdr:absoluteAnchor><xdr:pos x="${x}" y="0"/><xdr:ext cx="9525" cy="9525"/>${pic('rId1', 'bad')}</xdr:absoluteAnchor>`)
  }
  const valid = two(corner('from', MAX_COL - 2, MAX_ROWS - 2, -1, 1 / EMU), corner('to', MAX_COL - 1, MAX_ROWS - 1))
  const engine = new Engine(() => {})
  await engine.open(await withDrawings(invalid.join('') + valid), {})
  const list = await engine.call('xlsx.drawings', [0]) as SheetDrawing[]
  expect(list).toHaveLength(1)
  expect(list[0].from).toEqual({ c: MAX_COL - 2, r: MAX_ROWS - 2, dx: -1, dy: 1 / EMU })
  expect(drawingExtent(list, new Axis(64), new Axis(20))).toEqual({ rows: MAX_ROWS, cols: MAX_COL })
})

test('valid large pixel anchors contribute at most an OOXML worksheet to view extents', async () => {
  const size = `<xdr:ext cx="${MAX_SHEET_WIDTH_PX * EMU}" cy="${MAX_SHEET_HEIGHT_PX * EMU}"/>`
  const engine = new Engine(() => {})
  await engine.open(await withDrawings(
    `<xdr:oneCellAnchor>${corner('from', MAX_COL - 1, MAX_ROWS - 1)}${size}${pic('rId1', 'large cell anchor')}</xdr:oneCellAnchor>` +
    `<xdr:absoluteAnchor><xdr:pos x="${MAX_SHEET_WIDTH_PX * EMU}" y="${MAX_SHEET_HEIGHT_PX * EMU}"/>${size}${pic('rId1', 'large absolute anchor')}</xdr:absoluteAnchor>`,
  ), {})
  const list = await engine.call('xlsx.drawings', [0]) as SheetDrawing[]
  expect(list).toHaveLength(2)
  for (const d of list) {
    expect(d.size).toEqual({ w: MAX_SHEET_WIDTH_PX, h: MAX_SHEET_HEIGHT_PX })
    expect(drawingExtent([d], new Axis(64), new Axis(20))).toEqual({ rows: MAX_ROWS, cols: MAX_COL })
  }
})

/** three pictures over rows 4–11, two columns wide: one keeps its size, one its place, one follows its cells */
const KINDS = ['oneCell', 'absolute', 'twoCell'] as const
const three = () =>
  withDrawings(KINDS.map((as, i) => `<xdr:twoCellAnchor editAs="${as}">${corner('from', 1 + 3 * i, 3, 4, 6)}${corner('to', 3 + 3 * i, 10, 4, 6)}${pic('rId1', as)}<xdr:clientData/></xdr:twoCellAnchor>`).join(''))

async function openThree(file?: Blob) {
  const events: any[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(file ?? (await three()), {})
  await engine.call('xlsx.load', [0])
  while (!events.some((e) => e.event === 'xlsx:progress' && e.data.done)) await new Promise((r) => setTimeout(r, 5))
  const op = (x: unknown) => engine.call('xlsx.sheetOp', [0, x])
  const save = async () => (await engine.call('save', [])) as Blob
  /** of each picture saved: [first row, its offset, last row, its offset] and the same of the columns, offsets in px */
  const corners = async (axis: 'row' | 'col' = 'row') => {
    const xml = await (await ZipArchive.open(new BlobSource(await save()))).text('xl/drawings/drawing1.xml')
    return [...xml.matchAll(/<xdr:twoCellAnchor[\s\S]*?<\/xdr:twoCellAnchor>/g)].map(([a]) =>
      [...a.matchAll(new RegExp(`<xdr:${axis}>(\\d+)</xdr:${axis}><xdr:${axis}Off>(-?\\d+)</`, 'g'))].flatMap((m) => [Number(m[1]), Number(m[2]) / EMU]),
    )
  }
  /** where the view puts each, px: over axes with the sizes `rows` says */
  const boxes = async (rows: [number, number][] = []) => {
    const cols = new Axis(64)
    const r = new Axis(20)
    cols.count = r.count = 200
    for (const [i, px] of rows) r.set(i, px)
    return ((await engine.call('xlsx.drawings', [0])) as SheetDrawing[]).map((d) => drawingBox(d, cols, r)!)
  }
  return { engine, op, save, corners, boxes }
}

const ROW4 = [3, 6, 10, 6]

test('rows inserted and deleted move a picture by its editAs; undo puts it back (#720)', async () => {
  const o = await openThree()
  await o.op({ op: 'insertRows', at: 5, n: 5 })
  expect(await o.corners()).toEqual([ROW4, ROW4, [3, 6, 15, 6]])
  await o.engine.call('xlsx.undo', [])
  expect(await o.corners()).toEqual([ROW4, ROW4, ROW4])
  await o.op({ op: 'deleteRows', at: 5, n: 3 })
  expect(await o.corners()).toEqual([ROW4, ROW4, [3, 6, 7, 6]])
  await o.engine.call('xlsx.undo', [])
  // above them: the one that keeps its place stays where it was
  await o.op({ op: 'insertRows', at: 0, n: 2 })
  expect(await o.corners()).toEqual([[5, 6, 12, 6], ROW4, [5, 6, 12, 6]])
  // its own first row deleted: one that keeps its size goes to the row that takes its place
  await o.engine.call('xlsx.undo', [])
  await o.op({ op: 'deleteRows', at: 3, n: 1 })
  expect(await o.corners()).toEqual([[3, 0, 10, 0], ROW4, [3, 6, 9, 6]])
})

test('columns inserted and deleted do the same (#720)', async () => {
  const o = await openThree()
  await o.op({ op: 'insertCols', at: 0, n: 1 })
  expect(await o.corners('col')).toEqual([[2, 4, 4, 4], [4, 4, 6, 4], [8, 4, 10, 4]])
  await o.engine.call('xlsx.undo', [])
  await o.op({ op: 'insertCols', at: 2, n: 1 })
  expect(await o.corners('col')).toEqual([[1, 4, 3, 4], [4, 4, 6, 4], [8, 4, 10, 4]])
})

test('rows resized and hidden: the picture that keeps its size keeps it, on screen and in the file, and undo gives the anchors back (#720)', async () => {
  const o = await openThree()
  const was = await o.boxes()
  await o.op({ op: 'rowHeight', r0: 5, r1: 5, px: 100 })
  const grown: [number, number][] = [[5, 100]]
  const box = await o.boxes(grown)
  expect([box[0].h, box[1].h, box[2].h]).toEqual([was[0].h, was[1].h, was[2].h + 80])
  expect([box[0].y, box[1].y]).toEqual([was[0].y, was[1].y])
  // (80 px more in row 6: the picture of 140 px ends 4 rows sooner)
  expect(await o.corners()).toEqual([[3, 6, 6, 6], [3, 6, 6, 6], ROW4])
  await o.engine.call('xlsx.undo', [])
  expect(await o.corners()).toEqual([ROW4, ROW4, ROW4])
  await o.op({ op: 'hideRows', a: 0, b: 1, hidden: true })
  // (40 px gone above: the one that keeps its place is two rows further on, the others keep their cells)
  expect(await o.corners()).toEqual([ROW4, [5, 6, 12, 6], ROW4])
  // the file read again, and resized again: the same as resized in one go
  const again = await openThree(await o.save())
  await again.op({ op: 'rowHeight', r0: 5, r1: 5, px: 100 })
  await o.op({ op: 'rowHeight', r0: 5, r1: 5, px: 100 })
  expect(await again.corners()).toEqual(await o.corners())
  // rows inserted after a resize: by the sizes there are then
  await again.op({ op: 'insertRows', at: 4, n: 2 })
  expect((await again.corners())[0]).toEqual([3, 6, 7, 66])
})

test('an anchor that keeps its size stays readable when its part is odd (#720)', async () => {
  const file = await withDrawings(
    `<xdr:twoCellAnchor editAs="oneCell">${corner('from', 0, 3)}<xdr:clientData/></xdr:twoCellAnchor>` +
      `<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>x</xdr:col></xdr:from>${corner('to', 1, 1)}<xdr:clientData/></xdr:twoCellAnchor>` +
      `<xdr:twoCellAnchor editAs="oneCell">${corner('from', 0, 2000000)}${corner('to', 1, 2000001)}<xdr:clientData/></xdr:twoCellAnchor>`.repeat(2000),
  )
  const o = await openThree(file)
  const t = performance.now()
  await o.op({ op: 'insertRows', at: 0, n: 1 })
  await o.save()
  expect(performance.now() - t).toBeLessThan(5000)
})

test('anchors that keep their size are read in time that grows with rows and anchors, not with their product (#720)', async () => {
  const time = async (n: number) => {
    const anchors = Array.from({ length: n }, (_, i) => `<xdr:twoCellAnchor editAs="oneCell">${corner('from', 1, i * 2)}${corner('to', 2, i * 2 + 1)}${pic('rId1', '')}<xdr:clientData/></xdr:twoCellAnchor>`).join('')
    const base = await withDrawings(anchors)
    const zip = await ZipArchive.open(new BlobSource(base))
    const tall = Array.from({ length: n * 20 }, (_, i) => `<row r="${i + 1}" ht="20" customHeight="1"><c r="A${i + 1}"><v>1</v></c></row>`).join('')
    const sheet = (await zip.text('xl/worksheets/sheet1.xml')).replace(/<sheetData[\s\S]*<\/sheetData>/, () => `<sheetData>${tall}</sheetData>`)
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(await rebuildZip(zip, new Map([['xl/worksheets/sheet1.xml', sheet]]), base.type), {})
    await engine.call('xlsx.load', [0])
    while (!events.some((e) => e.event === 'xlsx:progress' && e.data.done)) await new Promise((r) => setTimeout(r, 5))
    let best = Infinity
    for (let i = 0; i < 5; i++) {
      const from = performance.now()
      expect(await engine.call('xlsx.drawings', [0])).toHaveLength(n)
      best = Math.min(best, performance.now() - from)
    }
    return best
  }
  const small = await time(500)
  const large = await time(2000)
  // (four times as much of both: about 4 when each is done once, 16 when the rows are gathered for every anchor)
  expect(large / small).toBeLessThan(9)
}, 60000)

// A picture's turn, mirroring and crop (#254): read with it, drawn on the pages, and left as they are by the rows and
// columns that move its anchor.

/** a picture of 80 × 40 px whose frame says `xfrm`, at x (px), in an anchor of w × h */
const turned = (n: number, x: number, w: number, h: number, xfrm = '', src = '', nv = '') =>
  `<xdr:absoluteAnchor><xdr:pos x="${x * EMU}" y="${40 * EMU}"/><xdr:ext cx="${w * EMU}" cy="${h * EMU}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${n}" name="p${n}" descr="p${n}"${nv}/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/>${src}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm ${xfrm}/></xdr:spPr></xdr:pic><xdr:clientData/></xdr:absoluteAnchor>`

test('a turned, mirrored or cut picture is read and drawn on the page as the screen shows it; a hidden one is neither (#254)', async () => {
  const anchors =
    turned(1, 20, 80, 40) +
    turned(2, 140, 40, 80, 'rot="5400000"') +
    turned(3, 220, 80, 40, 'flipH="1"') +
    turned(4, 340, 80, 40, '', '<a:srcRect r="50000"/>') +
    turned(5, 460, 80, 40, 'rot="-10800000"') +
    turned(6, 560, 80, 40, '', '', ' hidden="1"')
  const { engine } = await openThree(await withDrawings(anchors, { 'xl/media/image1.png': png(80, 40) }))
  const list = (await engine.call('xlsx.drawings', [0])) as SheetDrawing[]
  expect(list.map((d) => d.title)).toEqual(['p1', 'p2', 'p3', 'p4', 'p5'])
  expect(list.map((d) => d.look)).toEqual([undefined, { rot: 90 }, { flipH: true }, { crop: [0, 0, 0.5, 0] }, { rot: -180 }])
  // where the stored picture's top edge runs on the page: from its left corner to its right one
  const runs: number[][] = []
  const walk = (items: DrawItem[], m: number[]) => {
    for (const it of items) {
      if (it.t === 'image') runs.push([m[0] * it.w, m[1] * it.w].map((v) => Math.round(v) || 0))
      if (it.t !== 'group') continue
      const t = it.transform ?? [1, 0, 0, 1, 0, 0]
      walk(it.items, [m[0] * t[0] + m[2] * t[1], m[1] * t[0] + m[3] * t[1], m[0] * t[2] + m[2] * t[3], m[1] * t[2] + m[3] * t[3]])
    }
  }
  const inner = engine as unknown as { xlsx: Parameters<typeof workbookPages>[0]; sheetDrawOptions(): Parameters<typeof workbookPages>[2] }
  walk((await workbookPages(inner.xlsx, [0], inner.sheetDrawOptions())).pages[0].items, [1, 0, 0, 1])
  // (the cut one is drawn twice as wide, and clipped to its box)
  expect(runs).toEqual([[80, 0], [0, 80], [-80, 0], [160, 0], [-80, 0]])
})

test('the box of a turned picture is its anchor\'s, the sides exchanged from 45° to under 135° and from 225° to under 315° (#254)', () => {
  const box = (rot: number) => {
    const b = sheetPicture({ kind: 'picture', title: '', look: { rot } }, 100, 20).box
    return [b.x, b.y, b.w, b.h]
  }
  for (const rot of [0, 44, 135, 180, 224, 315]) expect(box(rot)).toEqual([0, 0, 100, 20])
  for (const rot of [45, 90, 134, 225, 270, 314, -90, -270]) expect(box(rot)).toEqual([40, -40, 20, 100])
})

test('rows put in above a turned picture move its anchor and leave its turn; undo (#254)', async () => {
  const anchors = `<xdr:twoCellAnchor>${corner('from', 1, 2)}${corner('to', 3, 8)}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="p"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill><xdr:spPr><a:xfrm rot="5400000" flipV="1"/></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`
  const o = await openThree(await withDrawings(anchors))
  const read = async () => (await o.engine.call('xlsx.drawings', [0])) as SheetDrawing[]
  const written = async () => (await (await ZipArchive.open(new BlobSource(await o.save()))).text('xl/drawings/drawing1.xml'))
  await o.op({ op: 'insertRows', at: 0, n: 2 })
  expect((await read())[0]).toMatchObject({ from: { r: 4 }, to: { r: 10 }, look: { rot: 90, flipV: true } })
  expect(await written()).toContain('<a:xfrm rot="5400000" flipV="1"/>')
  await o.engine.call('xlsx.undo', [])
  expect((await read())[0]).toMatchObject({ from: { r: 2 }, to: { r: 8 }, look: { rot: 90, flipV: true } })
})
