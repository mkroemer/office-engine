/**
 * Text boxes, shapes, connectors, groups and sparklines on a sheet are drawn where the file has them (#254, #255).
 */
import { expect, test } from 'bun:test'
import { strToU8, zipSync } from 'fflate'
import { PNG, useBrowser, viewer } from './harness'

useBrowser()

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const PX = 9525

const at = (tag: string, c: number, r: number, dx = 0, dy = 0) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>${dx * PX}</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>${dy * PX}</xdr:rowOff></xdr:${tag}>`
const anchor = (body: string, c0: number, r0: number, c1: number, r1: number) => `<xdr:twoCellAnchor>${at('from', c0, r0)}${at('to', c1, r1)}${body}<xdr:clientData/></xdr:twoCellAnchor>`
const fill = (rgb: string) => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`
const xfrm = (x: number, y: number, w: number, h: number, more = '') => `<a:xfrm><a:off x="${x * PX}" y="${y * PX}"/><a:ext cx="${w * PX}" cy="${h * PX}"/>${more}</a:xfrm>`
const geom = (prst: string) => `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`
const sp = (id: number, spPr: string, text: string, run = '') =>
  `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="s${id}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>${spPr}</xdr:spPr><xdr:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r>${run}<a:t>${text}</a:t></a:r></a:p></xdr:txBody></xdr:sp>`
const pic = (id: number, x: number) =>
  `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="p${id}" descr="p${id}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>${xfrm(x, 0, 50, 50)}${geom('rect')}</xdr:spPr></xdr:pic>`

const SPARKS = '<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup type="column"><x14:colorSeries rgb="FF376092"/><x14:sparklines><x14:sparkline><xm:f>One!A1:C1</xm:f><xm:sqref>I2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>'

/** more of the sheet: text in cells, a frozen pane, merged cells */
interface More { cells?: string; views?: string; merge?: string }

function book(sparks = '', more: More = {}) {
  const xml = (s: string) => strToU8(`<?xml version="1.0" encoding="UTF-8"?>${s}`)
  const rels = (list: [string, string, string][]) => xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`).join('')}</Relationships>`)
  const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const group = `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="9" name="g"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>${xfrm(0, 0, 100, 50, `<a:chOff x="0" y="0"/><a:chExt cx="${100 * PX}" cy="${50 * PX}"/>`)}</xdr:grpSpPr>${pic(10, 0)}${pic(11, 50)}</xdr:grpSp>`
  const line = `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="12" name="l"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr>${geom('line')}<a:ln w="38100">${fill('FF0000')}<a:tailEnd type="triangle"/></a:ln></xdr:spPr></xdr:cxnSp>`
  const anchors =
    anchor(sp(2, geom('rect') + fill('FFF2CC') + `<a:ln w="9525">${fill('000000')}</a:ln>`, 'figures are provisional, in thousands'), 1, 1, 4, 4) +
    anchor(sp(3, geom('ellipse') + fill('5B9BD5'), 'oval', `<a:rPr><a:hlinkClick xmlns:r="${R}" r:id="rIdL"/></a:rPr>`), 5, 1, 7, 6) +
    anchor(group, 1, 6, 4, 11) +
    anchor(line, 1, 12, 5, 12)
  return Buffer.from(
    zipSync({
      '[Content_Types].xml': xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>'),
      '_rels/.rels': rels([['rId1', 'officeDocument', 'xl/workbook.xml']]),
      'xl/workbook.xml': xml(`<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="One" sheetId="1" r:id="rId1"/></sheets></workbook>`),
      'xl/_rels/workbook.xml.rels': rels([['rId1', 'worksheet', 'worksheets/sheet1.xml']]),
      'xl/worksheets/sheet1.xml': xml(`<worksheet xmlns="${S}" xmlns:r="${R}">${more.views ?? ''}<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row>${more.cells ?? ''}</sheetData>${more.merge ?? ''}<drawing r:id="rId1"/>${sparks}</worksheet>`),
      'xl/worksheets/_rels/sheet1.xml.rels': rels([['rId1', 'drawing', '../drawings/drawing1.xml']]),
      'xl/drawings/drawing1.xml': xml(`<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${A}" xmlns:r="${R}">${anchors}</xdr:wsDr>`),
      'xl/drawings/_rels/drawing1.xml.rels': xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdP" Type="${R}/image" Target="../media/p.png"/><Relationship Id="rIdL" Type="${R}/hyperlink" Target="https://example.invalid/oval" TargetMode="External"/></Relationships>`),
      'xl/media/p.png': new Uint8Array(PNG),
    }),
  )
}

async function show(sparks = '', editable = false, more: More = {}) {
  const bytes = book(sparks, more)
  const v = await viewer({ src: 'gen/shapes.xlsx', ...(editable ? { editable: true } : {}) }, { setup: (v) => v.page.route('**/gen/shapes.xlsx', (r) => r.fulfill({ body: bytes })) })
  await v.ready('xlsx')
  await v.page.locator('.de-xl-shapes').first().waitFor()
  return v
}

test('a text box, a shape, a group and a line are on the sheet, at their cells', async () => {
  const v = await show()
  const box = async (s: string) => (await v.page.locator(s).first().boundingBox())!
  const shapes = v.page.locator('.de-xl-shapes')
  expect(await shapes.count()).toBe(4)
  const text = await box('.de-xl-shapes >> text=provisional')
  const frame = await box('.de-xl-shapes')
  // (columns are 64 px and rows 20: three of each)
  expect([Math.round(frame.width), Math.round(frame.height)]).toEqual([192, 60])
  expect(text.width).toBeGreaterThan(20)
  expect(await v.page.locator('.de-xl-shapes >> text=oval').count()).toBe(1)
  // the two pictures of the group, side by side
  await v.page.waitForFunction(() => [...document.images].filter((i) => /^p1[01]$/.test(i.alt) && i.complete).length === 2)
  const [one, two] = [await box('img[alt="p10"]'), await box('img[alt="p11"]')]
  expect(Math.round(two.x - one.x)).toBe(Math.round(one.width))
  expect(Math.round(one.width)).toBe(96)
  // the line has no height and is there
  expect(await v.page.locator('.de-xl-shapes').nth(3).locator('path').count()).toBeGreaterThan(0)
  await v.page.screenshot({ path: process.env.SHOT || '/dev/null', type: 'png' })
  // a click on a shape reaches the cell under it
  await v.page.mouse.click(frame.x + 30, frame.y + 30)
  expect(await v.page.locator('.de-fx-ref').textContent()).toBe('B3')
  expect(v.errors).toEqual([])
})

test('a sparkline is in its cell, follows its values, and is in the web page', async () => {
  const v = await show(SPARKS, true)
  const spark = v.page.locator('img.de-xl-spark')
  await spark.waitFor()
  const [at, cell] = [(await spark.boundingBox())!, await v.cellPoint('I2')]
  expect(cell.x).toBeGreaterThan(at.x)
  expect(cell.x).toBeLessThan(at.x + at.width)
  expect(cell.y).toBeGreaterThan(at.y)
  expect(cell.y).toBeLessThan(at.y + at.height)
  const before = (await spark.getAttribute('src'))!
  await v.clickCell('A1')
  await v.page.keyboard.type('9')
  await v.page.keyboard.press('Enter')
  await v.page.waitForFunction((was) => document.querySelector('img.de-xl-spark')?.getAttribute('src') !== was, before)
  await v.page.screenshot({ path: process.env.SHOT || '/dev/null', type: 'png' })
  const { text } = await v.downloadAs('Web page (current sheet)')
  expect(text).toContain('de-xl-spark')
  expect(text).toContain('data:image/svg+xml')
  expect(v.errors).toEqual([])
})

const sparksAt = (...at: string[]) => SPARKS.replace(/<x14:sparklines>.*<\/x14:sparklines>/, `<x14:sparklines>${at.map((a) => `<x14:sparkline><xm:f>One!A1:C1</xm:f><xm:sqref>${a}</xm:sqref></x14:sparkline>`).join('')}</x14:sparklines>`)

test('a sparkline is under the text of its cell, and over it nothing is painted', async () => {
  const v = await show(sparksAt('F2'), false, { cells: '<row r="2"><c r="F2" t="inlineStr"><is><t>WWWWWW</t></is></c></row>' })
  await v.page.locator('img.de-xl-spark').waitFor()
  // (the picture lets the pointer through: asked to take it, it says what is painted on top)
  await v.page.addStyleTag({ content: '.de-xl-spark { pointer-events: auto !important }' })
  const text = (await v.page.getByText('WWWWWW', { exact: true }).boundingBox())!
  expect(await v.page.evaluate(([x, y]) => document.elementFromPoint(x, y)?.textContent, [text.x + text.width / 2, text.y + text.height / 2])).toBe('WWWWWW')
  expect(v.errors).toEqual([])
})

for (const [name, views] of [['', ''], [', over a frozen row', '<sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" state="frozen"/></sheetView></sheetViews>']]) {
  test(`the sparkline of a merged cell stays while the cell is in view${name}`, async () => {
    const v = await show(sparksAt('H1'), false, { views, merge: '<mergeCells count="1"><mergeCell ref="H1:H15"/></mergeCells>' })
    const spark = v.page.locator('img.de-xl-spark').first()
    await spark.waitFor()
    const tall = Math.round((await spark.boundingBox())!.height)
    expect(tall).toBeGreaterThan(250)
    const at = await v.cellPoint('H1')
    await v.page.locator('.de-grid').evaluate((el) => void (el.scrollTop = 100))
    await v.page.waitForTimeout(300)
    // (what is painted there, in the middle of the view and not what a pane cuts off)
    await v.page.addStyleTag({ content: '.de-xl-spark { pointer-events: auto !important }' })
    const grid = (await v.page.locator('.de-grid').boundingBox())!
    expect(await v.page.evaluate(([x, y]) => document.elementFromPoint(x, y)?.className, [at.x, grid.y + 150])).toBe('de-xl-spark')
    expect(v.errors).toEqual([])
  })
}

test('a link in the text of a shape is clicked', async () => {
  const v = await show()
  const link = v.page.locator('.de-xl-shapes a')
  await link.waitFor()
  await v.page.context().route('https://example.invalid/**', (r) => r.fulfill({ body: 'here' }))
  const [popup] = await Promise.all([v.page.waitForEvent('popup', { timeout: 10000 }), link.click()])
  expect(popup.url()).toBe('https://example.invalid/oval')
})
