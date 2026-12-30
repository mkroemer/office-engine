/**
 * A picture on a sheet, turned, mirrored or cut, is shown so (#254), a photo's own tag beside the turn or not: asked by
 * the colors on the screen.
 */
import { expect, test } from 'bun:test'
import { strToU8, zipSync } from 'fflate'
import { Engine } from '../src/core/worker/engine'
import { exifSegment, tiff } from '../test/picture-bytes'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const PX = 9525

/** 80 × 40 stored pixels: red left, blue right */
async function halves(v: Viewer, orientation?: number) {
  const plain = Buffer.from(
    await v.page.evaluate(() => {
      const c = document.createElement('canvas')
      c.width = 80
      c.height = 40
      const g = c.getContext('2d')!
      g.fillStyle = '#d00'
      g.fillRect(0, 0, 40, 40)
      g.fillStyle = '#00d'
      g.fillRect(40, 0, 40, 40)
      return c.toDataURL('image/jpeg', 0.95).split(',')[1]
    }),
    'base64',
  )
  return orientation ? Buffer.concat([plain.subarray(0, 2), exifSegment(tiff({ orientation })), plain.subarray(2)]) : plain
}

/** an anchor of one cell corner and a size (px) holding a picture of the file's `xfrm` */
const anchor = (n: number, x: number, w: number, h: number, xfrm = '', fill = '', nv = '') =>
  `<xdr:absoluteAnchor><xdr:pos x="${x * PX}" y="${40 * PX}"/><xdr:ext cx="${w * PX}" cy="${h * PX}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${n}" name="p${n}" descr="p${n}"${nv}/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rIdP"/>${fill}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm ${xfrm}><a:off x="0" y="0"/><a:ext cx="${80 * PX}" cy="${40 * PX}"/></a:xfrm><a:prstGeom prst="rect"/></xdr:spPr></xdr:pic><xdr:clientData/></xdr:absoluteAnchor>`

function book(anchors: string, image: Uint8Array) {
  const xml = (s: string) => strToU8(`<?xml version="1.0" encoding="UTF-8"?>${s}`)
  const rels = (list: [string, string, string][]) => xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`).join('')}</Relationships>`)
  const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  return Buffer.from(
    zipSync({
      '[Content_Types].xml': xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>'),
      '_rels/.rels': rels([['rId1', 'officeDocument', 'xl/workbook.xml']]),
      'xl/workbook.xml': xml(`<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="One" sheetId="1" r:id="rId1"/></sheets></workbook>`),
      'xl/_rels/workbook.xml.rels': rels([['rId1', 'worksheet', 'worksheets/sheet1.xml']]),
      'xl/worksheets/sheet1.xml': xml(`<worksheet xmlns="${S}" xmlns:r="${R}"><sheetData/><drawing r:id="rId1"/></worksheet>`),
      'xl/worksheets/_rels/sheet1.xml.rels': rels([['rId1', 'drawing', '../drawings/drawing1.xml']]),
      'xl/drawings/drawing1.xml': xml(`<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${A}" xmlns:r="${R}">${anchors}</xdr:wsDr>`),
      'xl/drawings/_rels/drawing1.xml.rels': rels([['rIdP', 'image', '../media/p.jpeg']]),
      'xl/media/p.jpeg': image as Uint8Array<ArrayBuffer>,
    }),
  )
}

/** the colors near the four sides of what the screen shows in the box of a picture, and the box's proportion */
async function seen(v: Viewer, selector: string) {
  const el = v.page.locator(selector).first()
  await el.waitFor()
  await v.page.waitForFunction(() => [...document.images].every((i) => i.complete))
  const box = (await el.boundingBox())!
  const shot = (await v.page.screenshot({ clip: box })).toString('base64')
  const colors = await v.page.evaluate(async (shot) => {
    const img = new Image()
    img.src = `data:image/png;base64,${shot}`
    await img.decode()
    const c = document.createElement('canvas')
    c.width = img.width
    c.height = img.height
    const g = c.getContext('2d')!
    g.drawImage(img, 0, 0)
    const at = (x: number, y: number) => {
      const [r, , b] = g.getImageData(Math.floor(x * (c.width - 1)), Math.floor(y * (c.height - 1)), 1, 1).data
      return r > 150 && b < 90 ? 'red' : b > 150 && r < 90 ? 'blue' : 'other'
    }
    return { left: at(0.1, 0.5), right: at(0.9, 0.5), top: at(0.5, 0.1), bottom: at(0.5, 0.9) }
  }, shot)
  return { ...colors, tall: box.height / box.width }
}

async function show(anchors: string, orientation?: number) {
  const make = await viewer({ src: 'samples/sample.xlsx' })
  await make.ready('xlsx')
  const image = await halves(make, orientation)
  const bytes = book(anchors, image)
  const v = await viewer({ src: 'gen/turned.xlsx' }, { setup: (v) => v.page.route('**/gen/turned.xlsx', (r) => r.fulfill({ body: bytes })) })
  await v.ready('xlsx')
  return v
}
/** the box of a picture that is more than its bitmap over its anchor */
const framed = (n: number) => `.de-xl-pic:has(img[alt="p${n}"])`

test('a turn, a flip and a crop; a hidden picture is not shown', async () => {
  // (the second is a quarter round: anchored as Office anchors it, the sides of its box exchanged)
  const v = await show(anchor(1, 20, 80, 40) + anchor(2, 140, 40, 80, 'rot="5400000"') + anchor(3, 220, 80, 40, 'flipH="1"') + anchor(4, 340, 80, 40, '', '<a:srcRect r="50000"/>') + anchor(5, 460, 80, 40, 'rot="10800000"') + anchor(6, 560, 80, 40, '', '', ' hidden="1"'))
  expect(await seen(v, 'img[alt="p1"]')).toMatchObject({ left: 'red', right: 'blue' })
  const quarter = await seen(v, '.de-xl-pic:has(img[alt="p2"]) img')
  expect(quarter).toMatchObject({ top: 'red', bottom: 'blue' })
  expect(quarter.tall).toBeCloseTo(2, 1)
  expect(await seen(v, framed(3))).toMatchObject({ left: 'blue', right: 'red' })
  expect(await seen(v, framed(4))).toMatchObject({ left: 'red', right: 'red' })
  expect(await seen(v, '.de-xl-pic:has(img[alt="p5"]) img')).toMatchObject({ left: 'blue', right: 'red' })
  expect(await v.page.locator('img[alt="p6"]').count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('a photo with a tag and the turn Word and Excel write for it is turned once', async () => {
  // (stored red left, blue right; the tag turns it as the frame does: applied too it would lie the wrong way round)
  const v = await show(anchor(1, 20, 40, 80, 'rot="5400000"'), 6)
  const got = await seen(v, '.de-xl-pic:has(img[alt="p1"]) img')
  expect(got).toMatchObject({ top: 'red', bottom: 'blue' })
  expect(got.tall).toBeCloseTo(2, 1)
})

test('on paper a photo with a tag is drawn as it is stored, as on the sheet', async () => {
  const v = await viewer({ src: 'samples/sample.xlsx' })
  await v.ready('xlsx')
  const engine = new Engine(() => {})
  await engine.open(new Blob([book(anchor(1, 20, 80, 40) + anchor(2, 140, 40, 80, 'rot="5400000"'), await halves(v, 6))]), { name: 'photo.xlsx' })
  const { pages } = (await engine.call('pages.svg', [])) as { pages: { svg: string }[] }
  await v.page.evaluate((s) => document.body.insertAdjacentHTML('beforeend', `<div style="position:absolute;left:0;top:0;z-index:99;background:#fff">${s}</div>`), pages[0].svg)
  expect(await seen(v, 'svg image >> nth=0')).toMatchObject({ left: 'red', right: 'blue' })
  expect(await seen(v, 'svg image >> nth=1')).toMatchObject({ top: 'red', bottom: 'blue' })
})
