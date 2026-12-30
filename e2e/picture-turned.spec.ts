/** A turned picture of a document on screen: its frame, the room it takes, and resizing along its own sides (#212). */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { png } from '../src/core/pptx/shadow'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const EMU = 12700
const picture = `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="${200 * EMU}" cy="${100 * EMU}"/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdP"/></pic:blipFill><pic:spPr><a:xfrm rot="5400000"><a:off x="0" y="0"/><a:ext cx="${200 * EMU}" cy="${100 * EMU}"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`

test('it stands on its side in the room that takes, and its handles work along its own sides', async () => {
  const image = await png(40, 20, new Uint8Array(40 * 20 * 4).fill(200))
  const blob = await bareDocx(picture + para('after'), { files: { 'word/media/p.png': image }, rels: '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/>', types: '<Default Extension="png" ContentType="image/png"/>' })
  const v = await viewer({ src: `data:${DOCX};base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'case.docx', editable: true, onSave: true })
  await v.ready('docx')
  const img = v.page.locator('.de-pages .de-pic img')
  await img.waitFor()
  const room = (await v.page.locator('.de-pages .de-pic').boundingBox())!
  const shown = (await img.boundingBox())!
  expect(room.height / room.width).toBeCloseTo(2, 1)
  expect(shown.height / shown.width).toBeCloseTo(2, 1)
  expect(Math.abs(shown.y - room.y)).toBeLessThan(2)
  expect((await v.page.getByText('after').boundingBox())!.y).toBeGreaterThanOrEqual(room.y + room.height - 1)

  await img.click()
  // the handle on the picture's right side is at the bottom of what is seen: dragged down, the picture gets longer
  const handle = (await v.page.locator('.de-img-e').boundingBox())!
  const at = { x: handle.x + handle.width / 2, y: handle.y + handle.height / 2 }
  expect(at.y).toBeGreaterThan(room.y + room.height - 8)
  await v.page.mouse.move(at.x, at.y)
  await v.page.mouse.down()
  await v.page.mouse.move(at.x, at.y + room.height / 10, { steps: 4 })
  await v.page.mouse.up()
  await v.page.waitForFunction((h) => document.querySelector('.de-pages .de-pic')!.getBoundingClientRect().height > (h as number) + 5, room.height)
  const after = (await v.page.locator('.de-pages .de-pic').boundingBox())!
  expect(after.height / room.height).toBeCloseTo(1.1, 1)
  expect(after.width).toBeCloseTo(room.width, 0)
  const xml = await (await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart])))).text('word/document.xml')
  const size = /<wp:extent cx="(\d+)" cy="(\d+)"\/>/.exec(xml)!
  expect(Number(size[1]) / Number(size[2])).toBeCloseTo(2.2, 1)
  expect(xml).toContain('rot="5400000"')
  expect(v.errors).toEqual([])
})

test('the web page download draws the turn and the flip, in the room of the turned frame, of a document and of a slide', async () => {
  const image = await png(40, 20, new Uint8Array(40 * 20 * 4).fill(200))
  const mirrored = picture.replace('rot="5400000"', 'rot="5400000" flipH="1"')
  const blob = await bareDocx(mirrored + para('after'), { files: { 'word/media/p.png': image }, rels: '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/>', types: '<Default Extension="png" ContentType="image/png"/>' })
  const z = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
  z['ppt/media/p.png'] = image as Uint8Array<ArrayBuffer>
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', '<Relationship Id="rIdTurned" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/p.png"/></Relationships>'))
  const slide = 'ppt/slides/slide1.xml'
  z[slide] = strToU8(strFromU8(z[slide]).replace(/<p:spTree>[\s\S]*<\/p:spTree>/, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:pic><p:nvPicPr><p:cNvPr id="2" name="p" descr="Turned"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdTurned"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm rot="5400000" flipH="1"><a:off x="1905000" y="1905000"/><a:ext cx="${200 * EMU}" cy="${100 * EMU}"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr></p:pic></p:spTree>`))
  const deck = Buffer.from(zipSync(z as Record<string, Uint8Array<ArrayBuffer>>))

  for (const [name, type, bytes, kind] of [
    ['case.docx', DOCX, Buffer.from(await blob.arrayBuffer()), 'docx'],
    ['case.pptx', 'application/vnd.openxmlformats-officedocument.presentationml.presentation', deck, 'pptx'],
  ] as const) {
    const v = await viewer({ src: `gen/${name}` }, { setup: (v) => v.page.route(`**/gen/${name}`, (r) => r.fulfill({ body: bytes, contentType: type })) })
    await v.ready(kind)
    const html = (await v.downloadAs('Web page')).text
    await v.page.setContent(html)
    const img = v.page.locator('img[src^="data:image/png"]').first()
    const box = (await img.boundingBox())!
    expect(box.height / box.width).toBeCloseTo(2, 1)
    // (the matrix of what is drawn: turned a quarter, and mirrored)
    const m = await img.evaluate((el) => {
      let all = new DOMMatrix()
      for (let at: Element | null = el; at; at = at.parentElement) {
        const t = getComputedStyle(at).transform
        if (t !== 'none') all = new DOMMatrix(t).multiply(all)
      }
      return [Math.sign(Math.round(all.b * 100)), Math.sign(all.a * all.d - all.b * all.c)]
    })
    expect(m).toEqual([-1, -1])
    if (kind === 'docx') expect((await v.page.getByText('after').boundingBox())!.y).toBeGreaterThanOrEqual(box.y + box.height - 1)
  }
})

test('in a line of an exact height it stands on screen as a picture of its turned size does', async () => {
  const image = await png(40, 20, new Uint8Array(40 * 20 * 4).fill(200))
  const at = async (xml: string) => {
    const body = para('before') + xml.replace('<w:p>', '<w:p><w:pPr><w:spacing w:line="240" w:lineRule="exact"/></w:pPr>') + para('after')
    const blob = await bareDocx(body, { files: { 'word/media/p.png': image }, rels: '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/>', types: '<Default Extension="png" ContentType="image/png"/>' })
    const v = await viewer({ src: `data:${DOCX};base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'case.docx' })
    await v.ready('docx')
    await v.page.locator('.de-pages img').waitFor()
    const before = (await v.page.getByText('before').boundingBox())!.y
    return { after: (await v.page.getByText('after').boundingBox())!.y - before, img: (await v.page.locator('.de-pages img').boundingBox())! }
  }
  const upright = picture.replace('rot="5400000"', '').replace(`<wp:extent cx="${200 * EMU}" cy="${100 * EMU}"/>`, `<wp:extent cx="${100 * EMU}" cy="${200 * EMU}"/>`).replace(`<a:ext cx="${200 * EMU}" cy="${100 * EMU}"/>`, `<a:ext cx="${100 * EMU}" cy="${200 * EMU}"/>`)
  const [flat, turned] = [await at(upright), await at(picture)]
  expect(Math.abs(turned.after - flat.after)).toBeLessThan(2)
  expect(Math.abs(turned.img.y - flat.img.y)).toBeLessThan(2)
  expect(Math.abs(turned.img.height - flat.img.height)).toBeLessThan(2)
})

test('a copy of it for another document is the picture as seen: on its side, its size with it', async () => {
  const image = await png(40, 20, new Uint8Array(40 * 20 * 4).fill(200))
  const blob = await bareDocx(picture + para('after'), { files: { 'word/media/p.png': image }, rels: '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/>', types: '<Default Extension="png" ContentType="image/png"/>' })
  const v = await viewer({ src: `data:${DOCX};base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'case.docx', editable: true })
  await v.ready('docx')
  await v.edit()
  await v.page.locator('.de-page-inner .de-pic img').click()
  await v.page.evaluate(() => {
    document.addEventListener('copy', (e) => ((window as unknown as { copied: string }).copied = (e as ClipboardEvent).clipboardData!.getData('text/html')))
  })
  await v.page.keyboard.press('ControlOrMeta+c')
  const html = await v.page.waitForFunction(() => (window as unknown as { copied?: string }).copied)
  const img = /<img [^>]*>/.exec((await html.jsonValue())!)![0]
  // (points on paper to px: 100 by 200)
  expect(Number(/ width="(\d+)"/.exec(img)![1]) / Number(/ height="(\d+)"/.exec(img)![1])).toBeCloseTo(0.5, 1)
  const size = await v.page.evaluate(async (src) => {
    const i = new Image()
    i.src = src
    await i.decode()
    return [i.naturalWidth, i.naturalHeight]
  }, /src="(data:image\/png;base64,[^"]+)"/.exec(img)![1])
  expect(size).toEqual([20, 40])
  expect(v.errors).toEqual([])
})
