/**
 * A photo with an EXIF turn is shown as its file means it (#696), and put in as Office would, at its size on paper (#408).
 */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { BlobSource } from '../src/core/source'
import { pictureInfo } from '../src/core/picture'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para } from '../test/docx-builder'
import { ODT, odtFile } from '../test/odt-builder'
import { exifSegment, png, tiff } from '../test/picture-bytes'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const dataUrl = (type: string, bytes: Uint8Array) => `data:${type};base64,${Buffer.from(bytes).toString('base64')}`

/** a picture made by the browser: `w` × `h`, the left half red, the right half blue */
const made = async (v: Viewer, w: number, h: number, type: 'image/jpeg' | 'image/png') =>
  Buffer.from(
    await v.page.evaluate(
      ([w, h, type]) => {
        const c = document.createElement('canvas')
        c.width = w as number
        c.height = h as number
        const g = c.getContext('2d')!
        g.fillStyle = '#d00'
        g.fillRect(0, 0, c.width, c.height)
        g.fillStyle = '#00d'
        g.fillRect(c.width / 2, 0, c.width / 2, c.height)
        return c.toDataURL(type as string).split(',')[1]
      },
      [w, h, type],
    ),
    'base64',
  )

/** 80 × 40 stored pixels, to be turned a quarter clockwise: seen, it is red above blue */
async function photo(v: Viewer) {
  const plain = await made(v, 80, 40, 'image/jpeg')
  return Buffer.concat([plain.subarray(0, 2), exifSegment(tiff({ orientation: 6 })), plain.subarray(2)])
}

/** the colors at the left, right, top and bottom of what is on the screen in `selector` */
async function sides(v: Viewer, selector: string) {
  const el = v.page.locator(selector).first()
  await el.waitFor()
  await v.page.waitForFunction((s) => (document.querySelector(s) as HTMLImageElement | null)?.complete !== false, selector)
  const shot = (await el.screenshot()).toString('base64')
  return v.page.evaluate(async (shot) => {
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
    return { left: at(0.1, 0.5), right: at(0.9, 0.5), top: at(0.5, 0.1), bottom: at(0.5, 0.9), w: img.width, h: img.height }
  }, shot)
}

const inline = (rid: string, cx: number, cy: number) =>
  `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`

const open = async (body: string, files: Record<string, Uint8Array> = {}) => {
  const rels = Object.keys(files).map((f, i) => `<Relationship Id="rIdP${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${f.slice(5)}"/>`)
  const blob = await bareDocx(body, { files, rels: rels.join(''), types: '<Default Extension="jpeg" ContentType="image/jpeg"/>' })
  return viewer({ src: dataUrl(DOCX, new Uint8Array(await blob.arrayBuffer())), name: 'case.docx', editable: true, onSave: true })
}

test('in a document the stored pixels are drawn; in a Markdown and an HTML file the photo is turned', async () => {
  const scratch = await open(para('x'))
  await scratch.ready('docx')
  const jpg = await photo(scratch)
  const v = await open(inline('rIdP0', 1524000, 762000), { 'word/media/photo.jpeg': jpg })
  await v.ready('docx')
  expect(await sides(v, '.de-pages img')).toMatchObject({ left: 'red', right: 'blue' })
  for (const [name, type, text] of [
    ['a.md', 'text/markdown', `![photo](${dataUrl('image/jpeg', jpg)})\n`],
    ['a.html', 'text/html', `<p><img src="${dataUrl('image/jpeg', jpg)}" alt="photo"></p>`],
  ]) {
    const m = await viewer({ src: dataUrl(type, new TextEncoder().encode(text)), name })
    await m.ready('docx')
    const seen = await sides(m, '.de-pages img')
    expect(seen).toMatchObject({ top: 'red', bottom: 'blue' })
    expect(seen.h).toBe(seen.w * 2)
  }
  expect(v.errors).toEqual([])
})

async function choose(v: Viewer, files: { name: string; mimeType: string; buffer: Buffer }[]) {
  const chooser = v.page.waitForEvent('filechooser')
  await v.btn('Insert image').click()
  await (await chooser).setFiles(files)
}

/** the pictures of the saved document: their frames in EMU, and their parts */
async function saved(v: Viewer, dir = 'word', part = 'word/document.xml') {
  const zip = await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart])))
  const xml = await zip.text(part)
  const frames = [...xml.matchAll(/<pic:blipFill>.*?<a:ext cx="(\d+)" cy="(\d+)"/g)].map((m) => [Number(m[1]), Number(m[2])])
  const media = await Promise.all(zip.list().map((e) => e.name).filter((n) => n.startsWith(`${dir}/media/`)).map(async (n) => pictureInfo(await zip.bytes(n))!))
  return { xml, frames, media }
}

test('a photo put into a document is stored turned, and without the tag', async () => {
  const v = await open(para('x'))
  await v.ready('docx')
  await v.edit()
  await v.page.locator('.de-page-inner [data-pa="0"]').first().click()
  await choose(v, [{ name: 'photo.jpg', mimeType: 'image/jpeg', buffer: await photo(v) }])
  await v.page.locator('.de-pages img').waitFor()
  expect(await sides(v, '.de-pages img')).toMatchObject({ top: 'red', bottom: 'blue' })
  const { frames, media } = await saved(v)
  expect(frames).toEqual([[40 * 9525, 80 * 9525]])
  expect(media.map((m) => [m.w, m.h, m.orientation])).toEqual([[40, 80, 1]])
  expect(v.errors).toEqual([])
})

test('a picture has its size on paper, fitted to the page both ways; one that cannot be taken is named', async () => {
  const v = await open(para('x'))
  await v.ready('docx')
  await v.edit()
  await v.page.locator('.de-page-inner [data-pa="0"]').first().click()
  // a real PNG of the browser with a resolution of 300 dpi written into it, and one taller than the page
  const fine = await made(v, 900, 600, 'image/png')
  const phys = Buffer.from(png(1, 1, 300).subarray(33, 33 + 21))
  phys.writeUInt32BE(Bun.hash.crc32(phys.subarray(4, 17)), 17)
  await choose(v, [
    { name: 'a.heic', mimeType: 'image/heic', buffer: Buffer.from('\0\0\0\x18ftypheic\0\0\0\0') },
    { name: 'fine.png', mimeType: 'image/png', buffer: Buffer.concat([fine.subarray(0, 33), phys, fine.subarray(33)]) },
    { name: 'tall.png', mimeType: 'image/png', buffer: await made(v, 600, 3000, 'image/png') },
  ])
  expect(await v.toast()).toContain('cannot be inserted (HEIC)')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-pages img').length === 2)
  const { frames } = await saved(v)
  // 3 × 2 in; and 9 in of the page's text high
  expect(frames).toEqual([[2743200, 1828800], [1645920, 8229600]])
  expect(v.errors).toEqual([])
})

test('a photo with a tag in a frame that is turned, as Word and PowerPoint write one, is turned once', async () => {
  const scratch = await open(para('x'))
  await scratch.ready('docx')
  const jpg = await photo(scratch)
  // (the frame is stored 2 : 1 and turned a quarter; the tag applied too would leave it upside down or lying)
  const v = await open(inline('rIdP0', 1524000, 762000).replace('<a:xfrm>', '<a:xfrm rot="5400000">'), { 'word/media/photo.jpeg': jpg })
  await v.ready('docx')
  const doc = await sides(v, '.de-pages img')
  expect(doc).toMatchObject({ top: 'red', bottom: 'blue' })
  expect(doc.h / doc.w).toBeCloseTo(2, 1)

  const z = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
  z['ppt/media/photo.jpeg'] = jpg as Uint8Array<ArrayBuffer>
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', '<Relationship Id="rIdTurned" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/photo.jpeg"/></Relationships>'))
  z['[Content_Types].xml'] = strToU8(strFromU8(z['[Content_Types].xml']).replace('</Types>', '<Default Extension="jpeg" ContentType="image/jpeg"/></Types>'))
  const slide = 'ppt/slides/slide1.xml'
  z[slide] = strToU8(strFromU8(z[slide]).replace(/<p:spTree>[\s\S]*<\/p:spTree>/, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:pic><p:nvPicPr><p:cNvPr id="2" name="p"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdTurned"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm rot="5400000"><a:off x="1905000" y="1905000"/><a:ext cx="1524000" cy="762000"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr></p:pic></p:spTree>`))
  const deck = Buffer.from(zipSync(z as Record<string, Uint8Array<ArrayBuffer>>))
  const s = await viewer({ src: 'gen/turned.pptx' }, { setup: (s) => s.page.route('**/gen/turned.pptx', (r) => r.fulfill({ body: deck })) })
  await s.ready('pptx')
  const seen = await sides(s, '.de-slide-frame .de-slide-inner img')
  expect(seen).toMatchObject({ top: 'red', bottom: 'blue' })
  expect(seen.h / seen.w).toBeCloseTo(2, 1)
  expect(v.errors).toEqual([])
  expect(s.errors).toEqual([])
})

test('a photo put on a slide is stored turned; a type that cannot be taken is named', async () => {
  const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
  await v.ready('pptx')
  await v.edit()
  const n = await v.page.locator('.de-slide-inner img').count()
  await v.chooseFile(() => v.pick('Insert', 'Image…'), { name: 'a.tiff', mimeType: 'image/tiff', buffer: Buffer.from('MM\0*\0\0\0\x08\0\0') })
  expect(await v.toast()).toContain('cannot be inserted (TIFF)')
  await v.chooseFile(() => v.pick('Insert', 'Image…'), { name: 'photo.jpg', mimeType: 'image/jpeg', buffer: await photo(v) })
  await v.page.waitForFunction((n) => document.querySelectorAll('.de-slide-inner img').length > n, n)
  const zip = await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart])))
  const slide = await zip.text('ppt/slides/slide1.xml')
  expect(slide).toContain(`<a:ext cx="${40 * 9525}" cy="${80 * 9525}"/>`)
  expect(v.errors).toEqual([])
})

test('a linked picture is a frame with its description and address, and nothing asks its server (#440)', async () => {
  const link = 'https://pictures.invalid/sales.png'
  const body = inline('rIdL', 1905000, 952500).replace('r:embed="rIdL"', 'r:link="rIdL"').replace('name="p"/>', 'name="p" descr="Sales chart"/>')
  const blob = await bareDocx(body, { rels: `<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${link}" TargetMode="External"/>` })
  const asked: string[] = []
  const v = await viewer({ src: dataUrl(DOCX, new Uint8Array(await blob.arrayBuffer())), name: 'case.docx' }, { setup: async (v) => v.page.on('request', (r) => asked.push(r.url())) })
  await v.ready('docx')
  const frame = v.page.locator('.de-pages [role="img"][aria-label^="Sales chart"]')
  await frame.waitFor()
  expect(await frame.innerText()).toContain(link)
  const box = (await frame.boundingBox())!
  expect(box.width / box.height).toBeCloseTo(2, 1)
  expect(asked.filter((u) => u.includes('pictures.invalid'))).toEqual([])
  // (what the frame says is no text of the document: Find does not count it)
  await v.page.locator('.de-page').first().click()
  await v.page.keyboard.press('ControlOrMeta+f')
  await v.page.locator('.de-find input').first().fill('Sales chart')
  await v.page.waitForTimeout(400)
  expect(await v.page.locator('.de-find-count').textContent()).toMatch(/^0|^No/)
  expect(v.errors).toEqual([])
})

test('the downloaded web page draws a photo as the page does: of a document by its stored pixels', async () => {
  const setup = await viewer({ src: 'samples/sample.docx' })
  await setup.ready('docx')
  const bytes = await photo(setup)
  const blob = await bareDocx(inline('rIdP0', 1016000, 508000), { files: { 'word/media/p.jpeg': bytes }, rels: '<Relationship Id="rIdP0" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.jpeg"/>', types: '<Default Extension="jpeg" ContentType="image/jpeg"/>' })
  const v = await viewer({ src: dataUrl(DOCX, new Uint8Array(await blob.arrayBuffer())), name: 'case.docx' })
  await v.ready('docx')
  const html = (await v.downloadAs('Web page')).text
  await v.page.setContent(html)
  // (stored: red left, blue right. Turned by its tag it would be red above blue)
  expect(await sides(v, 'img[src^="data:image/jpeg"]')).toMatchObject({ left: 'red', right: 'blue' })
})

test('a photo worked over in a canvas, as a faded background is, keeps the pixels the page and the PDF show', async () => {
  const scratch = await open(para('x'))
  await scratch.ready('docx')
  const jpg = await photo(scratch)
  const z = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
  z['ppt/media/photo.jpeg'] = jpg as Uint8Array<ArrayBuffer>
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', '<Relationship Id="rIdBg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/photo.jpeg"/></Relationships>'))
  z['[Content_Types].xml'] = strToU8(strFromU8(z['[Content_Types].xml']).replace('</Types>', '<Default Extension="jpeg" ContentType="image/jpeg"/></Types>'))
  const slide = 'ppt/slides/slide1.xml'
  const bg = '<p:bg><p:bgPr><a:blipFill><a:blip r:embed="rIdBg"><a:alphaModFix amt="90000"/></a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>'
  z[slide] = strToU8(strFromU8(z[slide]).replace(/<p:bg>[\s\S]*?<\/p:bg>/, '').replace(/<p:cSld([^>]*)>/, `<p:cSld$1>${bg}`).replace(/<p:spTree>[\s\S]*<\/p:spTree>/, '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree>'))
  const deck = Buffer.from(zipSync(z as Record<string, Uint8Array<ArrayBuffer>>))
  const v = await viewer({ src: 'gen/faded.pptx' }, { setup: (v) => v.page.route('**/gen/faded.pptx', (r) => r.fulfill({ body: deck })) })
  await v.ready('pptx')
  // (the painted picture: red left and blue right as stored, not red above blue as the tag would have it)
  await v.page.locator('.de-slide-frame .de-slide-inner').first().waitFor()
  await v.page.waitForFunction(() => !document.querySelector('.de-slide-frame [data-de-painting]'))
  expect(await sides(v, '.de-slide-frame .de-slide-inner')).toMatchObject({ left: 'red', right: 'blue' })
  expect(v.errors).toEqual([])
})

test('a turned photo copied into another document is seen there as it was, not squeezed', async () => {
  const scratch = await open(para('x'))
  await scratch.ready('docx')
  const jpg = await photo(scratch)
  // (as Word writes such a photo: stored 2 : 1, turned a quarter by its frame, the tag beside it)
  const turned = inline('rIdP0', 1524000, 762000).replace('<a:xfrm>', '<a:xfrm rot="5400000">')
  // (and one with no turn but its own tag, which is shown as stored)
  for (const [body, seen, tall] of [
    [turned, { top: 'red', bottom: 'blue' }, 2],
    [inline('rIdP0', 1524000, 762000), { left: 'red', right: 'blue' }, 0.5],
  ] as const) {
    const v = await open(body, { 'word/media/photo.jpeg': jpg })
    await v.ready('docx')
    await v.edit()
    await v.page.locator('.de-page-inner img[data-oe-own]').first().click()
    await v.page.evaluate(() => document.addEventListener('copy', (e) => ((window as { copiedHtml?: string }).copiedHtml = e.clipboardData?.getData('text/html')), { once: true }))
    await v.page.keyboard.press('ControlOrMeta+c')
    const html = await v.page.evaluate(() => (window as { copiedHtml?: string }).copiedHtml ?? '')
    const other = await open(para('x'))
    await other.ready('docx')
    await other.edit()
    await other.page.locator('.de-page-inner [data-pa="0"]').first().click()
    await other.page.evaluate((html) => {
      const data = new DataTransfer()
      data.setData('text/html', html)
      document.activeElement!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: data, bubbles: true, cancelable: true }))
    }, html)
    const got = await sides(other, '.de-page-inner img')
    expect(got).toMatchObject(seen)
    expect(got.h / got.w).toBeCloseTo(tall, 1)
    const { bytes } = await other.save()
    const zip = await ZipArchive.open(new BlobSource(new Blob([bytes as BlobPart])))
    const size = /<wp:extent cx="(\d+)" cy="(\d+)"/.exec(await zip.text('word/document.xml'))!
    expect(Number(size[2]) / Number(size[1])).toBeCloseTo(tall, 1)
    expect([v.errors, other.errors]).toEqual([[], []])
  }
})

test('in an OpenDocument file the tag turns a photo, as its upright frame expects', async () => {
  const scratch = await open(para('x'))
  await scratch.ready('docx')
  const odt = await odtFile({
    body: '<text:p><draw:frame draw:name="p" text:anchor-type="as-char" svg:width="40pt" svg:height="80pt"><draw:image xlink:href="Pictures/photo.jpg" xlink:type="simple"/></draw:frame></text:p>',
    files: { 'Pictures/photo.jpg': await photo(scratch) },
  })
  const bytes = Buffer.from(await odt.arrayBuffer())
  const v = await viewer({ src: 'gen/photo.odt' }, { setup: (v) => v.page.route('**/gen/photo.odt', (r) => r.fulfill({ body: bytes, contentType: ODT })) })
  await v.ready('docx')
  const got = await sides(v, '.de-pages img')
  expect(got).toMatchObject({ top: 'red', bottom: 'blue' })
  expect(got.h / got.w).toBeCloseTo(2, 1)
  expect(v.errors).toEqual([])
})
