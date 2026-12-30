/** an SVG or a WebP put into a document or a slide is saved as Word and PowerPoint hold it (#757) */
import { expect, test } from 'bun:test'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const SVG = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100"><rect width="200" height="100" fill="#c00"/></svg>')

/** a 4×4 WebP made by the browser: solid, or with a transparent half */
const webp = async (v: Viewer, solid: boolean) =>
  Buffer.from(
    await v.page.evaluate((solid) => {
      const c = document.createElement('canvas')
      c.width = c.height = 4
      const g = c.getContext('2d')!
      g.fillStyle = '#00c'
      g.fillRect(0, 0, solid ? 4 : 2, 4)
      return c.toDataURL('image/webp').split(',')[1]
    }, solid),
    'base64',
  )

async function insert(v: Viewer, name: string, mimeType: string, buffer: Buffer) {
  const chooser = v.page.waitForEvent('filechooser')
  await v.btn('Insert image').click()
  await (await chooser).setFiles({ name, mimeType, buffer })
}

async function unzip(bytes: Uint8Array, dir: string) {
  const zip = await ZipArchive.open(new BlobSource(new Blob([bytes as BlobPart])))
  const media = zip.list().map((e) => e.name).filter((n) => n.startsWith(`${dir}/media/`))
  return { zip, media, kinds: media.map((n) => n.split('.').pop()!).sort() }
}
/** width and height of a PNG */
const pngSize = (b: Uint8Array) => [new DataView(b.buffer, b.byteOffset).getUint32(16), new DataView(b.buffer, b.byteOffset).getUint32(20)]

test('in a document: an SVG with its PNG, a WebP as JPEG or PNG', async () => {
  const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
  await v.ready('docx')
  await v.edit()
  const had = (await unzip((await v.save()).bytes, 'word')).media
  await v.page.locator('.de-page-inner [data-pa="0"]').first().click()
  const count = () => v.page.locator('.de-pages img').count()
  let n = await count()
  for (const [name, type, bytes] of [['a.svg', 'image/svg+xml', SVG], ['solid.webp', 'image/webp', await webp(v, true)], ['clear.webp', 'image/webp', await webp(v, false)]] as const) {
    await insert(v, name, type, bytes)
    await v.page.waitForFunction((n) => document.querySelectorAll('.de-pages img').length > n, n)
    n = await count()
  }
  const { zip, media } = await unzip((await v.save()).bytes, 'word')
  const added = media.filter((m) => !had.includes(m))
  expect(added.map((m) => m.split('.').pop()).sort()).toEqual(['jpg', 'png', 'png', 'svg'])
  const xml = await zip.text('word/document.xml')
  expect(xml.match(/asvg:svgBlip /g)).toHaveLength(1)
  const sizes = await Promise.all(added.filter((m) => m.endsWith('.png')).map(async (m) => pngSize(await zip.bytes(m))))
  // the SVG's raster is larger than the picture is, the WebP's is as large
  expect(sizes.sort((a, b) => a[0] - b[0])).toEqual([[4, 4], [1024, 512]])
  expect(v.errors).toEqual([])
})

test('on a slide: an SVG with its PNG', async () => {
  const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
  await v.ready('pptx')
  await v.edit()
  const had = (await unzip((await v.save()).bytes, 'ppt')).media
  const n = await v.page.locator('.de-slide-inner img').count()
  await v.chooseFile(() => v.pick('Insert', 'Image…'), { name: 'a.svg', mimeType: 'image/svg+xml', buffer: SVG })
  await v.page.waitForFunction((n) => document.querySelectorAll('.de-slide-inner img').length > n, n)
  const { zip, media } = await unzip((await v.save()).bytes, 'ppt')
  expect(media.filter((m) => !had.includes(m)).map((m) => m.split('.').pop()).sort()).toEqual(['png', 'svg'])
  expect((await zip.text('ppt/slides/slide1.xml')).match(/asvg:svgBlip /g)).toHaveLength(1)
  expect(v.errors).toEqual([])
})
