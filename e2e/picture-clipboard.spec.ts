/** a picture of the document cut or copied and pasted is that picture: the same part, its SVG with it */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const SVG = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100"><rect width="200" height="100" fill="#c00"/></svg>')
// (HTML in it, as diagram programs write: a canvas drawn from a blob: address is not read back)
const FOREIGN = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100"><foreignObject width="200" height="100"><div xmlns="http://www.w3.org/1999/xhtml">label</div></foreignObject></svg>')

async function insert(v: Viewer, name: string, mimeType: string, buffer: Buffer) {
  const chooser = v.page.waitForEvent('filechooser')
  await v.btn('Insert image').click()
  await (await chooser).setFiles({ name, mimeType, buffer })
}
const images = (v: Viewer) => v.page.locator('.de-page-inner img[data-oe-own]')
const count = (v: Viewer, n: number) => v.page.waitForFunction((n) => document.querySelectorAll('.de-page-inner img[data-oe-own]').length === n, n, { timeout: 10_000 })

/** a PNG large enough to be clicked (the handles of a selected picture cover a tiny one) */
async function bigPng() {
  const v = await viewer({ src: 'samples/sample.docx' })
  const url = await v.page.evaluate(() => {
    const c = document.createElement('canvas')
    c.width = 160
    c.height = 90
    c.getContext('2d')!.fillRect(10, 10, 60, 40)
    return c.toDataURL('image/png')
  })
  return Buffer.from(url.split(',')[1], 'base64')
}

async function saved(v: Viewer) {
  const zip = await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart])))
  const xml = await zip.text('word/document.xml')
  return {
    media: zip.list().map((e) => e.name).filter((n) => n.startsWith('word/media/')).sort(),
    blips: xml.match(/<a:blip [^>]*r:embed="[^"]+"/g)?.length ?? 0,
    svgs: xml.match(/asvg:svgBlip /g)?.length ?? 0,
    ids: [...xml.matchAll(/<wp:docPr id="(\d+)"/g)].map((m) => m[1]),
  }
}

/** the sample document with a picture put in at the start of its second paragraph */
async function withPicture(name: string, type: string, bytes: Buffer, params: Record<string, string | boolean> = {}) {
  const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true, ...params })
  await v.ready('docx')
  await v.edit()
  const had = await saved(v)
  const n = await images(v).count()
  await v.page.locator('.de-page-inner [data-pa="0"]').first().click()
  await v.page.keyboard.press('Home')
  await insert(v, name, type, bytes)
  await count(v, n + 1)
  return { v, had, n: n + 1 }
}

for (const [name, type, bytes, svgs, parts] of [
  ['a.svg', 'image/svg+xml', SVG, 1, 2],
  ['a.png', 'image/png', null, 0, 1],
  ['diagram.svg', 'image/svg+xml', FOREIGN, 1, 2],
] as const) {
  test(`${name}: cut and paste, copy and paste, undo`, async () => {
    const { v, had, n } = await withPicture(name, type, bytes ?? (await bigPng()))
    const at = await saved(v)
    expect([at.media.length, at.blips, at.svgs]).toEqual([had.media.length + parts, had.blips + 1, had.svgs + svgs])
    const mine = () => images(v).first()
    await mine().click()
    await v.page.keyboard.press('ControlOrMeta+x')
    await count(v, n - 1)
    await v.page.keyboard.press('ControlOrMeta+v')
    await count(v, n)
    expect(await saved(v)).toMatchObject({ media: at.media, blips: at.blips, svgs: at.svgs })
    await v.page.keyboard.press('ControlOrMeta+z')
    await count(v, n - 1)
    await v.page.keyboard.press('ControlOrMeta+z')
    await count(v, n)
    expect((await saved(v)).media).toEqual(at.media)

    await mine().click()
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.press('ControlOrMeta+v')
    await count(v, n + 1)
    const two = await saved(v)
    expect([two.media, two.blips, two.svgs]).toEqual([at.media, at.blips + 1, at.svgs + svgs])
    expect(new Set(two.ids).size).toBe(two.ids.length)
    await v.page.keyboard.press('ControlOrMeta+z')
    await count(v, n)
    expect(v.errors).toEqual([])
  })
}

test('a picture of the file: copied and pasted it is the same part, with a drawing id of its own', async () => {
  const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
  await v.ready('docx')
  await v.edit()
  const had = await saved(v)
  const n = await images(v).count()
  expect(n).toBeGreaterThan(0)
  await images(v).first().click()
  await v.page.keyboard.press('ControlOrMeta+c')
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.press('ControlOrMeta+v')
  await count(v, n + 1)
  const two = await saved(v)
  expect(two.media).toEqual(had.media)
  expect(two.blips).toBe(had.blips + 1)
  expect(new Set(two.ids).size).toBe(two.ids.length)
  expect(v.errors).toEqual([])
})

test('cut and pasted by the menu, which reads the clipboard the browser’s other way', async () => {
  const { v, had, n } = await withPicture('a.svg', 'image/svg+xml', SVG)
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  await images(v).first().click()
  await images(v).first().click({ button: 'right', force: true })
  await v.page.locator('.de-dd-opt, [role="menuitem"]').filter({ hasText: /^Cut/ }).first().click()
  await count(v, n - 1)
  await v.page.locator('.de-page-inner [data-pa="0"]').first().click({ button: 'right' })
  await v.page.locator('.de-dd-opt, [role="menuitem"]').filter({ hasText: /^Paste(?! )/ }).first().click()
  await count(v, n)
  expect(await saved(v)).toMatchObject({ blips: had.blips + 1, svgs: had.svgs + 1 })
  expect(v.errors).toEqual([])
})

test('an HTML file keeps the SVG that is put in', async () => {
  const v = await viewer({ editable: true, onSave: true })
  await v.page.evaluate(() => window.__setProps({ src: new Blob(['<p>text here</p>']), name: 'page.html' }))
  await v.ready('docx')
  await v.edit()
  await v.page.locator('.de-page-inner [data-pa="0"]').first().click()
  // (a picture alone does not mark an HTML file edited, on main too)
  await v.page.keyboard.type('X')
  await insert(v, 'a.svg', 'image/svg+xml', SVG)
  await v.page.locator('.de-page-inner img').first().waitFor()
  const text = (await v.save()).bytes.toString('utf8')
  expect(text).toContain('data:image/svg+xml;base64,')
  expect(v.errors).toEqual([])
})

test('in a room: a picture put in there is cut and pasted, and the others have it too', async () => {
  const port = 19_000 + Math.floor(Math.random() * 900)
  const http = `http://localhost:${port}`
  const server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(port) }, stdout: 'ignore', stderr: 'inherit' })
  try {
    for (let i = 0; i < 100 && !(await fetch(http).then((r) => r.ok, () => false)); i++) await Bun.sleep(50)
    const id = `e2e-${Math.random().toString(36).slice(2, 8)}`
    await fetch(`${http}/rooms/${id}/file`, { method: 'PUT', body: readFileSync(`${SAMPLES}/sample.docx`), headers: { 'X-File-Name': 'sample.docx' } })
    const join = async (user: string) => {
      const v = await viewer({ src: `${http}/rooms/${id}/file?base=0`, name: 'shared.docx', collab: `ws://localhost:${port}/collab`, room: id, user, base: 0, editable: true, onSave: true })
      await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
      await v.ready('docx')
      await v.edit()
      return v
    }
    const [a, b] = [await join('Ann'), await join('Bob')]
    const had = await saved(a)
    const n = await images(a).count()
    await a.page.locator('.de-page-inner [data-pa="0"]').first().click()
    await a.page.keyboard.press('Home')
    await insert(a, 'a.svg', 'image/svg+xml', SVG)
    await count(a, n + 1)
    await count(b, n + 1)
    await images(a).first().click()
    await a.page.keyboard.press('ControlOrMeta+x')
    await count(a, n)
    await count(b, n)
    await a.page.keyboard.press('ControlOrMeta+v')
    await count(a, n + 1)
    await count(b, n + 1)
    for (const v of [a, b]) {
      const now = await saved(v)
      expect([now.media.length, now.blips, now.svgs]).toEqual([had.media.length + 2, had.blips + 1, had.svgs + 1])
    }
    await a.page.keyboard.press('ControlOrMeta+z')
    await count(b, n)
    expect([a.errors, b.errors]).toEqual([[], []])
  } finally {
    server.kill()
  }
})

/** what the next copy puts on the clipboard as a web page */
async function copied(v: Viewer) {
  await v.page.evaluate(() => document.addEventListener('copy', (e) => ((window as { copiedHtml?: string }).copiedHtml = e.clipboardData?.getData('text/html')), { once: true }))
  await v.page.keyboard.press('ControlOrMeta+c')
  return v.page.evaluate(() => (window as { copiedHtml?: string }).copiedHtml ?? '')
}
/** a paste of that web page, with picture files beside it where given */
const paste = (v: Viewer, html: string, files: number[][] = []) =>
  v.page.evaluate(
    ([html, files]) => {
      const data = new DataTransfer()
      if (html) data.setData('text/html', html as string)
      for (const bytes of files as number[][]) data.items.add(new File([new Uint8Array(bytes)], 'p.png', { type: 'image/png' }))
      document.activeElement!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: data, bubbles: true, cancelable: true }))
    },
    [html, files] as const,
  )

for (const [name, type] of [
  ['a.svg', 'image/svg+xml'],
  ['a.png', 'image/png'],
] as const) {
  test(`${name}: what is copied holds the picture, so another document takes it`, async () => {
    const { v } = await withPicture(name, type, name === 'a.svg' ? SVG : await bigPng())
    await images(v).first().click()
    const html = await copied(v)
    expect(html).toContain('src="data:image/png;base64,')
    const other = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await other.ready('docx')
    await other.edit()
    const had = await saved(other)
    const n = await images(other).count()
    await other.page.locator('.de-page-inner [data-pa="0"]').first().click()
    await paste(other, html)
    await count(other, n + 1)
    expect((await saved(other)).blips).toBe(had.blips + 1)
    expect([v.errors, other.errors]).toEqual([[], []])
  })
}

test('a picture file pasted with a web page that names a picture of another document is put in', async () => {
  const png = [...(await bigPng())]
  const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
  await v.ready('docx')
  await v.edit()
  const n = await images(v).count()
  await v.page.locator('.de-page-inner [data-pa="0"]').first().click()
  await paste(v, '<img data-oe-own="elsewhere []" alt="">', [png])
  await count(v, n + 1)
  expect(v.errors).toEqual([])
})

test('with Track changes on, a picture cut and pasted arrives as an insertion', async () => {
  const { v, n } = await withPicture('a.png', 'image/png', await bigPng())
  await v.btn('Track changes').click()
  await images(v).first().click()
  await v.page.keyboard.press('ControlOrMeta+x')
  // (struck out where it was, so that rejecting the change gives it back)
  await v.page.locator('.de-page-inner [data-obj][data-tc="del"]').first().waitFor()
  await count(v, n)
  await v.page.keyboard.press('ControlOrMeta+v')
  await count(v, n + 1)
  const zip = await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart])))
  const xml = await zip.text('word/document.xml')
  expect(xml).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*<w:drawing>/s)
  expect(xml).toMatch(/<w:del [^>]*>(?:(?!<\/w:del>).)*<w:drawing>/s)
  await v.pick('Review changes', 'Reject all changes')
  await count(v, n)
  expect(v.errors).toEqual([])
})
