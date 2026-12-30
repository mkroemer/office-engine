/**
 * Pictures in a room: what one copy does with a photo and a linked frame, the other ends with too, and after Undo on both.
 */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para } from '../test/docx-builder'
import { exifSegment, tiff } from '../test/picture-bytes'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 22_000 + Math.floor(Math.random() * 1000)
const HTTP = `http://localhost:${PORT}`
let server: ReturnType<typeof Bun.spawn> | null = null
beforeAll(async () => {
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  for (let i = 0; i < 100; i++) {
    try {
      if ((await fetch(HTTP)).ok) return
    } catch {
      // not listening yet
    }
    await Bun.sleep(100)
  }
  throw new Error('no collaboration server')
})
afterAll(() => server?.kill())

const IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const linkedRel = `<Relationship Id="rIdL" Type="${IMAGE}" Target="https://pictures.invalid/sales.png" TargetMode="External"/>`

/** Ann and Bob in a room with `file` */
async function pair(name: string, file: Uint8Array) {
  const id = `p${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: file as Uint8Array<ArrayBuffer>, headers: { 'X-File-Name': name } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name, collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true })
    await v.ready(name.endsWith('pptx') ? 'pptx' : 'docx')
    return v
  }
  return [await join('Ann'), await join('Bob')] as const
}

/** 80 × 40 stored pixels with a tag that turns them a quarter */
async function photo(v: Viewer, color: string) {
  const plain = Buffer.from(
    await v.page.evaluate((color) => {
      const c = document.createElement('canvas')
      c.width = 80
      c.height = 40
      const g = c.getContext('2d')!
      g.fillStyle = color
      g.fillRect(0, 0, 80, 40)
      return c.toDataURL('image/jpeg').split(',')[1]
    }, color),
    'base64',
  )
  return { name: 'photo.jpg', mimeType: 'image/jpeg', buffer: Buffer.concat([plain.subarray(0, 2), exifSegment(tiff({ orientation: 6 })), plain.subarray(2)]) }
}

/** what a copy saves: its XML parts and relationships, and its pictures */
async function saved(v: Viewer, parts: RegExp) {
  const zip = await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart])))
  const out: Record<string, string> = {}
  for (const { name } of zip.list())
    if (parts.test(name)) out[name] = await zip.text(name)
    else if (name.includes('/media/')) out[name] = String((await zip.bytes(name)).length)
  return out
}

/** waits until both copies save the same, and `ready` says what is in it */
async function same(a: Viewer, b: Viewer, parts: RegExp, ready: (all: string) => boolean = () => true) {
  let x: Record<string, string> = {}
  let y: Record<string, string> = {}
  for (let i = 0; i < 20; i++) {
    await a.page.waitForTimeout(500)
    ;[x, y] = [await saved(a, parts), await saved(b, parts)]
    if (JSON.stringify(x) === JSON.stringify(y) && ready(Object.values(x).join(''))) break
  }
  expect(y).toEqual(x)
  expect(ready(Object.values(x).join(''))).toBe(true)
  return Object.values(x).join('')
}

async function undo(v: Viewer, times: number) {
  for (let i = 0; i < times; i++) {
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(250)
  }
}

async function drag(v: Viewer, box: { x: number; y: number; width: number; height: number }, dx: number, dy: number) {
  await v.page.mouse.move(box.x + box.width / 2, box.y + box.height / 2)
  await v.page.mouse.down()
  await v.page.mouse.move(box.x + box.width / 2 + dx, box.y + box.height / 2 + dy, { steps: 5 })
  await v.page.mouse.up()
}

test('slides: a photo put in by one is turned and resized by the other, a linked frame moved and deleted, then undone', async () => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', `${linkedRel}</Relationships>`))
  const slide = 'ppt/slides/slide1.xml'
  const frame = `<p:pic><p:nvPicPr><p:cNvPr id="2" name="p" descr="Sales chart"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:link="rIdL"/></p:blipFill><p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr></p:pic>`
  z[slide] = strToU8(strFromU8(z[slide]).replace(/<p:spTree>[\s\S]*<\/p:spTree>/, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${frame}</p:spTree>`))
  const [ann, bob] = await pair('shared.pptx', zipSync(z))
  const parts = /slide1\.xml(\.rels)?$/
  const main = (v: Viewer) => v.page.locator('.de-slide-frame[data-slide="1"]')

  await ann.chooseFile(() => ann.pick('Insert', 'Image…'), await photo(ann, '#d00'))
  await same(ann, bob, parts, (s) => s.includes('<p:blip') || s.includes('r:embed'))

  // Bob turns and resizes Ann's photo
  await main(bob).locator('img').click()
  await main(bob).locator('img').click({ button: 'right' })
  await bob.page.getByRole('menuitem', { name: 'Rotate 90° clockwise' }).click()
  await same(ann, bob, parts, (s) => s.includes('rot="5400000"'))
  const was = await same(ann, bob, parts)
  await drag(bob, (await bob.page.locator('.de-h-se').boundingBox())!, 40, 40)
  await same(ann, bob, parts, (s) => s !== was)

  // Ann moves the linked frame, Bob deletes it
  const at = () => main(ann).getByText('Sales chart').boundingBox()
  await drag(ann, (await at())!, 30, 60)
  await same(ann, bob, parts, (s) => !s.includes('<a:off x="457200" y="457200"/>') && s.includes('r:link="rIdL"'))
  await main(bob).getByText('Sales chart').click()
  await bob.page.keyboard.press('Delete')
  await same(ann, bob, parts, (s) => !s.includes('r:link="rIdL"'))

  await undo(ann, 3)
  await undo(bob, 4)
  const end = await same(ann, bob, parts)
  // (Bob's delete is undone: the frame is back, with its link)
  expect(end).toContain('<a:blip r:link="rIdL"/>')
  expect(ann.errors).toEqual([])
  expect(bob.errors).toEqual([])
})

test('a document: a photo put in by one is resized and replaced by the other, a linked frame moved and deleted, then undone', async () => {
  const linked = `<w:p><w:r><w:t>ab</w:t></w:r><w:r><w:drawing><wp:inline><wp:extent cx="1905000" cy="952500"/><wp:docPr id="7" name="l" descr="Sales chart"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="l"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:link="rIdL"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="1905000" cy="952500"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
  const blob = await bareDocx(para('first') + linked + para('last'), { rels: linkedRel })
  const [ann, bob] = await pair('shared.docx', new Uint8Array(await blob.arrayBuffer()))
  const parts = /word\/(document\.xml|_rels\/document\.xml\.rels)$/
  const images = (s: string) => (s.match(/<a:blip r:embed=/g) ?? []).length

  await ann.page.getByText('first').click()
  await ann.page.keyboard.press('End')
  await ann.chooseFile(() => ann.btn('Insert image').click(), await photo(ann, '#d00'))
  const put = await same(ann, bob, parts, (s) => images(s) === 1)

  // Bob resizes it, then puts another in its place
  await bob.page.locator('.de-pages img').click()
  await drag(bob, (await bob.page.locator('.de-img-se').boundingBox())!, 60, 60)
  const sized = await same(ann, bob, parts, (s) => s !== put)
  await bob.page.locator('.de-pages img').click()
  await bob.chooseFile(() => bob.btn('Replace image').click(), await photo(bob, '#00d'))
  await same(ann, bob, parts, (s) => s !== sized && images(s) === 1)

  // Ann moves the linked frame to the end, Bob deletes it there
  const frame = (v: Viewer) => v.page.locator('.de-pages [role="img"][aria-label^="Sales chart"]')
  // (the clipboard of a document carries no drawn object: the frame is moved with its line, by a line break before it)
  await ann.page.getByText('ab', { exact: true }).click()
  await ann.page.keyboard.press('Home')
  await ann.page.keyboard.press('ArrowRight')
  await ann.page.keyboard.press('Enter')
  await same(ann, bob, parts, (s) => s.indexOf('</w:p>', s.indexOf('>a<')) < s.indexOf('r:link='))
  // (selected as a drag across it selects it: a click puts the caret among the words the frame shows)
  await frame(bob).evaluate((el) => {
    const at = [...el.parentNode!.childNodes].indexOf(el as ChildNode)
    ;(el.closest('[contenteditable="true"]') as HTMLElement).focus()
    getSelection()!.setBaseAndExtent(el.parentNode!, at, el.parentNode!, at + 1)
  })
  await bob.page.waitForTimeout(200)
  await bob.page.keyboard.press('Delete')
  await same(ann, bob, parts, (s) => !s.includes('r:link='))

  await undo(ann, 4)
  await undo(bob, 4)
  const end = await same(ann, bob, parts)
  // (Bob's delete is undone: the frame is back, with its link)
  expect(end).toContain('<a:blip r:link="rIdL"/>')
  expect(ann.errors).toEqual([])
  expect(bob.errors).toEqual([])
})
