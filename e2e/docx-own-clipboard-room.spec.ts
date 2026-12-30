/** in a room, what one cuts and pastes or drags is the same in every copy, and Undo takes it back in every copy */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { bareDocx, para, wordPart } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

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

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const note = () =>
  bareDocx(
    '<w:p><w:r><w:t>Sales grew</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>' + para('Second') + para('Third'),
    {
      files: { 'word/footnotes.xml': wordPart('footnotes', '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>See the report.</w:t></w:r></w:p></w:footnote>') },
      rels: `<Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/>`,
      types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
    },
  )

/** Ann and Bob in a room with the document */
async function pair() {
  const id = `c${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: Buffer.from(await (await note()).arrayBuffer()), headers: { 'X-File-Name': 'n.docx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'n.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.page.waitForTimeout(500)
    await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    return v
  }
  return [await join('Ann'), await join('Bob')] as const
}

const xml = async (v: Viewer) => {
  const zip = await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart])))
  return (await zip.text('word/document.xml')).replace(/^.*<w:body>|<w:sectPr[^]*$/g, '')
}
const texts = (x: string) => (x.match(/<w:p[ >][^]*?<\/w:p>|<w:p\/>/g) ?? []).map((p) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join(''))
const notes = (x: string) => x.match(/<w:footnoteReference /g)?.length ?? 0
const press = async (v: Viewer, key: string) => {
  await v.page.keyboard.press(key)
  await v.page.waitForTimeout(700)
}
/** the first paragraph, mark and all, as a triple click and Shift+Down select it */
const wholeFirst = async (v: Viewer) => {
  await v.page.locator('.de-page-inner [data-pa="0"]').click()
  await v.page.evaluate(() => {
    const all = document.querySelectorAll('.de-page-inner [data-pa]')
    getSelection()!.setBaseAndExtent(all[0]!, 0, all[1]!, 0)
  })
  await v.page.waitForTimeout(300)
}
const both = async (ann: Viewer, bob: Viewer) => {
  await ann.page.waitForTimeout(900)
  const a = await xml(ann)
  expect(await xml(bob)).toBe(a)
  return a
}

test('a paragraph with a footnote cut and pasted is the same for both, and Undo gives it back to both', async () => {
  const [ann, bob] = await pair()
  await wholeFirst(ann)
  await press(ann, 'ControlOrMeta+x')
  await ann.page.getByText('Third').click()
  await press(ann, 'End')
  await ann.page.evaluate(() => {
    const t = [...document.querySelectorAll('.de-page-inner [data-pa]')].find((e) => e.textContent === 'Third')!
    getSelection()!.collapse(t.querySelector('span')?.firstChild ?? t.firstChild, 5)
  })
  await press(ann, 'Enter')
  await press(ann, 'ControlOrMeta+v')
  let x = await both(ann, bob)
  expect(notes(x)).toBe(1)
  expect(texts(x)).toEqual(['Second', 'Third', 'Sales grew', ''])
  for (let i = 0; i < 3; i++) await press(ann, 'ControlOrMeta+z')
  x = await both(ann, bob)
  expect(texts(x)).toEqual(['Sales grew', 'Second', 'Third'])
  expect(notes(x)).toBe(1)
  expect(ann.errors).toEqual([])
  expect(bob.errors).toEqual([])
})

test('a paragraph dragged is moved for both, and Undo puts it back for both', async () => {
  const [ann, bob] = await pair()
  await wholeFirst(ann)
  const at = async (text: string) => (await ann.page.getByText(text).boundingBox())!
  const from = await at('Sales grew')
  const to = await at('Third')
  await ann.page.mouse.move(from.x + 20, from.y + from.height / 2)
  await ann.page.mouse.down()
  // (Chromium on a Mac takes a move at once for a new selection, not a drag)
  await ann.page.waitForTimeout(300)
  await ann.page.mouse.move(from.x + 28, from.y + from.height / 2, { steps: 3 })
  await ann.page.mouse.move(to.x + to.width + 4, to.y + to.height / 2, { steps: 8 })
  await ann.page.mouse.up()
  let x = await both(ann, bob)
  expect(texts(x)).toEqual(['Second', 'ThirdSales grew', ''])
  expect(notes(x)).toBe(1)
  await press(ann, 'ControlOrMeta+z')
  x = await both(ann, bob)
  expect(texts(x)).toEqual(['Sales grew', 'Second', 'Third'])
  expect(notes(x)).toBe(1)
  expect(bob.errors).toEqual([])
})

test('one drags while the other cuts and pastes: both copies end alike, with the note once or twice and no text lost', async () => {
  const [ann, bob] = await pair()
  await ann.page.getByText('Sales grew').click({ clickCount: 3 })
  const at = async (text: string) => (await ann.page.getByText(text).boundingBox())!
  const from = await at('Sales grew')
  const to = await at('Third')
  await wholeFirst(bob)
  const dragging = async () => {
    await ann.page.mouse.move(from.x + 20, from.y + from.height / 2)
    await ann.page.mouse.down()
    await ann.page.waitForTimeout(300)
    await ann.page.mouse.move(from.x + 28, from.y + from.height / 2, { steps: 3 })
    await ann.page.mouse.move(to.x + to.width + 4, to.y + to.height / 2, { steps: 8 })
    await ann.page.mouse.up()
  }
  const cutting = async () => {
    await bob.page.keyboard.press('ControlOrMeta+x')
    await bob.page.getByText('Second').click()
    await bob.page.keyboard.press('ControlOrMeta+v')
  }
  await Promise.all([dragging(), cutting()])
  await ann.page.waitForTimeout(1500)
  const x = await both(ann, bob)
  expect(texts(x).join('')).toContain('Sales grew')
  expect(notes(x)).toBeGreaterThan(0)
  expect(notes(x)).toBeLessThan(3)
  expect([...ann.errors, ...bob.errors]).toEqual([])
})
