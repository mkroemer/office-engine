/** The `collab` prop taken away and given again while the document stays open (#513) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 20_000 + Math.floor(Math.random() * 900)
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

async function pair(name = 'a.docx', body?: Blob) {
  const id = `j${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: body ?? (await bareDocx(para('abc'))), headers: { 'X-File-Name': name } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name, collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true })
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  return { id, ann: await join('Ann'), bob: await join('Bob') }
}
/** gives Ann's viewer each of these rooms in turn (null: none), without waiting for one to be joined; the last one left is left when it returns */
const rooms = async (v: Viewer, list: (string | null)[]) => {
  await v.page.evaluate(
    async ([list, transport]) => {
      for (const room of list) {
        window.__setProps({ collab: room ? { transport, room, base: 0, user: { name: 'Ann' } } : undefined } as never)
        await new Promise((r) => setTimeout(r, 0))
      }
    },
    [list, `ws://localhost:${PORT}/collab`] as const,
  )
  if (list.at(-1) === null) await v.page.locator('.de-collab-status').waitFor({ state: 'detached' })
}
const shows = (v: Viewer, want: string) =>
  v.page
    .waitForFunction((w) => document.querySelector('.de-pages')!.textContent!.replace(/\u200b|\ufeff/g, '').trim() === w, want, { timeout: 8000 })
    .catch(async () => expect((await v.page.locator('.de-pages').innerText()).trim()).toBe(want))

test('edited without the room: joining it again is refused with a message', async () => {
  const { id, ann, bob } = await pair()
  await rooms(ann, [null])
  await ann.selectText('abc', 'start')
  await ann.page.keyboard.type('Q')
  await rooms(ann, [id])
  const chip = ann.page.locator('.de-collab-error')
  await chip.waitFor()
  expect(await chip.getAttribute('title')).toContain('was changed while it was not connected')
  await shows(ann, 'Qabc')
  await shows(bob, 'abc')
})

test('taken away and given again a few times at once: it goes on, and nothing is applied twice', async () => {
  const { id, ann, bob } = await pair()
  await bob.selectText('abc', 'start')
  await bob.page.keyboard.type('Y')
  await shows(ann, 'Yabc')
  await rooms(ann, [null, id, null, id])
  await ann.page.locator('.de-collab-live').waitFor()
  await ann.selectText('Yabc', 'end')
  await ann.page.keyboard.type('Z')
  for (const v of [bob, ann]) await shows(v, 'YabcZ')
  expect([...ann.errors, ...bob.errors]).toEqual([])
})

test('slides and sheets: looked at without the room, and nothing changed: joining again goes on', async () => {
  const sample = (name: string) => Bun.file(`${import.meta.dir}/../playground/public/samples/${name}`)
  const live = async (v: Viewer, id: string) => {
    await rooms(v, [id])
    await v.page.locator('.de-collab-live, .de-collab-error').waitFor()
    expect(await v.page.locator('.de-collab-error').count()).toBe(0)
  }
  const slides = await pair('sample.pptx', sample('sample.pptx'))
  await rooms(slides.ann, [null])
  await slides.ann.page.locator('.de-slide-frame[data-slide="1"] [data-sid]').first().dblclick()
  await slides.ann.page.locator('.de-slide-frame [contenteditable=true]').first().waitFor()
  await slides.ann.page.keyboard.press('Escape')
  await slides.ann.page.keyboard.press('Escape')
  await live(slides.ann, slides.id)

  const sheet = await pair('sample.xlsx', sample('sample.xlsx'))
  await rooms(sheet.ann, [null])
  await sheet.ann.clickCell('B5')
  await sheet.ann.page.keyboard.press('ControlOrMeta+z')
  // (there, and taken back)
  await sheet.ann.page.keyboard.type('Q')
  await sheet.ann.page.keyboard.press('Enter')
  await sheet.ann.page.keyboard.press('ControlOrMeta+z')
  await live(sheet.ann, sheet.id)
  for (const v of [slides.ann, sheet.ann]) expect(v.errors).toEqual([])
})
