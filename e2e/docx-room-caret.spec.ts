/** In a room, the caret of a person stays at its text when somebody else joins or splits the paragraph (#430) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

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

/** Ann and Bob in a room with a document of these paragraphs */
async function pair(...texts: string[]) {
  const id = `c${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await bareDocx(texts.map((t) => para(t)).join('')), headers: { 'X-File-Name': 'a.docx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'a.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true })
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  return [await join('Ann'), await join('Bob')] as const
}
const lines = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-pages [data-pa]')].map((e) => e.textContent!.replace(/\u200b|\ufeff/g, '')))
const shows = (v: Viewer, want: string[]) =>
  v.page
    .waitForFunction((w) => JSON.stringify([...document.querySelectorAll('.de-pages [data-pa]')].map((e) => e.textContent!.replace(/\u200b|\ufeff/g, ''))) === w, JSON.stringify(want), { timeout: 8000 })
    .catch(async () => expect(await lines(v)).toEqual(want))

async function both(vs: readonly Viewer[], want: string[]) {
  for (const v of vs) {
    await shows(v, want)
    expect((await docxParas((await v.save()).bytes)).map(paraText)).toEqual(want)
    expect(v.errors).toEqual([])
  }
}

test('the paragraph is joined to the one before: what is typed next stands where the caret was', async () => {
  const [ann, bob] = await pair('Alpha one', 'Beta two')
  await bob.selectText('Beta', 'end')
  await ann.selectText('Beta', 'start')
  await ann.page.keyboard.press('Backspace')
  await shows(bob, ['Alpha oneBeta two'])
  await bob.page.keyboard.type('QQQ')
  await both([ann, bob], ['Alpha oneBetaQQQ two'])
})

test('the paragraph is split before the caret, and typing goes on through it', async () => {
  const [ann, bob] = await pair('HelloWorld')
  await bob.selectText('Wor', 'end')
  await ann.selectText('Hello', 'end')
  const typing = bob.page.keyboard.type('0123456789', { delay: 40 })
  await ann.page.waitForFunction(() => /Wor\d\d/.test(document.querySelector('.de-pages')!.textContent!))
  await ann.page.keyboard.press('Enter')
  await typing
  await both([ann, bob], ['Hello', 'Wor0123456789ld'])
})
