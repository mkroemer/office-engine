/** In a room, what is typed while a comment of somebody else is being set stands where it was typed (#512) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 23_000 + Math.floor(Math.random() * 900)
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

/** the worker of the page takes a quarter of a second to get to a comment, as it does while it is busy */
function slowComments() {
  const post = Worker.prototype.postMessage
  Worker.prototype.postMessage = function (this: Worker, m: { method?: string }, ...rest: never[]) {
    if (m?.method === 'comments.set') setTimeout(() => post.call(this, m, ...rest), 250)
    else post.call(this, m, ...rest)
  } as typeof post
}

/** `away(true)`: the page loses its connection to the room, until `away(false)` */
function lines() {
  const Socket = WebSocket
  const open = new Set<WebSocket>()
  let gone = false
  ;(window as unknown as { away: (x: boolean) => void }).away = (x) => {
    gone = x
    if (x) for (const s of open) s.close()
  }
  window.WebSocket = class extends Socket {
    constructor(url: string | URL, protocols?: string | string[]) {
      const room = String(url).endsWith('/collab')
      super(gone && room ? 'ws://localhost:9/' : url, protocols)
      if (room) open.add(this)
    }
  }
}
const away = (v: Viewer, x: boolean) => v.page.evaluate((x) => (window as unknown as { away: (x: boolean) => void }).away(x), x)

const shown = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-pages [data-pa]')].map((e) => e.textContent!.replace(/\u200b|\ufeff/g, '')))

test('a word typed while a comment and a letter of somebody else come in stays one word', async () => {
  const id = `b${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await bareDocx(para('abcdef') + para('second')), headers: { 'X-File-Name': 'a.docx' } })
  const join = async (user: string) => {
    const v = await viewer(
      { src: `${HTTP}/rooms/${id}/file?base=0`, name: 'a.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true, comments: true },
      { setup: (v) => v.page.addInitScript(user === 'Ann' ? slowComments : lines) },
    )
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  const [ann, bob] = [await join('Ann'), await join('Bob')]
  await ann.selectText('abc', 'end')
  // Bob comments and types without a connection: both reach Ann at once
  await away(bob, true)
  await bob.page.locator('.de-collab-offline').waitFor()
  await bob.selectText('second')
  await bob.page.keyboard.press('ControlOrMeta+Alt+KeyM')
  await bob.page.keyboard.type('a note')
  await bob.page.keyboard.press('Enter')
  await bob.waitEvent('comment')
  await bob.selectText('abc', 'start')
  await bob.page.keyboard.type('Z')
  await away(bob, false)
  // Ann types all the while
  let word = ''
  for (let more = 8; more > 0; ) {
    const ch = String(word.length % 10)
    await ann.page.keyboard.type(ch)
    word += ch
    await ann.page.waitForTimeout(40)
    if ((await shown(ann))[0].startsWith('Z')) more--
    expect(word.length).toBeLessThan(400)
  }
  const want = [`Zabc${word}def`, 'second']
  for (const v of [ann, bob]) {
    await v.page.waitForFunction((w) => JSON.stringify([...document.querySelectorAll('.de-pages [data-pa]')].map((e) => e.textContent!.replace(/\u200b|\ufeff/g, ''))) === w, JSON.stringify(want), { timeout: 8000 }).catch(() => {})
    expect(await shown(v)).toEqual(want)
    expect((await docxParas((await v.save()).bytes)).map(paraText)).toEqual(want)
    expect(v.errors.filter((e) => !/WebSocket/.test(e))).toEqual([])
  }
})
