/** In a room, a list nothing uses any more is not in the document: copies that made it and copies that did not are the same (#161) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const PORT = 17_000 + Math.floor(Math.random() * 1000)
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

/** what the page sends to the room is under way for 600 ms: what another does in that time is first */
function far() {
  const send = WebSocket.prototype.send
  WebSocket.prototype.send = function (this: WebSocket, ...a: [string]) {
    setTimeout(() => this.readyState === WebSocket.OPEN && send.apply(this, a), 600)
  }
}

/** Ann, whose edits take a while to the room, and Bob */
async function pair(...texts: string[]) {
  const id = `f${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await bareDocx(texts.map((t) => para(t)).join('')), headers: { 'X-File-Name': 'a.docx' } })
  const join = async (user: string, late: boolean) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'a.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true }, { setup: async (v) => void (late && (await v.page.addInitScript(far))) })
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  return { ann: await join('Ann', true), bob: await join('Bob', false), seq: async () => (await (await fetch(`${HTTP}/rooms/${id}`)).json()) as { seq: number; snapshot: number } }
}

test('a list given to a line that another joins to the one before it: nobody is told that their copy went out of step', async () => {
  const { ann, bob } = await pair('One', 'Two')
  await ann.selectText('Two')
  await bob.selectText('Two', 'start')
  await ann.btn('Numbered list').click()
  await bob.page.keyboard.press('Backspace')
  for (const v of [ann, bob]) await v.page.waitForFunction(() => [...document.querySelectorAll('.de-pages [data-pa]')].map((p) => p.textContent).join('|') === 'OneTwo')
  // (the copies say what they hold once they are quiet for 1.5 s, and the server compares them with the room's history)
  await ann.page.waitForTimeout(5000)
  for (const v of [ann, bob]) {
    expect(await v.page.locator('.de-collab-live').count()).toBe(1)
    expect(v.errors).toEqual([])
  }
})

test('a list switched on and off again: the room has a snapshot once everybody left', async () => {
  const { ann, bob, seq } = await pair('One', 'Two')
  await ann.selectText('One')
  const marks = (n: number) => bob.page.waitForFunction((n) => document.querySelectorAll('.de-pages .de-marker').length === n, n)
  await ann.btn('Bulleted list').click()
  await marks(1)
  await ann.btn('Bulleted list').click()
  await marks(0)
  for (const v of [ann, bob]) await v.page.close()
  for (let i = 0; i < 100 && !(await seq()).snapshot; i++) await Bun.sleep(100)
  const got = await seq()
  expect(got.seq).toBeGreaterThan(1)
  expect(got.snapshot).toBe(got.seq)
})
