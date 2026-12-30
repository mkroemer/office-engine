/** In a room, two formats given to one text or one paragraph at the same moment both stay (#431) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, runsOf, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 19_000 + Math.floor(Math.random() * 1000)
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

/** what the page sends to the room is under way for 150 ms: what the two do in that time is at the same moment */
function far() {
  const send = WebSocket.prototype.send
  WebSocket.prototype.send = function (this: WebSocket, ...a: [string]) {
    setTimeout(() => this.readyState === WebSocket.OPEN && send.apply(this, a), 150)
  }
}

async function pair(...texts: string[]) {
  const id = `f${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await bareDocx(texts.map((t) => para(t)).join('')), headers: { 'X-File-Name': 'a.docx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'a.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true }, { setup: (v) => v.page.addInitScript(far) })
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  return [await join('Ann'), await join('Bob')] as const
}
/** the first span with this text, as it is drawn: whether it is bold and larger than the text, its style, and how its paragraph is aligned */
const drawn = (v: Viewer, text: string) =>
  v.page.evaluate((text) => {
    const e = [...document.querySelectorAll('.de-pages [data-pa] *')].find((e) => !e.children.length && e.textContent === text)
    const s = e && getComputedStyle(e)
    return s ? `${Number(s.fontWeight) >= 600 ? 'bold' : 'regular'} ${parseFloat(s.fontSize) > 17 ? 'large ' : ''}${s.fontStyle} ${getComputedStyle(e.closest('[data-pa]')!).textAlign}` : 'none'
  }, text)
async function until(v: Viewer, text: string, want: string) {
  for (let i = 0; i < 80 && (await drawn(v, text)) !== want; i++) await v.page.waitForTimeout(100)
  expect(await drawn(v, text)).toBe(want)
}

test('bold by one and italic by the other on the same word, and one paragraph a heading and centred', async () => {
  const [ann, bob] = await pair('The quick brown fox', 'a title')
  for (const v of [ann, bob]) await v.selectText('quick')
  await Promise.all([ann.page.keyboard.press('ControlOrMeta+b'), bob.page.keyboard.press('ControlOrMeta+i')])
  for (const v of [ann, bob]) await until(v, 'quick', 'bold italic left')

  for (const v of [ann, bob]) await v.selectText('a title')
  await Promise.all([ann.page.keyboard.press('ControlOrMeta+Alt+Digit1'), bob.btn('Center').click()])
  for (const v of [ann, bob]) {
    await until(v, 'a title', 'regular large normal center')
    const [text, title] = await docxParas((await v.save()).bytes)
    expect(runsOf(text).find((r) => r.text === 'quick')?.s).toMatchObject({ b: true, i: true })
    expect([title.sid, title.ps.align]).toEqual(['Heading1', 'center'])
    expect(v.errors).toEqual([])
  }
})
