/** In a room, letters typed while somebody else accepts all changes stay where they are typed (#666) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 21_000 + Math.floor(Math.random() * 1000)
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

const mark = (k: string, n: number) => `<w:${k} w:id="${n}" w:author="Ann" w:date="2025-01-01T00:00:00Z"`
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const BODY = `<w:p>${run('One ')}${mark('ins', 1)}>${run('two three four')}</w:ins>${mark('del', 2)}>${run(' old').replaceAll('w:t', 'w:delText')}</w:del>${run(' five')}</w:p>`

/** what the page sends to the room is under way for 60 ms */
function far() {
  const send = WebSocket.prototype.send
  WebSocket.prototype.send = function (this: WebSocket, ...a: [string]) {
    setTimeout(() => this.readyState === WebSocket.OPEN && send.apply(this, a), 60)
  }
}

const lines = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-pages [data-pa]')].map((e) => e.textContent!.replace(/\u200b|\ufeff/g, '')))

test('all changes are accepted while the other types in the inserted text', async () => {
  const id = `r${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await bareDocx(BODY), headers: { 'X-File-Name': 'a.docx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'a.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true }, { setup: (v) => v.page.addInitScript(far) })
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  const [ann, bob] = [await join('Ann'), await join('Bob')]
  await ann.selectText('One')
  await bob.selectText('two th', 'end')
  let word = ''
  let done = false
  const typing = (async () => {
    for (let more = 5; more; done && more--) {
      const ch = String(word.length % 10)
      await bob.page.keyboard.type(ch)
      word += ch
      await bob.page.waitForTimeout(40)
    }
  })()
  await ann.page.waitForFunction(() => /th012/.test(document.querySelector('.de-pages')!.textContent!))
  await ann.pick('Review changes', 'Accept all changes')
  await bob.page.waitForFunction(() => !/old/.test(document.querySelector('.de-pages')!.textContent!))
  done = true
  await typing
  const want = [`One two th${word}ree four five`]
  for (const v of [ann, bob]) {
    await v.page.waitForFunction((w) => document.querySelector('.de-pages')!.textContent!.replace(/\u200b|\ufeff/g, '').includes(w), want[0], { timeout: 8000 }).catch(() => {})
    expect(await lines(v)).toEqual(want)
    expect((await docxParas((await v.save()).bytes)).map(paraText)).toEqual(want)
    expect(v.errors).toEqual([])
  }
})
