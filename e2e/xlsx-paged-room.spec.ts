/** a CSV read by pages in a room: someone who has it whole inserts a row, and it is one there too (#1172) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { decode, encode } from '../src/collab/codec'
import { OPS_REV, type HubMsg } from '../src/collab/protocol'
import { useBrowser, viewer } from './harness'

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
    await Bun.sleep(50)
  }
  throw new Error('collab server did not start')
})
afterAll(() => server?.kill())

/** a peer that speaks the protocol by itself: what somebody with another copy of the sheet asks for */
async function peer(room: string) {
  const ws = new WebSocket(`ws://localhost:${PORT}/collab`)
  const joined = new Promise<number>((done, fail) => {
    ws.onmessage = (e) => {
      const m = decode<HubMsg>(String(e.data))
      if (m.t === 'welcome') done(m.site)
    }
    ws.onerror = () => fail(new Error('no room'))
  })
  await new Promise((done) => (ws.onopen = done))
  ws.send(encode({ t: 'hello', room, user: { name: 'Bob' }, rev: OPS_REV, init: true }))
  const site = await joined
  return (n: number, base: number, op: object) => ws.send(encode({ t: 'ops', id: `bob.${n}`, base, ops: [{ id: `${site}.${n}.b`, sheet: 'xl/worksheets/sheet1.xml', ...op }] }))
}

test('a row somebody inserts in a file read by pages is inserted, and the sheet goes on as any other', async () => {
  const id = 'paged-' + Math.random().toString(36).slice(2, 8)
  // (more cells than are held in memory)
  const wide = ',1'.repeat(1998)
  const ROWS = 8200
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: Array.from({ length: ROWS }, (_, i) => `${i + 1},row${i + 1}${wide}`).join('\n') + '\n', headers: { 'X-File-Name': 'paged.csv' } })
  const v = await viewer({ src: `${HTTP}/rooms/${id}/file?seq=0`, name: 'paged.csv', collab: `ws://localhost:${PORT}/collab`, room: id, user: 'Ann', editable: true })
  const rows = (n: number) => v.page.waitForFunction((n) => document.querySelector('.de-bar .de-status')?.textContent?.startsWith(n) && !document.querySelector('.de-bar .de-status')!.textContent!.includes('loading'), n.toLocaleString('en-US'), { timeout: 60_000 })
  await rows(ROWS)
  await v.page.locator('.de-collab-live').waitFor({ timeout: 30_000 })
  const menu = async (item: RegExp) => {
    const p = await v.cellPoint('B2')
    await v.page.mouse.click(p.x, p.y)
    await v.page.mouse.click(p.x, p.y, { button: 'right' })
    await v.page.locator('.de-ctx').getByText(item).first().click()
  }
  await menu(/Insert row above|Insert 1 row above/)
  expect(await v.toast()).toContain('cannot be inserted')

  const send = await peer(id)
  send(1, 0, { t: 'sheet', op: { op: 'insertRows', at: 1, n: 1 } })
  send(2, 1, { t: 'set', cells: [{ r: 1, c: 1, input: 'new' }] })
  await v.waitShown('B2', 'new')
  await v.waitShown('B3', 'row2')
  await rows(ROWS + 1)
  // rows far down, which were not in memory, are where they belong
  await v.page.locator('.de-fx-ref').click()
  await v.page.keyboard.type(`B${ROWS + 1}`)
  await v.page.keyboard.press('Enter')
  await v.waitShown(`B${ROWS + 1}`, `row${ROWS}`)
  await v.page.locator('.de-fx-ref').click()
  await v.page.keyboard.type('B2')
  await v.page.keyboard.press('Enter')
  await v.waitShown('B2', 'new')
  // and what was refused before is done now
  await menu(/Insert row above|Insert 1 row above/)
  await v.waitShown('B3', 'new')
  await v.page.locator('.de-collab-live').waitFor()
  // (the one refused is told of in the console, too)
  expect(v.errors.filter((e) => !e.includes('cannot be inserted'))).toEqual([])
})
