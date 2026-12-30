/**
 * A room's changes that it does not have yet are kept on the device (#434): a reload, or a page closed and opened
 * again, brings them into the room.
 */
import { afterAll, beforeAll, describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import type { Page } from 'playwright-core'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 19_000 + Math.floor(Math.random() * 1000)
const HTTP = `http://localhost:${PORT}`
let server: ReturnType<typeof Bun.spawn> | null = null

beforeAll(async () => {
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT), SNAPSHOT_EVERY: '2' }, stdout: 'ignore', stderr: 'inherit' })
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

async function room(sample: string) {
  const id = 'e2e-' + Math.random().toString(36).slice(2, 8)
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: readFileSync(`${SAMPLES}/${sample}`), headers: { 'X-File-Name': sample } })
  return id
}

/** a viewer in the room, and a switch for its connection to the hub */
async function join(id: string, name: string) {
  const net = { down: false, sockets: [] as { close(): Promise<void> }[] }
  const route = (page: Page) => {
    page.on('dialog', (d) => void d.accept())
    return page.routeWebSocket(new RegExp(`:${PORT}/collab`), (ws) => {
      if (net.down) return void ws.close()
      net.sockets.push(ws)
      ws.connectToServer()
    })
  }
  const ext = name.slice(name.lastIndexOf('.'))
  const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: `shared${ext}`, collab: `ws://localhost:${PORT}/collab`, room: id, user: 'Ann', editable: true }, { setup: (v) => route(v.page) })
  await live(v.page)
  const offline = async () => {
    net.down = true
    for (const ws of net.sockets.splice(0)) await ws.close()
    await chip(v.page, /Offline/)
  }
  return { v, net, route, offline }
}

const live = (page: Page) => page.locator('.de-collab-live').waitFor({ timeout: 30_000 })
const chip = (page: Page, says: RegExp) => page.waitForFunction((r) => new RegExp(r).test(document.querySelector('.de-collab')?.textContent ?? ''), says.source, { timeout: 20_000 })
const shows = (page: Page, text: string) => page.waitForFunction((t) => document.body.innerText.includes(t), text, { timeout: 30_000 })
const records = (page: Page) =>
  page.evaluate(
    () =>
      new Promise<number>((resolve) => {
        const r = indexedDB.open('office-engine-unsent')
        r.onsuccess = () => {
          const n = r.result.transaction('heads').objectStore('heads').count()
          n.onsuccess = () => (r.result.close(), resolve(n.result))
        }
      }),
  )
const typeDocx = async (v: Viewer, text: string) => {
  // (a paragraph, not the middle of the page: by the fonts of the machine that is the picture, which takes no typing)
  await v.page.locator('.de-page-inner [data-pa="0"]').click()
  await v.page.keyboard.press('End')
  await v.page.keyboard.type(text)
}

describe('unsent changes over a reload', () => {
  test('typed while offline, the page reloaded: the cell and the row are in the room, once', async () => {
    const id = await room('sample.xlsx')
    const { v, net, offline } = await join(id, 'x.xlsx')
    await offline()
    await chip(v.page, /kept on this device/)
    await v.typeCell('J10', 'kept over a reload')
    await v.waitShown('J10', 'kept over a reload')
    await chip(v.page, /kept on this device/)
    await v.page.reload()
    net.down = false
    await live(v.page)
    await shows(v.page, 'kept over a reload')
    await v.page.waitForFunction(() => /Live|editing/.test(document.querySelector('.de-collab')?.textContent ?? ''))
    const other = await join(id, 'y.xlsx')
    await shows(other.v.page, 'kept over a reload')
    expect(await other.v.shown('J10')).toBe('kept over a reload')
    for (let i = 0; i < 100 && (await records(v.page)); i++) await Bun.sleep(100)
    expect(await records(v.page)).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('the page closed while offline and opened again in the same browser: the typing is there, once', async () => {
    const id = await room('sample.docx')
    const { v, net, route, offline } = await join(id, 'x.docx')
    const url = v.page.url()
    await offline()
    await typeDocx(v, ' KEPTWORDS')
    await shows(v.page, 'KEPTWORDS')
    await chip(v.page, /kept on this device/)
    await v.page.close()
    net.down = false
    const page = await v.ctx.newPage()
    await route(page)
    await page.goto(url)
    await live(page)
    await shows(page, 'KEPTWORDS')
    const other = await join(id, 'y.docx')
    await shows(other.v.page, 'KEPTWORDS')
    for (let i = 0; i < 100 && (await records(page)); i++) await Bun.sleep(100)
    expect(await records(page)).toBe(0)
    expect((await other.v.page.evaluate(() => document.body.innerText)).split('KEPTWORDS').length - 1).toBe(1)
  })

  test('changes that cannot be put back are said, shown to copy, and removed by the person', async () => {
    const id = await room('sample.xlsx')
    const { v, net, offline } = await join(id, 'x.xlsx')
    await offline()
    await v.typeCell('J10', 'cannot go back')
    await v.waitShown('J10', 'cannot go back')
    await chip(v.page, /kept on this device/)
    // (as made by an editor with another revision of the operations)
    await v.page.evaluate(
      () =>
        new Promise<void>((resolve) => {
          const r = indexedDB.open('office-engine-unsent')
          r.onsuccess = () => {
            const t = r.result.transaction('heads', 'readwrite')
            const heads = t.objectStore('heads')
            const all = heads.getAll()
            all.onsuccess = () => all.result.forEach((h) => heads.put({ ...h, ops: h.ops - 1 }))
            t.oncomplete = () => (r.result.close(), resolve())
          }
        }),
    )
    await v.page.reload()
    net.down = false
    await live(v.page)
    const button = v.page.getByTestId('de-collab-unsent')
    await button.click()
    expect(await v.page.locator('.de-collab-unsent-entry textarea').inputValue()).toBe('cannot go back')
    await v.page.getByRole('button', { name: 'Remove' }).click()
    await button.waitFor({ state: 'detached' })
    expect(await records(v.page)).toBe(0)
    expect(v.errors).toEqual([])
  })
})
