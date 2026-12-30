/**
 * What a command waits with is what was meant, and what a search has counted is the sheet as it is: rows and edits that
 * come in between are in neither case left out
 */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { sheetsToXlsx } from '../src/core/convert'
import { testTime, useBrowser, viewer, type Viewer } from './harness'
import { openStalled } from './xlsx-stalled'

useBrowser()

const loadedAll = (v: Viewer) => v.page.waitForFunction(() => !/loading/.test(document.querySelector('.de-bar .de-status')?.textContent ?? ''), null, { timeout: 60_000 })
const head = (v: Viewer, c: string) => v.page.locator('.de-head-c').filter({ hasText: new RegExp(`^${c}$`) }).first()
const count = (v: Viewer, text: string) => v.page.waitForFunction((t) => document.querySelector('.de-find-count')?.textContent === t, text, { timeout: 30_000 })

test('a paste into a whole column that waits for its copy fills all the rows there are when it is made', async () => {
  const ROWS = 50_000
  const body = Buffer.from(Array.from({ length: ROWS }, (_, i) => `${i + 1},v${i + 1}`).join('\n') + '\n')
  const { v, rest, answer } = await openStalled('paste.csv', body, 'xlsx.copy')
  await v.clickCell('B2')
  await v.page.keyboard.press('ControlOrMeta+c')
  await head(v, 'E').click()
  await v.page.keyboard.press('ControlOrMeta+v')
  await rest()
  await loadedAll(v)
  await answer()
  await v.clickCell('E1')
  await v.waitShown('E1', 'v2')
  await v.page.keyboard.press('ControlOrMeta+ArrowDown')
  await v.waitShown(`E${ROWS}`, 'v2')
  expect(v.errors).toEqual([])
  await v.ctx.close()
}, testTime(60_000))

test('with fewer matches than the user was at, after an option, the last ones are held and replaced', async () => {
  const body = Buffer.from(Array.from({ length: 30_000 }, (_, i) => (i < 25_000 ? 'ab' : 'AB')).join('\n') + '\n')
  const v = await viewer({ src: 'gen/case.csv', name: 'case.csv', editable: true }, { wait: false, viewport: { width: 1000, height: 600 }, setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
  await v.page.locator('.de-head-c').first().waitFor()
  await loadedAll(v)
  await v.page.keyboard.press('ControlOrMeta+f')
  const field = v.page.locator('.de-find input').first()
  await field.fill('AB')
  await count(v, '1 / 30000')
  await field.press('Shift+Enter')
  await count(v, '30000 / 30000')
  await v.page.getByLabel('Match case').check()
  await count(v, '5000 / 5000')
  await v.page.locator('.de-find').getByTitle('Replace', { exact: true }).click()
  await v.page.getByLabel('Replace with').fill('cd')
  await v.page.locator('.de-find button.de-btn', { hasText: /^All$/ }).click()
  await count(v, '0 / 0')
  await v.waitShown('A30000', 'cd')
  expect(v.errors).toEqual([])
  await v.ctx.close()
}, testTime(60_000))

const PORT = 19_100 + Math.floor(Math.random() * 800)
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

/** Find searches one block a slice, and every slice but the first waits, while `__find.hold` is set, to be sent */
const holding = (v: Viewer) =>
  v.page.addInitScript(() => {
    const find = { hold: true, sent: 0, held: [] as (() => void)[] }
    ;(window as any).__find = find
    const post = Worker.prototype.postMessage
    Worker.prototype.postMessage = function (this: Worker, m: any, ...rest: any[]) {
      if (m?.method === 'xlsx.findPart') m.args[3].ms = 0
      if (m?.method === 'xlsx.findPart' && find.hold && find.sent++) return void find.held.push(() => (post as any).call(this, m, ...rest))
      return (post as any).call(this, m, ...rest)
    } as typeof post
  })

test('rows another person inserts while a search is under way are neither counted twice nor missed, nor is a later edit', async () => {
  const ROWS = 20_000
  const id = 'find-' + Math.random().toString(36).slice(2, 8)
  const file = await (await sheetsToXlsx([{ name: 'One', rows: Array.from({ length: ROWS }, (_, i) => [`hit ${i + 1}`]) }])).arrayBuffer()
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: file, headers: { 'X-File-Name': 'find.xlsx' } })
  const join = async (user: string, setup?: (v: Viewer) => Promise<unknown>) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'find.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user, base: 0, editable: true }, { wait: false, viewport: { width: 1000, height: 600 }, setup })
    await v.page.locator('.de-collab-live').waitFor({ timeout: 40_000 })
    await loadedAll(v)
    return v
  }
  const a = await join('Ann', holding)
  const b = await join('Bob')
  await a.page.keyboard.press('ControlOrMeta+f')
  await a.page.locator('.de-find input').first().fill('hit')
  // (the first slice is counted, and there are rows left)
  await a.page.waitForFunction(() => (window as any).__find.held.length === 1, null, { timeout: 30_000 })
  expect(await a.page.locator('.de-find-count').innerText()).toMatch(/\+$/)
  await head(b, 'A').waitFor()
  await b.page.locator('.de-head-r').filter({ hasText: /^2$/ }).first().click()
  for (let r = 0; r < 9; r++) await b.page.keyboard.press('Shift+ArrowDown')
  await b.page.locator('.de-head-r').filter({ hasText: /^3$/ }).first().click({ button: 'right' })
  await b.page.locator('.de-ctx').getByText('Insert 10 rows above', { exact: true }).click()
  await a.page.waitForFunction(() => [...document.querySelectorAll('.de-head-r')].some((h) => h.textContent === '2') && ![...document.querySelectorAll('.de-cell')].some((c) => c.textContent === 'hit 3' && (c as HTMLElement).getAttribute('aria-rowindex') === '3'), null, { timeout: 20_000 })
  await a.page.waitForTimeout(500)
  await a.page.evaluate(() => {
    const find = (window as any).__find
    find.hold = false
    for (const send of find.held.splice(0)) send()
  })
  await count(a, `1 / ${ROWS}`)
  await a.page.waitForTimeout(1000)
  expect(await a.page.locator('.de-find-count').innerText()).toBe(`1 / ${ROWS}`)
  // one match less, typed by the other person after the count was done
  await b.typeCell('A1', 'gone')
  await count(a, `1 / ${ROWS - 1}`)
  expect([...a.errors, ...b.errors]).toEqual([])
  await a.ctx.close()
  await b.ctx.close()
}, testTime(90_000))
