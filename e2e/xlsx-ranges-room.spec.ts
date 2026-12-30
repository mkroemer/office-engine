/** #411: several ranges selected while a collaborator changes the rows, the name and the list of the sheets */
import { afterAll, beforeAll, describe, expect, test } from 'bun:test'
import { decode, encode } from '../src/collab/codec'
import { OPS_REV, type HubMsg } from '../src/collab/protocol'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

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

/** two in one workbook, whose first sheet holds `A1` to `E6`, each cell the name of where it was */
async function two() {
  const id = 'ranges-' + Math.random().toString(36).slice(2, 8)
  const grid = Array.from({ length: 6 }, (_, r) => ['A', 'B', 'C', 'D', 'E'].map((c) => c + (r + 1)))
  const file = await book({ sheets: [{ name: 'Sheet1', rows: rows(grid) }, { name: 'Other', rows: rows([['x']]) }] })
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: file, headers: { 'X-File-Name': 'ranges.xlsx' } })
  const join = (user: string) => viewer({ src: `${HTTP}/rooms/${id}/file?seq=0`, name: 'ranges.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true })
  const a = await join('Ann')
  const b = await join('Bob')
  for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 30_000 })
  return [a, b] as const
}
/** a peer that speaks the protocol by itself, and says of itself what it likes */
async function peer(room: string) {
  const ws = new WebSocket(`ws://localhost:${PORT}/collab`)
  const joined = new Promise<void>((done, fail) => {
    ws.onmessage = (e) => decode<HubMsg>(String(e.data)).t === 'welcome' && done()
    ws.onerror = () => fail(new Error('no room'))
  })
  await new Promise((done) => (ws.onopen = done))
  ws.send(encode({ t: 'hello', room, user: { name: 'Eve' }, rev: OPS_REV, init: true }))
  await joined
  return (data: unknown) => ws.send(encode({ t: 'presence', data }))
}
const ref = (v: Viewer) => v.page.locator('.de-fx-ref').innerText()
const until = async (what: () => Promise<unknown>, want: unknown) => {
  let got: unknown
  for (let i = 0; i < 150; i++) {
    got = await what()
    if (JSON.stringify(got) === JSON.stringify(want)) return
    await Bun.sleep(100)
  }
  expect(got).toEqual(want)
}
const add = async (v: Viewer, a: string, b = a) => {
  await v.page.keyboard.down('ControlOrMeta')
  const [p, q] = [await v.cellPoint(a), await v.cellPoint(b)]
  await v.page.mouse.move(p.x, p.y)
  await v.page.mouse.down()
  await v.page.mouse.move(q.x, q.y, { steps: 4 })
  await v.page.mouse.up()
  await v.page.keyboard.up('ControlOrMeta')
}
const menu = async (v: Viewer, cell: string, item: string | RegExp) => {
  // (two clicks close together would make a double click)
  await v.page.waitForTimeout(600)
  const p = await v.cellPoint(cell)
  await v.page.mouse.click(p.x, p.y, { button: 'right' })
  await v.page.getByRole('menuitem', { name: item }).click()
}
/** the cells of columns A to E that still hold something, after what each held at first */
const held = async (v: Viewer) => {
  const s = await xlsxSheet((await v.save()).bytes)
  const out: string[] = []
  for (let r = 1; r <= 8; r++) for (const c of 'ABCDE') if (s.cell(c + r)) out.push(s.cell(c + r))
  return out.join(' ')
}
const all = Array.from({ length: 6 }, (_, r) => ['A', 'B', 'C', 'D', 'E'].map((c) => c + (r + 1))).flat()
const without = (...gone: string[]) => all.filter((x) => !gone.includes(x)).join(' ')

describe('several ranges in a room (#411)', () => {
  test('a collaborator’s rows move them, one whose rows are all deleted goes, and a command then writes the right cells for both', async () => {
    const [a, b] = await two()
    await a.clickCell('A2')
    await add(a, 'C3', 'C5')
    await add(a, 'E6')
    await menu(b, 'A1', 'Insert 1 row above')
    await until(() => ref(a), 'E7')
    // inside the second range
    await menu(b, 'B5', 'Insert 1 row above')
    await until(() => ref(a), 'E8')
    // the row of the first range, and no other
    await menu(b, 'B3', /^Delete row 3$/)
    await until(() => ref(a), 'E7')
    await a.page.keyboard.press('Delete')
    const cleared = without('C3', 'C4', 'C5', 'E6', ...['A2', 'B2', 'C2', 'D2', 'E2'])
    for (const v of [a, b]) await until(() => held(v), cleared)
    // one step of Undo, and of Redo, for both
    await a.page.keyboard.press('ControlOrMeta+z')
    for (const v of [a, b]) await until(() => held(v), without('A2', 'B2', 'C2', 'D2', 'E2'))
    await a.page.keyboard.press('ControlOrMeta+y')
    for (const v of [a, b]) await until(() => held(v), cleared)
    expect(a.errors).toEqual([])
    expect(b.errors).toEqual([])
  })

  test('the sheet renamed keeps them; the sheet removed leaves no range behind', async () => {
    const [a, b] = await two()
    await a.clickCell('A2')
    await add(a, 'C4')
    const tab = (v: Viewer, name: string) => v.page.locator('.de-tab[role=tab]', { hasText: new RegExp(`^${name}$`) })
    await tab(b, 'Sheet1').dblclick()
    await b.page.locator('.de-tab-input').fill('Renamed')
    await b.page.keyboard.press('Enter')
    await tab(a, 'Renamed').waitFor({ timeout: 20_000 })
    expect(await a.page.locator('.de-ranges').count()).toBe(1)
    await a.page.keyboard.press('Delete')
    for (const v of [a, b]) await until(() => held(v), without('A2', 'C4'))
    await tab(b, 'Renamed').click({ button: 'right' })
    await b.page.locator('.de-ctx [role=menuitem]', { hasText: 'Delete sheet' }).click()
    await b.page.locator('[role=alertdialog] button', { hasText: 'Delete' }).click()
    await tab(a, 'Renamed').waitFor({ state: 'detached', timeout: 20_000 })
    await until(() => ref(a), 'A1')
    expect(await a.page.locator('.de-ranges').count()).toBe(0)
    await a.page.keyboard.press('Delete')
    await until(async () => (await xlsxSheet((await b.save()).bytes)).cell('A1'), '')
    expect(a.errors).toEqual([])
    expect(b.errors).toEqual([])
  })

  test('what a peer says is selected, when broken, neither breaks the view nor slows it', async () => {
    const id = 'ranges-' + Math.random().toString(36).slice(2, 8)
    const file = await book({ sheets: [{ name: 'Sheet1', rows: rows([[1, 2], [3, 4]]) }] })
    await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: file, headers: { 'X-File-Name': 'ranges.xlsx' } })
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?seq=0`, name: 'ranges.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user: 'Ann', editable: true })
    await v.page.locator('.de-collab-live').waitFor({ timeout: 30_000 })
    const say = await peer(id)
    const at = { r0: 1, c0: 1, r1: 1, c1: 1 }
    for (const ranges of [Array.from({ length: 200_000 }, () => at), [{ r0: -5, c0: 0, r1: 1e300, c1: -1 }, null, 'x', { r0: '1' }], 'none', { length: 1e9 }]) {
      say({ k: 'xlsx', sheet: 'xl/worksheets/sheet1.xml', range: at, ar: 1, ac: 1, ranges })
      await v.page.waitForTimeout(500)
      const boxes = await v.page.locator('.de-peer-range').count()
      expect(boxes).toBeGreaterThan(0)
      expect(boxes).toBeLessThanOrEqual(100)
    }
    const t = Date.now()
    await v.clickCell('A2')
    expect(await ref(v)).toBe('A2')
    expect(Date.now() - t).toBeLessThan(5000)
    expect(v.errors).toEqual([])
  })
})
