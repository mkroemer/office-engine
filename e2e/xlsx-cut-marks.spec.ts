/** a cut marks its cells and changes nothing until it is pasted (#202) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { book, rows, unzip } from '../test/xlsx-builder'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (props = {}, grid: Parameters<typeof rows>[0] = [[1, { f: 'A1*2', v: 2 }], [3]], tail = '') => {
  const b64 = Buffer.from(await (await book({ sheets: [{ name: 'S', rows: rows(grid), tail }, { name: 'T', rows: rows([['t']]) }] })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'b.xlsx', editable: true, onSave: true, ...props })
}
const marks = (v: Viewer) => v.page.locator('.de-taken')
/** waits until the cell shows nothing (an empty cell may have no element, which `waitShown` waits for) */
const emptied = async (v: Viewer, ref: string) => {
  for (const until = Date.now() + 10_000; (await v.shown(ref)) !== '' && Date.now() < until; ) await Bun.sleep(30)
  expect(await v.shown(ref)).toBe('')
}
const press = (v: Viewer, k: string) => v.page.keyboard.press(k)
/** the marked cells: their border is one pixel to the left of and above the first, and ends with the last */
const marked = async (v: Viewer, from: string, to = from) => {
  // (next to the frozen rows, theirs has its top edge as well: the last is that of the pane it is in)
  await marks(v).last().waitFor()
  const m = (await marks(v).last().boundingBox())!
  const [a, b] = [await v.cellPoint(from), await v.cellPoint(to)]
  expect(m.x < a.x && m.x + m.width > b.x && m.y < a.y && m.y + m.height > b.y).toBe(true)
  return m
}

test('the cells stay, marked, and are saved; Escape lets them go; the paste moves them in one step', async () => {
  const v = await open()
  await v.clickCell('A1')
  await press(v, 'ControlOrMeta+x')
  await marked(v, 'A1')
  const xml = await (await unzip(new Blob([(await v.save()).bytes as Uint8Array<ArrayBuffer>]))).text('xl/worksheets/sheet1.xml')
  expect(xml).toMatch(/<c r="A1"[^>]*><v>1<\/v>/)
  expect([await v.shown('A1'), await v.shown('B1')]).toEqual(['1', '2'])
  await press(v, 'Escape')
  await marks(v).waitFor({ state: 'detached' })
  expect(await v.btn('Undo').isDisabled()).toBe(true)

  await press(v, 'ControlOrMeta+x')
  await marked(v, 'A1')
  await v.clickCell('C2')
  await press(v, 'ControlOrMeta+v')
  await v.waitShown('C2', '1')
  await emptied(v, 'A1')
  await v.waitShown('B1', '2')
  await marks(v).waitFor({ state: 'detached' })
  expect(await v.formula('B1')).toBe('=C2*2')
  await press(v, 'ControlOrMeta+z')
  await v.waitShown('A1', '1')
  await emptied(v, 'C2')
  expect(await v.btn('Undo').isDisabled()).toBe(true)
  expect(v.errors).toEqual([])
})

test('a copy is marked too, and stays so while it is pasted; another edit takes the mark away', async () => {
  const v = await open()
  await v.selectRange('A1', 'B2')
  await press(v, 'ControlOrMeta+c')
  await marked(v, 'A1', 'B2')
  for (const ref of ['D1', 'D4']) {
    await v.clickCell(ref)
    await press(v, 'ControlOrMeta+v')
    await v.waitShown(ref, '1')
  }
  await marked(v, 'A1', 'B2')
  await v.typeCell('F1', 'x')
  await marks(v).waitFor({ state: 'detached' })
  await v.clickCell('D7')
  await press(v, 'ControlOrMeta+v')
  await v.waitShown('D7', '1')
  expect(v.errors).toEqual([])
})

test('cut and pasted on another sheet; put where it was, it is let go and nothing is a step', async () => {
  const v = await open()
  await v.selectRange('A1', 'A2')
  await press(v, 'ControlOrMeta+x')
  await marked(v, 'A1', 'A2')
  await press(v, 'ControlOrMeta+v')
  await marks(v).waitFor({ state: 'detached' })
  expect([await v.shown('A1'), await v.btn('Undo').isDisabled()]).toEqual(['1', true])
  await press(v, 'ControlOrMeta+x')
  await marks(v).waitFor()
  const tab = (name: string) => v.page.locator('.de-tab[role=tab]', { hasText: name })
  await tab('T').click()
  await v.waitShown('A1', 't')
  expect(await marks(v).count()).toBe(0)
  await v.clickCell('B2')
  await press(v, 'ControlOrMeta+v')
  await v.waitShown('B3', '3')
  await tab('S').click()
  await emptied(v, 'A1')
  await v.waitShown('B1', '2')
  expect(await v.formula('B1')).toBe('=T!B2*2')
  await press(v, 'ControlOrMeta+z')
  await tab('S').click()
  await v.waitShown('A2', '3')
  expect(v.errors).toEqual([])
})

test('cut, a sheet added for them, pasted there: moved, in one step', async () => {
  const v = await open()
  await v.selectRange('A1', 'B2')
  await press(v, 'ControlOrMeta+x')
  await marked(v, 'A1', 'B2')
  await v.page.locator('.de-tab-add').click()
  await emptied(v, 'A1')
  await v.clickCell('B2')
  await press(v, 'ControlOrMeta+v')
  await v.waitShown('B2', '1')
  await v.waitShown('B3', '3')
  expect(await v.formula('C2')).toBe('=B2*2')
  await v.page.locator('.de-tab[role=tab]').first().click()
  await emptied(v, 'A1')
  await emptied(v, 'A2')
  await press(v, 'ControlOrMeta+z')
  // (Undo shows the sheet it changed)
  await emptied(v, 'B2')
  await v.page.locator('.de-tab[role=tab]').first().click()
  await v.waitShown('A1', '1')
  await v.waitShown('A2', '3')
  expect(await v.btn('Undo').isDisabled()).toBe(true)
  expect(v.errors).toEqual([])
})

test('a merged cell is marked as large as it is shown; a whole column only as wide as it is', async () => {
  const v = await open({}, [[1, 'x'], ['wide'], [3]], '<mergeCells count="1"><mergeCell ref="A2:C3"/></mergeCells>')
  for (const k of ['x', 'c']) {
    await v.clickCell('A2')
    await press(v, `ControlOrMeta+${k}`)
    const m = await marked(v, 'A2', 'C3')
    // (the cell is selected too: the mark is seen over the line round it, as dashes with the sheet between them)
    const at = { x: m.x + 4, y: m.y, width: m.width - 8, height: 1 }
    const colors = await v.page.evaluate(async (png) => {
      const img = await createImageBitmap(await (await fetch(`data:image/png;base64,${png}`)).blob())
      const g = new OffscreenCanvas(img.width, 1).getContext('2d')!
      g.drawImage(img, 0, 0)
      const d = g.getImageData(0, 0, img.width, 1).data
      return [...new Set(Array.from({ length: img.width }, (_, i) => (d[i * 4] > 200 ? 'sheet' : 'dash')))].sort()
    }, (await v.page.screenshot({ clip: at })).toString('base64'))
    expect(colors).toEqual(['dash', 'sheet'])
  }
  await v.selectRange('A1', 'C3')
  await press(v, 'ControlOrMeta+x')
  await marked(v, 'A1', 'C3')
  await v.page.locator('.de-head-c', { hasText: /^A$/ }).click()
  await press(v, 'ControlOrMeta+x')
  await v.page.waitForFunction(() => (document.querySelector<HTMLElement>('.de-taken')?.offsetWidth ?? 999) < 100)
  await marked(v, 'A1', 'A3')
  expect(v.errors).toEqual([])
})

test('what writes no cell leaves the cut as it is: names of sheets, sizes, hidden columns, panes, a filter, and their Undo', async () => {
  const v = await open({}, [[1, { f: 'A1*2', v: 2 }, 'x'], [3, { f: 'LEN(T!A1)', v: 1 }, 'y']])
  await v.selectRange('A1', 'B2')
  await press(v, 'ControlOrMeta+x')
  await marked(v, 'A1', 'B2')
  const tab = v.page.locator('.de-tab[role=tab]').last()
  await tab.dblclick()
  await v.page.locator('.de-tab-input').fill('Renamed')
  await press(v, 'Enter')
  await v.page.locator('.de-tab[role=tab]', { hasText: 'Renamed' }).waitFor()
  await v.page.locator('.de-tab[role=tab]').first().click()
  await marked(v, 'A1', 'B2')
  await v.pick('View: freeze', 'Freeze 1 row')
  await v.clickCell('E5')
  await v.pick('Insert, delete or hide rows & columns', /Hide column/)
  const head = v.page.locator('.de-head-c', { hasText: /^E$/ })
  await head.waitFor({ state: 'detached' })
  await v.btn('Undo').click()
  await head.waitFor()
  await v.clickCell('C1')
  await v.btn('Filter').click()
  await marked(v, 'A1', 'B2')
  await v.clickCell('E6')
  await press(v, 'ControlOrMeta+v')
  await v.waitShown('E6', '1')
  await emptied(v, 'A1')
  await emptied(v, 'A2')
  // (the formula cut goes by the name the other sheet has now)
  expect([await v.formula('F6'), await v.formula('F7')]).toEqual(['=E6*2', '=LEN(Renamed!A1)'])
  expect(v.errors).toEqual([])
})

test('pasted while the Undo of a row put in above is on its way: the cells cut move, not those that took their place', async () => {
  const v = await open({}, [['top'], ['cut'], ['stays']])
  await v.clickCell('A1')
  await v.pick('Insert, delete or hide rows & columns', /Insert row above/)
  await v.waitShown('A3', 'cut')
  await v.clickCell('A3')
  // (what the cut puts on the clipboard, for the paste made below as the browser would)
  await v.page.evaluate(() => document.addEventListener('cut', (e) => ((window as any).__cut = e.clipboardData!.getData('text/html'))))
  await press(v, 'ControlOrMeta+x')
  await marked(v, 'A3')
  await v.clickCell('D1')
  // (both keys before the worker answers)
  await v.page.evaluate(() => {
    const at = document.activeElement!
    const mac = /Mac/.test(navigator.platform)
    at.dispatchEvent(new KeyboardEvent('keydown', { key: 'z', code: 'KeyZ', ctrlKey: !mac, metaKey: mac, bubbles: true, cancelable: true }))
    const data = new DataTransfer()
    data.setData('text/plain', 'cut')
    data.setData('text/html', (window as any).__cut)
    at.dispatchEvent(new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }))
  })
  await v.waitShown('D1', 'cut')
  await v.waitShown('A1', 'top')
  await emptied(v, 'A2')
  await v.waitShown('A3', 'stays')
  expect(v.errors).toEqual([])
})

test('cut, and pasted at once: the keys do not wait for the worker', async () => {
  const v = await open()
  await v.clickCell('A2')
  await press(v, 'ControlOrMeta+x')
  await marks(v).waitFor()
  await press(v, 'ArrowRight')
  await press(v, 'ControlOrMeta+v')
  // (the second is a copy of what the first moved)
  await press(v, 'ArrowRight')
  await press(v, 'ControlOrMeta+v')
  await v.page.keyboard.type('typed')
  await press(v, 'Enter')
  await v.waitShown('C2', 'typed')
  await v.waitShown('B2', '3')
  await emptied(v, 'A2')
  expect(v.errors).toEqual([])
})

/** a table in A1:B3, and cells beside it */
const withTable = async () => {
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const blob = await book({
    sheets: [{ name: 'S', rows: rows([['Item', 'Qty', null, 'cut one', 'cut two'], ['Pen', 2], ['Ink', 3], [], [], [], [], [null, null, null, 'far']]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="List" displayName="List" ref="A1:B3"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/></tableColumns></table>`,
    },
  })
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true })
}

test('a table that grows: what is typed under it ends the cut as anywhere, and cells pasted there are marked no more', async () => {
  const v = await withTable()
  await v.clickCell('D8')
  await press(v, 'ControlOrMeta+x')
  await marked(v, 'D8')
  await v.typeCell('A4', 'new')
  await v.waitShown('A4', 'new')
  await marks(v).waitFor({ state: 'detached' })
  // (pasted now, it is a copy)
  await v.clickCell('F5')
  await press(v, 'ControlOrMeta+v')
  await v.waitShown('F5', 'far')
  expect(await v.shown('D8')).toBe('far')

  await v.selectRange('D1', 'E1')
  await press(v, 'ControlOrMeta+x')
  await marked(v, 'D1', 'E1')
  await v.clickCell('A5')
  await press(v, 'ControlOrMeta+v')
  await v.waitShown('B5', 'cut two')
  await emptied(v, 'D1')
  await marks(v).waitFor({ state: 'detached' })
  await press(v, 'ControlOrMeta+z')
  // (the table gives up its row)
  await v.page.waitForTimeout(300)
  expect(await marks(v).count()).toBe(0)
  await press(v, 'ControlOrMeta+z')
  await v.waitShown('D1', 'cut one')
  expect(await marks(v).count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('in a room: rows someone inserts take the mark along; what they type in the cells ends the cut', async () => {
  const PORT = 19_000 + Math.floor(Math.random() * 900)
  const server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  try {
    const http = `http://localhost:${PORT}/rooms/cut/file`
    for (let i = 0; i < 100 && !(await fetch(`http://localhost:${PORT}`).catch(() => null))?.ok; i++) await Bun.sleep(50)
    await fetch(http, { method: 'PUT', body: readFileSync(`${SAMPLES}/sample.xlsx`), headers: { 'X-File-Name': 'sample.xlsx' } })
    const join = (user: string) => viewer({ src: `${http}?base=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: 'cut', user, base: 0, editable: true })
    const [a, b] = [await join('Ann'), await join('Bo')]
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor()
    await a.typeCell('J10', 'one')
    await a.typeCell('J11', 'two')
    await b.waitShown('J11', 'two')
    await a.clickCell('J10')
    await press(a, 'ControlOrMeta+x')
    const was = await marked(a, 'J10')
    await b.clickCell('A9')
    await b.pick('Insert, delete or hide rows & columns', /Insert row above/)
    await a.waitShown('J11', 'one')
    expect((await marked(a, 'J11')).y).toBeGreaterThan(was.y + 10)
    await a.clickCell('L3')
    await press(a, 'ControlOrMeta+v')
    for (const v of [a, b]) {
      await v.waitShown('L3', 'one')
      await emptied(v, 'J11')
      await v.waitShown('J12', 'two')
    }
    // the same by the one who cut: a row put in above, then a sheet added, and pasted there
    await a.clickCell('L3')
    await press(a, 'ControlOrMeta+x')
    const at = await marked(a, 'L3')
    await a.clickCell('A1')
    await a.pick('Insert, delete or hide rows & columns', /Insert row above/)
    await a.waitShown('J13', 'two')
    expect((await marked(a, 'L4')).y).toBeGreaterThan(at.y + 10)
    const first = (v: Viewer) => v.page.locator('.de-tab[role=tab]').first()
    await a.page.locator('.de-tab-add').click()
    await emptied(a, 'A1')
    await a.clickCell('B2')
    await press(a, 'ControlOrMeta+v')
    await a.waitShown('B2', 'one')
    await emptied(b, 'L4')
    await first(a).click()
    await emptied(a, 'L4')
    await press(a, 'ControlOrMeta+z')
    for (const v of [a, b]) {
      await first(v).click()
      await v.waitShown('L4', 'one')
    }
    await a.clickCell('J13')
    await press(a, 'ControlOrMeta+x')
    await marked(a, 'J13')
    await b.typeCell('J13', 'new')
    await a.waitShown('J13', 'new')
    await marks(a).waitFor({ state: 'detached' })
    await a.clickCell('L6')
    await press(a, 'ControlOrMeta+v')
    await b.waitShown('L6', 'two')
    expect([await a.shown('J13'), await b.shown('J13')]).toEqual(['new', 'new'])
  } finally {
    server.kill()
  }
}, 90_000)
