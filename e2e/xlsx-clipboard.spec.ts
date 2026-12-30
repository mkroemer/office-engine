/** what is copied in a sheet is pasted as what it was, where it was meant (#704 #705 #706 #707) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { book, rows } from '../test/xlsx-builder'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

type Grid = Parameters<typeof rows>[0]
const bytes = async (sheets: [string, Grid][]) => Buffer.from(await (await book({ sheets: sheets.map(([name, grid]) => ({ name, rows: rows(grid) })) })).arrayBuffer())
const open = async (...sheets: [string, Grid][]) => {
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${(await bytes(sheets)).toString('base64')}`, name: 'b.xlsx', editable: true })
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  return v
}
const press = (v: Viewer, k: string) => v.page.keyboard.press(k)
const copy = (v: Viewer) => press(v, 'ControlOrMeta+c')
const paste = (v: Viewer) => press(v, 'ControlOrMeta+v')
const tab = (v: Viewer, name: string) => v.page.locator('.de-tab[role=tab]', { hasText: name })
/** what another program copies */
const elsewhere = (v: Viewer, text: string) => v.page.evaluate((t) => navigator.clipboard.writeText(t), text)
/** waits until the marks are there: the worker has answered the copy */
const read = (v: Viewer) => v.page.locator('.de-taken').first().waitFor()
const formulas = async (v: Viewer, ...refs: string[]) => {
  const out: string[] = []
  for (const r of refs) out.push(await v.formula(r))
  return out
}

const PRICES: Grid = [['Qty', 'Price', 'Net', 'Tax'], [1, 10, { f: 'A2*B2', v: 10 }, { f: 'C2*0.1', v: 1 }], [2, 10], [3, 10], [4, 10], [5, 10]]

test('one row copied fills a selection one column wide; one column a selection one row high; else it is pasted once', async () => {
  const v = await open(['S', PRICES])
  await v.selectRange('C2', 'D2')
  await copy(v)
  await read(v)
  await v.selectRange('C3', 'C6')
  await paste(v)
  for (const [ref, text] of [['C3', '20'], ['D3', '2'], ['C4', '30'], ['D4', '3'], ['C5', '40'], ['D5', '4'], ['C6', '50'], ['D6', '5']]) await v.waitShown(ref, text)
  expect(await v.formula('D6')).toBe('=C6*0.1')

  // a column into a row
  await v.selectRange('A2', 'A3')
  await copy(v)
  await read(v)
  await v.selectRange('F1', 'H1')
  await paste(v)
  for (const ref of ['F', 'G', 'H']) {
    await v.waitShown(`${ref}1`, '1')
    await v.waitShown(`${ref}2`, '2')
  }

  // a selection that holds no whole number of blocks: once, at its first cell
  await v.selectRange('J1', 'J3')
  await v.selectRange('A2', 'B3')
  await copy(v)
  await read(v)
  await v.selectRange('J1', 'J3')
  await paste(v)
  await v.waitShown('K2', '10')
  expect([await v.shown('J1'), await v.shown('J3'), await v.shown('L1')]).toEqual(['1', '', ''])
  expect(v.errors).toEqual([])
})

/** B1 = 40, B2 = 10, A5 = 20, A6 = B1 / A5 */
const FIXED: Grid = [[null, 40], [null, 10], [], [], [20], [{ f: 'B1/$A$5', v: 2 }]]

test('copied, then a row put in above: pasted as a copy made then, and as one made before after Undo', async () => {
  const v = await open(['S', FIXED])
  await v.clickCell('A6')
  await copy(v)
  await read(v)
  await v.clickCell('A1')
  await v.pick('Insert, delete or hide rows & columns', /Insert row above/)
  await v.waitShown('A6', '20')
  await v.clickCell('B7')
  await paste(v)
  await v.waitShown('B7', '0')
  expect(await v.formula('B7')).toBe('=C2/$A$6')
  // (the paste, then the row)
  await press(v, 'ControlOrMeta+z')
  await press(v, 'ControlOrMeta+z')
  await v.waitShown('A5', '20')
  await v.clickCell('B7')
  await paste(v)
  await v.waitShown('B7', '0')
  expect(await v.formula('B7')).toBe('=C2/$A$5')
  expect(v.errors).toEqual([])
})

test('copied, then a sheet renamed: the formula goes by the new name', async () => {
  const v = await open(['Sheet1', [[5]]], ['Other', [[{ f: 'SUM(Sheet1!A1)', v: 5 }]]])
  await tab(v, 'Other').click()
  await v.waitShown('A1', '5')
  await v.clickCell('A1')
  await copy(v)
  await read(v)
  await tab(v, 'Sheet1').dblclick()
  await v.page.locator('.de-tab-input').fill('Data')
  await press(v, 'Enter')
  await tab(v, 'Data').waitFor()
  await v.clickCell('B1')
  await paste(v)
  await v.waitShown('B1', '0')
  expect(await v.formula('B1')).toBe('=SUM(Data!B1)')
  expect(v.errors).toEqual([])
})

test('a row put in among the copied rows, and a copied row deleted: each pasted as the cell it was', async () => {
  const v = await open(['S', [[{ f: 'B1*$D$6', v: 0 }, 1], [{ f: 'B2*$D$6', v: 0 }, 2], [{ f: 'B3*$D$6', v: 0 }, 3], [], [], [null, null, null, 100]]])
  await v.selectRange('A1', 'A3')
  await copy(v)
  await read(v)
  await v.clickCell('A2')
  await v.pick('Insert, delete or hide rows & columns', /Insert row above/)
  await v.waitShown('A4', '300')
  await v.clickCell('F1')
  await paste(v)
  await v.waitShown('F3', '0')
  expect(await formulas(v, 'F1', 'F2', 'F3')).toEqual(['=G1*$D$7', '=G2*$D$7', '=G3*$D$7'])

  // the third copied row, now the fourth, is deleted: it is pasted as it was, the fixed cell following
  await v.clickCell('A4')
  await v.pick('Insert, delete or hide rows & columns', /Delete row/)
  await v.waitShown('D6', '100')
  await v.clickCell('H1')
  await paste(v)
  await v.waitShown('H3', '0')
  expect(await formulas(v, 'H1', 'H2', 'H3')).toEqual(['=I1*$D$6', '=I2*$D$6', '=I3*$D$6'])
  expect(v.errors).toEqual([])
})

test('a number copied in another program is pasted as that number, not as the formula copied earlier', async () => {
  const v = await open(['S', [[100, 7], [{ f: 'A1*2', v: 200 }]]])
  await v.clickCell('A2')
  await copy(v)
  await read(v)
  await elsewhere(v, '200')
  await v.clickCell('B2')
  await paste(v)
  await v.waitShown('B2', '200')
  expect(await v.formula('B2')).toBe('200')
  // the sheet's own copy, again: by its id
  await v.clickCell('A2')
  await copy(v)
  await read(v)
  await v.clickCell('C2')
  await paste(v)
  await v.waitShown('C2', '0')
  expect(await v.formula('C2')).toBe('=C1*2')
  expect(v.errors).toEqual([])
})

test("Paste of the menu tells a copy by its id too; another tab's copy is pasted as what it put on the clipboard", async () => {
  const sheet: [string, Grid] = ['S', [[100, 7], [{ f: 'A1*2', v: 200 }]]]
  const v = await open(sheet)
  const menuPaste = async (ref: string) => {
    await v.page.mouse.click((await v.cellPoint(ref)).x, (await v.cellPoint(ref)).y, { button: 'right' })
    await v.page.locator('[role=menuitem]', { hasText: /^Paste/ }).click()
  }
  await v.clickCell('A2')
  await copy(v)
  await read(v)
  await menuPaste('B2')
  await v.waitShown('B2', '14')
  expect(await v.formula('B2')).toBe('=B1*2')
  await elsewhere(v, '200')
  await menuPaste('C2')
  await v.waitShown('C2', '200')
  expect(await v.formula('C2')).toBe('200')

  // this tab has its own copy of the same text; then the other tab copies a number that reads alike
  await v.clickCell('A2')
  await copy(v)
  await read(v)
  const other = await open(['S', [[200]]])
  await other.page.bringToFront()
  await other.clickCell('A1')
  await copy(other)
  await read(other)
  await v.page.bringToFront()
  await v.clickCell('D2')
  await paste(v)
  await v.waitShown('D2', '200')
  expect(await v.formula('D2')).toBe('200')
  expect([v.errors, other.errors]).toEqual([[], []])
})

test('cells cut and pasted, then pasted again: a copy of them where they are now', async () => {
  const v = await open(['S', [[1, null, { f: 'A1*2', v: 2 }], [5], [9]]])
  await v.clickCell('C1')
  await press(v, 'ControlOrMeta+x')
  await read(v)
  await v.clickCell('C2')
  await paste(v)
  await v.waitShown('C2', '2')
  await v.clickCell('C3')
  await paste(v)
  await v.waitShown('C3', '10')
  expect(await formulas(v, 'C2', 'C3')).toEqual(['=A1*2', '=A2*2'])
  expect(v.errors).toEqual([])
})

test('pasted while a row put in above is on its way: once it is there', async () => {
  const v = await open(['S', FIXED])
  await v.clickCell('A6')
  // (what the copy puts on the clipboard, for the paste made below as the browser would)
  await v.page.evaluate(() => document.addEventListener('copy', (e) => ((window as any).__copy = [e.clipboardData!.getData('text/plain'), e.clipboardData!.getData('text/html')])))
  await copy(v)
  await read(v)
  await v.clickCell('A1')
  await v.pick('Insert, delete or hide rows & columns', /Insert row above/)
  await v.waitShown('A6', '20')
  await v.clickCell('B7')
  // (both keys before the worker answers)
  await v.page.evaluate(() => {
    const at = document.activeElement!
    const mac = /Mac/.test(navigator.platform)
    at.dispatchEvent(new KeyboardEvent('keydown', { key: 'z', code: 'KeyZ', ctrlKey: !mac, metaKey: mac, bubbles: true, cancelable: true }))
    const data = new DataTransfer()
    data.setData('text/plain', (window as any).__copy[0])
    data.setData('text/html', (window as any).__copy[1])
    at.dispatchEvent(new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }))
  })
  await v.waitShown('B7', '0')
  expect(await v.formula('B7')).toBe('=C2/$A$5')
  expect(v.errors).toEqual([])
})

/** keeps the worker from being asked for copied cells (and for what comes after) until `let go`; `fail`: the copy does */
const holdCopy = (v: Viewer, fail = false) =>
  v.page.evaluate((fail) => {
    const post = Worker.prototype.postMessage
    let held: [Worker, any][] | null = null
    Worker.prototype.postMessage = function (this: Worker, m: any) {
      if (m?.method === 'xlsx.copy') held ??= []
      if (held) held.push([this, m?.method === 'xlsx.copy' && fail ? { ...m, args: [99, m.args[1]] } : m])
      else post.call(this, m)
    } as typeof post
    // (`slow`: what the session asks for others' changes arrives that much later than what the view asks)
    ;(window as any).letGo = (slow: number) => {
      const send = (w: Worker, m: any) => (slow && m?.method?.startsWith('collab.') ? setTimeout(() => post.call(w, m), slow) : post.call(w, m))
      Worker.prototype.postMessage = slow
        ? (function (this: Worker, m: any) { send(this, m) } as typeof post)
        : post
      for (const [w, m] of held ?? []) send(w, m)
      held = null
    }
  }, fail)
const letGo = (v: Viewer, slow = 0) => v.page.evaluate((slow) => (window as any).letGo(slow), slow)

test('pasted while the cells are still being read: waited for, and pasted as cells', async () => {
  const v = await open(['S', [[{ f: 'B1*2', v: 2 }, 1], [null, 5]]])
  await v.waitShown('A1', '2')
  await holdCopy(v)
  await v.clickCell('A1')
  await copy(v)
  await v.clickCell('A2')
  await paste(v)
  await press(v, 'ArrowDown')
  await paste(v)
  await v.page.waitForTimeout(300)
  expect([await v.shown('A2'), await v.shown('A3')]).toEqual(['', ''])
  await letGo(v)
  await v.waitShown('A2', '10')
  await v.waitShown('A3', '0')
  expect(await formulas(v, 'A2', 'A3')).toEqual(['=B2*2', '=B3*2'])
  expect(v.errors).toEqual([])
})

test('not waited for when the clipboard holds something else; dropped with a word after an edit; a failed copy does not hang it', async () => {
  const v = await open(['S', [[{ f: 'B1*2', v: 2 }, 1]]])
  await v.waitShown('A1', '2')
  await holdCopy(v)
  await v.clickCell('A1')
  await copy(v)
  await elsewhere(v, 'other')
  await v.clickCell('A2')
  await paste(v)
  await letGo(v)
  await v.waitShown('A2', 'other')

  await holdCopy(v)
  await v.clickCell('A1')
  await copy(v)
  await v.clickCell('A3')
  await paste(v)
  await v.page.keyboard.type('typed')
  await press(v, 'Enter')
  await letGo(v)
  await v.page.locator('.de-toast', { hasText: 'Paste again' }).waitFor()
  await v.waitShown('A3', 'typed')

  await holdCopy(v, true)
  await v.clickCell('A1')
  await copy(v)
  await v.clickCell('A4')
  await paste(v)
  await letGo(v)
  // (the text the copy had put there)
  await v.waitShown('A4', '2')
  expect(await v.formula('A4')).toBe('2')
  await v.clickCell('A5')
  await elsewhere(v, 'after')
  await paste(v)
  await v.waitShown('A5', 'after')
  expect(v.errors).toEqual([])
})

test('a selection of rows not at hand yet: pasted at once, it is that selection, not what was on the clipboard', async () => {
  // (only the first rows and one far down hold anything: more rows than the view reads at once)
  const v = await open(['S', Array.from({ length: 2500 }, (_, i) => (i < 3 || i === 2499 ? [i + 1] : []))])
  await v.waitShown('A1', '1')
  await elsewhere(v, 'before')
  await holdCopy(v)
  await v.page.locator('.de-head-c', { hasText: /^A$/ }).click()
  await copy(v)
  await v.clickCell('C1')
  await paste(v)
  await v.page.waitForTimeout(200)
  expect(await v.shown('C1')).toBe('')
  await letGo(v)
  await v.waitShown('C1', '1')
  await v.waitShown('C3', '3')
  // the clipboard has the text for other programs
  const text = await v.page.evaluate(() => navigator.clipboard.readText())
  expect(text.split('\n').length).toBe(2500)
  expect(v.errors).toEqual([])
})

for (const [where, at, rowOfFixed] of [['above', 1, 3], ['among', 2, 3], ['after', 3, 2]] as const)
  test(`a block with an empty end, a row put in ${where} its cells: pasted as large as it was, once and repeated`, async () => {
    const formula = (r: number) => ({ f: `B${r}+$D$2`, v: 100 })
    const v = await open(['S', [[formula(1)], [formula(2), null, null, 100]]])
    await v.waitShown('A2', '100')
    // (the sheet ends with row 2: A3 and A4 are written out by no clip)
    await v.selectRange('A1', 'A4')
    await copy(v)
    await read(v)
    await v.clickCell(`A${at}`)
    await v.pick('Insert, delete or hide rows & columns', /Insert row above/)
    await v.waitShown(`D${rowOfFixed}`, '100')
    for (const ref of ['F3', 'F4', 'H3', 'H7']) await v.typeCell(ref, 'old')
    await v.clickCell('F1')
    await paste(v)
    await v.waitShown('F2', '100')
    // (what was typed there is emptied by the block's empty end)
    expect([await v.shown('F3'), await v.shown('F4')]).toEqual(['', ''])
    expect(await formulas(v, 'F1', 'F2')).toEqual([`=G1+$D$${rowOfFixed}`, `=G2+$D$${rowOfFixed}`])
    await v.selectRange('H1', 'H8')
    await paste(v)
    await v.waitShown('H6', '100')
    expect([await v.shown('H3'), await v.shown('H4'), await v.shown('H7'), await v.shown('H8')]).toEqual(['', '', '', ''])
    expect(await formulas(v, 'H2', 'H5', 'H6')).toEqual([`=I2+$D$${rowOfFixed}`, `=I5+$D$${rowOfFixed}`, `=I6+$D$${rowOfFixed}`])
    expect(v.errors).toEqual([])
  })

test('cells with links, cut and pasted, then pasted twice more: each has the link', async () => {
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const blob = await book({
    sheets: [{ name: 'S', rows: rows([['out', 'in'], ['x'], ['y'], ['z']]), tail: '<hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="B1" location="S!D4" display="in"/></hyperlinks>' }],
    parts: { 'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/hyperlink" Target="https://plan.test/" TargetMode="External"/></Relationships>` },
  })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'l.xlsx', editable: true })
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  await v.selectRange('A1', 'B1')
  await press(v, 'ControlOrMeta+x')
  await read(v)
  await v.clickCell('A2')
  for (const row of [2, 3, 4]) {
    // (by key: the card of the link just pasted may lie over the next cell)
    if (row > 2) await press(v, 'ArrowDown')
    await paste(v)
    await v.waitShown(`B${row}`, 'in')
  }
  const card = v.page.locator('.de-linkcard a')
  for (const row of [2, 3, 4]) {
    await v.clickCell(`A${row}`)
    await card.waitFor()
    expect(await card.getAttribute('href')).toBe('https://plan.test/')
    await press(v, 'Escape')
    await v.clickCell(`B${row}`)
    await v.page.locator('.de-linkcard', { hasText: 'D4' }).waitFor()
    await press(v, 'Escape')
  }
  expect(v.errors).toEqual([])
})

test('in a room: what someone else types where a paste is waiting stays, with a word; typed elsewhere, the paste is made', async () => {
  const PORT = 22_000 + Math.floor(Math.random() * 900)
  const server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  try {
    const http = `http://localhost:${PORT}/rooms/wait/file`
    for (let i = 0; i < 100 && !(await fetch(`http://localhost:${PORT}`).catch(() => null))?.ok; i++) await Bun.sleep(50)
    await fetch(http, { method: 'PUT', body: readFileSync(`${SAMPLES}/sample.xlsx`), headers: { 'X-File-Name': 'sample.xlsx' } })
    const join = (user: string) => viewer({ src: `${http}?base=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: 'wait', user, base: 0, editable: true })
    const [a, b] = [await join('Ann'), await join('Bo')]
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor()
    await a.typeCell('J10', 'mine')
    await b.waitShown('J10', 'mine')
    for (const [theirs, target, got] of [['J12', 'J12', 'theirs'], ['L20', 'J13', 'mine']]) {
      await a.page.bringToFront()
      await holdCopy(a)
      await a.clickCell('J10')
      await copy(a)
      await a.clickCell(target)
      await paste(a)
      await b.page.bringToFront()
      await b.typeCell(theirs, 'theirs')
      // (it reaches Ann's session, which asks its worker behind the copy)
      await a.page.waitForTimeout(500)
      await letGo(a)
      for (const v of [a, b]) {
        await v.page.bringToFront()
        await v.waitShown(target, got)
        await v.waitShown(theirs, 'theirs')
      }
      if (theirs === target) await a.page.locator('.de-toast', { hasText: 'Paste again' }).waitFor()
    }
    expect([a.errors, b.errors]).toEqual([[], []])
  } finally {
    server.kill()
  }
}, 90_000)

test('in a room: a row someone else puts in takes the copy along', async () => {
  const PORT = 21_000 + Math.floor(Math.random() * 900)
  const server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  try {
    const http = `http://localhost:${PORT}/rooms/clip/file`
    for (let i = 0; i < 100 && !(await fetch(`http://localhost:${PORT}`).catch(() => null))?.ok; i++) await Bun.sleep(50)
    await fetch(http, { method: 'PUT', body: readFileSync(`${SAMPLES}/sample.xlsx`), headers: { 'X-File-Name': 'sample.xlsx' } })
    const join = (user: string) => viewer({ src: `${http}?base=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: 'clip', user, base: 0, editable: true })
    const [a, b] = [await join('Ann'), await join('Bo')]
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor()
    await a.typeCell('J10', '7')
    await a.typeCell('J11', '=J10*$J$10')
    await b.waitShown('J11', '49')
    await a.page.bringToFront()
    await a.clickCell('J11')
    await copy(a)
    await read(a)
    await b.clickCell('A9')
    await b.pick('Insert, delete or hide rows & columns', /Insert row above/)
    await a.waitShown('J12', '49')
    await a.page.bringToFront()
    await a.clickCell('L14')
    await paste(a)
    for (const v of [a, b]) await v.waitShown('L14', '0')
    expect([await a.formula('L14'), await b.formula('L14')]).toEqual(['=L13*$J$11', '=L13*$J$11'])
    expect([a.errors, b.errors]).toEqual([[], []])
  } finally {
    server.kill()
  }
}, 90_000)

test('a paste that waited for a cut does not put the cut back over what was copied since', async () => {
  const v = await open(['S', [[1, { f: 'A1*2', v: 2 }], [5, { f: 'A2*3', v: 15 }]]])
  await v.waitShown('B1', '2')
  await holdCopy(v)
  await v.clickCell('B1')
  await press(v, 'ControlOrMeta+x')
  await v.clickCell('D1')
  await paste(v)
  await v.clickCell('B2')
  await copy(v)
  await letGo(v)
  await v.waitShown('D1', '2')
  await v.clickCell('E2')
  await paste(v)
  await v.waitShown('E2', '0')
  expect(await v.formula('E2')).toBe('=D2*3')
  // (and B1 is where the cut took it, B2 where it was)
  expect([await v.shown('B1'), await v.shown('B2')]).toEqual(['', '15'])
  expect(v.errors).toEqual([])
})

test('a paste given up, or a copy that failed, is said on the sheet the reader went to', async () => {
  const v = await open(['S', [[{ f: 'B1*2', v: 2 }, 1]]], ['T', [[1]]])
  await v.waitShown('A1', '2')
  // (seen before the worker is held: it is what draws a sheet)
  await tab(v, 'T').click()
  await v.waitShown('A1', '1')
  await tab(v, 'S').click()
  await v.waitShown('A1', '2')
  await holdCopy(v)
  await v.clickCell('A1')
  await copy(v)
  await v.clickCell('A3')
  await paste(v)
  await tab(v, 'T').click()
  await v.waitShown('A1', '1')
  await v.typeCell('C3', 'x')
  await letGo(v)
  await v.page.locator('.de-toast', { hasText: 'Paste again' }).waitFor()

  // (a sheet added meanwhile is shown in its place)
  await tab(v, 'S').click()
  await v.waitShown('A1', '2')
  await holdCopy(v, true)
  await v.clickCell('A1')
  await copy(v)
  await v.page.getByTitle('Add sheet').click()
  await letGo(v)
  await v.page.locator('.de-tab[role=tab]').nth(2).waitFor()
  // (the copy's own message: what the worker said of it)
  await v.page.locator('.de-toast', { hasNotText: 'Paste again' }).waitFor()
})

test('Escape gives up a paste that waits, and the cut with it', async () => {
  const v = await open(['S', [[1, { f: 'A1*2', v: 2 }]]])
  await v.waitShown('B1', '2')
  await holdCopy(v)
  await v.clickCell('B1')
  await press(v, 'ControlOrMeta+x')
  await v.clickCell('D1')
  await paste(v)
  await press(v, 'Escape')
  await letGo(v)
  await v.page.waitForTimeout(800)
  expect([await v.shown('B1'), await v.shown('D1'), await v.page.locator('.de-taken').count()]).toEqual(['2', '', 0])
  // (pasted again, it is a copy: the cell stays)
  await v.clickCell('D1')
  await paste(v)
  await v.waitShown('D1', '0')
  expect([await v.shown('B1'), await v.formula('D1')]).toEqual(['2', '=C1*2'])
  expect(v.errors).toEqual([])
})

test('copied while a paste waits: the cells as that paste leaves them', async () => {
  const v = await open(['S', [[7]]])
  await v.waitShown('A1', '7')
  await holdCopy(v)
  await v.clickCell('A1')
  await copy(v)
  await v.clickCell('C1')
  await paste(v)
  await copy(v)
  await v.clickCell('E1')
  await paste(v)
  await letGo(v)
  await v.waitShown('C1', '7')
  await v.waitShown('E1', '7')
  expect(v.errors).toEqual([])
})

test('cells brought up to date in turns: pasted the same, and given up with Escape meanwhile', async () => {
  const v = await open(['S', FIXED])
  await v.clickCell('A6')
  await copy(v)
  await read(v)
  await v.clickCell('A1')
  await v.pick('Insert, delete or hide rows & columns', /Insert row above/)
  await v.waitShown('A6', '20')
  await v.clickCell('B7')
  /** a clock by which every turn is over at once; pastes, then presses `then` before the turns go on */
  const pasteSlowly = (then?: string) =>
    v.page.evaluate((then) => {
      const now = performance.now.bind(performance)
      let t = now()
      performance.now = () => (t += 100)
      const at = document.activeElement!
      const dt = new DataTransfer()
      return navigator.clipboard.read().then(async ([item]) => {
        for (const type of item.types) dt.setData(type, await (await item.getType(type)).text())
        at.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }))
        if (then) at.dispatchEvent(new KeyboardEvent('keydown', { key: then, bubbles: true, cancelable: true }))
        setTimeout(() => (performance.now = now), 500)
      })
    }, then)
  await pasteSlowly('Escape')
  await v.page.waitForTimeout(800)
  expect(await v.shown('B7')).toBe('')
  await pasteSlowly()
  await v.waitShown('B7', '0')
  expect(await v.formula('B7')).toBe('=C2/$A$6')
  expect(v.errors).toEqual([])
})

test('in a room: a filter someone else applies while a paste waits hides the rows from it', async () => {
  const PORT = 23_000 + Math.floor(Math.random() * 900)
  const server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  try {
    const http = `http://localhost:${PORT}/rooms/filter/file`
    for (let i = 0; i < 100 && !(await fetch(`http://localhost:${PORT}`).catch(() => null))?.ok; i++) await Bun.sleep(50)
    const list = rows([['City', null, null, 'x'], ['Rome', null, null, 'y'], ['Oslo'], ['Rome']])
    const file = await book({ sheets: [{ name: 'S', rows: list, tail: '<autoFilter ref="A1:A4"/>' }] })
    await fetch(http, { method: 'PUT', body: file, headers: { 'X-File-Name': 'list.xlsx' } })
    const join = (user: string) => viewer({ src: `${http}?base=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: 'filter', user, base: 0, editable: true })
    const [a, b] = [await join('Ann'), await join('Bo')]
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor()
    await a.page.bringToFront()
    await a.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    await holdCopy(a)
    await a.clickCell('D1')
    await copy(a)
    // (one cell into two rows, one of which the filter hides by the time it is pasted)
    await a.selectRange('C2', 'C3')
    await paste(a)
    await b.page.bringToFront()
    await b.page.locator('.de-filter-btn[data-filter-col="0"]').click()
    await b.page.locator('.de-filtercard-item', { hasText: 'Oslo' }).locator('input').click()
    await b.page.locator('.de-filtercard .de-btn-primary').click()
    await b.page.locator('.de-filtercard').waitFor({ state: 'detached' })
    await a.page.waitForTimeout(800)
    await a.page.bringToFront()
    await letGo(a, 150)
    for (const v of [a, b]) {
      await v.page.bringToFront()
      await v.waitShown('C2', 'x')
      await v.page.waitForTimeout(300)
      // (once, not into the row shown after the two it was for)
      expect(await v.shown('C4')).toBe('')
    }
    expect([a.errors, b.errors]).toEqual([[], []])
  } finally {
    server.kill()
  }
}, 90_000)

const COLUMN: Grid = [['a0', 'b0'], ['a1', 'b1'], ['a2', 'b2'], ['a3', 'b3']]
for (const [key, how] of [['c', 'copied'], ['x', 'cut']])
  test(`${how} while a paste waits, then a row put in above: the cells that were selected, where they are`, async () => {
    const v = await open(['S', COLUMN])
    await v.waitShown('B4', 'b3')
    await holdCopy(v)
    await v.clickCell('A1')
    await copy(v)
    await v.clickCell('D1')
    await paste(v)
    await v.clickCell('B3')
    await press(v, `ControlOrMeta+${key}`)
    await v.clickCell('A1')
    await v.pick('Insert, delete or hide rows & columns', /Insert row above/)
    await letGo(v)
    await v.waitShown('B4', 'b2')
    await read(v)
    await v.clickCell('F6')
    await paste(v)
    await v.waitShown('F6', 'b2')
    expect([await v.shown('B3'), await v.shown('B4')]).toEqual(['b1', key === 'x' ? '' : 'b2'])
    expect(v.errors).toEqual([])
  })

test('copied while a paste waits, then typed into before it is read: given up with a word', async () => {
  const v = await open(['S', COLUMN])
  await v.waitShown('B4', 'b3')
  await holdCopy(v)
  await v.clickCell('A1')
  await copy(v)
  await v.clickCell('D1')
  await paste(v)
  await v.clickCell('B3')
  await copy(v)
  await v.typeCell('B3', 'typed')
  await letGo(v)
  await v.page.locator('.de-toast', { hasText: 'Not copied' }).waitFor()
  await v.clickCell('F6')
  await paste(v)
  await v.page.waitForTimeout(600)
  expect([await v.shown('F6'), await v.shown('B3')]).toEqual(['', 'typed'])
  expect(v.errors).toEqual([])
})

test('made read-only while a paste waits: nothing is written', async () => {
  const v = await open(['S', COLUMN])
  await v.waitShown('B4', 'b3')
  await holdCopy(v)
  await v.clickCell('A1')
  await copy(v)
  await v.clickCell('D1')
  await paste(v)
  await v.page.evaluate(() => window.__setProps({ editable: false }))
  await v.page.waitForTimeout(300)
  await letGo(v)
  await v.page.waitForTimeout(800)
  expect(await v.shown('D1')).toBe('')
  expect(v.errors).toEqual([])
})

test('bringing copied cells up to date fails: said, and later copies are made', async () => {
  const v = await open(['S', FIXED])
  await v.clickCell('A6')
  await copy(v)
  await read(v)
  await v.clickCell('A1')
  await v.pick('Insert, delete or hide rows & columns', /Insert row above/)
  await v.waitShown('A6', '20')
  await v.clickCell('B7')
  // (every turn over at once, and the second one, in its own task, fails)
  await v.page.evaluate(async () => {
    const now = performance.now.bind(performance)
    let t = now()
    let later = false
    performance.now = () => {
      if (later && /bringUp|turn/.test(new Error().stack!)) {
        performance.now = now
        throw new Error('the carry failed')
      }
      return (t += 100)
    }
    const at = document.activeElement!
    const dt = new DataTransfer()
    const [item] = await navigator.clipboard.read()
    for (const type of item.types) dt.setData(type, await (await item.getType(type)).text())
    at.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }))
    later = true
  })
  await v.page.locator('.de-toast', { hasText: 'the carry failed' }).waitFor()
  await v.clickCell('B2')
  await copy(v)
  await v.clickCell('D2')
  await paste(v)
  await v.waitShown('D2', '40')
})
