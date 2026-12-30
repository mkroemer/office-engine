/**
 * A sheet that is still loading, is longer than Excel's limit or is read by pages answers for all of it, or says that
 * it does not (#652, #738, #740, #742, #854, #856)
 */
import { expect, test } from 'bun:test'
import { useBrowser, viewer, type Viewer } from './harness'
import { openStalled } from './xlsx-stalled'

useBrowser()

/** `early`: handed over as soon as the grid is there, with the rows still coming in */
const open = async (name: string, body: Buffer, early = false, width = 1000) => {
  const v = await viewer({ src: `gen/${name}`, name, editable: true }, { wait: !early, viewport: { width, height: 600 }, setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
  await v.page.locator('.de-head-c').first().waitFor()
  return v
}
/** rows of a CSV, the header included: `n,1000,…` */
const csv = (rows: number, more = '') => {
  const out = ['id,amount,note']
  for (let i = 1; i < rows; i++) out.push(`${i},1,${more || `order ${i}`}`)
  return Buffer.from(out.join('\n') + '\n')
}
const loaded = (v: Viewer, rows: number) =>
  v.page.waitForFunction((n) => (document.querySelector('.de-bar .de-status')?.textContent ?? '').startsWith(n) && !document.querySelector('.de-bar .de-status')!.textContent!.includes('loading'), rows.toLocaleString('en-US'), { timeout: 60_000 })
const header = (v: Viewer, col: string) => v.page.locator('.de-head-c').filter({ hasText: new RegExp(`^${col}$`) }).first()
const ref = (v: Viewer) => v.page.locator('.de-fx-ref').innerText()

test('a column picked while the rows come in is the whole column: its figures and Delete (#652)', async () => {
  const rows = 800_000
  const { v, rest } = await openStalled('loading.csv', csv(rows))
  // (picked with a part of the rows there)
  await header(v, 'B').click()
  const early = await ref(v)
  await rest()
  await loaded(v, rows)
  expect(early).not.toBe(`B1:B${rows}`)
  expect(await ref(v)).toBe(`B1:B${rows}`)
  await v.page.waitForFunction((n) => document.body.textContent!.includes(n), (rows - 1).toLocaleString('en-US'))
  await v.page.keyboard.press('Delete')
  await v.page.waitForFunction(() => document.body.textContent!.includes('Count: 0'), null, { timeout: 30_000 })
  // taken back whole
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForFunction((n) => document.body.textContent!.includes(n), `Sum: ${(rows - 1).toLocaleString('en-US')}`, { timeout: 30_000 })
  expect(v.errors).toEqual([])
})

test('Delete on a column while it loads empties all of it, and Shift+Right keeps whole columns (#652)', async () => {
  const rows = 800_000
  const { v, rest } = await openStalled('loading2.csv', csv(rows))
  await header(v, 'B').click()
  expect(await ref(v)).not.toBe(`B1:B${rows}`)
  await v.page.keyboard.press('Shift+ArrowRight')
  expect(await v.page.locator('.de-fx-ref').innerText()).toMatch(/^B1:C\d+$/)
  await v.page.keyboard.press('Delete')
  await rest()
  await loaded(v, rows)
  expect(await ref(v)).toBe(`B1:C${rows}`)
  await v.page.waitForFunction(() => document.body.textContent!.includes('Count: 0'), null, { timeout: 30_000 })
  expect(v.errors).toEqual([])
})

test('the figures of a column of a CSV longer than a workbook count every row (#738)', async () => {
  const rows = 1_060_001
  const out = ['id,amount']
  for (let i = 1; i < rows; i++) out.push(`${i},1`)
  const v = await open('over.csv', Buffer.from(out.join('\n') + '\n'))
  await loaded(v, rows)
  await header(v, 'B').click()
  await v.page.waitForFunction(() => document.body.textContent!.includes('Sum: 1,060,000'), null, { timeout: 30_000 })
  expect(await v.page.locator('body').innerText()).toContain('Count: 1,060,001')
  expect(v.errors).toEqual([])
})

test('the tab of a CSV duplicates it (#739), and a file read by pages says why its rows are not sorted or filtered (#742)', async () => {
  const small = await open('a.csv', Buffer.from('a,b\n1,2\n'))
  await small.page.locator('.de-tabs .de-tab').filter({ hasText: /^a$/ }).click({ button: 'right' })
  await small.page.locator('.de-ctx').getByText('Duplicate sheet').click()
  await small.page.locator('.de-tabs .de-tab').filter({ hasText: 'a (2)' }).waitFor()
  await small.waitShown('B2', '2')
  await small.ctx.close()

  // (more cells than are held in memory)
  const wide = ',1'.repeat(1997)
  const v = await open('paged.csv', Buffer.from(Array.from({ length: 8_200 }, (_, i) => `${9000 - i},row${9000 - i},1${wide}`).join('\n') + '\n'))
  await loaded(v, 8_200)
  const menu = async (item: RegExp) => {
    const p = await v.cellPoint('B2')
    await v.page.mouse.click(p.x, p.y)
    await v.page.mouse.click(p.x, p.y, { button: 'right' })
    await v.page.locator('.de-ctx').getByText(item).click()
    const said = await v.toast()
    await v.page.locator('.de-toast').waitFor({ state: 'detached' })
    return said
  }
  expect(await menu(/Z → A/)).toContain('select the rows to sort')
  expect(await menu(/Create a filter/)).toContain('select the rows to filter')
  expect(await v.page.locator('.de-filter-btn').count()).toBe(0)
  // (some rows of one column: they are sorted, and whole)
  const [from, to] = [await v.cellPoint('A3'), await v.cellPoint('A6')]
  await v.page.mouse.move(from.x, from.y)
  await v.page.mouse.down()
  await v.page.mouse.move(to.x, to.y, { steps: 4 })
  await v.page.mouse.up()
  await v.page.mouse.click(from.x, from.y, { button: 'right' })
  await v.page.locator('.de-ctx').getByText(/A → Z/).click()
  await v.waitShown('A3', '8995')
  for (const [r, n] of [[2, 8999], [3, 8995], [4, 8996], [5, 8997], [6, 8998], [7, 8994]]) await v.waitShown(`B${r}`, `row${n}`)
  // (and Select all is the whole sheet, not the block of some rows of it)
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A1:BXX8200')
  await v.page.locator('.de-tabs .de-tab').filter({ hasText: /^paged$/ }).click({ button: 'right' })
  await v.page.locator('.de-ctx').getByText('Duplicate sheet').click()
  await v.page.waitForFunction(() => document.body.textContent!.includes('too large to be duplicated'))
})

test('Find begun while the rows come in finds those that come later, counts past 20,000 and reaches the last match (#740)', async () => {
  const rows = 800_000
  const out = ['id,note']
  for (let i = 1; i < rows; i++) out.push(`${i},${i % 9 ? 'item' : 'fifth'}${i === rows - 2 ? ' needle' : ''}`)
  const v = await open('find.csv', Buffer.from(out.join('\n') + '\n'), true)
  const count = () => v.page.locator('.de-find-count').innerText()
  const field = v.page.locator('.de-find input').first()
  await v.page.locator('.de-head-c').first().waitFor()
  await v.page.keyboard.press('ControlOrMeta+f')
  await field.fill('needle')
  await v.page.waitForFunction(() => document.querySelector('.de-find-count')?.textContent !== '')
  const early = await count()
  const at = await ref(v)
  await loaded(v, rows)
  await v.page.waitForFunction(() => document.querySelector('.de-find-count')?.textContent === '1 / 1', null, { timeout: 30_000 })
  expect(early).toMatch(/^0 \/ 0/)
  // (the user is where they were, with the keyboard in the field)
  expect(await ref(v)).toBe(at)
  expect(await field.evaluate((e) => e === document.activeElement)).toBe(true)
  await field.press('Enter')
  await v.page.waitForFunction((r) => document.querySelector('.de-fx-ref')?.textContent === r, `B${rows - 1}`)

  const fifths = Math.floor((rows - 1) / 9)
  await field.fill('fifth')
  await v.page.waitForFunction((n) => document.querySelector('.de-find-count')?.textContent === `1 / ${n}`, fifths, { timeout: 30_000 })
  // to the last of them, back from the first
  await field.press('Shift+Enter')
  await v.page.waitForFunction((r) => document.querySelector('.de-fx-ref')?.textContent === r, `B${fifths * 9 + 1}`, { timeout: 30_000 })
  expect(await count()).toBe(`${fifths} / ${fifths}`)
  // and on to the first again, past the end
  await field.press('Enter')
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'B10', null, { timeout: 30_000 })
  expect(v.errors).toEqual([])
})

test('a column of a CSV is wide enough for its text in the font drawn with; the file is not edited (#854)', async () => {
  // (glyphs far wider than the digits the width is guessed from, and an 8 character text past the default width)
  const v = await open('wide.csv', Buffer.from(`order,id,code\n1234567890123456789,${'W'.repeat(20)},MMMMMMMM\n`))
  await v.waitShown('C2', 'MMMMMMMM')
  const cut = await v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-cell')].filter((el) => el.scrollWidth > el.clientWidth || (el.firstElementChild as HTMLElement | null)?.offsetWidth! > el.clientWidth).map((el) => el.textContent),
  )
  const fits = await v.page.evaluate(() => {
    const g = document.createElement('canvas').getContext('2d')!
    return [...document.querySelectorAll<HTMLElement>('.de-cell')]
      .filter((el) => el.textContent)
      .map((el) => {
        const css = getComputedStyle(el)
        g.font = `${css.fontWeight} ${css.fontSize} ${css.fontFamily}`
        return { text: el.textContent, over: Math.ceil(g.measureText(el.textContent!).width) - (el.clientWidth - 6) }
      })
      .filter((c) => c.over > 0)
  })
  expect(fits).toEqual([])
  expect(cut).toEqual([])
  expect((await v.events('dirty')).filter((e) => e.dirty)).toEqual([])
  expect(await v.page.locator('.de-save-dirty').count()).toBe(0)
  expect(v.errors).toEqual([])
})

/** the numbers of the rows shown whole, by their headers */
const shown = (v: Viewer) =>
  v.page.evaluate(() => {
    const grid = document.querySelector('.de-grid')!.getBoundingClientRect()
    return [...document.querySelectorAll<HTMLElement>('.de-head-r')]
      .filter((h) => h.getBoundingClientRect().top >= grid.top + 22 - 1 && h.getBoundingClientRect().bottom <= grid.bottom + 1)
      .map((h) => Number(h.textContent))
      .sort((a, b) => a - b)
  })

test('in a sheet past the scroll box, a step of the wheel moves by its pixels; the keys and the scroll bar reach both ends (#856)', async () => {
  const rows = 1_060_001
  const v = await open('long.csv', Buffer.from(Array.from({ length: rows }, (_, i) => i + 1).join('\n') + '\n'))
  await loaded(v, rows)
  const grid = (await v.page.locator('.de-grid').boundingBox())!
  await v.page.mouse.move(grid.x + 300, grid.y + 200)
  const first = () => shown(v).then((r) => r[0])
  const settled = () => v.page.waitForTimeout(350)
  // five steps of 100 px, rows of 20 px: five rows each, none passed over
  for (let i = 1; i <= 5; i++) {
    await v.page.mouse.wheel(0, 100)
    await settled()
    expect(await first()).toBe(1 + 5 * i)
  }
  // the scroll bar's thumb goes where it is dragged: the middle, then both ends
  const bar = (f: number) => v.page.locator('.de-grid').evaluate((el, f) => void (el.scrollTop = f * (el.scrollHeight - el.clientHeight)), f)
  await bar(0.5)
  await settled()
  const middle = await first()
  expect(Math.abs(middle - rows / 2)).toBeLessThan(rows / 100)
  await v.page.mouse.wheel(0, 100)
  await settled()
  expect(await first()).toBe(middle + 5)
  await v.page.mouse.wheel(0, -200)
  await settled()
  expect(await first()).toBe(middle - 5)
  await bar(1)
  await v.page.waitForFunction((n) => [...document.querySelectorAll('.de-head-r')].some((h) => h.textContent === n), String(rows))
  await bar(0)
  await v.page.waitForFunction(() => [...document.querySelectorAll('.de-head-r')].some((h) => h.textContent === '1'))
  await settled()
  expect(await first()).toBe(1)
  // the keys
  const p = await v.cellPoint('A3')
  await v.page.mouse.click(p.x, p.y)
  await v.page.keyboard.press('ControlOrMeta+ArrowDown')
  await v.waitShown(`A${rows}`, String(rows))
  await v.page.mouse.wheel(0, -100)
  await settled()
  const near = await first()
  await v.page.mouse.wheel(0, -100)
  await settled()
  expect(await first()).toBe(near - 5)
  await v.page.keyboard.press('ControlOrMeta+ArrowUp')
  await v.waitShown('A1', '1')
  expect(await first()).toBe(1)
  // sideways (a trackpad, or Shift+wheel, which the system turns into this): the row stays
  await v.page.mouse.wheel(200, 0)
  await v.page.waitForFunction(() => document.querySelector('.de-grid')!.scrollLeft > 0)
  await settled()
  expect(await first()).toBe(1)
  expect(v.errors).toEqual([])
})

test('a long sheet keeps its place: frozen rows stay, another tab and back, rows coming in under a box at its end (#856)', async () => {
  const rows = 800_000
  const v = await open('long2.csv', Buffer.from(Array.from({ length: rows }, (_, i) => i + 1).join('\n') + '\n'), true, 1600)
  const bottom = () => v.page.locator('.de-grid').evaluate((el) => void (el.scrollTop = el.scrollHeight))
  const has = (row: number) => v.page.waitForFunction((n) => [...document.querySelectorAll('.de-head-r')].some((h) => h.textContent === n), String(row), { timeout: 30_000 })
  // at the end of what is there while the rest comes in: the wheel still goes on to the last row
  await bottom()
  await loaded(v, rows)
  await bottom()
  await has(rows)
  const grid = (await v.page.locator('.de-grid').boundingBox())!
  await v.page.mouse.move(grid.x + 300, grid.y + 200)
  await v.page.mouse.wheel(0, -100)
  await v.page.waitForTimeout(350)
  const at = (await shown(v))[0]
  // another tab and back
  const tab = (name: string) => v.page.locator('.de-tabs .de-tab').filter({ hasText: name })
  await tab('long2').click({ button: 'right' })
  await v.page.locator('.de-ctx').getByText('Duplicate sheet').click()
  await tab('long2 (2)').waitFor()
  await v.waitShown('A1', '1')
  await tab('long2').first().click()
  await has(at)
  await v.page.waitForTimeout(350)
  expect((await shown(v))[0]).toBe(at)
  // row 1 frozen: it stays on top while the sheet goes on under it
  await v.page.locator('.de-grid').evaluate((el) => void (el.scrollTop = 0))
  await has(2)
  await v.pick('View: freeze, gridlines', 'Freeze 1 row')
  await v.page.mouse.move(grid.x + 300, grid.y + 200)
  await v.page.mouse.wheel(0, 100)
  await v.page.waitForFunction(() => ![...document.querySelectorAll('.de-head-r')].some((h) => h.textContent === '2'))
  expect((await shown(v)).slice(0, 3)).toEqual([1, 7, 8])
  await bottom()
  // (a loaded sheet ends in 20 empty rows)
  await has(rows + 20)
  expect((await shown(v))[0]).toBe(1)
  expect(v.errors).toEqual([])
})

test('a long sheet in a zoomed page: steps and both ends, and each row says its own number to a screen reader (#856)', async () => {
  const rows = 800_000
  const v = await open('long3.csv', Buffer.from(Array.from({ length: rows }, (_, i) => i + 1).join('\n') + '\n'))
  await loaded(v, rows)
  await v.page.evaluate(() => void (document.body.style.zoom = '1.25'))
  await v.page.waitForTimeout(300)
  const grid = (await v.page.locator('.de-grid').boundingBox())!
  await v.page.mouse.move(grid.x + 300, grid.y + 200)
  /** every row header says its own row: its number, the header row of the columns counted */
  const numbered = () => v.page.evaluate(() => [...document.querySelectorAll('.de-head-r')].every((h) => !h.closest('[aria-rowindex]') || Number(h.closest('[aria-rowindex]')!.getAttribute('aria-rowindex')) === Number(h.textContent) + 1))
  const first = async () => {
    await v.page.waitForTimeout(350)
    return v.page.evaluate(() => {
      const top = document.querySelector('.de-head-c')!.getBoundingClientRect().bottom
      return Math.min(...[...document.querySelectorAll('.de-head-r')].filter((h) => h.getBoundingClientRect().top >= top - 1).map((h) => Number(h.textContent)))
    })
  }
  await v.page.locator('.de-grid').evaluate((el) => void (el.scrollTop = el.scrollHeight / 2))
  const middle = await first()
  expect(await numbered()).toBe(true)
  await v.page.mouse.wheel(0, 100)
  const next = await first()
  // (100 px of the screen are 80 of the sheet: four rows of 20)
  expect(next - middle).toBeGreaterThanOrEqual(3)
  expect(next - middle).toBeLessThanOrEqual(5)
  await v.page.locator('.de-grid').evaluate((el) => void (el.scrollTop = el.scrollHeight))
  await v.page.waitForFunction((n) => [...document.querySelectorAll('.de-head-r')].some((h) => h.textContent === n), String(rows + 20))
  expect(await numbered()).toBe(true)
  await v.page.locator('.de-grid').evaluate((el) => void (el.scrollTop = 0))
  expect(await first()).toBe(1)
  expect(await v.page.locator('.de-grid [role=grid], .de-grid[role=grid], [aria-rowcount]').first().getAttribute('aria-rowcount')).toBe(String(rows + 21))
  expect(v.errors).toEqual([])
})
