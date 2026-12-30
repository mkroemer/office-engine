/**
 * While a sheet loads, a command on whole columns or rows goes through unless it has to name the end that is not
 * known yet: the last row of whole columns, the last column of whole rows (#652)
 */
import { expect, test } from 'bun:test'
import { sheetsToXlsx } from '../src/core/convert'
import { useBrowser, viewer, type Viewer } from './harness'
import { openStalled } from './xlsx-stalled'

useBrowser()

const ROWS = 100_000
const BODY = Buffer.from(['id,amount,note', ...Array.from({ length: ROWS - 1 }, (_, i) => `${i + 1},7,order ${i + 1}`)].join('\n') + '\n')
const open = () => openStalled('load.csv', BODY)
type Open = Awaited<ReturnType<typeof open>>

const head = (v: Viewer, sel: '.de-head-c' | '.de-head-r', text: string) => v.page.locator(sel).filter({ hasText: new RegExp(`^${text}$`) }).first()
const column = (v: Viewer, c: string) => head(v, '.de-head-c', c)
const row = (v: Viewer, r: number) => head(v, '.de-head-r', String(r))
const menu = async (v: Viewer, on: ReturnType<typeof column>, label: string | RegExp) => {
  await on.click({ button: 'right' })
  await v.page.locator('.de-ctx').getByText(label, { exact: true }).click()
}
const said = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-toast')].map((e) => e.textContent).join(' '))
const cells = async (v: Viewer, want: Record<string, string>) => {
  for (const [ref, value] of Object.entries(want)) await v.waitShown(ref, value)
}
const loaded = async ({ v, rest }: Open) => {
  await rest()
  await v.page.waitForFunction(() => !/loading/.test(document.querySelector('.de-bar .de-status')?.textContent ?? ''))
}

/** the cell, as something to right click */
const cellAt = async (v: Viewer, ref: string) => {
  const p = await v.cellPoint(ref)
  return { click: (o: { button: 'right' }) => v.page.mouse.click(p.x, p.y, o) } as unknown as ReturnType<typeof column>
}

/** a command that goes through, and what shows of it once the sheet is read */
const goes: [string, (v: Viewer) => Promise<unknown>, (v: Viewer) => Promise<unknown>][] = [
  ['delete a column', (v) => menu(v, column(v, 'B'), 'Delete column B'), (v) => cells(v, { B1: 'note', B3: 'order 2' })],
  ['hide a column, and unhide it', async (v) => {
    await menu(v, column(v, 'B'), 'Hide column B')
    await column(v, 'B').waitFor({ state: 'hidden' })
    await column(v, 'A').click()
    await column(v, 'C').click({ modifiers: ['Shift'] })
    // (made by cells, not headers: the menu of the columns A to C)
    await column(v, 'C').click({ button: 'right' })
    await v.page.locator('.de-ctx').getByText('Unhide columns').click()
  }, (v) => column(v, 'B').waitFor()],
  ['insert a column left', (v) => menu(v, column(v, 'B'), 'Insert 1 column left'), (v) => cells(v, { B1: '', C1: 'amount' })],
  ['insert a column right', (v) => menu(v, column(v, 'B'), 'Insert 1 column right'), (v) => cells(v, { C1: '', D1: 'note' })],
  ['insert a row above', (v) => menu(v, row(v, 3), 'Insert 1 row above'), (v) => cells(v, { A3: '', A4: '2' })],
  ['insert a row below', (v) => menu(v, row(v, 3), 'Insert 1 row below'), (v) => cells(v, { A3: '2', A4: '', A5: '3' })],
  ['delete a row', (v) => menu(v, row(v, 3), 'Delete row 3'), (v) => cells(v, { A3: '3' })],
  ['hide a row', (v) => menu(v, row(v, 3), 'Hide row 3'), (v) => row(v, 3).waitFor({ state: 'hidden' })],
  ['empty a column', async (v) => {
    await column(v, 'B').click()
    await v.page.keyboard.press('Delete')
  }, (v) => cells(v, { B1: '', B3: '', C3: 'order 2' })],
  ['paste lines of text at a column', async (v) => {
    await column(v, 'B').click()
    await paste(v, 'x\ny')
  }, (v) => cells(v, { B1: 'x', B2: 'y', B3: '7' })],
]

/** a text pasted where the keyboard is */
const paste = (v: Viewer, text: string) =>
  v.page.evaluate((text) => {
    const data = new DataTransfer()
    data.setData('text/plain', text)
    document.activeElement!.dispatchEvent(new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }))
  }, text)

for (const [name, act, shows] of goes)
  test(`while the sheet loads: ${name}`, async () => {
    const o = await open()
    await act(o.v)
    expect(await said(o.v)).not.toContain('still loading')
    await loaded(o)
    await shows(o.v)
    expect(o.v.errors).toEqual([])
    await o.v.ctx.close()
  })

/** a command that has to name the end that is not known, by what is selected */
const waits: [string, (v: Viewer) => Promise<unknown>, (v: Viewer) => Promise<unknown>][] = [
  ['fill down a column', (v) => column(v, 'B').click(), (v) => v.page.keyboard.press('ControlOrMeta+d')],
  ['fill right the columns', async (v) => {
    await column(v, 'B').click()
    await v.page.keyboard.press('Shift+ArrowRight')
  }, (v) => v.page.keyboard.press('ControlOrMeta+r')],
  ['merge a column', (v) => column(v, 'B').click(), (v) => menu(v, column(v, 'B'), 'Merge cells')],
  ['paste one value into a column', (v) => column(v, 'B').click(), (v) => paste(v, 'x')],
  ['paste one value into a row', (v) => row(v, 3).click(), (v) => paste(v, 'x')],
  ['delete the columns of the whole sheet', (v) => v.page.keyboard.press('ControlOrMeta+a'), async (v) => menu(v, await cellAt(v, 'B3'), /^Delete columns/)],
  ['delete the rows of the whole sheet', (v) => v.page.keyboard.press('ControlOrMeta+a'), async (v) => menu(v, await cellAt(v, 'B3'), /^Delete rows/)],
]

for (const [name, select, act] of waits)
  test(`while the sheet loads, it says to wait: ${name}`, async () => {
    const o = await open()
    await select(o.v)
    await act(o.v)
    await o.v.page.waitForFunction(() => [...document.querySelectorAll('.de-toast')].some((e) => e.textContent!.includes('still loading')))
    await loaded(o)
    await o.v.page.keyboard.press('ControlOrMeta+Home')
    await cells(o.v, { A1: 'id', B1: 'amount', C1: 'note', A3: '2', B3: '7', C3: 'order 2' })
    expect(await o.v.page.locator('.de-save-dirty').count()).toBe(0)
    expect(o.v.errors).toEqual([])
    await o.v.ctx.close()
  })

test('a selection made by cells is one of cells, though a header was picked first and it ends on the last row', async () => {
  const v = await viewer({ src: 'gen/s.csv', name: 's.csv', editable: true }, { viewport: { width: 1000, height: 600 }, setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body: Buffer.from('a,b,c\n1,2,3\n4,5,6\n') })) })
  const bold = () => v.btn('Bold').getAttribute('aria-pressed')
  await column(v, 'B').click()
  const last = await v.cellPoint('C3')
  await v.page.keyboard.down('Shift')
  await v.page.mouse.click(last.x, last.y)
  await v.page.keyboard.up('Shift')
  await v.page.keyboard.press('ControlOrMeta+b')
  await v.clickCell('B3')
  await v.page.waitForFunction(() => document.querySelector('button[aria-label^="Bold"]')?.getAttribute('aria-pressed') === 'true')
  // (below the data: whole columns made bold would have it bold)
  await v.clickCell('B6')
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'B6')
  await v.page.waitForTimeout(300)
  expect(await bold()).toBe('false')
  expect(v.errors).toEqual([])
})

const tabs = (v: Viewer) => v.page.locator('.de-tabs .de-tab[role=tab]')

test('another sheet shown, and back, while the sheet loads: the whole column picked is still the whole column', async () => {
  const rows = Array.from({ length: ROWS }, (_, i) => [String(i + 1), '7'])
  const o = await openStalled('two.xlsx', Buffer.from(await (await sheetsToXlsx([{ name: 'One', rows }, { name: 'Two', rows: [['other']] }])).arrayBuffer()))
  const v = o.v
  await column(v, 'B').click()
  await tabs(v).filter({ hasText: 'Two' }).click()
  await cells(v, { A1: 'other' })
  await tabs(v).filter({ hasText: 'One' }).click()
  await loaded(o)
  await v.page.waitForFunction((n) => document.querySelector('.de-fx-ref')?.textContent === `B1:B${n}`, ROWS)
  expect(v.errors).toEqual([])
})

test('a sheet added while it loads is added once it is read', async () => {
  const o = await open()
  const v = o.v
  await column(v, 'B').click()
  await v.page.locator('.de-tab-add').click()
  await loaded(o)
  await tabs(v).nth(1).waitFor()
  await tabs(v).first().click()
  await v.page.waitForFunction((n) => document.querySelector('.de-fx-ref')?.textContent === `B1:B${n}`, ROWS)
  await cells(v, { A1: 'id', B2: '7' })
  expect(v.errors).toEqual([])
})

test('the sheet deleted while it loads, and another file opened while it loads with a search under way: nothing fails', async () => {
  const o = await open()
  const v = o.v
  await column(v, 'B').click()
  await v.page.locator('.de-tab-add').click()
  await tabs(v).first().click({ button: 'right' })
  await v.page.locator('.de-ctx').getByText('Delete sheet').click()
  await v.page.getByRole('button', { name: 'Delete', exact: true }).click()
  await loaded(o)
  expect(v.errors).toEqual([])
  await v.ctx.close()

  const p = await open()
  await column(p.v, 'B').click()
  await p.v.page.keyboard.press('ControlOrMeta+f')
  await p.v.page.locator('.de-find input').first().fill('order')
  await p.v.page.route('**/gen/other.csv', (r) => r.fulfill({ body: Buffer.from('other,file\n1,2\n') }))
  await p.v.page.evaluate(() => (window as any).__setProps({ src: 'gen/other.csv', name: 'other.csv' }))
  await p.rest()
  await p.v.waitShown('A1', 'other')
  await p.v.page.waitForTimeout(500)
  expect(p.v.errors).toEqual([])
})
