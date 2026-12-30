/**
 * #1175: what an open box is about stays what it was opened for, whoever changes the document meanwhile: a comment being
 * written, Data validation, Format cells, the list of a filter. With that gone, it says so
 */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { strFromU8, unzipSync } from 'fflate'
import { bareDocx, para } from '../test/docx-builder'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 24_000 + Math.floor(Math.random() * 1000)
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

/** Ann and Bob in a room with this file */
async function pair(name: string, body: BodyInit) {
  const id = `f${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body, headers: { 'X-File-Name': name } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name, collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true })
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  return [await join('Ann'), await join('Bob')] as const
}
const clean = (...all: Viewer[]) => {
  for (const v of all) expect(v.errors).toEqual([])
}
const comment = async (v: Viewer, text: string) => {
  await v.page.keyboard.press('ControlOrMeta+Alt+KeyM')
  await draft(v).waitFor()
  await v.page.keyboard.type(text)
}
const draft = (v: Viewer) => v.page.locator('.de-cm-draft textarea')
const quote = (v: Viewer) => v.page.locator('.de-cm-draft .de-cm-quote')
const unplaced = (v: Viewer) => v.page.locator('.de-cm-draft .de-cm-unplaced')
const post = async (v: Viewer) => {
  await draft(v).press('Enter')
  await v.waitEvent('comment', 1)
}

// ---- a sheet ----
const FILTER = '<autoFilter ref="A1:C6"/>'
const sheets = (tail = '') => book({ sheets: [{ name: 'Data', rows: rows(Array.from({ length: 6 }, (_, r) => ['A', 'B', 'C'].map((c) => c + (r + 1)))), tail }, { name: 'Other', rows: rows([['x']]) }] })
const part = async (v: Viewer, name: string) => {
  const zip = unzipSync(new Uint8Array((await v.save()).bytes))
  const path = Object.keys(zip).find((x) => x.includes(name))
  return path ? strFromU8(zip[path]) : ''
}
const change = async (v: Viewer, ref: string, item: string) => {
  await v.clickCell(ref)
  await v.pick('Insert, delete or hide rows & columns', item)
}

test('a sheet: a comment being written goes with its cell, whoever puts rows in', async () => {
  const [ann, bob] = await pair('a.xlsx', await sheets())
  await ann.clickCell('B3')
  await comment(ann, 'which one?')
  await change(bob, 'A1', 'Insert row above')
  await ann.waitShown('B4', 'B3')
  await quote(ann).getByText('Data!B4').waitFor()
  // (and the writer themself, beside the open box)
  await change(ann, 'A1', 'Insert row above')
  await ann.waitShown('B5', 'B3')
  expect(await quote(ann).innerText()).toBe('Data!B5')
  await post(ann)
  expect(await part(ann, 'threadedComment')).toContain('ref="B5"')
  clean(ann, bob)
})

test('a sheet: with its row deleted, the comment has to be placed again', async () => {
  const [ann, bob] = await pair('a.xlsx', await sheets())
  await ann.clickCell('B3')
  await comment(ann, 'which one?')
  await change(bob, 'A3', 'Delete row(s)')
  await unplaced(ann).waitFor()
  await draft(ann).press('Enter')
  expect(await draft(ann).inputValue()).toBe('which one?')
  expect(await ann.events('comment')).toEqual([])
  clean(ann, bob)
})

test('a sheet: Data validation and Format cells are given to the cells they were opened for', async () => {
  const [ann, bob] = await pair('a.xlsx', await sheets())
  const box = ann.page.locator('.de-dialog')
  await ann.clickCell('B3')
  await ann.btn('Data validation').click()
  await box.waitFor()
  await change(bob, 'A1', 'Insert row above')
  await box.getByText('List of values for B4').waitFor()
  await box.locator('textarea').fill('Yes\nNo')
  await box.locator('.de-btn-primary').click()
  await box.waitFor({ state: 'detached' })
  await ann.clickCell('C3')
  await ann.page.keyboard.press('Control+1')
  const cells = ann.page.getByRole('dialog', { name: 'Format cells' })
  await cells.getByRole('tab', { name: 'Font' }).click()
  await cells.getByLabel('Bold').check()
  await change(bob, 'A1', 'Insert column left')
  await ann.waitShown('D3', 'C2')
  await cells.getByRole('button', { name: 'OK' }).click()
  await cells.waitFor({ state: 'detached' })
  const xml = await part(ann, 'worksheets/sheet1.xml')
  expect(xml).toMatch(/<dataValidation [^>]*sqref="C4"/)
  const styled = [...xml.matchAll(/<c r="([A-Z]+\d+)"[^>]* s="[1-9]\d*"/g)].map((m) => m[1])
  expect(styled).toEqual(['D3'])
  // the cells deleted: the dialog closes and says so
  await ann.clickCell('C4')
  await ann.btn('Data validation').click()
  await box.waitFor()
  await change(bob, 'A4', 'Delete row(s)')
  await box.waitFor({ state: 'detached' })
  expect(await ann.toast()).toBe('Nothing was changed: the cells that were selected are no longer there')
  clean(ann, bob)
})

test('a sheet: the list of a filter stays that of its column, with what is ticked in it', async () => {
  const [ann, bob] = await pair('a.xlsx', await sheets(FILTER))
  const card = ann.page.locator('.de-filtercard')
  await ann.page.locator('.de-filter-btn[data-filter-col="1"]').click()
  await card.locator('.de-filtercard-item', { hasText: 'B4' }).locator('input').click()
  await change(bob, 'A1', 'Insert column left')
  await ann.waitShown('C2', 'B2')
  expect(await card.locator('.de-filtercard-item', { hasText: 'B4' }).locator('input').isChecked()).toBe(false)
  await card.locator('.de-btn-primary').click()
  await card.waitFor({ state: 'detached' })
  await ann.page.waitForFunction(() => ![...document.querySelectorAll('.de-cell')].some((x) => x.textContent === 'B4'))
  expect(await part(ann, 'worksheets/sheet1.xml')).toMatch(/<filterColumn colId="1">/)
  clean(ann, bob)
})

// ---- a document ----
const marked = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-pages [data-cm]')].map((e) => e.textContent).join(''))

test('a document: words typed before the text, by either, are not commented; what the box quotes is what is', async () => {
  const [ann, bob] = await pair('a.docx', await bareDocx(para('This document shows it') + para('end')))
  await ann.selectText('document shows')
  await comment(ann, 'which one?')
  await bob.selectText('This', 'start')
  await bob.page.keyboard.type('Now ')
  await ann.page.locator('.de-pages', { hasText: 'Now This' }).waitFor()
  await ann.selectText('This', 'end')
  await ann.page.keyboard.type(' new')
  await ann.selectText('document', 'end')
  await ann.page.keyboard.type('s')
  await quote(ann).getByText('documents shows').waitFor()
  await post(ann)
  await ann.page.locator('.de-pages [data-cm]').first().waitFor()
  expect(await marked(ann)).toBe('documents shows')
  await bob.page.locator('.de-pages [data-cm]').first().waitFor()
  expect(await marked(bob)).toBe('documents shows')
  clean(ann, bob)
})

test('a document: the text typed over by someone else, the comment has to be placed again', async () => {
  const [ann, bob] = await pair('a.docx', await bareDocx(para('This document shows it') + para('end')))
  await ann.selectText('document')
  await comment(ann, 'which one?')
  await bob.selectText('document')
  await bob.page.keyboard.type('dent')
  await unplaced(ann).waitFor()
  await draft(ann).press('Enter')
  expect(await ann.events('comment')).toEqual([])
  clean(ann, bob)
})
