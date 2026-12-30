/** #413: in a room, a link goes to what was selected, where that is when the dialog is applied; with that gone, the dialog closes and says so */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { bareDocx, para } from '../test/docx-builder'
import { book, rows } from '../test/xlsx-builder'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 23_000 + Math.floor(Math.random() * 1000)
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
  const id = `l${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body, headers: { 'X-File-Name': name } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name, collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true })
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  return [await join('Ann'), await join('Bob')] as const
}
const field = (v: Viewer) => v.page.locator('.de-dialog input')
const ask = async (v: Viewer) => {
  await v.page.keyboard.press('ControlOrMeta+k')
  await field(v).waitFor()
}
const answer = async (v: Viewer, text: string) => {
  await field(v).fill(text)
  await v.page.keyboard.press('Enter')
  await field(v).waitFor({ state: 'detached' })
}
const gone = async (v: Viewer) => {
  await field(v).waitFor({ state: 'detached', timeout: 10_000 })
  expect(await v.toast()).toBe('The link was not changed: what was selected is no longer there')
}

// ---- a sheet ----
const sheets = (tail = '') => book({ sheets: [{ name: 'Data', rows: rows(Array.from({ length: 6 }, (_, r) => ['A', 'B', 'C'].map((c) => c + (r + 1)))), tail }, { name: 'Other', rows: rows([['x']]) }] })
const linked = async (v: Viewer) => {
  const xml = strFromU8(unzipSync(new Uint8Array((await v.save()).bytes))['xl/worksheets/sheet1.xml'])
  return [...xml.matchAll(/<hyperlink ref="([^"]*)"/g)].map((m) => m[1]).sort()
}
const rowMenu = async (v: Viewer, ref: string, item: string) => {
  await v.clickCell(ref)
  await v.pick('Insert, delete or hide rows & columns', item)
}

test('a sheet: a row put in above while the dialog is open, for one cell and for two ranges', async () => {
  const [ann, bob] = await pair('a.xlsx', await sheets())
  await ann.clickCell('B3')
  await ask(ann)
  await rowMenu(bob, 'A1', 'Insert row above')
  await ann.waitShown('B4', 'B3')
  await answer(ann, 'site.test')
  expect(await linked(ann)).toEqual(['B4'])
  await ann.clickCell('A2')
  const { x, y } = await ann.cellPoint('C6')
  await ann.page.keyboard.down('ControlOrMeta')
  await ann.page.mouse.click(x, y)
  await ann.page.keyboard.up('ControlOrMeta')
  await ask(ann)
  await rowMenu(bob, 'A3', 'Insert row above')
  await ann.waitShown('C7', 'C5')
  await answer(ann, 'site.test')
  expect(await linked(ann)).toEqual(['A2', 'B5', 'C7'])
  for (const v of [ann, bob]) expect(v.errors).toEqual([])
})

test('a sheet: the row deleted, or the sheet: the dialog closes and says so', async () => {
  const [ann, bob] = await pair('a.xlsx', await sheets())
  await ann.clickCell('B3')
  await ask(ann)
  await rowMenu(bob, 'A3', 'Delete row(s)')
  await gone(ann)
  expect(await linked(ann)).toEqual([])
  await ann.clickCell('B3')
  await ask(ann)
  await bob.page.locator('.de-tab[role=tab]', { hasText: 'Data' }).click({ button: 'right' })
  await bob.page.locator('.de-ctx button', { hasText: 'Delete sheet' }).click()
  await bob.page.locator('[role=alertdialog] button', { hasText: 'Delete' }).click()
  await gone(ann)
  for (const v of [ann, bob]) expect(v.errors).toEqual([])
})

test('a sheet: the menu opened on a link takes that one off, and edits it, where it is by then', async () => {
  const [ann, bob] = await pair('a.xlsx', await sheets('<hyperlinks><hyperlink ref="B3" location="Other!A1"/><hyperlink ref="B2" location="Other!A2"/></hyperlinks>'))
  const menu = async (ref: string) => {
    const { x, y } = await ann.cellPoint(ref)
    await ann.page.mouse.click(x, y, { button: 'right' })
    await ann.page.locator('.de-ctx').waitFor()
  }
  await menu('B3')
  await rowMenu(bob, 'A1', 'Insert row above')
  await ann.waitShown('B4', 'B3')
  await ann.page.locator('.de-ctx button', { hasText: 'Remove link' }).click()
  expect(await linked(ann)).toEqual(['B3'])
  await menu('B3')
  await ann.page.locator('.de-ctx button', { hasText: 'Edit link' }).click()
  await field(ann).waitFor()
  await rowMenu(bob, 'A1', 'Insert row above')
  await ann.waitShown('B4', 'B2')
  await answer(ann, '#Other!A5')
  expect(await linked(ann)).toEqual(['B4'])
  for (const v of [ann, bob]) expect(v.errors).toEqual([])
})

// ---- a slide ----
function deck(): Buffer {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  const box = '<p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="6000000" cy="2400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>TARGET</a:t></a:r></a:p></p:txBody></p:sp>'
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + box + xml.slice(xml.indexOf('</p:spTree>')))
  return Buffer.from(zipSync(z))
}
const box = (v: Viewer) => v.page.locator('.de-slide-frame[data-slide="1"] [data-top="2"]')
const enter = async (v: Viewer) => {
  await box(v).click({ position: { x: 20, y: 14 } })
  await v.page.locator('.de-txt-edit').waitFor()
}

test('a slide: words typed in front of the selected text while the dialog is open are no part of the link; the box deleted: it closes', async () => {
  const [ann, bob] = await pair('a.pptx', new Uint8Array(deck()))
  await enter(ann)
  await ann.page.keyboard.press('ControlOrMeta+a')
  await ask(ann)
  await enter(bob)
  await bob.page.keyboard.press('Home')
  await bob.page.keyboard.type('new words ')
  await ann.page.waitForFunction(() => document.querySelector('.de-txt-edit')?.textContent?.includes('new words TARGET'))
  await answer(ann, 'site.test')
  const xml = strFromU8(unzipSync(new Uint8Array((await ann.save()).bytes))['ppt/slides/slide1.xml'])
  expect([...xml.matchAll(/<a:r>(?:(?!<\/a:r>).)*hlinkClick(?:(?!<\/a:r>).)*<a:t[^>]*>([^<]*)</g)].map((m) => m[1])).toEqual(['TARGET'])
  await ann.page.keyboard.press('ControlOrMeta+a')
  await ask(ann)
  await bob.page.keyboard.press('Escape')
  await bob.page.keyboard.press('Delete')
  await gone(ann)
  for (const v of [ann, bob]) expect(v.errors).toEqual([])
})

test('a slide: moved in the list while the dialog is open it is still linked; deleted, the dialog closes and does not come back', async () => {
  const [ann, bob] = await pair('a.pptx', new Uint8Array(deck()))
  const command = async (n: number, name: string) => {
    await bob.page.locator('.de-thumb').nth(n).click({ button: 'right' })
    await bob.page.getByRole('menuitem', { name }).click()
  }
  await enter(ann)
  await ann.page.keyboard.press('ControlOrMeta+a')
  await ask(ann)
  await command(0, 'Move slide down')
  await ann.page.locator('.de-slide-frame[data-slide="2"] .de-txt-edit').waitFor()
  await answer(ann, 'site.test')
  expect(strFromU8(unzipSync(new Uint8Array((await ann.save()).bytes))['ppt/slides/slide1.xml'])).toMatch(/hlinkClick(?:(?!<\/a:r>).)*TARGET/)
  await ann.page.keyboard.press('ControlOrMeta+a')
  await ask(ann)
  await command(1, 'Delete slide')
  await gone(ann)
  await ann.page.locator('.de-slide-frame[data-slide="1"] [data-sid]').first().dblclick()
  await ann.page.waitForTimeout(300)
  expect(await field(ann).count()).toBe(0)
  for (const v of [ann, bob]) expect(v.errors).toEqual([])
})

// ---- a document ----
test('a document: words typed in front of the selected text are no part of the link; the text deleted: the dialog closes', async () => {
  const [ann, bob] = await pair('a.docx', await bareDocx(para('TARGET end') + para('last')))
  await ann.selectText('TARGET')
  await ask(ann)
  await bob.selectText('TARGET', 'start')
  await bob.page.keyboard.type('new words ')
  await ann.page.waitForFunction(() => document.querySelector('.de-pages')!.textContent!.includes('new words TARGET'))
  await answer(ann, 'site.test')
  const links = async () => [...strFromU8(unzipSync(new Uint8Array((await ann.save()).bytes))['word/document.xml']).matchAll(/<w:hyperlink [^>]*>(.*?)<\/w:hyperlink>/g)].map((m) => m[1].replace(/<[^>]*>/g, ''))
  expect(await links()).toEqual(['TARGET'])
  await ann.selectText('last')
  await ask(ann)
  await bob.selectText('last')
  await bob.page.keyboard.press('Delete')
  await gone(ann)
  expect(await links()).toEqual(['TARGET'])
  for (const v of [ann, bob]) expect(v.errors).toEqual([])
})
