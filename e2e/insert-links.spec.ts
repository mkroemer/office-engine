/** #413: a link is put in, edited and taken off with Ctrl+K, the toolbar and the menu: in a sheet and in the text of a slide */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { bareDocx, para } from '../test/docx-builder'
import { book, rows } from '../test/xlsx-builder'
import { SAMPLES, useBrowser, viewer, type Params, type Viewer } from './harness'

useBrowser()

const sheet = async (tail = '') => book({ sheets: [{ name: 'Data', rows: rows([['Site', 'Two'], [1, 2]]), tail }, { name: 'Other', rows: rows([[1], [2]]) }] })
const openSheet = async (params: Params = {}, tail = '', viewport = { width: 1500, height: 600 }) =>
  viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await (await sheet(tail)).arrayBuffer()).toString('base64')}`, type: 'xlsx', editable: true, onSave: true, ...params }, { viewport })
const field = (v: Viewer) => v.page.locator('.de-dialog input')
const answer = async (v: Viewer, text: string) => {
  await field(v).fill(text)
  await v.page.keyboard.press('Enter')
  await field(v).waitFor({ state: 'detached' })
}
/** the links of the saved part, each with where it leads */
const savedLinks = async (v: Viewer, part: string) => {
  const z = unzipSync(new Uint8Array((await v.save()).bytes))
  const at = part.replace(/([^/]+)$/, '_rels/$1.rels')
  const rels = z[at] ? strFromU8(z[at]) : ''
  const to = (id: string) => /Target="([^"]*)"/.exec(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`).exec(rels)?.[0] ?? '')?.[1]
  return [...strFromU8(z[part]).matchAll(/<(?:a:hlinkClick|hyperlink) [^>]*>/g)].map(([x]) => [/ref="([^"]*)"/.exec(x)?.[1], to(/r:id="([^"]*)"/.exec(x)?.[1] ?? '-') ?? /location="([^"]*)"/.exec(x)?.[1]].filter(Boolean).join(' '))
}
const SHEET = 'xl/worksheets/sheet1.xml'
const menuAt = async (v: Viewer, ref: string) => {
  const { x, y } = await v.cellPoint(ref)
  await v.page.mouse.click(x, y, { button: 'right' })
}
const card = (v: Viewer) => v.page.locator('.de-linkcard')

test('a sheet: Ctrl+K puts a link in, edits it and takes it off; the keys are the grid’s again; Undo', async () => {
  const v = await openSheet()
  await v.clickCell('A1')
  await v.page.keyboard.press('ControlOrMeta+k')
  await answer(v, 'site.test/a')
  await card(v).waitFor()
  expect(await card(v).locator('a').getAttribute('href')).toBe('https://site.test/a')
  expect(await v.shown('A1')).toBe('Site')
  expect(await savedLinks(v, SHEET)).toEqual(['A1 https://site.test/a'])
  // the pencil of the card: the same dialog, with the address
  await card(v).getByTitle('Edit link').click()
  expect(await field(v).inputValue()).toBe('https://site.test/a')
  await answer(v, '#Other!A2')
  await card(v).locator('.de-linkcard-goto').waitFor()
  expect(await savedLinks(v, SHEET)).toEqual(['A1 Other!A2'])
  await v.page.keyboard.press('ControlOrMeta+k')
  expect(await field(v).inputValue()).toBe('#Other!A2')
  await v.page.locator('.de-dialog button', { hasText: 'Remove' }).click()
  await card(v).waitFor({ state: 'detached' })
  expect(await savedLinks(v, SHEET)).toEqual([])
  await v.page.keyboard.press('Control+z')
  await card(v).waitFor()
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.type('x')
  await v.page.keyboard.press('Enter')
  await v.waitShown('B1', 'x')
  expect(v.errors).toEqual([])
})

test('a sheet: a link that is too long, and one more than a sheet takes, are refused with the reason; typed, both stay text', async () => {
  // (too large for an address of its own)
  const body = Buffer.from(await (await sheet(`<hyperlinks>${Array.from({ length: 65_530 }, (_, i) => `<hyperlink ref="F${i + 1}" location="B2"/>`).join('')}</hyperlinks>`)).arrayBuffer())
  const v = await viewer({ src: 'gen/full.xlsx', name: 'full.xlsx', editable: true, onSave: true }, { viewport: { width: 1500, height: 600 }, setup: (v) => v.ctx.route('**/gen/*', (r) => r.fulfill({ body })) })
  const long = 'https://site.test/'.padEnd(3000, 'a')
  await v.clickCell('A1')
  await v.page.keyboard.press('ControlOrMeta+k')
  await answer(v, long)
  expect(await v.toast()).toBe('This link is too long: Excel takes 2,079 characters at most')
  await v.page.keyboard.press('ControlOrMeta+k')
  await answer(v, 'site.test')
  await v.page.waitForFunction(() => document.querySelector('.de-toast')?.textContent?.includes('Too many links: a sheet takes 65,530 at most'))
  await v.clickCell('A4')
  await v.page.keyboard.type('www.site.test')
  await v.page.keyboard.press('Enter')
  await v.waitShown('A4', 'www.site.test')
  expect((await savedLinks(v, SHEET)).filter((x) => !x.startsWith('F'))).toEqual([])
  // (what the worker refuses is a line of the console, too)
  expect(v.errors.filter((x) => !x.includes('Too many links'))).toEqual([])
})

test('a sheet: the menu and the toolbar; an empty cell gets the address as its text; one that cannot be used is refused', async () => {
  const v = await openSheet()
  await v.clickCell('B3')
  await v.btn('Insert link (Ctrl+K)').click()
  await answer(v, 'ann@mail.test')
  await v.waitShown('B3', 'ann@mail.test')
  await menuAt(v, 'B3')
  await v.page.locator('.de-ctx button', { hasText: 'Remove link' }).click()
  await menuAt(v, 'A2')
  await v.page.locator('.de-ctx button', { hasText: 'Insert link…' }).click()
  await answer(v, 'javascript:alert(1)')
  expect(await v.toast()).toContain('cannot be used')
  await v.page.keyboard.press('ControlOrMeta+k')
  await field(v).waitFor()
  await v.page.keyboard.press('Escape')
  await field(v).waitFor({ state: 'detached' })
  // the menu is taller than this window: it stays in it, and its last entry is come to with the arrows
  await menuAt(v, 'A2')
  await v.page.locator('.de-ctx').waitFor()
  await v.page.keyboard.press('ArrowUp')
  await v.page.waitForFunction(() => {
    const [menu, last] = [document.querySelector('.de-ctx')!, [...document.querySelectorAll('.de-ctx button')].at(-1)!].map((e) => e.getBoundingClientRect())
    return menu.top >= 0 && menu.bottom <= innerHeight && last.bottom <= innerHeight
  })
  await v.page.keyboard.press('Escape')
  expect(await savedLinks(v, SHEET)).toEqual([])
  expect(v.errors).toEqual([])
})

test('a sheet: several ranges get the link together and lose it together, each one step of Undo; an address typed in all of them too', async () => {
  const v = await openSheet()
  const pick = async () => {
    await v.clickCell('A1')
    // (not below A1: the card of its link is there)
    const { x, y } = await v.cellPoint('C1')
    await v.page.keyboard.down('Control')
    await v.page.mouse.click(x, y)
    await v.page.keyboard.up('Control')
  }
  await pick()
  await v.page.keyboard.press('ControlOrMeta+k')
  await answer(v, 'site.test')
  expect((await savedLinks(v, SHEET)).sort()).toEqual(['A1 https://site.test', 'C1 https://site.test'])
  await v.page.keyboard.press('Control+z')
  expect(await savedLinks(v, SHEET)).toEqual([])
  await v.page.keyboard.press('Control+y')
  expect((await savedLinks(v, SHEET)).length).toBe(2)
  await pick()
  await v.page.keyboard.press('ControlOrMeta+k')
  await v.page.locator('.de-dialog button', { hasText: 'Remove' }).click()
  expect(await savedLinks(v, SHEET)).toEqual([])
  await v.page.keyboard.press('Control+z')
  expect((await savedLinks(v, SHEET)).length).toBe(2)
  await v.clickCell('A4')
  const { x, y } = await v.cellPoint('C5')
  await v.page.keyboard.down('Control')
  await v.page.mouse.click(x, y)
  await v.page.keyboard.up('Control')
  await v.page.keyboard.type('www.site.test')
  await v.page.keyboard.press('Control+Enter')
  await v.waitShown('A4', 'www.site.test')
  expect((await savedLinks(v, SHEET)).filter((l) => l.includes('www')).sort()).toEqual(['A4 https://www.site.test', 'C5 https://www.site.test'])
})

test('a sheet: an address typed into a cell is saved as its link; not one after an apostrophe', async () => {
  const v = await openSheet()
  await v.typeCell('A4', 'www.site.test')
  await v.typeCell('A5', "'www.site.test")
  await v.typeCell('A6', 'ann@mail.test')
  await v.waitShown('A6', 'ann@mail.test')
  expect(await savedLinks(v, SHEET)).toEqual(['A4 https://www.site.test', 'A6 mailto:ann@mail.test'])
})

test('a sheet that is read has no such command; its keys stay the browser’s', async () => {
  const v = await openSheet({ editable: false })
  await v.clickCell('A1')
  await v.page.keyboard.press('ControlOrMeta+k')
  await v.page.waitForTimeout(150)
  expect(await field(v).count()).toBe(0)
})

const p = (runs: string) => `<a:p>${runs}</a:p>`
const run = (text: string, kids = '') => `<a:r><a:rPr lang="en-US" sz="1800">${kids}</a:rPr><a:t>${text}</a:t></a:r>`
function deck(paras: string): Buffer {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  const box =
    '<p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="6000000" cy="2400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
    `<p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody></p:sp>`
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + box + xml.slice(xml.indexOf('</p:spTree>')))
  return Buffer.from(zipSync(z))
}
const openDeck = async (paras: string) => {
  const v = await viewer({ src: 'gen/links.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/links.pptx', (r) => r.fulfill({ body: deck(paras) })) })
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-top="2"]').click({ position: { x: 20, y: 14 } })
  await v.page.locator('.de-txt-edit').waitFor()
  return v
}
const SLIDE = 'ppt/slides/slide1.xml'
const text = (v: Viewer) => v.page.locator('.de-txt-edit').innerText()

test('a slide: the selected text gets a link, a caret in it means all of it, and it is taken off; Undo', async () => {
  const v = await openDeck(p(run('See our site now')))
  await v.page.keyboard.press('Home')
  for (let i = 0; i < 4; i++) await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.down('Shift')
  for (let i = 0; i < 8; i++) await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.up('Shift')
  await v.page.keyboard.press('ControlOrMeta+k')
  await answer(v, 'site.test')
  expect(await savedLinks(v, SLIDE)).toEqual(['https://site.test'])
  // the caret in the link: its address, the whole of it changed
  await v.page.locator('.de-txt-edit [data-pa="0"]').click({ position: { x: 60, y: 10 } })
  await v.btn('Edit link (Ctrl+K)').click()
  expect(await field(v).inputValue()).toBe('https://site.test')
  await answer(v, 'https://new.test')
  expect(await savedLinks(v, SLIDE)).toEqual(['https://new.test'])
  await v.page.keyboard.press('ControlOrMeta+k')
  await v.page.locator('.de-dialog button', { hasText: 'Remove' }).click()
  expect(await savedLinks(v, SLIDE)).toEqual([])
  await v.page.keyboard.press('Control+z')
  expect(await savedLinks(v, SLIDE)).toEqual(['https://new.test'])
  expect((await text(v)).trim()).toBe('See our site now')
  expect(v.errors).toEqual([])
})

test('the address it has already, given again, is no step of Undo, and typing goes on at the caret', async () => {
  const v = await openDeck(p(run('See our site')))
  await v.page.keyboard.press('End')
  await v.page.keyboard.press('Control+a')
  await v.page.keyboard.press('ControlOrMeta+k')
  await answer(v, 'site.test')
  await v.page.keyboard.press('End')
  await v.page.keyboard.press('ControlOrMeta+k')
  await answer(v, 'https://site.test')
  await v.page.waitForFunction(() => !!document.activeElement?.closest('.de-txt-edit') && getSelection()!.anchorOffset > 0)
  await v.page.keyboard.press('Control+z')
  await v.page.waitForTimeout(300)
  expect(await savedLinks(v, SLIDE)).toEqual([])
  expect(v.errors).toEqual([])
  const x = await openSheet()
  await x.clickCell('B2')
  await x.page.keyboard.press('Control+Space')
  await x.page.keyboard.press('ControlOrMeta+k')
  await answer(x, 'site.test')
  expect(await x.toast()).toContain('10,000')
  expect(await savedLinks(x, SHEET)).toEqual([])
  await x.clickCell('A1')
  for (const text of ['site.test', 'https://site.test']) {
    await x.page.keyboard.press('ControlOrMeta+k')
    await answer(x, text)
  }
  await card(x).waitFor()
  await x.page.keyboard.press('Control+z')
  await card(x).waitFor({ state: 'detached' })
})

test('a slide: with nothing selected the address is put in, and what is typed after it is no link; one refused says why', async () => {
  const v = await openDeck(p(run('Mail: ')))
  await v.page.keyboard.press('End')
  await v.page.keyboard.press('ControlOrMeta+k')
  await answer(v, 'ann@mail.test')
  await v.page.keyboard.type(' or call')
  expect((await text(v)).trim()).toBe('Mail: ann@mail.test or call')
  expect(await savedLinks(v, SLIDE)).toEqual(['mailto:ann@mail.test'])
  const z = unzipSync(new Uint8Array((await v.save()).bytes))
  expect(strFromU8(z[SLIDE])).toMatch(/<a:rPr[^>]*(?:\/>|>(?:(?!hlinkClick).)*?<\/a:rPr>)<a:t[^>]*> or call</)
  await v.page.keyboard.press('ControlOrMeta+k')
  await answer(v, 'javascript:alert(1)')
  expect(await v.toast()).toContain('cannot be used')
  expect(v.errors).toEqual([])
})

test('a slide: a link to another slide has no address to show; left as it is it stays, with the caret where it was; it is replaced and taken off', async () => {
  const jump = '<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="" action="ppaction://hlinkshowjump?jump=lastslide"/>'
  const v = await openDeck(p(run('Jump there', jump) + run(' and more')))
  const xml = async () => strFromU8(unzipSync(new Uint8Array((await v.save()).bytes))[SLIDE])
  await v.page.keyboard.press('Home')
  await v.page.keyboard.press('ArrowRight')
  for (const [key, typed] of [['Enter', 'X'], ['Escape', 'Y']]) {
    await v.page.keyboard.press('ControlOrMeta+k')
    expect(await field(v).inputValue()).toBe('')
    await v.page.keyboard.press(key)
    await field(v).waitFor({ state: 'detached' })
    await v.page.waitForFunction(() => !!document.activeElement?.closest('.de-txt-edit') && getSelection()!.anchorOffset > 0)
    await v.page.keyboard.type(typed)
  }
  expect(await xml()).toMatch(/hlinkshowjump.*<a:t>JXYump there</)
  await v.page.keyboard.press('ControlOrMeta+k')
  await answer(v, 'docs/plan.pdf')
  expect(await savedLinks(v, SLIDE)).toEqual(['docs/plan.pdf'])
  await v.page.keyboard.press('ControlOrMeta+k')
  await answer(v, '')
  expect(await savedLinks(v, SLIDE)).toEqual([])
  expect(await xml()).toContain('JXYump there')
  expect(v.errors).toEqual([])
})

/** links of a file with targets that read as something else when they are typed */
const TARGETS = ['files.old/report.xlsx', 'sub.dir/a.pdf', 'v1.2/plan.docx', '../x.xlsx', '\\\\server\\share\\x.xlsx', 'mailto:ann@site.test?subject=two%20words', 'https://site.test/my page', 'https://site.test/'.padEnd(3000, 'a'), 'javascript:alert(1)']
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'

test('a sheet: Apply without a change leaves every link of the file as it is, and is no step of Undo', async () => {
  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${TARGETS.map((t, i) => `<Relationship Id="rId${i + 1}" Type="${REL}" Target="${t}" TargetMode="External"/>`).join('')}</Relationships>`
  const tail = `<hyperlinks>${TARGETS.map((_, i) => `<hyperlink ref="A${i + 1}" r:id="rId${i + 1}" tooltip="tip" display="shown"/>`).join('')}<hyperlink ref="A10" location="Other!A2"/></hyperlinks>`
  const file = await book({ sheets: [{ name: 'Data', rows: rows(Array.from({ length: 10 }, (_, i) => ['t' + i])), tail }, { name: 'Other', rows: rows([[1], [2]]) }], parts: { 'xl/worksheets/_rels/sheet1.xml.rels': relsXml } })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, type: 'xlsx', editable: true, onSave: true }, { viewport: { width: 1500, height: 800 } })
  const undo = v.btn('Undo (Ctrl+Z)')
  for (let i = 0; i < 10; i++) {
    await v.page.keyboard.press('Escape')
    await v.clickCell('C1')
    await v.page.keyboard.press('ArrowLeft')
    await v.page.keyboard.press('ArrowLeft')
    for (let k = 0; k < i; k++) await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.press('ControlOrMeta+k')
    await field(v).waitFor()
    expect(await field(v).inputValue()).toBe(TARGETS[i] ?? '#Other!A2')
    await v.page.keyboard.press('Enter')
    await field(v).waitFor({ state: 'detached' })
  }
  // two cells with different links: the first one's address is not spread over the other
  await v.clickCell('C1')
  await v.page.keyboard.press('ArrowLeft')
  await v.page.keyboard.press('ArrowLeft')
  await v.page.keyboard.press('Shift+ArrowDown')
  await v.page.keyboard.press('ControlOrMeta+k')
  await field(v).waitFor()
  await v.page.keyboard.press('Enter')
  await field(v).waitFor({ state: 'detached' })
  expect(await undo.isDisabled()).toBe(true)
  // another file in the folder stays a file; the tip and the `display` of the link stay
  await v.clickCell('C1')
  await v.page.keyboard.press('ArrowLeft')
  await v.page.keyboard.press('ArrowLeft')
  await v.page.keyboard.press('ControlOrMeta+k')
  await answer(v, 'files.old/report2.xlsx')
  const z = unzipSync(new Uint8Array((await v.save()).bytes))
  const xml = strFromU8(z[SHEET])
  const rels = strFromU8(z['xl/worksheets/_rels/sheet1.xml.rels'])
  expect(xml).toMatch(/<hyperlink ref="A1"[^>]*(tooltip="tip"[^>]*display="shown"|display="shown"[^>]*tooltip="tip")/)
  expect(rels).toContain('Target="files.old/report2.xlsx"')
  for (const t of TARGETS.slice(1)) expect(rels).toContain(`Target="${t}"`)
  expect(v.errors).toEqual([])
})

test('a slide: Apply without a change leaves the link of a file as it is, and is no step of Undo', async () => {
  const z = unzipSync(new Uint8Array(deck(p(run('Report', '<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId900" tooltip="tip"/>') + run(' text')))))
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', `<Relationship Id="rId900" Type="${REL}" Target="files.old/report.xlsx" TargetMode="External"/></Relationships>`))
  const v = await viewer({ src: 'gen/links.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/links.pptx', (r) => r.fulfill({ body: Buffer.from(zipSync(z)) })) })
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-top="2"]').click({ position: { x: 20, y: 14 } })
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('Home')
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.press('ControlOrMeta+k')
  expect(await field(v).inputValue()).toBe('files.old/report.xlsx')
  await v.page.keyboard.press('Enter')
  await field(v).waitFor({ state: 'detached' })
  // (in the text the button is always on: what is left to undo is seen outside)
  await v.page.waitForFunction(() => !!document.activeElement?.closest('.de-txt-edit'))
  await v.page.keyboard.press('Escape')
  await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  await v.page.waitForTimeout(500)
  expect(await v.btn('Undo (Ctrl+Z)').isDisabled()).toBe(true)
  expect(await savedLinks(v, SLIDE)).toEqual(['files.old/report.xlsx'])
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-top="2"]').click({ position: { x: 20, y: 14 } })
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('Home')
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.press('ControlOrMeta+k')
  await answer(v, 'files.old/report2.xlsx')
  expect(await savedLinks(v, SLIDE)).toEqual(['files.old/report2.xlsx'])
  expect(v.errors).toEqual([])
})

test('a document: Apply without a change is no step of Undo', async () => {
  const link = `<w:p><w:hyperlink r:id="rId900"><w:r><w:t>Report</w:t></w:r></w:hyperlink></w:p>`
  const z = unzipSync(new Uint8Array(await (await bareDocx(link + para('end'))).arrayBuffer()))
  const rels = 'word/_rels/document.xml.rels'
  z[rels] = strToU8((z[rels] ? strFromU8(z[rels]) : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>').replace('</Relationships>', `<Relationship Id="rId900" Type="${REL}" Target="files.old/report.xlsx" TargetMode="External"/></Relationships>`))
  const v = await viewer({ src: 'gen/links.docx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/links.docx', (r) => r.fulfill({ body: Buffer.from(zipSync(z)) })) })
  await v.selectText('Repo', 'end')
  await v.page.keyboard.press('ControlOrMeta+k')
  expect(await field(v).inputValue()).toBe('files.old/report.xlsx')
  await v.page.keyboard.press('Enter')
  await field(v).waitFor({ state: 'detached' })
  await v.page.waitForTimeout(300)
  expect(await v.btn('Undo (Ctrl+Z)').isDisabled()).toBe(true)
  expect(strFromU8(unzipSync(new Uint8Array((await v.save()).bytes))[rels])).toContain('Target="files.old/report.xlsx"')
  expect(v.errors).toEqual([])
})

test('a CSV file: the dialog says that the file keeps no links', async () => {
  const v = await viewer({ src: 'data:text/csv,Site,Two', name: 'a.csv', editable: true, onSave: true })
  await v.clickCell('A1')
  await v.page.keyboard.press('ControlOrMeta+k')
  await field(v).waitFor()
  expect(await v.page.locator('.de-dialog').innerText()).toContain('keeps no links')
  await answer(v, 'site.test')
  await card(v).waitFor()
})
