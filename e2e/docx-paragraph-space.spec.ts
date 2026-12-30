/** The space between two paragraphs on the page: the larger of the two, or both where the document says so (#665) */
import { expect, test } from 'bun:test'
import { bareDocx, item, listParts, para, table, wordPart, type DocxParts } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const ADD = '<w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat>'
const AUTO = 'w:beforeAutospacing="1" w:afterAutospacing="1"'
/** lines of exactly 20 pt: the places do not hang on the font */
const space = (attrs = '', more = '') => `<w:spacing ${attrs} w:line="400" w:lineRule="exact"/>${more}`
const pt = (before: number, after = 0) => `w:before="${before * 20}" w:after="${after * 20}"`
const line = (text: string, attrs = '', more = '') => para(text, `${more}${space(attrs)}`)
const two = line('one', pt(10, 15)) + line('two', pt(20))

const open = async (body: string, parts: DocxParts = {}, params = {}, saved?: Uint8Array | number[]) => {
  const b64 = Buffer.from(saved ? new Uint8Array(saved) : new Uint8Array(await (await bareDocx(body, parts)).arrayBuffer())).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', ...params }, { viewport: { width: 1200, height: 1300 } })
}
/** the room above each line of the text under the one before it, pt (`from`: lines from this one on) */
const gaps = (v: Viewer, sel = '.de-page .de-p') =>
  v.page.evaluate((sel) => {
    const tops = [...document.querySelectorAll<HTMLElement>(sel)].filter((p) => !p.querySelector('.de-p')).map((p) => {
      const r = document.createRange()
      // (the text, not the number before it)
      r.selectNodeContents(p.lastElementChild ?? p)
      return r.getBoundingClientRect().top
    })
    const k = 612 / document.querySelector('.de-page')!.getBoundingClientRect().width
    return tops.slice(1).map((y, i) => Math.round((y - tops[i]) * k - 20) + 0)
  }, sel)
/** the first and the last text of each page in view, and how many paragraphs it has */
const pages = (v: Viewer) =>
  v.page.evaluate(() => [...document.querySelectorAll('.de-page')].map((p) => [...p.querySelectorAll('.de-p')].map((x) => x.textContent!.trim())).map((t) => [t[0], t[t.length - 1], t.length]))

test('the larger of the two spaces, both where the document says so (#665)', async () => {
  for (const [parts, want] of [[{}, 20], [{ settings: '' }, 20], [{ settings: ADD }, 35]] as [DocxParts, number][]) {
    const v = await open(two, parts)
    expect(await gaps(v)).toEqual([want])
    expect(v.errors).toEqual([])
    await v.ctx.close()
  }
})

test('automatic spaces: none between the items of a list, nor at the top and the end of a cell (#665)', async () => {
  const parts = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')
  const it = (text: string) => item(text, 0, space(AUTO))
  const v = await open(line('a', AUTO) + it('b') + it('c') + line('d', AUTO), parts)
  expect(await gaps(v)).toEqual([14, 0, 14])
  await v.ctx.close()
  const cell = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${line('b', AUTO)}${line('c', AUTO)}</w:tc></w:tr></w:tbl>`
  const w = await open(line('a') + cell + line('d'))
  expect(await gaps(w)).toEqual([0, 14, 0])
})

test('in a header and a text box too (#665)', async () => {
  const box = `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:200pt;height:100pt"><v:textbox><w:txbxContent>${two}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`
  const v = await open(box, {
    files: { 'word/header1.xml': wordPart('hdr', two) },
    types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
    rels: '<Relationship Id="rH1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
    sectPr: '<w:headerReference w:type="default" r:id="rH1"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="360" w:footer="720" w:gutter="0"/>',
  })
  expect(await gaps(v, '.de-hf .de-p')).toEqual([20])
  expect(await gaps(v, '.de-tbox .de-p')).toEqual([20])
})

// The page holds 648 pt. `b` has 26 pt above it, and none of its own under a paragraph that has 26 pt below it: then the
// 29 lines after it fit the page, else the last one does not
const rest = Array.from({ length: 29 }, (_, i) => line(`r${i + 1}`)).join('')

test('a paragraph taken out: the next one has its space from the one before, and the pages are cut by it (#665)', async () => {
  const v = await open(line('a', pt(0, 26)) + line('x') + line('b', pt(26)) + rest, {}, { editable: true, onSave: true })
  expect(await pages(v)).toEqual([['a', 'r26', 29], ['r27', 'r29', 3]])
  await v.page.locator('.de-p', { hasText: /^x$/ }).selectText()
  await v.page.keyboard.press('Backspace')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page').length === 1)
  expect(await pages(v)).toEqual([['a', 'r29', 31]])
  expect((await gaps(v)).slice(0, 2)).toEqual([26, 0])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page').length === 2)
  expect(await pages(v)).toEqual([['a', 'r26', 29], ['r27', 'r29', 3]])
  expect(v.errors).toEqual([])
})

test('a paragraph that gets a style with space below: the next one gives up its own, as in the saved file (#665)', async () => {
  const styles = `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr>${space(pt(0, 26))}<w:outlineLvl w:val="0"/></w:pPr></w:style>`
  const v = await open(para('a') + line('b', pt(26)) + rest, { styles, pPrDefault: space() }, { editable: true, onSave: true })
  const one = [['a', 'r29', 31]]
  // (the space is the same 26 pt, now that of the first: the pages stay)
  expect(await pages(v)).toEqual(one)
  await v.page.locator('.de-p', { hasText: /^a$/ }).click()
  await v.page.keyboard.press('ControlOrMeta+Alt+1')
  await v.page.waitForFunction(() => parseFloat(getComputedStyle(document.querySelector('.de-page .de-p')!).paddingBottom) > 26)
  await v.page.waitForTimeout(300)
  expect(await pages(v)).toEqual(one)
  expect((await gaps(v)).slice(0, 2)).toEqual([26, 0])
  const w = await open('', {}, {}, (await v.save()).bytes)
  expect(await pages(w)).toEqual(one)
  expect((await gaps(w)).slice(0, 2)).toEqual([26, 0])
})

test('a table between two paragraphs taken out (#665)', async () => {
  const v = await open(line('a', pt(0, 26)) + table([['t']]) + line('b', pt(26)) + rest, {}, { editable: true, onSave: true })
  expect((await pages(v)).length).toBe(2)
  await v.page.locator('.de-page td .de-p').click()
  await v.page.locator('.de-page td .de-p').click({ button: 'right' })
  await v.page.getByText('Delete table', { exact: true }).click()
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page').length === 1)
  expect((await gaps(v)).slice(0, 2)).toEqual([26, 0])
})

test('no space above or below a page break inside a paragraph, also when its text is changed (#665)', async () => {
  const cut = `<w:p><w:pPr>${space(pt(24, 8))}</w:pPr><w:r><w:t>one</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>two</w:t></w:r></w:p>`
  const v = await open(cut + line('three', pt(24)), {}, { editable: true, onSave: true })
  /** the space above and below each paragraph, pt */
  const pads = () => v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].map((p) => [p.textContent!.trim(), parseFloat(p.style.paddingTop) || 0, parseFloat(p.style.paddingBottom) || 0]))
  expect(await pads()).toEqual([['one', 24, 0], ['two', 0, 8], ['three', 16, 0]])
  await v.page.locator('.de-p', { hasText: 'two' }).click()
  await v.page.keyboard.press('End')
  await v.page.keyboard.type('!')
  await v.page.waitForFunction(() => document.body.textContent!.includes('two!'))
  expect(await pads()).toEqual([['one', 24, 0], ['two!', 0, 8], ['three', 16, 0]])
  // Enter in the first part: the paragraph the break is in now begins with what follows
  await v.page.locator('.de-p', { hasText: 'one' }).click()
  await v.page.keyboard.press('Home')
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.press('Enter')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page .de-p').length === 4)
  const now = [['o', 24, 8], ['ne', 16, 0], ['two!', 0, 8], ['three', 16, 0]]
  expect(await pads()).toEqual(now)
  const w = await open('', {}, {}, (await v.save()).bytes)
  expect(await w.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].map((p) => [p.textContent!.trim(), parseFloat(p.style.paddingTop) || 0, parseFloat(p.style.paddingBottom) || 0]))).toEqual(now)
  expect(v.errors).toEqual([])
})
