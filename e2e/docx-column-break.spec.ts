/** Column breaks, and text columns of different widths with a line between them, on the page (#323) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const COL = '<w:r><w:br w:type="column"/></w:r>'
const r = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const setup = (cols: string) => `<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${cols}`
const EQUAL = setup('<w:cols w:num="2" w:space="720"/>')
const OWN = setup('<w:cols w:num="2" w:sep="1" w:space="720" w:equalWidth="0"><w:col w:w="2880" w:space="720"/><w:col w:w="5760"/></w:cols>')

const serve = async (body: string, sectPr: string, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, { sectPr })).arrayBuffer()).toString('base64')
  const v = await viewer({ onSave: true, ...params }, { wait: false, viewport: { width: 1200, height: 1100 } })
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'case.docx', zoom: 1 }), b64)
  await v.ready('docx')
  await v.page.locator('.de-page .de-p').first().waitFor()
  await v.page.waitForTimeout(300)
  return v
}
const documentXml = async (v: Viewer) => new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([new Uint8Array((await v.save()).bytes)])))).text('word/document.xml')
/** the pages, each as its columns: where each starts from the page's left and how wide it is (pt), and its text */
const layout = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-page')].map((page) => {
      const p = page.getBoundingClientRect()
      const k = 612 / p.width
      const cols = [...page.querySelectorAll<HTMLElement>('.de-page-col')]
      return (cols.length ? cols : [page]).map((c) => {
        const b = c.getBoundingClientRect()
        return { x: Math.round((b.left - p.left) * k), w: Math.round(b.width * k), text: [...c.querySelectorAll<HTMLElement>('.de-p')].map((e) => e.innerText.replace(/\n$|\u200b/g, '')).join('|') }
      })
    }),
  )
/** the text of each page of its PDF */
const openPdf = async (body: string, sectPr: string) => {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { sectPr }))))
  const drawn = (items: DrawItem[]): string => items.map((i) => (i.t === 'text' ? i.text : i.t === 'group' ? drawn(i.items) : '')).join('')
  return (await docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: new FontBook([]), part: async () => null })).map((p) => drawn(p.items))
}
/** the words that go out of their column (a space at the end of a line may) */
const outside = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll('.de-page-col')].flatMap((c) => {
      const box = c.getBoundingClientRect()
      const out: string[] = []
      const walk = document.createTreeWalker(c, NodeFilter.SHOW_TEXT)
      while (walk.nextNode())
        for (const m of (walk.currentNode as Text).data.matchAll(/[^\s\u200b]+/g)) {
          const range = document.createRange()
          range.setStart(walk.currentNode, m.index)
          range.setEnd(walk.currentNode, m.index + m[0].length)
          const b = range.getBoundingClientRect()
          if (b.right > box.right + 2 || b.left < box.left - 2) out.push(m[0])
        }
      return out
    }),
  )

test('a column break starts the next column; typed in, joined, undone and saved (#323)', async () => {
  const v = await serve(`<w:p>${r('one')}${COL}${r('two')}</w:p>` + para('three'), EQUAL, { editable: true })
  expect(await layout(v)).toEqual([[{ x: 72, w: 216, text: 'one' }, { x: 324, w: 216, text: 'two|three' }]])
  await v.selectText('two', 'end')
  await v.page.keyboard.type(' more')
  await v.page.waitForTimeout(200)
  expect((await layout(v))[0].map((c) => c.text)).toEqual(['one', 'two more|three'])
  const xml = await documentXml(v)
  expect(xml.match(/<w:br w:type="column"\/>/g)).toHaveLength(1)
  expect(xml).not.toContain('w:type="page"')
  expect(xml.indexOf('one')).toBeLessThan(xml.indexOf('w:type="column"'))
  expect(xml.indexOf('w:type="column"')).toBeLessThan(xml.indexOf('two more'))
  // Backspace at its start takes the break away
  await v.selectText('two', 'start')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForTimeout(200)
  expect((await layout(v))[0].map((c) => c.text)).toEqual(['onetwo more|three'])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(200)
  expect((await layout(v))[0].map((c) => c.text)).toEqual(['one', 'two more|three'])
  expect(await documentXml(v)).toContain('<w:br w:type="column"/>')
  expect(v.errors).toEqual([])
})

test('without columns it starts the next page, and behind the last column too (#323)', async () => {
  const v = await serve(`<w:p>${r('one')}${COL}</w:p>${para('two')}`, setup(''))
  expect((await layout(v)).map((p) => p[0].text)).toEqual(['one', '|two'])
  const w = await serve(`<w:p>${r('one')}${COL}${r('two')}${COL}${r('three')}</w:p>`, EQUAL)
  expect((await layout(w)).map((p) => p.map((c) => c.text))).toEqual([['one', 'two'], ['three']])
  expect([...v.errors, ...w.errors]).toEqual([])
})

test('columns of different widths: each text in its own, a long paragraph broken again where it goes on (#323)', async () => {
  const words = Array.from({ length: 1100 }, (_, i) => `w${i}`).join(' ')
  const v = await serve(para(words) + para('last'), OWN, { editable: true })
  const pages = await layout(v)
  expect(pages[0].map(({ x, w }) => [x, w])).toEqual([[72, 144], [252, 288]])
  expect(await outside(v)).toEqual([])
  // every word is there once, in its order
  const all = pages.flatMap((p) => p.map((c) => c.text)).join(' ').split(/[\s|]+/).filter(Boolean)
  expect(all).toEqual([...words.split(' '), 'last'])
  // the lines of the wide column are filled: twice as many words as in the narrow one
  const [narrow, wide] = pages[0].map((c) => c.text.split(' ').length)
  expect(wide).toBeGreaterThan(narrow * 1.6)
  // a line between them
  expect(await v.page.evaluate(() => { const s = getComputedStyle(document.querySelectorAll('.de-page-col')[1], '::before'); return [s.borderLeftStyle, s.content] })).toEqual(['solid', '""'])
  // typed in the first column, what follows moves on, still whole
  await v.selectText('w3 ', 'start')
  await v.page.keyboard.type('some new words here ')
  await v.page.waitForTimeout(300)
  expect(await outside(v)).toEqual([])
  const now = (await layout(v)).flatMap((p) => p.map((c) => c.text)).join(' ').split(/[\s|]+/).filter(Boolean)
  expect(now).toEqual([...words.replace('w3 ', 'some new words here w3 ').split(' '), 'last'])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(300)
  expect(await layout(v)).toEqual(pages)
  expect(await documentXml(v)).toContain('<w:col w:w="2880" w:space="720"/>')
  expect(v.errors).toEqual([])
})

test('a column break makes no page the PDF has not, in sections with other columns on the page (#323)', async () => {
  const ends = (text: string, cols: string) => `<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>${setup(cols)}</w:sectPr></w:pPr>${text}</w:p>`
  const TWO = '<w:cols w:num="2" w:space="720"/>'
  const last = (cols: string, kind = 'continuous') => `<w:type w:val="${kind}"/>${setup(cols)}`
  for (const [name, body, sectPr, pages] of [
    ['two columns, then one', ends(r('a') + COL + r('b'), TWO) + para('c'), last(''), ['abc']],
    ['two columns with a break, then two with one', ends(r('a') + COL + r('b'), TWO) + `<w:p>${r('c')}${COL}${r('d')}</w:p>`, last(TWO), ['abcd']],
    ['one column with a break, then two', ends(r('a') + COL + r('b'), '') + para('c'), last(TWO), ['a', 'bc']],
    ['one, two with a break, one', ends(r('a'), '') + ends(r('b') + COL + r('c'), TWO) + para('d'), last(''), ['abcd']],
    ['a break as the last thing of a section', ends(r('a') + COL, TWO) + para('b'), last(''), ['ab']],
    ['a break behind the last column', ends(r('a') + COL + r('b') + COL + r('c'), TWO) + para('d'), last(''), ['ab', 'cd']],
    ['two columns, then one from a new page', ends(r('a') + COL + r('b'), TWO) + `<w:p>${r('c')}${COL}${r('d')}</w:p>`, last('', 'nextPage'), ['ab', 'c', 'd']],
  ] as const) {
    const v = await serve(body, sectPr)
    // (all pages are drawn)
    await v.page.setViewportSize({ width: 1200, height: 3600 })
    await v.page.waitForFunction((n) => document.querySelectorAll('.de-page').length === n, pages.length)
    expect([name, (await layout(v)).map((p) => p.map((c) => c.text).join('').replace(/\W/g, ''))]).toEqual([name, [...pages]])
    const pdf = await openPdf(body, sectPr)
    expect([name, pdf]).toEqual([name, [...pages]])
    expect(v.errors).toEqual([])
    await v.page.close()
  }
})
