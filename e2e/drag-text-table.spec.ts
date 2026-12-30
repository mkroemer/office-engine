/** text dragged between the body and table cells, and onto what is not edited: it is where it was dropped, or where it was */
import { expect, test } from 'bun:test'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { bareDocx, para, wordPart } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
const table = (...rows: string[][]) => `<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map(cell).join('')}</w:tr>`).join('')}</w:tbl>`
const NESTED = table([para('inner one'), para('inner two')]) + para('after inner')
const BOX = '<w:p><w:r><w:pict><v:rect style="width:200pt;height:40pt"><v:textbox><w:txbxContent>' + para('boxed words') + '</w:txbxContent></v:textbox></v:rect></w:pict></w:r></w:p>'
const BODY = para('Before this') + table([para('cellone words'), para('celltwo')], [para('cellthree'), para('cellfour')]) + para('After table target') + table([para('nest'), NESTED]) + BOX + para('the end')
const PARTS = {
  sectPr: '<w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>',
  files: {
    'word/header1.xml': wordPart('hdr', para('head line')),
  },
  rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>`,
  types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
}

async function open() {
  const body = Buffer.from(await (await bareDocx(BODY, PARTS)).arrayBuffer())
  const v = await viewer(
    { src: 'gen/t.docx', editable: true, onSave: true },
    { viewport: { width: 1600, height: 2000 }, setup: (v) => v.page.route('**/gen/t.docx', (r) => r.fulfill({ body, contentType: 'application/octet-stream' })) },
  )
  await v.page.locator('.de-ebar').waitFor()
  await v.page.waitForTimeout(400)
  return v
}
/** the text of every paragraph of the saved body, table by table */
const texts = async (v: Viewer) => {
  const zip = await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart])))
  const xml = (await zip.text('word/document.xml')).replace(/<w:pict>[^]*?<\/w:pict>/g, '')
  return (xml.match(/<w:p[ >][^]*?<\/w:p>|<w:p\/>/g) ?? []).map((p) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join(''))
}
const letters = (paras: string[]) => [...paras.join('')].sort().join('')
const FIRST = ['Before this', 'cellone words', 'celltwo', 'cellthree', 'cellfour', 'After table target', 'nest', 'inner one', 'inner two', 'after inner', '', 'the end']

/** where the character `o` of the first text holding `t` is (`from`: within what that selector picks) */
const point = (v: Viewer, t: string, o: number, from = '.de-pages') =>
  v.page.evaluate(([t, o, from]) => {
    const w = document.createTreeWalker(document.querySelector(from as string)!, NodeFilter.SHOW_TEXT)
    for (let n = w.nextNode(); n; n = w.nextNode()) {
      const at = n.textContent!.indexOf(t as string)
      if (at < 0) continue
      const r = document.createRange()
      r.setStart(n, at + (o as number))
      r.collapse(true)
      const b = r.getBoundingClientRect()
      return { x: b.left + 0.5, y: b.top + b.height / 2 }
    }
    throw new Error(`no text ${t}`)
  }, [t, o, from] as const)
async function select(v: Viewer, a: string, ao: number, b = a, bo = ao) {
  await v.page.evaluate(([a, ao, b, bo]) => {
    const root = document.querySelector<HTMLElement>('.de-pages')!
    const find = (t: string) => {
      const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
      for (let n = w.nextNode(); n; n = w.nextNode()) if (n.textContent!.includes(t)) return [n, n.textContent!.indexOf(t)] as const
      throw new Error(`no text ${t}`)
    }
    const x = find(a as string)
    const y = find(b as string)
    root.focus()
    getSelection()!.setBaseAndExtent(x[0], x[1] + (ao as number), y[0], y[1] + (bo as number))
  }, [a, ao, b, bo] as const)
  await v.page.waitForTimeout(200)
}
async function drag(v: Viewer, from: { x: number; y: number }, to: { x: number; y: number }) {
  await v.page.mouse.move(from.x, from.y)
  await v.page.mouse.down()
  // (Chromium on a Mac takes a move at once for a new selection, not a drag)
  await v.page.waitForTimeout(300)
  await v.page.mouse.move(from.x + 6, from.y, { steps: 3 })
  await v.page.mouse.move(to.x, to.y, { steps: 8 })
  await v.page.mouse.up()
  await v.page.waitForTimeout(700)
}
const undo = async (v: Viewer) => {
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(700)
}

type Case = [name: string, sel: [string, number, string?, number?], from: [string, number], to: [string, number], expected: Record<number, string> | 'same']
const CASES: Case[] = [
  ['a word of a cell to the body after the table', ['cellone', 0, 'cellone', 8], ['cellone', 3], ['After table', 6], { 1: 'words', 5: 'After cellone table target' }],
  ['a word of a cell to the body before the table', ['cellone', 0, 'cellone', 8], ['cellone', 3], ['Before', 0], { 0: 'cellone Before this', 1: 'words' }],
  ['a word of the body to a cell', ['Before', 0, 'Before', 7], ['Before', 2], ['celltwo', 7], { 0: 'this', 2: 'celltwoBefore ' }],
  ['a word of the body past a table', ['Before', 0, 'Before', 7], ['Before', 2], ['After table', 0], { 0: 'this', 5: 'Before After table target' }],
  ['a word of a cell to a later cell', ['cellone', 0, 'cellone', 8], ['cellone', 3], ['cellfour', 8], { 1: 'words', 4: 'cellfourcellone ' }],
  ['a word of a cell to an earlier cell', ['cellfour', 0, 'cellfour', 4], ['cellfour', 2], ['celltwo', 0], { 2: 'cellcelltwo', 4: 'four' }],
  ['cells to the body after the table', ['cellone', 0, 'celltwo', 7], ['cellone', 3], ['After table', 6], { 1: '', 2: '' }],
]
for (const [name, sel, from, to, expected] of CASES) {
  test(`${name}: nothing is lost, and Undo puts it back`, async () => {
    const v = await open()
    await select(v, ...sel)
    await drag(v, await point(v, ...from), await point(v, ...to))
    const got = await texts(v)
    if (expected !== 'same') for (const [i, t] of Object.entries(expected)) expect(got[Number(i)]).toBe(t)
    // every letter there was is there, once
    expect(letters(got)).toBe(letters(FIRST))
    await undo(v)
    expect(await texts(v)).toEqual(FIRST)
    expect(v.errors).toEqual([])
  })
}

test('a drag of text that begins in a paragraph and ends in a cell moves it, the cell whole: nothing is lost, and Undo puts it back', async () => {
  const v = await open()
  await select(v, 'Before', 0, 'cellone', 7)
  await drag(v, await point(v, 'Before', 2), await point(v, 'After table', 6))
  const got = await texts(v)
  // (its paragraph and its cell stay, empty)
  expect(got.slice(0, 5)).toEqual(['', '', ...FIRST.slice(2, 5)])
  expect(got.slice(5)).toContain('cellone words')
  expect(letters(got)).toBe(letters(FIRST))
  await undo(v)
  expect(await texts(v)).toEqual(FIRST)
  expect(v.errors).toEqual([])
})

const SHUT: [name: string, to: [string, number, string?]][] = [
  ['a table in a cell', ['inner one', 3]],
  ['a text box', ['boxed words', 3]],
  ['the header', ['head line', 2]],
]
for (const [name, [t, o]] of SHUT) {
  test(`dropped on ${name}, which is not edited here, nothing changes`, async () => {
    const v = await open()
    await select(v, 'Before', 0, 'Before', 7)
    await drag(v, await point(v, 'Before', 2), await point(v, t, o))
    expect(await texts(v)).toEqual(FIRST)
    expect(v.errors).toEqual([])
  })
  test(`dragged out of ${name}, it stays there too`, async () => {
    const v = await open()
    const had = await texts(v)
    await select(v, t, 0, t, o + 2)
    await drag(v, await point(v, t, 1), await point(v, 'After table', 0))
    const got = await texts(v)
    for (const word of had.join(' ').split(' ').filter(Boolean)) expect(got.join(' ')).toContain(word)
    expect(v.errors).toEqual([])
  })
}
