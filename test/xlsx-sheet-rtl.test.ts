/** A sheet whose columns run from the right (`<sheetView rightToLeft>`): on paper and on the web page (#195) */
import { describe, expect, test } from 'bun:test'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font/book'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { SheetDrawer, workbookPages } from '../src/core/xlsx/draw'
import type { WorkbookMeta } from '../src/core/xlsx/types'
import { Axis } from '../src/react/xlsx/axis'
import { sheetPrintable } from '../src/react/xlsx/print'
import { en } from '../src/react/strings/en'
import { buildFont } from './font-tables'
import { book, openBook, rows } from './xlsx-builder'
import { printBook, row } from './xlsx-print-builder'

const codes = Array.from({ length: 95 }, (_, i) => 0x20 + i)
const FONT = buildFont({ advances: [500, ...codes.map(() => 500)], chars: codes.map((c, i) => [c, i + 1]) })
const view = (rtl: boolean) => `<sheetViews><sheetView workbookViewId="0"${rtl ? ' rightToLeft="1"' : ''}/></sheetViews>`
const COLS = '<cols><col min="1" max="1" width="20" customWidth="1"/><col min="2" max="3" width="8" customWidth="1"/></cols>'

/** what a page draws, in the paper's px: each text and each path, from its left to its right edge */
async function drawn(rtl: boolean, tail = '') {
  const engine = new Engine(() => {})
  const sheet = {
    name: 'S',
    rows: row(1, ['first', 7, 'last']) + row(2, ['a text far too long for its column, run on', null, 'x']),
    head: view(rtl) + COLS,
    tail: `${tail}<pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0" footer="0"/>`,
  }
  await engine.open(await printBook({ sheets: [sheet] }), { name: 'book.xlsx' })
  const wb = (engine as unknown as { xlsx: Parameters<typeof SheetDrawer.open>[0] }).xlsx
  const { pages } = await workbookPages(wb, [0], { fonts: new FontBook([{ family: 'Calibri', src: FONT }]), part: async () => null, date: new Date(0), file: 'book.xlsx' })
  const out: { what: string; x0: number; x1: number; y: number }[] = []
  const walk = (items: DrawItem[], m: number[]) => {
    const X = (x: number) => m[0] * x + m[4]
    const Y = (y: number) => m[3] * y + m[5]
    for (const it of items) {
      if (it.t === 'group') {
        const [a, , , d, e, f] = it.transform ?? [1, 0, 0, 1, 0, 0]
        walk(it.items, [m[0] * a, 0, 0, m[3] * d, X(e), Y(f)])
      } else if (it.t === 'text') out.push({ what: it.text, x0: X(it.x), x1: X(it.x + it.advances.reduce((s, w) => s + w, 0)), y: Y(it.y) })
      else if (it.t === 'path') {
        const xs = it.d.flatMap((s) => ('x' in s ? [s.x] : []))
        const ys = it.d.flatMap((s) => ('y' in s ? [s.y] : []))
        // (the paper itself is not one of them)
        if (ys.length && !(it.fill && !Math.min(...xs))) out.push({ what: it.fill ? 'fill' : 'line', x0: X(Math.min(...xs)), x1: X(Math.max(...xs)), y: Y(Math.min(...ys)) })
      }
    }
  }
  walk(pages[0].items, [1, 0, 0, 1, 0, 0])
  return { w: pages[0].w, items: out }
}
const at = (p: Awaited<ReturnType<typeof drawn>>, text: string) => p.items.find((i) => i.what === text)!
const shapes = (p: Awaited<ReturnType<typeof drawn>>, mirrored: boolean) =>
  p.items
    .filter((i) => i.what === 'line' || i.what === 'fill')
    .map((i) => [i.what, ...(mirrored ? [p.w - i.x1, p.w - i.x0] : [i.x0, i.x1]), i.y].map((v) => (typeof v === 'number' ? Math.round(v * 100) / 100 : v)).join())
    .sort()

describe('on paper', () => {
  const PRINT = '<printOptions headings="1" gridLines="1"/>'

  test('lines, gridlines and headings are those of the sheet from the left, mirrored', async () => {
    const [l, r] = [await drawn(false, PRINT), await drawn(true, PRINT)]
    expect(shapes(r, true)).toEqual(shapes(l, false))
  })

  test('column A and the row numbers are at the right; a text is not mirrored and runs over the neighbor on its side', async () => {
    const [l, r] = [await drawn(false, PRINT), await drawn(true, PRINT)]
    expect(at(r, 'first').x0).toBeGreaterThan(at(r, 'last').x0)
    expect(at(r, '1').x0).toBeGreaterThan(at(r, 'first').x1)
    expect(at(r, 'A').x0).toBeGreaterThan(at(r, 'C').x0)
    // the text begins at the left of its cell's box, which is at the mirrored place: the padding is the same
    const inset = (p: typeof l, t: string, letter: string, width: number) => at(p, t).x0 - ((at(p, letter).x0 + at(p, letter).x1) / 2 - width / 2)
    const widthOfA = at(l, 'B').x0 + at(l, 'B').x1 - (at(l, 'A').x0 + at(l, 'A').x1)
    expect(widthOfA).toBeGreaterThan(0)
    const a = (p: typeof l) => inset(p, 'first', 'A', 145)
    expect(a(r)).toBeCloseTo(a(l), 3)
  })
})

const STYLES = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf/></cellXfs></styleSheet>'

describe('the web page', () => {
  async function page(rtl: boolean) {
    const o = await openBook(await book({ sheets: [{ name: 'S', head: view(rtl), rows: '<row r="1"><c r="A1" s="1" t="inlineStr"><is><t>a</t></is></c></row><row r="3"><c r="C3"><v>3</v></c></row>' }], styles: STYLES }))
    const client = { call: (method: string, ...args: unknown[]) => o.engine.call(method as never, args as never) } as unknown as DocumentClient
    const meta = { sheets: [], styles: [{}, { borderLeft: '1px solid #000000', paddingLeft: 12 }], formats: [], baseFont: {} } as unknown as WorkbookMeta
    const l = { rtl, rows: 3, cols: 3, rowAxis: new Axis(20), colAxis: new Axis(64), merges: [], colStyles: [], gridLines: true, done: true }
    return renderToStaticMarkup((await sheetPrintable(client, () => 0, l, meta, en, undefined)).node as never)
  }

  test('runs from the right, with the borders on the sides they are on', async () => {
    const [l, r] = [await page(false), await page(true)]
    expect(l).not.toContain('dir="rtl"')
    expect(r).toContain('dir="rtl"')
    const side = (html: string) => /<td[^>]*style="([^"]*)"[^>]*>a</.exec(html)![1]
    expect(side(l)).toContain('border-left')
    expect(side(r)).toContain('border-right')
    expect(side(r)).not.toContain('border-left')
    // an indent is from the side the text is at, which is not turned round
    expect(side(r)).toContain('padding-left:12px')
  })
})

test('the sheet says which way it runs as it is read, and keeps it when saved', async () => {
  const o = await openBook(await book({ sheets: [{ name: 'R', head: view(true), rows: rows([[1]]) }, { name: 'L', head: view(false), rows: rows([[1]]) }] }))
  // (the first progress message of each sheet has it)
  const said = new Map<number, boolean | undefined>()
  const heard = new Engine((event, data) => {
    const p = data as { sheet: number; rtl?: boolean }
    if (event === 'xlsx:progress' && 'rtl' in p) said.set(p.sheet, p.rtl)
  })
  await heard.open(await book({ sheets: [{ name: 'R', head: view(true), rows: rows([[1]]) }, { name: 'L', head: view(false), rows: rows([[1]]) }] }), { name: 'b.xlsx' })
  for (const sheet of [0, 1]) await heard.call('xlsx.load', [sheet])
  while (said.size < 2) await new Promise((r) => setTimeout(r, 5))
  expect([said.get(0), said.get(1)]).toEqual([true, false])
  await o.engine.call('xlsx.sheetOp', [0, { op: 'gridlines', show: false }])
  expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).toContain('rightToLeft="1"')
})

test('over a page break, links and drawings are at the mirrored places on each page', async () => {
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const corner = (tag: string, c: number, r: number) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`
  // a filled box over B2:D3, with the page break between B and C
  const box = `<xdr:twoCellAnchor>${corner('from', 1, 1)}${corner('to', 4, 3)}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="b"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`
  const pages = async (rtl: boolean) => {
    const engine = new Engine(() => {})
    const file = await book({
      sheets: [{ name: 'S', head: view(rtl), rows: rows([['a', 'b', 'c', 'd'], ['e']]), tail: `<hyperlinks><hyperlink xmlns:r="${R}" ref="B1:C1" r:id="rL"/></hyperlinks><pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0" footer="0"/><drawing xmlns:r="${R}" r:id="rD"/><colBreaks count="1" manualBreakCount="1"><brk id="2" max="1048575" man="1"/></colBreaks>` }],
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rL" Type="${R}/hyperlink" Target="https://site.test/" TargetMode="External"/><Relationship Id="rD" Type="${R}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
        'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${box}</xdr:wsDr>`,
      },
    })
    await engine.open(file, { name: 'book.xlsx' })
    const wb = (engine as unknown as { xlsx: Parameters<typeof SheetDrawer.open>[0] }).xlsx
    return (await workbookPages(wb, [0], { fonts: new FontBook([{ family: 'Calibri', src: FONT }]), part: async () => null, date: new Date(0), file: 'book.xlsx' })).pages
  }
  /** the links and the red boxes of each page, left and right edges from the left of the paper, or from its right */
  const places = (all: Awaited<ReturnType<typeof pages>>, mirrored: boolean) =>
    all.map((page) => {
      const out: string[] = []
      const walk = (items: DrawItem[], s: number, e: number) => {
        const put = (what: string, x: number, w: number) => {
          const [a, b] = [e + s * x, e + s * (x + w)]
          out.push(`${what} ${(mirrored ? page.w - b : a).toFixed(1)} ${(mirrored ? page.w - a : b).toFixed(1)}`)
        }
        for (const it of items) {
          if (it.t === 'group') walk(it.items, s * (it.transform?.[0] ?? 1), e + s * (it.transform?.[4] ?? 0))
          else if (it.t === 'link') put('link', it.x, it.w)
          else if (it.t === 'path' && it.fill?.t === 'color' && it.fill.color.r === 255 && !it.fill.color.g) {
            const xs = it.d.flatMap((p) => ('x' in p ? [p.x] : []))
            put('box', Math.min(...xs), Math.max(...xs) - Math.min(...xs))
          }
        }
      }
      walk(page.items, 1, 0)
      return out.sort()
    })
  const [l, r] = [places(await pages(false), false), places(await pages(true), true)]
  expect(l.map((p) => p.map((x) => x.split(' ')[0]))).toEqual([['box', 'link'], ['box', 'link']])
  expect(r).toEqual(l)
})
