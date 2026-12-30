/**
 * An Excel table is drawn with its table style (#417): the built-in styles and those a file defines, under the cells'
 * own formats and under the conditional formats, on the grid's blocks and the PDF, without a change to the file.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font/book'
import { SheetDrawer } from '../src/core/xlsx/draw'
import { presetStyle } from '../src/core/xlsx/table-presets'
import type { BlockOut, CellCss } from '../src/core/xlsx/types'
import type { TableInfo } from '../src/core/xlsx/formula/types'
import { testFont } from './font-builder'
import { at, book, cell, openBook, rows, type Opened } from './xlsx-builder'
import { drawing, lost, type Shape } from './xlsx-lines'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const TABLE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml'
const THEME_TYPE = 'application/vnd.openxmlformats-officedocument.theme+xml'

/**
 * xf 0 plain; 1 bold, 2 a fill, 3 a red font, 4 black by its rgb, 5 a font that says the theme's text color, 6 a line
 * under it, 7 struck through; dxf 0 to 3 are for the file's own style, 4 for a conditional format
 */
const font = (inner: string, color = '<color theme="1"/>') => `<font>${inner}<sz val="11"/>${color}<name val="Calibri"/></font>`
const STYLES =
  `<styleSheet xmlns="${NS}"><fonts count="6">${font('')}${font('<b/>')}${font('', '<color rgb="FFFF0000"/>')}${font('', '<color rgb="FF000000"/>')}${font('<i/>')}${font('<strike/>')}</fonts>` +
  '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill></fill></fills>' +
  '<borders count="2"><border/><border><bottom style="thin"><color rgb="FF00FF00"/></bottom></border></borders>' +
  '<cellXfs count="8">' +
  [[0, 0, 0], [1, 0, 0], [0, 2, 0], [2, 0, 0], [3, 0, 0], [4, 0, 0], [0, 0, 1], [5, 0, 0]].map(([f, fl, b]) => `<xf numFmtId="0" fontId="${f}" fillId="${fl}" borderId="${b}" xfId="0"/>`).join('') +
  '</cellXfs><dxfs count="5">' +
  '<dxf><font><color rgb="FF111111"/></font><fill><patternFill><bgColor rgb="FFEEEEEE"/></patternFill></fill><border><left style="medium"><color rgb="FF0000FF"/></left><right style="medium"><color rgb="FF0000FF"/></right><top style="medium"><color rgb="FF0000FF"/></top><bottom style="medium"><color rgb="FF0000FF"/></bottom><vertical style="thin"><color rgb="FF222222"/></vertical><horizontal style="dashed"><color rgb="FF333333"/></horizontal></border></dxf>' +
  '<dxf><font><b/><u/></font><fill><patternFill><bgColor rgb="FFAAAAAA"/></patternFill></fill></dxf>' +
  '<dxf><fill><patternFill><bgColor rgb="FFBBBBBB"/></patternFill></fill></dxf>' +
  '<dxf><font><i/></font><fill><patternFill><bgColor rgb="FFCCCCCC"/></patternFill></fill></dxf>' +
  '<dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>' +
  '</dxfs><tableStyles count="1"><tableStyle name="Mine" pivot="0" count="4"><tableStyleElement type="wholeTable" dxfId="0"/><tableStyleElement type="headerRow" dxfId="1"/>' +
  '<tableStyleElement type="firstRowStripe" dxfId="2" size="2"/><tableStyleElement type="firstHeaderCell" dxfId="3"/></tableStyle></tableStyles></styleSheet>'

const clr = (name: string, hex: string) => `<a:${name}><a:srgbClr val="${hex}"/></a:${name}>`
const theme = (accents: string[]) =>
  `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="t"><a:themeElements><a:clrScheme name="c">${clr('dk1', '000000')}${clr('lt1', 'FFFFFF')}${clr('dk2', '44546A')}${clr('lt2', 'E7E6E6')}${accents.map((a, i) => clr(`accent${i + 1}`, a)).join('')}</a:clrScheme></a:themeElements></a:theme>`

interface Spec {
  styles?: string
  style?: string | null
  /** attributes of `<tableStyleInfo>` beside the name */
  show?: string
  ref?: string
  totals?: boolean
  headers?: boolean
  /** cells, `null` for none */
  grid?: Parameters<typeof rows>[0]
  head?: string
  tail?: string
  accents?: string[]
  /** defined names */
  names?: string
  /** `<row>` elements instead of `grid` */
  xml?: string
}

const GRID: Parameters<typeof rows>[0] = [
  ['Item', 'Qty', 'Price'],
  ['a', 1, 10],
  ['b', 2, 20],
  ['c', 3, 30],
  ['d', 4, 40],
  ['Total', 10, 100],
]
const BANDED = 'showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"'

async function tableBook({ styles = STYLES, style = 'TableStyleMedium2', show = BANDED, ref = 'A1:C6', totals = true, headers = true, grid = GRID, head, tail = '', accents, xml, names }: Spec = {}) {
  const [a, b] = ref.split(':').map(at)
  const columns = Array.from({ length: b.c - a.c + 1 }, (_, i) => `<tableColumn id="${i + 1}" name="${(headers && (grid[a.r]?.[a.c + i] as string)) || `C${i}`}"/>`).join('')
  const table =
    `<table xmlns="${NS}" id="1" name="T" displayName="T" ref="${ref}"${totals ? ' totalsRowCount="1"' : ' totalsRowShown="0"'}${headers ? '' : ' headerRowCount="0"'}>` +
    `<tableColumns count="${b.c - a.c + 1}">${columns}</tableColumns>${style === null ? '' : `<tableStyleInfo name="${style}" ${show}/>`}</table>`
  return book({
      styles,
      names,
      sheets: [{ name: 'S', rows: xml ?? rows(grid), head, tail: `${tail}<tableParts count="1"><tablePart r:id="rId1"/></tableParts>` }],
      types: `<Override PartName="/xl/tables/table1.xml" ContentType="${TABLE_TYPE}"/>${accents ? `<Override PartName="/xl/theme/theme1.xml" ContentType="${THEME_TYPE}"/>` : ''}`,
      ...(accents ? { rels: `<Relationship Id="rIdT" Type="${REL}/theme" Target="theme/theme1.xml"/>` } : {}),
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
        'xl/tables/table1.xml': table,
        ...(accents ? { 'xl/theme/theme1.xml': theme(accents) } : {}),
      },
  })
}

const open = async (spec?: Spec) => openBook(await tableBook(spec))

/** what the look of each place adds to its own format, by the cell's name (without the mark that a line is the table's) */
async function looks(o: Opened, sheet = 0, r1 = 40): Promise<(ref: string) => CellCss | undefined> {
  const b = (await o.engine.call('xlsx.block', [sheet, 0, r1])) as BlockOut
  return (ref) => {
    const { r, c } = at(ref)
    const css = b.rows.find((x) => x.r === r)?.cf?.find(([c0, c1]) => c >= c0 && c <= c1)?.[2].css
    if (!css) return undefined
    const { weakSides: _, ...rest } = css
    return rest
  }
}

// the default theme's accent1 and its tints
const BLUE = '#4472c4'
const PALE = '#dae3f3'
const SOFT = '#8faadc'
const WHITE = '#ffffff'
const BLACK = '#000000'
const thin = `1px solid ${SOFT}`

const op = (o: Opened, x: unknown) => o.engine.call('xlsx.sheetOp', [0, x]) as Promise<any>

describe('a table is drawn with its style', () => {
  test('the table of the issue: Medium2, banded, a total row', async () => {
    const css = await looks(await open())
    expect(css('A1')).toEqual({ background: BLUE, color: WHITE, fontWeight: 700, borderTop: thin, borderBottom: thin, borderLeft: thin })
    expect(css('C1')).toEqual({ background: BLUE, color: WHITE, fontWeight: 700, borderTop: thin, borderBottom: thin, borderRight: thin })
    expect(css('A2')).toEqual({ background: PALE, color: BLACK, borderTop: thin, borderBottom: thin, borderLeft: thin })
    expect(css('B3')).toEqual({ color: BLACK, borderTop: thin, borderBottom: thin })
    expect(css('A4')!.background).toBe(PALE)
    expect(css('A5')!.background).toBeUndefined()
    expect(css('B6')).toEqual({ color: BLACK, fontWeight: 700, borderTop: `3px double ${BLUE}`, borderBottom: thin })
    expect(css('A5')!.borderBottom).toBe(`3px double ${BLUE}`)
    // outside the table: nothing
    expect(css('D1')).toBeUndefined()
    expect(css('A7')).toBeUndefined()
  })

  test('the colors are the theme of the workbook', async () => {
    const css = await looks(await open({ accents: ['C00000', '00B050', '7030A0', 'FFC000', '5B9BD5', '70AD47'], style: 'TableStyleMedium3' }))
    expect(css('A1')!.background).toBe('#00b050')
    expect(css('A3')!.background).toBeUndefined()
    expect(css('A2')!.background).not.toBe(PALE)
  })

  test('no style, a style switched off and a name nobody knows draw nothing', async () => {
    for (const style of [null, 'None', 'TableStyleMedium29', 'TableStyleLight0', 'constructor', 'Other']) {
      const css = await looks(await open({ style }))
      expect([style, css('A1'), css('A2')]).toEqual([style, undefined, undefined])
    }
    expect(presetStyle('TableStyleDark12')).toBeUndefined()
    expect(presetStyle('TableStyleDark11')).toBeDefined()
    expect(['Light', 'Medium', 'Dark'].flatMap((f) => Array.from({ length: 28 }, (_, i) => presetStyle(`TableStyle${f}${i + 1}`))).filter(Boolean).length).toBe(60)
  })

  test('first and last column, column stripes, and no row stripes', async () => {
    const css = await looks(await open({ style: 'TableStyleDark3', show: 'showFirstColumn="1" showLastColumn="1" showRowStripes="0" showColumnStripes="1"', ref: 'A1:D6', grid: GRID.map((r) => [...r, 'z']) }))
    // accent2 itself, and it darkened for the first and last columns and the stripes
    expect(css('B3')!.background).toBe('#ed7d31')
    expect(css('A3')).toMatchObject({ background: '#c55a11', fontWeight: 700, borderRight: `2px solid ${WHITE}` })
    expect(css('B3')!.borderLeft).toBe(`2px solid ${WHITE}`)
    expect(css('C3')!.background).toBe('#c55a11')
    expect(css('D3')).toMatchObject({ background: '#c55a11', borderLeft: `2px solid ${WHITE}` })
    // (the header's own fill wins over the column's and the stripe's)
    expect(css('A1')!.background).toBe(BLACK)
    expect(css('C1')!.background).toBe(BLACK)
  })

  test('the second stripe of the styles that have one, a table without a header or total row', async () => {
    const css = await looks(await open({ style: 'TableStyleLight9', totals: false, headers: false }))
    for (const r of [1, 2, 3, 6]) expect(css(`B${r}`)!.borderTop).toBe(`1px solid ${BLUE}`)
    expect(css('A1')!.background).toBeUndefined()
    expect(css('A1')!.fontWeight).toBeUndefined()
  })

  test('a style the file defines: its elements, stripe size, inner lines and header cell', async () => {
    const css = await looks(await open({ style: 'Mine', show: 'showFirstColumn="1" showRowStripes="1"' }))
    const outer = '2px solid #0000ff'
    expect(css('A1')).toEqual({ background: '#cccccc', color: '#111111', fontWeight: 700, fontStyle: 'italic', textDecoration: 'underline', borderTop: outer, borderLeft: outer, borderRight: '1px solid #222222', borderBottom: '1px dashed #333333' })
    expect(css('B1')!.background).toBe('#aaaaaa')
    expect(css('B1')!.fontStyle).toBeUndefined()
    // two rows to the first stripe, one (nothing said) to the second
    expect([2, 3, 4, 5].map((r) => css(`B${r}`)!.background)).toEqual(['#bbbbbb', '#bbbbbb', '#eeeeee', '#bbbbbb'])
    expect(css('C6')).toMatchObject({ borderRight: outer, borderBottom: outer })
  })
})

describe('what a cell says of its own wins', () => {
  const own = (s: number, v: string | number = 'x') => ({ s, v })
  const grid = () => GRID.map((r) => [...r])

  test('property by property', async () => {
    const g = grid()
    g[0] = [own(3), own(4), own(5)]
    g[1] = [own(2), own(1), own(5)]
    g[2] = [own(7), own(6), 'x']
    const css = await looks(await open({ grid: g }))
    // a red font and a black one by its rgb stay; bold, fill and lines are the table's
    expect(css('A1')).toMatchObject({ color: '#ff0000', background: BLUE, fontWeight: 700 })
    expect(css('B1')).toMatchObject({ color: BLACK, background: BLUE })
    // italic is the cell's, a font that says the theme's text color takes the table's
    expect(css('C1')).toMatchObject({ color: WHITE, fontWeight: 700 })
    // an own fill: the rest is the table's
    expect(css('A2')!.background).toBeUndefined()
    expect(css('A2')).toMatchObject({ color: BLACK, borderTop: thin })
    // a bold cell: nothing to add for bold
    expect(css('B2')!.background).toBe(PALE)
    // an own line under B3: not the table's (what B4 says of that edge gives way to it where it is drawn, below)
    expect(css('B3')!.borderBottom).toBeUndefined()
    expect(css('B3')!.borderTop).toBe(thin)
    expect(css('A4')!.borderTop).toBe(thin)
  })

  test('a color of the number format shows over the table\'s', async () => {
    const styles = STYLES.replace('<fonts', '<numFmts count="1"><numFmt numFmtId="164" formatCode="[Red]0"/></numFmts><fonts').replace('<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>', '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0"/>')
    const o = await openBook(
      await book({
        styles,
        sheets: [{ name: 'S', rows: rows([['h'], [own(1, 5)]]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
        types: `<Override PartName="/xl/tables/table1.xml" ContentType="${TABLE_TYPE}"/>`,
        parts: {
          'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
          'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="T" displayName="T" ref="A1:A2"><tableColumns count="1"><tableColumn id="1" name="h"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>`,
        },
      }),
    )
    const css = await looks(o)
    expect(css('A2')!.color).toBeUndefined()
    expect(css('A2')!.background).toBe(PALE)
  })

  test('a whole column or row formatted: its places without a cell', async () => {
    const css = await looks(await open({ grid: [['Item', 'Qty', 'Price']], head: '<cols><col min="2" max="2" width="9" style="2" customWidth="1"/></cols>' }))
    expect(css('A2')!.background).toBe(PALE)
    expect(css('B2')!.background).toBeUndefined()
    expect(css('B2')!.borderTop).toBe(thin)
  })

  test('a conditional format lies over the table, also past its edge', async () => {
    const tail = '<conditionalFormatting sqref="B2:E3"><cfRule type="expression" dxfId="4" priority="1"><formula>TRUE</formula></cfRule></conditionalFormatting>'
    const css = await looks(await open({ tail }))
    for (const ref of ['B2', 'C2', 'D2', 'E2', 'B3']) expect([ref, css(ref)!.background]).toEqual([ref, '#ffc7ce'])
    expect(css('B2')!.color).toBe(BLACK)
    expect(css('A2')!.background).toBe(PALE)
    expect(css('D2')).toEqual({ background: '#ffc7ce' })
  })
})

test('a conditional format that begins left of the table and ends inside it', async () => {
  const tail = '<conditionalFormatting sqref="A2:B2"><cfRule type="expression" dxfId="4" priority="1"><formula>TRUE</formula></cfRule></conditionalFormatting>'
  const css = await looks(await open({ ref: 'B1:D6', grid: GRID.map((r) => [null, ...r]), tail }))
  expect(css('A2')).toEqual({ background: '#ffc7ce' })
  expect(css('B2')).toMatchObject({ background: '#ffc7ce', borderLeft: thin })
  expect(css('C2')!.background).toBe(PALE)
})

describe('stripes are counted over the rows and columns shown', () => {
  const fills = async (o: Opened) => {
    const css = await looks(o)
    return [2, 3, 4, 5].map((r) => (css(`A${r}`)?.background ? 1 : 0))
  }

  test('rows hidden by hand, by a filter, and shown again', async () => {
    const o = await open()
    expect(await fills(o)).toEqual([1, 0, 1, 0])
    await op(o, { op: 'hideRows', a: 2, b: 2, hidden: true })
    // (row 3 is not shown, and has no look)
    expect(await fills(o)).toEqual([1, 0, 0, 1])
    // the same from a block that starts below the hidden row
    const b = (await o.engine.call('xlsx.block', [0, 3, 5])) as BlockOut
    expect(b.rows.map((x) => !!x.cf![0][2].css!.background)).toEqual([false, true])
    await o.engine.call('xlsx.undo', [])
    expect(await fills(o)).toEqual([1, 0, 1, 0])
  })

  test('a hidden column: the stripes and the first column go to those shown', async () => {
    const css = await looks(await open({ show: 'showFirstColumn="1" showColumnStripes="1"', head: '<cols><col min="1" max="1" width="9" hidden="1" customWidth="1"/></cols>' }))
    expect(css('A2')).toBeUndefined()
    expect(css('B2')).toMatchObject({ background: PALE, fontWeight: 700, borderLeft: thin })
    expect(css('C2')!.background).toBeUndefined()
  })
})

describe('the look follows the table, and the file does not change by it', () => {
  test('rows and columns in and out, a sort, a renamed and a copied sheet, undo', async () => {
    const o = await open()
    await op(o, { op: 'insertRows', at: 2, n: 1 })
    let css = await looks(o)
    expect([2, 3, 4, 5, 6].map((r) => (css(`A${r}`)!.background ? 1 : 0))).toEqual([1, 0, 1, 0, 1])
    expect(css('A7')!.fontWeight).toBe(700)
    await op(o, { op: 'deleteRows', at: 2, n: 1 })
    await op(o, { op: 'insertCols', at: 1, n: 1 })
    css = await looks(o)
    expect(css('D1')!.background).toBe(BLUE)
    await o.engine.call('xlsx.undo', [])
    await op(o, { op: 'sort', range: { r0: 1, c0: 0, r1: 4, c1: 2 }, col: 1, desc: true })
    css = await looks(o)
    expect(await o.shown(0, 1, 0)).toBe('d')
    expect(css('A2')!.background).toBe(PALE)
    expect(css('A3')!.background).toBeUndefined()
    await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 0, name: 'Renamed' }])
    expect((await looks(o))('A1')!.background).toBe(BLUE)
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    await o.load(1)
    // (a copy of a sheet has a copy of its tables, drawn like them)
    expect((await looks(o, 1))('A1')!.background).toBe(BLUE)
    expect((await looks(o))('A1')!.background).toBe(BLUE)
  })

  test('a table deleted has no look left, and undo brings it back', async () => {
    const o = await open()
    await op(o, { op: 'deleteRows', at: 0, n: 6 })
    expect(((await o.engine.call('xlsx.block', [0, 0, 20])) as BlockOut).rows.some((x) => x.cf)).toBe(false)
    await o.engine.call('xlsx.undo', [])
    expect((await looks(o))('A1')!.background).toBe(BLUE)
  })

  test('nothing of the look is saved', async () => {
    const o = await open()
    await looks(o)
    await o.set(0, 'A2', 'z')
    const f = await o.save()
    expect(await f.text('xl/styles.xml')).toBe(STYLES)
    expect(await f.text('xl/worksheets/sheet1.xml')).not.toContain(' s="')
  })

  test('a sheet without a table has no looks', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(GRID) }] }))
    const b = (await o.engine.call('xlsx.block', [0, 0, 20])) as BlockOut
    expect(b.cond).toBeUndefined()
    expect(b.rows.some((x) => x.cf)).toBe(false)
  })

  test('a long table: rows far down, rows the file has no cells for, and few looks for many places', async () => {
    const o = await open({ ref: 'A1:C100000', totals: false, xml: `<row r="1">${cell('A1', 'Item')}${cell('B1', 'Qty')}${cell('C1', 'Price')}</row><row r="100000">${cell('A100000', 'end')}</row>` })
    const b = (await o.engine.call('xlsx.block', [0, 99800, 100000])) as BlockOut
    expect(b.rows.length).toBe(200)
    expect(b.cond).toBe(true)
    // (row 99802 is the 99801st data row: the first stripe)
    expect(b.rows[1].cf![0][2].css!.background).toBe(PALE)
    expect(new Set(b.rows.flatMap((x) => x.cf!.map((run) => run[2]))).size).toBeLessThan(20)
  })
})

test('in a room: every copy draws the table as it has become, also after an undo', async () => {
  const hub = new CollabHub()
  const file = await tableBook()
  const join = async (name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'x', user: { name } })
    return { client, collab }
  }
  const a = await join('a')
  const b = await join('b')
  const settle = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      await Promise.all([a, b].map((x) => x.collab.session.idle()))
      if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
    }
    throw new Error('did not settle')
  }
  const fills = async (c: DocumentClient) => (await c.call('xlsx.block', 0, 0, 10)).rows.map((r) => `${r.r}:${r.cf?.[0][2].css?.background ?? ''}`)
  await settle()
  const plain = await fills(b.client)
  expect(plain).toEqual(['0:#4472c4', '1:#dae3f3', '2:', '3:#dae3f3', '4:', '5:'])
  await a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 2, n: 1 })
  await settle()
  expect(await fills(b.client)).toEqual(await fills(a.client))
  expect(await fills(b.client)).toEqual(['0:#4472c4', '1:#dae3f3', '2:', '3:#dae3f3', '4:', '5:#dae3f3', '6:'])
  await a.client.call('xlsx.undo')
  await settle()
  expect(await fills(b.client)).toEqual(plain)
  a.collab.close()
  b.collab.close()
})

describe('the PDF', () => {
  const EM = testFont({ family: 'Calibri', advance: 600, space: 300 })

  const rgb = (c: { r: number; g: number; b: number }) => [c.r, c.g, c.b].join()

  /** the colors of the filled shapes and of the texts of a page */
  function inks(page: Page) {
    const fills = new Set<string>()
    const text = new Map<string, string>()
    const walk = (items: DrawItem[]) => {
      for (const it of items as any[]) {
        if (it.t === 'group') walk(it.items)
        else if (it.t === 'path' && it.fill?.t === 'color') fills.add(rgb(it.fill.color))
        else if (it.t === 'text') text.set(it.text, rgb(it.fill))
      }
    }
    walk(page.items)
    return { fills, text }
  }

  test('fills, font colors and the stripes are on the page', async () => {
    const o = await open()
    const wb = (o.engine as unknown as { xlsx: Parameters<typeof SheetDrawer.open>[0] }).xlsx
    const drawer = await SheetDrawer.open(wb, 0, { fonts: new FontBook([{ family: 'Calibri', src: EM }]), part: async () => null, date: new Date(0), file: 'b.xlsx' })
    const { fills, text } = inks(await drawer.page(0, { number: 1, total: 1, nth: 1 }))
    expect([...fills].sort()).toEqual(expect.arrayContaining(['218,227,243', '68,114,196']))
    expect(text.get('Item')).toBe('255,255,255')
    expect(text.get('a')).toBe('0,0,0')
  })
})

describe('a table\'s line gives way to every line a format gives', () => {
  const rule = (ref: string, dxf: number) => `<conditionalFormatting sqref="${ref}"><cfRule type="expression" dxfId="${dxf}" priority="${dxf}"><formula>TRUE</formula></cfRule></conditionalFormatting>`
  const DXFS =
    '<dxf><border><top style="dashed"><color rgb="FFFF0000"/></top></border></dxf>' +
    '<dxf><border><bottom style="thin"><color rgb="FF00AA00"/></bottom></border></dxf>'
  const line = (side: string, hex = 'FFFF0000') => `<border><${side} style="thin"><color rgb="${hex}"/></${side}></border>`
  /** STYLES with two more dxfs (5 a dashed red top, 6 a green bottom) and xfs 8 to 11: a red line right, left, top, bottom */
  const styles = STYLES.replace('<borders count="2">', '<borders count="6">')
    .replace('</borders>', `${['left', 'right', 'top', 'bottom'].map((x) => line(x)).join('')}</borders>`)
    .replace('<cellXfs count="8">', '<cellXfs count="12">')
    .replace('</cellXfs>', `${[3, 2, 4, 5].map((b) => `<xf numFmtId="0" fontId="0" fillId="0" borderId="${b}" xfId="0"/>`).join('')}</cellXfs>`)
    .replace('<dxfs count="5">', '<dxfs count="7">')
    .replace('</dxfs>', `${DXFS}</dxfs>`)
  const [RIGHT, LEFT, TOP, BOTTOM] = [8, 9, 10, 11]
  /** a table at B1:D6 */
  const inner = GRID.map((r) => [null, ...r])
  const row = (r: number, cells = '', attrs = '') => `<row r="${r}"${attrs}>${cells}</row>`
  const sheet = (more: Record<number, string> = {}, attrs: Record<number, string> = {}) =>
    Array.from({ length: 12 }, (_, i) => {
      const own = i < 6 ? GRID[i].map((v, c) => cell(`${'BCD'[c]}${i + 1}`, v as string | number)).join('') : ''
      return row(i + 1, `${more[i + 1] ?? ''}${own}${i === 11 ? cell('H12', 'far') : ''}`, attrs[i + 1])
    }).join('')

  /** the book with and without its table: every line drawn without it is drawn the same with it */
  async function kept(spec: Spec, shape: Shape = {}) {
    const draw = async (table: boolean) => {
      const file = await tableBook({ ref: 'B1:D6', grid: inner, styles, ...spec, style: table ? (spec.style ?? undefined) : null })
      return drawing(await openBook(file), { rows: 12, cols: 8, ...shape })
    }
    const plain = await draw(false)
    expect(plain.pdf.length).toBeGreaterThan(0)
    expect(plain.web.size).toBeGreaterThan(0)
    expect(lost(plain, await draw(true))).toEqual([])
  }

  test('conditional formats, on the cell\'s own side and on the one a neighbor faces it with', async () => {
    await kept({ xml: sheet(), tail: rule('C3', 5) + rule('C4', 6) })
    await kept({ xml: sheet(), tail: rule('C7', 5) + rule('A3', 6) })
  })

  test('a column format beside the table', async () => {
    await kept({ xml: sheet({ 12: cell('A12', 'far') }), head: `<cols><col min="1" max="1" width="9" style="${RIGHT}" customWidth="1"/></cols>` }, { colStyles: [[0, 0, RIGHT]] })
  })

  // (the file's own style has medium lines around the table, which a thin one beat by weight before they were weak)
  test('the next column shown, past a hidden one', async () => {
    const head = '<cols><col min="5" max="5" width="9" hidden="1" customWidth="1"/></cols>'
    const xml = sheet().replace(/(<row r="3">)(.*?)(<\/row>)/, `$1$2${cell('F3', { s: LEFT })}$3`)
    await kept({ xml, head, style: 'Mine' }, { hiddenCols: [4] })
  })

  test('the next row shown, past many hidden ones', async () => {
    const hidden = Object.fromEntries([7, 8, 9, 10].map((r) => [r, ' hidden="1"']))
    await kept({ xml: sheet({ 11: cell('C11', { s: TOP }) }, hidden), style: 'Mine' }, { hiddenRows: [6, 7, 8, 9] })
  })

  test('a merged neighbor with its border on its first cell', async () => {
    await kept({ xml: sheet({ 2: cell('A2', { s: RIGHT }) }).replace(/(<row r="2">)(<c r="A2"[^>]*\/>)/, '$1$2'), head: '', tail: '<mergeCells count="1"><mergeCell ref="A2:A4"/></mergeCells>' }, { merges: [{ r0: 1, c0: 0, r1: 3, c1: 0 }] })
    await kept({ xml: sheet({ 7: cell('A7', { s: TOP }) }), tail: '<mergeCells count="1"><mergeCell ref="A7:C8"/></mergeCells>' }, { merges: [{ r0: 6, c0: 0, r1: 7, c1: 2 }] })
  })

  test('a cell\'s line under or over a table\'s cell, and left of it', async () => {
    await kept({ style: 'Mine', xml: sheet({ 7: cell('B7', { s: TOP }), 2: cell('A2', { s: RIGHT }) }).replace(cell('D3', 20), cell('D3', { s: BOTTOM, v: 20 })) })
  })
})

describe('a line of an edge on paper and in the web page', () => {
  const line = (side: string) => `<border><${side} style="thin"><color rgb="FFFF0000"/></${side}></border>`
  /** STYLES with xfs 8 to 10: a red line left, under, all around */
  const styles = STYLES.replace('<borders count="2">', '<borders count="5">')
    .replace('</borders>', `${line('left')}${line('bottom')}<border>${['left', 'right', 'top', 'bottom'].map((x) => line(x).slice(8, -9)).join('')}</border></borders>`)
    .replace('<cellXfs count="8">', '<cellXfs count="11">')
    .replace('</cellXfs>', `${[2, 3, 4].map((b) => `<xf numFmtId="0" fontId="0" fillId="0" borderId="${b}" xfId="0"/>`).join('')}</cellXfs>`)
  const [LEFT, UNDER, AROUND] = [8, 9, 10]
  const RED = '"r":255,"g":0,"b":0'
  const row = (r: number, cells: string, attrs = '') => `<row r="${r}"${attrs}>${cells}</row>`
  const values = (r: number, s?: number) => ['A', 'B', 'C'].map((c) => cell(`${c}${r}`, s ? { s, v: 'h' } : r)).join('')

  const drawn = async (spec: Spec, shape: Shape, table: boolean) => drawing(await openBook(await tableBook({ styles, totals: false, ...spec, style: table ? (spec.style ?? undefined) : null })), shape)

  test('under a repeated title row it is the title row\'s line, not one of the row the sheet has above', async () => {
    const spec: Spec = { ref: 'A1:C100', xml: Array.from({ length: 100 }, (_, i) => row(i + 1, values(i + 1, i ? undefined : UNDER))).join(''), names: '<definedName name="_xlnm.Print_Titles" localSheetId="0">S!$1:$1</definedName>' }
    const plain = await drawn(spec, { rows: 100, cols: 3 }, false)
    expect(plain.pdf.filter((s) => s.as.includes(RED)).length).toBeGreaterThan(3)
    expect(lost(plain, await drawn(spec, { rows: 100, cols: 3 }, true))).toEqual([])
  })

  test('a neighbor that is not printed: the line that wins the edge is drawn from the table\'s side', async () => {
    const beside = (s: number, v?: number) => Array.from({ length: 6 }, (_, i) => row(i + 1, values(i + 1) + cell(`D${i + 1}`, v === undefined ? { s } : { s, v }))).join('')
    const cases: Spec[] = [
      { xml: Array.from({ length: 6 }, (_, i) => row(i + 1, values(i + 1))).join(''), head: `<cols><col min="4" max="4" width="9" style="${LEFT}" customWidth="1"/></cols>` },
      { xml: beside(LEFT, 1), names: '<definedName name="_xlnm.Print_Area" localSheetId="0">S!$A$1:$C$6</definedName>' },
      { xml: beside(LEFT, 1), tail: '<colBreaks count="1" manualBreakCount="1"><brk id="3" man="1"/></colBreaks>' },
    ]
    for (const spec of cases) {
      const { pdf } = await drawn({ ref: 'A1:C6', ...spec }, {}, true)
      // the right edge of column C, on the first page
      const edge = pdf.filter((s) => !s.flat && s.x < 1e5 && Math.abs(s.x - pdf.reduce((m, q) => (q.x < 1e5 ? Math.max(m, q.x) : m), 0)) < 1)
      expect(edge.length).toBe(6)
      expect(edge.every((s) => s.as.includes(RED))).toBe(true)
    }
  })

  test('a merged cell whose last row is hidden keeps its line over a table', async () => {
    const xml = row(1, cell('B1', { s: AROUND, v: 'm' })) + row(2, '') + row(3, '', ' hidden="1"') + [4, 5, 6].map((r) => row(r, ['B', 'C', 'D'].map((c) => cell(`${c}${r}`, r)).join(''))).join('')
    const spec: Spec = { ref: 'B4:D6', xml, tail: '<mergeCells count="1"><mergeCell ref="B1:B3"/></mergeCells>' }
    const shape: Shape = { rows: 6, cols: 4, hiddenRows: [2], merges: [{ r0: 0, c0: 1, r1: 2, c1: 1 }] }
    const plain = await drawn(spec, shape, false)
    expect(plain.pdf.filter((s) => s.as.includes(RED)).length).toBeGreaterThan(0)
    expect(lost(plain, await drawn(spec, shape, true))).toEqual([])
  })

  test('where the web page starts its next table, a line is not said a second time', async () => {
    const xml = Array.from({ length: 150 }, (_, i) => row(i + 1, values(i + 1, i === 99 ? UNDER : undefined))).join('')
    const said = async (gridLines: boolean) => {
      const { web } = await drawn({ ref: 'A1:C150', xml, style: null }, { rows: 150, cols: 3, gridLines }, false)
      return [web.get('row 99 td 0 border-bottom'), web.get('row 100 td 0 border-top')]
    }
    expect(await said(false)).toEqual(['1px solid #ff0000', undefined])
    // (with gridlines the two tables lie over each other by that line: a fill of the later one would cover it)
    expect(await said(true)).toEqual(['1px solid #ff0000', '1px solid #ff0000'])
  })
})

test('many tables side by side', async () => {
  const o = await open({ ref: 'A1:A3', totals: false })
  const wb = (o.engine as unknown as { xlsx: { tables: TableInfo[] } }).xlsx
  const one = wb.tables[0]
  wb.tables.length = 0
  // (out of order, with every other one over the one before it)
  for (let i = 5; i >= 0; i--) wb.tables.push({ ...one, name: `T${i}`, c0: i * 2, c1: i * 2 + (i % 2 ? 2 : 0) })
  const b = (await o.engine.call('xlsx.block', [0, 0, 3])) as BlockOut
  for (const x of b.rows) {
    let last = -1
    for (const [c0, c1] of x.cf!) {
      expect(c0).toBeGreaterThan(last)
      last = c1
    }
  }
})

test('a cell of two tables is the first one\'s, and a table with nothing left is not worked out', async () => {
  const o = await open({ ref: 'A1:C6' })
  const wb = (o.engine as unknown as { xlsx: { tables: TableInfo[] } }).xlsx
  wb.tables.push({ ...wb.tables[0], name: 'U', c1: 4, look: { ...wb.tables[0].look!, name: 'TableStyleDark3' } })
  const css = await looks(o)
  expect(css('A1')!.background).toBe(BLUE)
  expect(css('C2')!.background).toBe(PALE)
  expect(css('D1')!.background).toBe(BLACK)
  const b = (await o.engine.call('xlsx.block', [0, 0, 6])) as BlockOut
  for (const x of b.rows) {
    let last = -1
    for (const [c0, c1] of x.cf!) {
      expect(c0).toBeGreaterThan(last)
      last = c1
    }
  }
})

test('hidden rows after a table are found again when rows are hidden and shown', async () => {
  const o = await open({ totals: false })
  const fill = async () => (await looks(o))('A6')!.background
  expect(await fill()).toBe(PALE)
  await op(o, { op: 'hideRows', a: 2, b: 3, hidden: true })
  expect(await fill()).toBe(PALE)
  await op(o, { op: 'hideRows', a: 1, b: 1, hidden: true })
  expect(await fill()).toBeUndefined()
  await o.engine.call('xlsx.undo', [])
  await o.engine.call('xlsx.undo', [])
  expect(await fill()).toBe(PALE)
})
