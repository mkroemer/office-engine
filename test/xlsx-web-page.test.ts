/** "Download as → Web page" of a sheet: its cells are links where the sheet's are (#400) */
import { expect, test } from 'bun:test'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DocumentClient } from '../src/core/worker/client'
import type { Merge, WorkbookMeta } from '../src/core/xlsx/types'
import { Axis } from '../src/react/xlsx/axis'
import { sheetPrintable } from '../src/react/xlsx/print'
import { en } from '../src/react/strings/en'
import { book, openBook, rows } from './xlsx-builder'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const LINKS = ['https://site.test/?a=1&b=2', 'javascript:alert(1)', 'https://merged.test/', 'https://first.test/', 'https://last.test/']

/** the cells of the first column, as the web page has them */
async function cellsOf() {
  const o = await openBook(
    await book({
      sheets: [
        {
          name: 'S',
          rows: rows([
            ['site'],
            ['script'],
            ['place'],
            ['merged'],
            ['two'],
            [{ f: 'HYPERLINK("https://site.test/"&B6,"formula")', v: 'formula' }, 7],
            [{ f: 'HYPERLINK("#Other!A1","there")', v: 'there' }],
            ['see www.site.test/x, or ann@mail.test.'],
            ['plain <b>'],
          ]),
          tail:
            '<mergeCells count="1"><mergeCell ref="A4:B4"/></mergeCells><hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A2" r:id="rId2"/><hyperlink ref="A3" location="Other!A1"/>' +
            '<hyperlink ref="A4:B4" r:id="rId3"/><hyperlink ref="A5" r:id="rId4"/><hyperlink ref="A5" r:id="rId5"/></hyperlinks>',
        },
        { name: 'Other', rows: rows([[1]]) },
      ],
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${LINKS.map((to, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/hyperlink" Target="${to.replace(/&/g, '&amp;')}" TargetMode="External"/>`).join('')}</Relationships>`,
      },
    }),
  )
  const client = { call: (method: string, ...args: unknown[]) => o.engine.call(method as never, args as never) } as unknown as DocumentClient
  const meta = { sheets: [], styles: [{}], formats: [], baseFont: {} } as unknown as WorkbookMeta
  const merges: Merge[] = [{ r0: 3, c0: 0, r1: 3, c1: 1 }]
  const out = await sheetPrintable(client, () => 0, { rows: 9, cols: 2, rowAxis: new Axis(20), colAxis: new Axis(64), merges, colStyles: [], gridLines: true, done: true }, meta, en)
  return [...renderToStaticMarkup(out.node as never).matchAll(/<tr[^>]*><td[^>]*>(.*?)<\/td>/g)].map((x) => x[1])
}

test('links of the file, of formulas and in a text, those a browser may open', async () => {
  expect(await cellsOf()).toEqual([
    '<a href="https://site.test/?a=1&amp;b=2">site</a>',
    'script',
    'place',
    '<a href="https://merged.test/">merged</a>',
    '<a href="https://last.test/">two</a>',
    '<a href="https://site.test/7">formula</a>',
    'there',
    'see <a href="https://www.site.test/x" class="de-xlink">www.site.test/x</a>, or <a href="mailto:ann@mail.test" class="de-xlink">ann@mail.test</a>.',
    'plain &lt;b&gt;',
  ])
})

/** the table of a sheet of one cell, A1, with these drawings and comments */
async function over(drawings: unknown[], o: { comments?: unknown[]; merges?: Merge[]; hiddenCol?: number; cell?: [string, number]; styles?: object[]; answers?: Record<string, unknown> } = {}) {
  const [text, style] = o.cell ?? ['x', 0]
  const answers: Record<string, unknown> = {
    'xlsx.block': { rows: [{ r: 0, cells: [[0, text, style, 0]] }] },
    'xlsx.hrefs': [],
    'xlsx.sparklines': { styles: [], list: [] },
    'xlsx.drawings': drawings,
    'comments.list': o.comments ?? [],
    ...o.answers,
  }
  const client = {
    call: async (method: string) => {
      if (answers[method] instanceof Error) throw answers[method]
      return answers[method]
    },
    mediaUrl: async (path: string) => {
      if (path === 'bad') throw new Error('unreadable')
      return `blob:${path}`
    },
  } as unknown as DocumentClient
  const colAxis = new Axis(64)
  if (o.hiddenCol !== undefined) colAxis.set(o.hiddenCol, 0)
  const meta = { sheets: [{ path: 's1' }], styles: o.styles ?? [{}], formats: [], baseFont: {} } as unknown as WorkbookMeta
  const out = await sheetPrintable(client, () => 0, { rows: 1, cols: 1, rowAxis: new Axis(20), colAxis, merges: o.merges ?? [], colStyles: [], gridLines: true, done: true }, meta, en)
  const html = renderToStaticMarkup(out.node as never)
  const table = [...html.matchAll(/<tr[\s>].*?<\/tr>/g)].map(([tr]) => [...tr.matchAll(/<td[^>]*>(.*?)<\/td>/g)].map((m) => m[1]))
  /** the drawings, by the place of the cell each is in and where it stands from its corner */
  const placed = table.flatMap((row, r) => row.flatMap((td, c) => [...td.matchAll(/class="de-print-drawing" style="inset-inline-start:([^;]+);top:([^;]+);/g)].map((m) => [r, c, parseFloat(m[1]), parseFloat(m[2])])))
  return { html, table, placed, notice: out.notice }
}
const shape = (c: number, r: number, more: object = {}) => ({ kind: 'picture', title: 'p', from: { c, r, dx: 5, dy: 3 }, size: { w: 30, h: 10 }, ...more })

test('a drawing is in the cell it starts in: the merged one over it, the next one shown, or the last of the table (#284)', async () => {
  // (under a merged cell B2:D3, from its corner)
  expect((await over([shape(2, 2)], { merges: [{ r0: 1, c0: 1, r1: 2, c1: 3 }] })).placed).toEqual([[1, 1, 69, 23]])
  // (from a hidden column: at the start of the next, as the grid has it)
  expect((await over([shape(1, 0)], { hiddenCol: 1 })).placed).toEqual([[0, 1, 5, 3]])
  // far out: the table has a bounded number of empty cells, and the page room for what is past them
  const far = await over([shape(5000, 500_000)])
  expect([far.table.length, far.table[0].length]).toEqual([100, 201])
  expect(far.placed).toEqual([[99, 200, (5000 - 200) * 64 + 5, (500_000 - 99) * 20 + 3]])
  expect(far.html).toContain(`padding-bottom:${500_000 * 20 + 13 - 2000}px`)
})

test('a sheet with drawings and no filled cell has a table under them', async () => {
  const { table, placed } = await over([shape(2, 4)], { cell: ['', 0] })
  expect([table.length, table[0].length]).toEqual([5, 3])
  expect(placed).toEqual([[4, 2, 5, 3]])
})

test('a thread that is not resolved marks its cell, of this sheet', async () => {
  const at = (r: number, c: number, sheet = 's1') => ({ sheet, r, c })
  const comments = [
    { id: 'a', at: at(1, 1) },
    { id: 'b', at: at(0, 2), done: true },
    { id: 'c', at: at(0, 3, 's2') },
    { id: 'd', parent: 'a', at: at(0, 4) },
  ]
  const { table } = await over([], { comments })
  expect(table.map((row) => row.map((td) => td.includes('de-print-mark')))).toEqual([
    [false, false],
    [false, true],
  ])
})

test('turned text is turned, and not cut as a line of text is', async () => {
  const { html } = await over([], { styles: [{}, { textRotate: 90 }], cell: ['up', 1] })
  expect(html).toMatch(/writing-mode:vertical-rl;transform:rotate\(180deg\)[^>]*>up</)
  expect(html).not.toContain('data-de-fit')
})

test('drawings or comments that cannot be read leave the cells their page, and it is said', async () => {
  for (const method of ['xlsx.drawings', 'comments.list']) {
    const page = await over([shape(1, 1)], { answers: { [method]: new Error('Empty XML document') }, comments: [{ id: 'a', at: { sheet: 's1', r: 0, c: 0 } }] })
    expect(page.table[0][0]).toContain('x')
    expect(page.notice).toBe(en.xlsx.webPageWithoutDrawings)
    expect([page.placed.length, page.html.includes('de-print-mark')]).toEqual(method === 'xlsx.drawings' ? [0, true] : [1, false])
  }
  // one picture that cannot be read is a box in its place, and the others stay
  const one = await over([shape(0, 1, { target: 'bad' }), shape(1, 1, { target: 'good' })])
  expect([one.placed.length, one.notice]).toEqual([2, undefined])
  expect(one.html).toContain('src="blob:good"')
})

test('a comment far out does not grow the table', async () => {
  const at = (id: string, r: number, c: number) => ({ id, at: { sheet: 's1', r, c } })
  const { table, html } = await over([], { comments: [at('a', 99, 16_383), at('b', 5, 5), at('c', 500_000, 0), at('d', 19_999, 3)] })
  expect([table.length, table[0].length]).toEqual([6, 6])
  expect(html.match(/de-print-mark/g)).toHaveLength(1)
})
