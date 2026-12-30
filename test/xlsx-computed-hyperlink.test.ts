/** HYPERLINK with an address that is computed: from cells, by a formula, in a branch (#708) */
import { describe, expect, test } from 'bun:test'
import { rowsToXlsx } from '../src/core/convert'
import { OpcPackage } from '../src/core/opc'
import { BlobSource, type ByteSource } from '../src/core/source'
import { openHref } from '../src/core/url'
import { loadDelimited } from '../src/core/xlsx/import'
import { SheetData, XlsxWorkbook } from '../src/core/xlsx/workbook'
import { ZipArchive } from '../src/core/zip'
import { at, book, openBook, rows, type Opened } from './xlsx-builder'

type Cell = string | number | null | { f: string; v?: string | number }
const open = async (cells: Cell[][], more: { name: string; rows?: string }[] = [], names?: string) => openBook(await book({ sheets: [{ name: 'S', rows: rows(cells as never) }, ...more], ...(names ? { names } : {}) }))
const linksOf = async (o: Opened, ref: string, sheet = 0) => ((await o.engine.call('xlsx.cell', [sheet, at(ref).r, at(ref).c])) as { links?: { from: string; href?: string; location?: string; goto?: object }[] } | undefined)?.links
const hrefOf = async (o: Opened, ref: string) => (await linksOf(o, ref))?.map((l) => l.href ?? `#${l.location}`)[0]
/** the address the formula `f` gives in A5, over the values of `DATA` */
const DATA: Cell[][] = [['P-7', 'https://example.com/b1', 3, null, '#S!C1'], ['open', 'shut'], [], []]
const address = async (f: string) => hrefOf(await open([...DATA, [{ f, v: 'shown' }]]), 'A5')

describe('the address is what its formula gives', () => {
  const cases: [string, string, string | undefined][] = [
    ['a text joined with a cell', 'HYPERLINK("https://example.com/item/"&A1,"Item")', 'https://example.com/item/P-7'],
    ['a cell', 'HYPERLINK(B1,"From a cell")', 'https://example.com/b1'],
    ['no friendly name', 'HYPERLINK("https://example.com/"&C1)', 'https://example.com/3'],
    ['a text in the formula, as before', 'HYPERLINK("https://example.com/x","Item")', 'https://example.com/x'],
    ['the branch taken', 'IF(A1<>"",HYPERLINK("https://example.com/"&A1,"Open"),"")', 'https://example.com/P-7'],
    ['the other branch taken', 'IF(A1="",HYPERLINK("https://example.com/"&A1,"Open"),"")', undefined],
    ['one in each branch', 'IF(C1>5,HYPERLINK("https://a.example/"),HYPERLINK("https://b.example/"))', 'https://b.example/'],
    ['no branch for it', 'IF(C1>5,HYPERLINK(B1))', undefined],
    ['IFERROR, no error', 'IFERROR(HYPERLINK(B1,A1),"none")', 'https://example.com/b1'],
    ['IFERROR, an error', 'IFERROR(HYPERLINK(B1,1/0),HYPERLINK("https://other.example/"))', 'https://other.example/'],
    ['IFNA of a lookup', 'IFNA(HYPERLINK(VLOOKUP("x",A1:B2,2,FALSE)),HYPERLINK("https://none.example/"))', 'https://none.example/'],
    ['IFS', 'IFS(C1=1,HYPERLINK("https://1.example/"),C1=3,HYPERLINK("https://3.example/"))', 'https://3.example/'],
    ['SWITCH, its default', 'SWITCH(C1,1,"one",HYPERLINK("https://other.example/"&C1))', 'https://other.example/3'],
    ['CHOOSE', 'CHOOSE(2,"a",HYPERLINK(B1),"c")', 'https://example.com/b1'],
    ['LET', 'LET(id,A1,HYPERLINK("https://example.com/"&id,id))', 'https://example.com/P-7'],
    ['a function of the format of today', 'HYPERLINK("https://example.com/"&TEXTJOIN("-",TRUE,A1,C1),"x")', 'https://example.com/P-7-3'],
    ['INDIRECT', 'HYPERLINK(INDIRECT("B"&1),"x")', 'https://example.com/b1'],
    // (the link of a part of the value is not that of the value)
    ['in the middle of a formula', '"See "&HYPERLINK(B1,"x")', undefined],
    ['counted', 'LEN(HYPERLINK(B1,"x"))', undefined],
    ['an error', 'HYPERLINK("https://example.com/"&1/0,"x")', undefined],
    ['an empty cell', 'HYPERLINK(D1,"x")', undefined],
    ['a number', 'HYPERLINK(C1,"x")', undefined],
    ['a function there is not', 'HYPERLINK(NOSUCH(A1),"x")', undefined],
    ['no argument', 'HYPERLINK()', undefined],
  ]
  for (const [name, f, want] of cases) test(name, async () => expect(await address(f)).toBe(want as string))

  test('a place in the workbook, also by a cell', async () => {
    const o = await open([...DATA, [{ f: 'HYPERLINK("#"&"Other!B"&C1,"x")', v: 'x' }, { f: 'HYPERLINK(E1,"x")', v: 'x' }]], [{ name: 'Other' }])
    expect(await linksOf(o, 'A5')).toEqual([{ from: 'formula', location: 'Other!B3', goto: { sheet: 1, r: 2, c: 1 } }])
    expect(await linksOf(o, 'B5')).toEqual([{ from: 'formula', location: 'S!C1', goto: { sheet: 0, r: 0, c: 2 } }])
  })

  test('a relative and a shared formula read at their own cell', async () => {
    const o = await openBook(
      await book({
        sheets: [
          {
            name: 'S',
            rows: '<row r="1"><c r="A1"><v>1</v></c><c r="B1" t="str"><f t="shared" si="0" ref="B1:B3">HYPERLINK("https://example.com/"&amp;A1,"go")</f><v>go</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2" t="str"><f t="shared" si="0"/><v>go</v></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3" t="str"><f t="shared" si="0"/><v>go</v></c></row>',
          },
        ],
      }),
    )
    expect([await hrefOf(o, 'B1'), await hrefOf(o, 'B2'), await hrefOf(o, 'B3')]).toEqual(['https://example.com/1', 'https://example.com/2', 'https://example.com/3'])
  })
})

test('what a computed address may open is what one in the file may', async () => {
  for (const [parts, opens] of [
    [['javascript:', 'alert(1)'], undefined],
    [['java\tscript', ':alert(1)'], undefined],
    [[' JavaScript', ':alert(1)'], undefined],
    [['data:', 'text/html,x'], undefined],
    [['file:', '///etc/passwd'], undefined],
    [['vbscript:', 'x'], undefined],
    [['/admin', '?a=1'], undefined],
    [['mailto:', 'a@b.example'], 'mailto:a@b.example'],
    [['tel:', '+123'], 'tel:+123'],
    [['https://a.', 'example/'], 'https://a.example/'],
  ] as [string[], string | undefined][]) {
    const o = await open([parts, [{ f: 'HYPERLINK(A1&B1,"x")', v: 'x' }]])
    const [l] = (await linksOf(o, 'A2'))!
    // (the card shows the address as text, and makes it a link when `openHref` has one)
    expect(l.href).toBe((parts[0] + parts[1]).trim())
    expect(openHref(l.href)).toBe(opens as string)
  }
})

test('in the PDF: computed web addresses and places are links, others are not', async () => {
  const links = async (cells: Cell[][]) => {
    const o = await open(cells)
    const pdf = new TextDecoder('latin1').decode(new Uint8Array(await ((await o.engine.call('pdf', [{}])) as Blob).arrayBuffer()))
    return { count: pdf.match(/\/Subtype\/Link/g)?.length ?? 0, to: [...pdf.matchAll(/\/URI\s*\(([^)]*)\)/g)].map((m) => m[1]) }
  }
  expect(await links([['a', 'javascript:alert(1)', 'file:///x'], [{ f: 'HYPERLINK("https://example.com/"&A1,"go")', v: 'go' }, { f: 'HYPERLINK(B1,"js")', v: 'js' }, { f: 'HYPERLINK(C1,"file")', v: 'file' }, { f: 'HYPERLINK("#A"&1,"up")', v: 'up' }]])).toEqual({ count: 2, to: ['https://example.com/a'] })
})

test('it is the one of the values of now: after an edit, Undo, and a change of what the branch asks', async () => {
  const o = await open([['one'], [{ f: 'IF(A1="","",HYPERLINK("https://example.com/"&A1,"go"))', v: 'go' }]])
  expect(await hrefOf(o, 'A2')).toBe('https://example.com/one')
  await o.set(0, 'A1', 'two')
  expect(await hrefOf(o, 'A2')).toBe('https://example.com/two')
  await o.engine.call('xlsx.undo', [])
  expect(await hrefOf(o, 'A2')).toBe('https://example.com/one')
  await o.engine.call('xlsx.sheetOp', [0, { op: 'clear', range: { r0: 0, c0: 0, r1: 0, c1: 0 } }] as never)
  expect(await hrefOf(o, 'A2')).toBeUndefined()
  // (and nothing was changed by asking)
  await o.engine.call('xlsx.undo', [])
  expect(((await o.engine.call('xlsx.cell', [0, 1, 0])) as { value: string }).value).toBe('go')
})

test('a circle, and a formula that reads itself, give the values the cells hold', async () => {
  const o = await open([[{ f: 'B1', v: 'x' }, { f: 'A1', v: 'x' }], [{ f: 'HYPERLINK("https://example.com/"&A1,"go")', v: 'go' }, { f: 'HYPERLINK("https://example.com/"&B2,"me")', v: 'me' }]])
  expect(await hrefOf(o, 'A2')).toBe('https://example.com/x')
  expect(await hrefOf(o, 'B2')).toBe('https://example.com/me')
})

test('from a sheet not read yet: it is read, the view is told, and the address is there then', async () => {
  const o = await open([[{ f: 'HYPERLINK(Rates!A1&Suffix,"go")', v: 'go' }]], [{ name: 'Rates', rows: rows([['https://example.com/']]) }, { name: 'More', rows: rows([['end']]) }], '<definedName name="Suffix">More!$A$1</definedName>')
  const wb = (o.engine as unknown as { xlsx: { onValues?: (p: { sheet: number; recalc?: boolean }) => void } }).xlsx
  const told = new Promise<{ sheet: number; recalc?: boolean }>((done) => (wb.onValues = done))
  // (what the cell holds is not kept waiting)
  expect(await linksOf(o, 'A1')).toBeUndefined()
  expect(await told).toMatchObject({ sheet: 0, recalc: true })
  expect(await hrefOf(o, 'A1')).toBe('https://example.com/end')
})

test('from a row of a large sheet that is not in memory: it is brought in', async () => {
  const bytes = new TextEncoder().encode('1\n'.repeat(5000) + 'https://example.com/far\n')
  const source: ByteSource = {
    size: bytes.length,
    read: async (offset, length) => bytes.subarray(offset, offset + length),
    // (a few KB at a time: the budget is checked between chunks)
    stream: (offset, length) => {
      let pos = offset
      const end = Math.min(offset + length, bytes.length)
      return new ReadableStream<Uint8Array>({
        pull(ctrl) {
          if (pos >= end) return ctrl.close()
          ctrl.enqueue(bytes.slice(pos, Math.min(pos + 4096, end)))
          pos += 4096
        },
      })
    },
  }
  const d = new SheetData()
  await loadDelimited(d, { source, sep: ',', budget: 1000, pageRows: 1024 }, { chunk: async () => {}, reset: () => {} })
  expect(d.pages!.has(5000)).toBe(false)
  const wb = await XlsxWorkbook.open(new OpcPackage(await ZipArchive.open(new BlobSource(await rowsToXlsx([['base']])))), 'xl/workbook.xml')
  await wb.loadSheet(0, () => {})
  d.done = true
  wb.sheetsData.set(0, d)
  d.formulas.set(0, 'HYPERLINK(A5001,"go")')
  expect((await wb.cell(0, 0, 0))?.links).toEqual([{ from: 'formula', href: 'https://example.com/far' }])
})
