import { describe, expect, test } from 'bun:test'
import { strFromU8, unzipSync } from 'fflate'
import { fieldValue, parseCsv, sheetsToXlsx } from '../src/core/convert'
import { htmlToSheets } from '../src/core/html'
import type { ByteSource } from '../src/core/source'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { xlsxDigest } from '../src/collab/xlsx-worker'
import { Engine } from '../src/core/worker/engine'
import { importName, loadDelimited, type LoadReport } from '../src/core/xlsx/import'
import type { BlockOut, RowOut, SheetProgress } from '../src/core/xlsx/types'
import { SheetData, T_BOOL, T_NUM, T_STR } from '../src/core/xlsx/workbook'
import { en } from '../src/react/strings/en'
import { sheetPrintable } from '../src/react/xlsx/print'

const enc = (s: string) => new TextEncoder().encode(s)
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

/** bytes handed out `chunk` at a time: a file can be cut anywhere (inside a quote, a CRLF, a multi-byte character) */
class Chunked implements ByteSource {
  readonly size: number
  constructor(
    private bytes: Uint8Array,
    private chunk: number,
    readonly type?: string,
    readonly name?: string,
  ) {
    this.size = bytes.length
  }
  async read(offset: number, length: number) {
    return this.bytes.subarray(offset, offset + length)
  }
  stream(offset: number, length: number) {
    const end = Math.min(offset + length, this.bytes.length)
    const { bytes, chunk } = this
    let pos = offset
    return new ReadableStream<Uint8Array>({
      pull(ctrl) {
        if (pos >= end) return ctrl.close()
        const next = Math.min(pos + chunk, end)
        ctrl.enqueue(bytes.slice(pos, next))
        pos = next
      },
    })
  }
}

const quiet: LoadReport = { chunk: async () => {}, reset: () => {} }

type Cell = [number, number, unknown]
/** the model's rows as [col, type, value] triples (undefined: a row without cells) */
function cellsOf(d: SheetData): (Cell[] | undefined)[] {
  const out: (Cell[] | undefined)[] = []
  for (let r = 0; r < d.rows.length; r++) {
    const row = d.rows[r]
    if (!row) {
      out.push(undefined)
      continue
    }
    const cells: Cell[] = []
    for (let k = 0; k < row.length; k += 4) cells.push([row[k] as number, row[k + 1] as number, row[k + 2]])
    out.push(cells)
  }
  return out
}

/** what the whole-text parser gives, typed the same way */
function expected(text: string, sep?: string): (Cell[] | undefined)[] {
  const rows = parseCsv(text, sep).map((row) => {
    const cells: Cell[] = []
    row.forEach((v, c) => {
      if (v === '') return
      const k = fieldValue(v, sep === ';')
      cells.push(k === null ? [c, T_STR, v] : typeof k === 'boolean' ? [c, T_BOOL, k ? 1 : 0] : [c, T_NUM, k])
    })
    return cells.length ? cells : undefined
  })
  while (rows.length && rows[rows.length - 1] === undefined) rows.pop()
  return rows
}

async function load(bytes: Uint8Array, chunk: number, opts: { sep?: string; type?: string; budget?: number; pageRows?: number } = {}, report = quiet) {
  const d = new SheetData()
  await loadDelimited(d, { source: new Chunked(bytes, chunk, opts.type), sep: opts.sep, budget: opts.budget, pageRows: opts.pageRows }, report)
  return d
}

describe('a field that looks like a number', () => {
  test('a number past what a double holds is text, not Infinity in the workbook', () => {
    expect(fieldValue('1e999')).toBeNull()
    expect(fieldValue('-1e999')).toBeNull()
    expect(fieldValue('1e308')).toBe(1e308)
    expect(fieldValue('12,5', true)).toBe(12.5)
  })
})

describe('delimited text streamed into a sheet', () => {
  const SAMPLE = 'id,name,note,ok\r\n1,"Pear, green","say ""hi""",TRUE\n2,Apple,"multi\nline",false\r\n\n3,,x,\r4,"a""b"c,,\n"",7,"",008\n5,last line,no break,true'

  test('cut anywhere, the rows are those of the whole text', async () => {
    const bytes = enc(SAMPLE)
    const want = expected(SAMPLE)
    expect(want.length).toBe(8)
    for (const chunk of [1, 2, 3, 5, 7, 11, 64, bytes.length]) {
      const d = await load(bytes, chunk)
      expect(cellsOf(d)).toEqual(want)
      expect(d.maxRow).toBe(7)
      expect(d.maxCol).toBe(3)
      expect(d.structural).toBe(true)
      expect(d.dirtyCols).toBe(true)
    }
  })

  test('values: numbers, booleans, codes and text; a semicolon file reads 12,5 as a number', async () => {
    const d = await load(enc('n;b;code;t;big;sp\n12,5;false;007;1.234,5;1234567890123456; 42 \n'), 4)
    expect(cellsOf(d)[1]).toEqual([
      [0, T_NUM, 12.5],
      [1, T_BOOL, 0],
      [2, T_STR, '007'],
      // (the point between groups of three is a thousands separator, as the number's format says, #232)
      [3, T_NUM, 1234.5],
      [4, T_STR, '1234567890123456'],
      [5, T_NUM, 42],
    ])
    const c = await load(enc('a,b,c,d,e\n1e3,-.5,+7,TRUE,yes\n'), 3)
    expect(cellsOf(c)[1]).toEqual([
      // (a bare exponent is part of what was written, #232; a `+` before a short number is a sign, which its format keeps)
      [0, T_STR, '1e3'],
      [1, T_NUM, -0.5],
      [2, T_NUM, 7],
      [3, T_BOOL, 1],
      [4, T_STR, 'yes'],
    ])
  })

  test('tabs, and a separator given beats the detected one', async () => {
    expect(cellsOf(await load(enc('a\tb\n1\t2\n'), 2))).toEqual(expected('a\tb\n1\t2\n'))
    const d = await load(enc('a,b\tc\n'), 100, { sep: '\t' })
    expect(cellsOf(d)[0]).toEqual([
      [0, T_STR, 'a,b'],
      [1, T_STR, 'c'],
    ])
  })

  test('title line, multiline quoted header, pipe delimiter, and Excel sep= line across chunks and pages', async () => {
    const titled = 'Báo cáo bán hàng\nTên;Giá;SL\nBút;1,5;10\n'
    for (const chunk of [3, 12, titled.length]) {
      expect(cellsOf(await load(enc(titled), chunk))).toEqual(expected(titled, ';'))
    }
    const multiline = '"Họ và tên\n(đầy đủ)";Tuổi;Lương\nAn;30;1,5\n'
    expect(cellsOf(await load(enc(multiline), 5))).toEqual(expected(multiline, ';'))

    const sepSemi = 'sep=;\r\na;b;c\r\n1;2;3\r\n4;5;6\r\n7;8;9\r\n'
    for (const chunk of [1, 5, 6, 7, 16, sepSemi.length]) {
      expect(cellsOf(await load(enc(sepSemi), chunk))).toEqual(expected(sepSemi, ';'))
    }
    // explicit matching sep= with CRLF split across chunk boundary (6 bytes = "sep=;\r")
    expect(cellsOf(await load(enc(sepSemi), 6, { sep: ';' }))).toEqual(expected(sepSemi, ';'))
    // paged sheet starting with sep= skips the directive on page 0 and later pages
    const bigSep = 'sep=;\r\n' + Array.from({ length: 120 }, (_, i) => `${i};${i * 2};${i * 3}`).join('\r\n') + '\r\n'
    const paged = await load(enc(bigSep), 40, { budget: 150, pageRows: 10 })
    expect(paged.pages).toBeDefined()
    expect(await pagedCells(paged)).toEqual(expected(bigSep, ';'))
    // evict page 0 and load it back from the file to confirm starts[0] is past sep=;
    await paged.pages!.ensure(100, 109)
    expect(paged.pages!.has(0)).toBe(false)
    await paged.pages!.ensure(0, 9)
    expect(cellsOfRow(paged.rows[0])).toEqual(expected(bigSep, ';')[0])

    const sepPipe = 'sep=|\nname|qty\npen|3\n'
    const { engine } = await open(enc(sepPipe), 'items.csv')
    expect(await shown(engine)).toEqual([
      ['name', 'qty'],
      ['pen', '3'],
    ])

    const quotedSemi = 'id,description\n1,"Steps:\nopen; then\nclick; then\nsave; then\nclose; done"\n2,ok\n'
    for (const chunk of [5, 16, quotedSemi.length]) {
      expect(cellsOf(await load(enc(quotedSemi), chunk))).toEqual(expected(quotedSemi, ','))
    }
    const longQuoted = 'id,description\n1,"Steps:\n' + 'a;b\n'.repeat(50) + 'end"\n2,ok\n'
    expect(cellsOf(await load(enc(longQuoted), 32))).toEqual(expected(longQuoted, ','))

    const titles = 'title\nHome | Acme\nAbout | Acme\nBlog | Acme\n'
    expect(cellsOf(await load(enc(titles), 8))).toEqual(expected(titles, ','))
    const cmds = 'cmd\nls; pwd\ncd x; ls\n'
    expect(cellsOf(await load(enc(cmds), 8))).toEqual(expected(cmds, ','))
  })

  test('a quote never closed is named by its line in a file with `sep=`', async () => {
    const warnings: string[] = []
    const d = new SheetData()
    await loadDelimited(d, { source: new Chunked(enc('sep=;\na;b\n"c;d\n'), 4), onWarning: (t) => warnings.push(t) }, quiet)
    expect(warnings[0]).toContain('row 3 of the file')
  })

  test('multi-byte UTF-8 split between chunks', async () => {
    const text = 'é,日本語,😀 ok\nçà,"x\n😀",fin\n'
    const bytes = enc(text)
    for (const chunk of [1, 2, 3, 4, 5, bytes.length]) expect(cellsOf(await load(bytes, chunk))).toEqual(expected(text))
  })

  test('byte order marks: UTF-8, UTF-16 LE and BE', async () => {
    const text = 'name,qty\nPêche,3\n'
    const want = expected(text)
    expect(cellsOf(await load(new Uint8Array([0xef, 0xbb, 0xbf, ...enc(text)]), 5))).toEqual(want)
    const le = new Uint8Array(2 + text.length * 2)
    le[0] = 0xff
    le[1] = 0xfe
    const be = new Uint8Array(le.length)
    be[0] = 0xfe
    be[1] = 0xff
    for (let i = 0; i < text.length; i++) {
      const code = text.charCodeAt(i)
      le[2 + i * 2] = code & 0xff
      le[3 + i * 2] = code >> 8
      be[2 + i * 2] = code >> 8
      be[3 + i * 2] = code & 0xff
    }
    expect(cellsOf(await load(le, 3))).toEqual(want)
    expect(cellsOf(await load(be, 3))).toEqual(want)
  })

  test('not UTF-8: read again as Windows-1252, the rows so far dropped first', async () => {
    const ascii = 'id,name\n1,Ann\n2,Bob\n'
    const bytes = new Uint8Array([...enc(ascii), 0x33, 0x2c, 0x50, 0xe9, 0x63, 0x68, 0x65, 0x0a]) // 3,Pêche (é as 0xe9)
    let resets = 0
    const d = await load(bytes, 4, {}, {
      chunk: async () => {},
      reset: () => {
        resets++
      },
    })
    expect(resets).toBe(1)
    expect(cellsOf(d)).toEqual(expected(ascii + '3,Péche\n'))
    // a declared charset is trusted as it is
    resets = 0
    const e = await load(bytes, 4, { type: 'text/csv; charset=iso-8859-1' }, { chunk: async () => {}, reset: () => resets++ })
    expect(resets).toBe(0)
    expect(cellsOf(e)[3]).toEqual([
      [0, T_NUM, 3],
      [1, T_STR, 'Péche'],
    ])
  })

  test('UTF-8 CSV with a stray non-UTF-8 byte stays UTF-8 with U+FFFD and warns', async () => {
    const bytes = new Uint8Array([...enc('Họ tên,Địa chỉ\nNguyễn Văn Đức,Hà Nội\nx,caf'), 0xe9, 0x0a])
    for (const chunk of [3, 17, bytes.length]) {
      const warnings: string[] = []
      const d = new SheetData()
      await loadDelimited(d, { source: new Chunked(bytes, chunk), onWarning: (w) => warnings.push(w) }, quiet)
      expect(cellsOf(d)).toEqual(expected('Họ tên,Địa chỉ\nNguyễn Văn Đức,Hà Nội\nx,caf\uFFFD\n'))
      expect(warnings).toHaveLength(1)
      expect(warnings[0]).toMatch(/could not be read/i)
    }
    const { engine, events } = await open(bytes, 'people.csv')
    expect(await shown(engine)).toEqual([
      ['Họ tên', 'Địa chỉ'],
      ['Nguyễn Văn Đức', 'Hà Nội'],
      ['x', 'caf\uFFFD'],
    ])
    const emitted = events.filter((e) => e.event === 'warning').map((e) => e.data.text)
    expect(emitted).toHaveLength(1)
    expect(emitted[0]).toMatch(/could not be read/i)
  })

  test('column widths come from the first rows; later ones do not change them', async () => {
    const lines = ['short,long column here,n']
    for (let i = 0; i < 6000; i++) lines.push(`a,${i === 5500 ? 'x'.repeat(80) : 'bb'},${i}`)
    const d = await load(enc(lines.join('\n')), 1 << 14)
    // 'long column here' = 16 chars → 18 chars wide; the 80-char text at row 5500 came after the header
    expect(d.colInfo).toEqual([{ min: 1, max: 1, w: 18 * 7, fit: 'long column here' }])
    expect(d.maxRow).toBe(6000)
    // a text wider than 60 characters is capped
    const w = await load(enc(`${'y'.repeat(90)},"two\nlines of text here"\n`), 100)
    expect(w.colInfo).toEqual([
      { min: 0, max: 0, w: 60 * 7 },
      { min: 1, max: 1, w: 20 * 7, fit: 'lines of text here' },
    ])
  })

  test('the view is told as the rows come: header first, then chunks', async () => {
    const lines = ['a,b']
    for (let i = 0; i < 12_000; i++) lines.push(`${i},x${i}`)
    const seen: number[] = []
    const d = new SheetData()
    await loadDelimited(d, { source: new Chunked(enc(lines.join('\n')), 1 << 12) }, {
      chunk: async () => {
        seen.push(d.maxRow + 1)
      },
      reset: () => {},
    })
    // nothing reported before 5000 rows (the widths sample), then growing counts
    expect(seen.length).toBeGreaterThan(2)
    expect(seen[0]).toBeGreaterThanOrEqual(5000)
    for (let i = 1; i < seen.length; i++) expect(seen[i]).toBeGreaterThanOrEqual(seen[i - 1])
    expect(d.maxRow).toBe(12_000)
  })

  test('edges: empty file, blank lines, an unclosed quote, a quote at the very end', async () => {
    expect(cellsOf(await load(new Uint8Array(0), 4))).toEqual([])
    const e = await load(new Uint8Array(0), 4)
    expect(e.maxRow).toBe(-1)
    expect(cellsOf(await load(enc('\n\n'), 1))).toEqual([])
    expect(cellsOf(await load(enc('a\n\n\nb\n'), 1))).toEqual(expected('a\n\n\nb\n'))
    expect(cellsOf(await load(enc('a,"unclosed\nquote'), 3))).toEqual(expected('a,"unclosed\nquote'))
    expect(cellsOf(await load(enc('a,"end"'), 2))).toEqual(expected('a,"end"'))
    expect(cellsOf(await load(enc('a,"end"\r'), 7))).toEqual(expected('a,"end"\r'))
  })
})

async function open(src: Blob | ArrayBuffer | Uint8Array, name?: string) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = await engine.open(src, name ? { name } : {})
  return { engine, info, events }
}

async function shown(engine: Engine, sheet = 0, rows = 50) {
  await engine.call('xlsx.load', [sheet])
  await sleep(50)
  const block: any = await engine.call('xlsx.block', [sheet, 0, rows])
  return block.rows.map((row: any) => row.cells.map((c: any) => c[1]))
}

describe('CSV through the engine', () => {
  test('opens as a workbook whose sheet streams in; saved, it is a plain workbook with the rows', async () => {
    const lines = ['id,city,population']
    for (let i = 1; i <= 7000; i++) lines.push(`${i},City ${i},${i * 1000}`)
    const file = new File([lines.join('\n')], 'cities.csv', { type: 'text/csv' })
    const { engine, info, events } = await open(file)
    expect(info).toMatchObject({ kind: 'xlsx', name: 'cities.csv', imported: 'csv' })
    expect(info.xlsx!.sheets.map((s) => s.name)).toEqual(['cities'])
    const rows = await shown(engine, 0, 3)
    expect(rows).toEqual([
      ['id', 'city', 'population'],
      ['1', 'City 1', '1000'],
      ['2', 'City 2', '2000'],
    ])
    const progress = events.filter((e) => e.event === 'xlsx:progress').map((e) => e.data)
    // 'population' (10 characters) is the one header wider than 9; the rows' texts are shorter
    // ('City 1000' is 9 characters: the default width, and listed for the view to measure)
    expect(progress[0].colInfo).toEqual([
      { min: 1, max: 1, w: 64, fit: 'City 1000' },
      { min: 2, max: 2, w: 12 * 7, fit: 'population' },
    ])
    expect(progress[0].defaultRowH).toBeDefined()
    expect(progress.at(-1)).toMatchObject({ rows: 7001, cols: 3, done: true })
    const detail: any = await engine.call('xlsx.cell', [0, 7000, 2])
    expect(detail).toMatchObject({ value: '7000000', type: 'number' })

    const saved = (await engine.call('save', [])) as Blob
    const again = await open(saved)
    expect(again.info.imported).toBeUndefined()
    expect(again.info.xlsx!.sheets.map((s) => s.name)).toEqual(['cities'])
    const back = await shown(again.engine, 0, 7001)
    expect(back.length).toBe(7001)
    expect(back[7000]).toEqual(['7000', 'City 7000', '7000000'])
    const layout = again.events.filter((e) => e.event === 'xlsx:progress').map((e) => e.data)[0]
    expect(layout.colInfo).toEqual([{ min: 2, max: 2, w: 12 * 7 }])
  })

  test('saving before the sheet was ever loaded keeps the rows', async () => {
    const { engine } = await open(new File(['a,b\n1,2\n3,4\n'], 'data.csv'))
    const saved = (await engine.call('save', [])) as Blob
    const again = await open(saved)
    expect(await shown(again.engine)).toEqual([
      ['a', 'b'],
      ['1', '2'],
      ['3', '4'],
    ])
  })

  test('edits on top of the streamed rows are saved with them', async () => {
    const { engine } = await open(new File(['a,b\n1,2\n'], 'data.csv'))
    await shown(engine)
    await engine.call('xlsx.set', [0, [{ r: 1, c: 1, input: '=A2*10' }, { r: 2, c: 0, input: 'new' }]])
    expect(await shown(engine)).toEqual([
      ['a', 'b'],
      ['1', '10'],
      ['new'],
    ])
    const again = await open((await engine.call('save', [])) as Blob)
    expect(await shown(again.engine)).toEqual([
      ['a', 'b'],
      ['1', '10'],
      ['new'],
    ])
  })

  test('the sheet of an import is named as asked, or after the file', () => {
    const from = (name: string | undefined, file?: string) => importName({ name: file } as Parameters<typeof importName>[0], name)
    expect(from('data.2024')).toBe('data.2024')
    expect(from('Sales 25.12.2026', 'x.tsv')).toBe('Sales 25.12.2026')
    expect(from('  ')).toBe('')
    expect(from(undefined, 'cities.tsv')).toBe('cities')
    expect(from(undefined, 'v1.2 cities.txt')).toBe('v1.2 cities')
    expect(from(undefined)).toBe('')
  })

  test('xlsx.import: a new sheet after the current one with the file’s rows, named after the file', async () => {
    const { engine } = await open(new File(['a,b\n1,2\n'], 'data.csv'))
    await shown(engine)
    const res: any = await engine.call('xlsx.import', [0, new File(['city\tpop\nHanoi\t8.4\n'], 'cities.tsv'), { sep: '\t' }])
    expect(res.sheets.map((s: any) => s.name)).toEqual(['data', 'cities'])
    expect(await shown(engine, 1)).toEqual([
      ['city', 'pop'],
      ['Hanoi', '8.4'],
    ])
    // a name given, a buffer instead of a file, the separator detected
    const res2: any = await engine.call('xlsx.import', [0, enc('x;y\n1,5;2\n').buffer, { name: 'EU data' }])
    expect(res2.sheets.map((s: any) => s.name)).toEqual(['data', 'EU data', 'cities'])
    expect(await shown(engine, 1)).toEqual([
      ['x', 'y'],
      ['1.5', '2'],
    ])
    expect(await engine.call('dirty', [])).toBe(true)
    const again = await open((await engine.call('save', [])) as Blob)
    expect(again.info.xlsx!.sheets.map((s) => s.name)).toEqual(['data', 'EU data', 'cities'])
    expect(await shown(again.engine, 2)).toEqual([
      ['city', 'pop'],
      ['Hanoi', '8.4'],
    ])
    expect(await shown(again.engine, 0)).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ])
  })

  test('an empty .csv is an empty workbook; a TSV opens by its extension', async () => {
    const { engine, info } = await open(new Uint8Array(0), 'empty.csv')
    expect(info.kind).toBe('xlsx')
    expect(await shown(engine)).toEqual([])
    const again = await open((await engine.call('save', [])) as Blob)
    expect(again.info.kind).toBe('xlsx')
    const tsv = await open(enc('a,b\tc\n'), 'd.tsv')
    expect(tsv.info.imported).toBe('tsv')
    expect(await shown(tsv.engine)).toEqual([['a,b', 'c']])
  })
})

// ---------------------------------------------------------------- rows past the budget: read from the file by pages

/** rows with ids, repeated names, amounts and quoted notes; a quoted line break every 50 rows, a blank line every 97 */
function bigText(n: number): string {
  const lines = ['id,name,amount,note']
  for (let i = 1; i <= n; i++) {
    if (i % 97 === 0) lines.push('')
    lines.push(i % 50 === 0 ? `${i},"two\nlines",${(i * 1.5).toFixed(1)},x` : `${i},Name ${i % 37},${(i * 1.5).toFixed(1)},"n, ${i}"`)
  }
  return lines.join('\n') + '\n'
}

function cellsOfRow(row: unknown[] | undefined): Cell[] | undefined {
  if (!row) return undefined
  const cells: Cell[] = []
  for (let k = 0; k < row.length; k += 4) cells.push([row[k] as number, row[k + 1] as number, row[k + 2]])
  return cells
}

/** every row of a paged sheet, page by page, as `cellsOf` gives them */
async function pagedCells(d: SheetData): Promise<(Cell[] | undefined)[]> {
  const pages = d.pages!
  const out: (Cell[] | undefined)[] = []
  for (let p = 0; p * pages.size <= d.maxRow; p++) {
    const rows = await pages.peek(p)
    for (let k = 0; k < pages.size && p * pages.size + k <= d.maxRow; k++) out.push(cellsOfRow(rows[k]))
  }
  while (out.length && out[out.length - 1] === undefined) out.pop()
  return out
}

describe('rows past the budget stay in the file, read by pages', () => {
  const TEXT = bigText(3000)
  const want = expected(TEXT)

  test('the first pages are in memory, the rest counted; every page reads back right', async () => {
    const d = await load(enc(TEXT), 777, { budget: 1000, pageRows: 50 })
    const pages = d.pages!
    expect(pages).toBeDefined()
    expect(pages.complete).toBe(true)
    expect(d.maxRow).toBe(want.length - 1)
    expect(d.maxCol).toBe(3)
    // the budget was passed while page 5 or 6 streamed in: those before it stayed
    expect(pages.count).toBeGreaterThanOrEqual(5)
    expect(pages.count).toBeLessThanOrEqual(7)
    expect(pages.has(10)).toBe(true)
    expect(pages.has(2000)).toBe(false)
    expect(d.rows[2000]).toBeUndefined()
    expect(await pagedCells(d)).toEqual(want)
    // the same file under the budget: every row in memory, no pages
    const whole = await load(enc(TEXT), 777)
    expect(whole.pages).toBeUndefined()
    expect(cellsOf(whole)).toEqual(want)
  })

  test('pages come as rows are needed and the least recently used leave; pinned (edited) pages stay; too many rows at once is refused', async () => {
    const d = await load(enc(TEXT), 1000, { budget: 1000, pageRows: 50 })
    const pages = d.pages!
    await pages.ensure(2000, 2100)
    expect(pages.has(2000) && pages.has(2050) && pages.has(2100)).toBe(true)
    expect(cellsOfRow(d.rows[2050])).toEqual(want[2050])
    expect(pages.cells).toBeLessThanOrEqual(1000)
    expect(pages.has(10)).toBe(false)
    expect(d.rows[10]).toBeUndefined()
    pages.pin(2050)
    await pages.ensure(0, 120)
    expect(pages.has(10)).toBe(true)
    expect(pages.has(2050)).toBe(true)
    expect(pages.has(2000)).toBe(false)
    expect(pages.cells).toBeLessThanOrEqual(1000)
    await expect(pages.ensure(0, 2000)).rejects.toThrow(/More rows at once/)
    // rows past the file's are never paged
    expect(pages.has(5000)).toBe(true)
  })

  test('UTF-16 (units split between chunks) and Windows-1252 (read again) files page too', async () => {
    const u16 = new Uint8Array(2 + TEXT.length * 2)
    u16[0] = 0xff
    u16[1] = 0xfe
    for (let i = 0; i < TEXT.length; i++) {
      const c = TEXT.charCodeAt(i)
      u16[2 + 2 * i] = c & 0xff
      u16[3 + 2 * i] = c >> 8
    }
    const d = await load(u16, 333, { budget: 1000, pageRows: 50 })
    expect(d.pages).toBeDefined()
    expect(await pagedCells(d)).toEqual(want)

    const latin = TEXT.replace('Name 5,', 'café,').replace('Name 7,', 'naïve,')
    const bytes = Uint8Array.from(latin, (ch) => ch.charCodeAt(0))
    let resets = 0
    const e = await load(bytes, 500, { budget: 1000, pageRows: 50 }, { chunk: async () => {}, reset: () => resets++ })
    expect(resets).toBe(1)
    expect(e.pages).toBeDefined()
    expect(await pagedCells(e)).toEqual(expected(latin))
  })

  test('any text cut into pages reads back as the whole text does', async () => {
    let seed = 7
    const rnd = (n: number) => {
      seed = (seed * 1103515245 + 12345) & 0x7fffffff
      return seed % n
    }
    const alphabet = ['a', 'b', '"', ',', ',', '\n', '\n', '\r', ' ', '1']
    for (let i = 0; i < 300; i++) {
      let text = ''
      const n = 1 + rnd(60)
      for (let k = 0; k < n; k++) text += alphabet[rnd(alphabet.length)]
      const d = await load(enc(text), 1 + rnd(9), { sep: ',', budget: 1, pageRows: 1 + rnd(3) })
      const got = d.pages ? await pagedCells(d) : cellsOf(d)
      const exp = expected(text, ',')
      expect([text, got]).toEqual([text, exp])
      expect([text, d.maxRow]).toEqual([text, exp.length - 1])
    }
  })

  test('through the engine: blocks, find, the cell, an edit far down, formulas, sort, export and save', async () => {
    const eng = new Engine(() => {})
    await eng.open(new Blob([TEXT], { type: 'text/csv' }), { name: 'big.csv', residentCells: 1000, pageRows: 50 })
    let last: SheetProgress | undefined
    await (eng as any).xlsx.loadSheet(0, (p: SheetProgress) => {
      last = p
    })
    expect(last!.rows).toBe(want.length)
    expect(last!.done).toBe(true)
    const texts = (rows: RowOut[]) => rows.map((r) => [r.r, r.cells.map((c) => [c[0], c[1]])])
    const wantTexts = (r0: number, r1: number) => {
      const out: [number, (string | number)[][]][] = []
      // (an amount shows with the decimal its field has: `4308.0`)
      for (let r = r0; r < r1; r++) if (want[r]) out.push([r, want[r]!.map((c) => [c[0], c[0] === 2 && c[1] === T_NUM ? (c[2] as number).toFixed(1) : String(c[2])])])
      return out
    }
    const far = (await eng.call('xlsx.block', [0, 2900, 2960])) as BlockOut
    expect(far.complete).toBe(true)
    expect(texts(far.rows)).toEqual(wantTexts(2900, 2960))
    expect(await eng.call('xlsx.cell', [0, want.length - 1, 1])).toMatchObject({ value: 'two\nlines' })
    expect(await eng.call('xlsx.find', [0, 'n, 2999'])).toEqual([{ r: want.length - 2, c: 3, text: 'n, 2999' }])
    // an edit far down, and a formula near the top reading a far row: both rows' pages come in and stay
    const r = 2500
    const id = Number(want[r]![0][2])
    await eng.call('xlsx.set', [0, [{ r, c: 1, input: 'edited' }, { r: 10, c: 5, input: `=A${r + 1}*2` }]])
    expect(await eng.call('xlsx.cell', [0, 10, 5])).toMatchObject({ value: String(id * 2), formula: `=A${r + 1}*2` })
    for (const r0 of [0, 1000, 1500, 2000, 2900, 500]) await eng.call('xlsx.block', [0, r0, r0 + 128])
    const edited = (await eng.call('xlsx.block', [0, r, r + 1])) as BlockOut
    expect(edited.rows[0].cells[1]).toEqual([1, 'edited', 0, 0])
    // a formula over every row of the sheet cannot be computed from memory
    await expect(eng.call('xlsx.set', [0, [{ r: 0, c: 6, input: '=SUM(A:A)' }]])).rejects.toThrow(/More rows at once/)
    // rows cannot move, a small range sorts
    await expect(eng.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 5, n: 1 }])).rejects.toThrow(/cannot be inserted/)
    await eng.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 2800, c0: 0, r1: 2810, c1: 3 }, col: 0, desc: true }])
    const sorted = (await eng.call('xlsx.block', [0, 2800, 2801])) as BlockOut
    expect(sorted.rows[0].cells[0][1]).toBe(String(Number(want[2810]![0][2])))
    // the whole sheet as CSV, page by page
    const csv = await ((await eng.call('xlsx.text', [0, ','])) as Blob).text()
    const lines = csv.split('\r\n')
    // a paged sheet's whole used range (the formula made it 6 columns wide), a byte order mark first (text() drops it)
    expect([...new Uint8Array(await ((await eng.call('xlsx.text', [0, ','])) as Blob).arrayBuffer()).slice(0, 3)]).toEqual([0xef, 0xbb, 0xbf])
    expect(lines[0]).toBe('id,name,amount,note,,')
    expect(lines[r]).toBe(`${id},edited,${(id * 1.5).toFixed(1)},"n, ${id}",,`)
    expect(lines.length).toBe(want.length + 1)
    // saved as a workbook: every row, with the edits
    const saved = (await eng.call('save', [])) as Blob
    const again = new Engine(() => {})
    await again.open(saved, { name: 'big.xlsx' })
    let l2: SheetProgress | undefined
    await (again as any).xlsx.loadSheet(0, (p: SheetProgress) => {
      l2 = p
    })
    expect(l2!.rows).toBe(want.length)
    const b2 = (await again.call('xlsx.block', [0, r, r + 1])) as BlockOut
    expect(b2.rows[0].cells.map((c) => c[1])).toEqual([String(id), 'edited', (id * 1.5).toFixed(1), `n, ${id}`])
    expect(texts(((await again.call('xlsx.block', [0, 2900, 2960])) as BlockOut).rows)).toEqual(wantTexts(2900, 2960))
  })

  test('Excel’s row limit: a sheet with more rows is not saved as a workbook, its CSV still is', async () => {
    const eng = new Engine(() => {})
    await eng.open(new Blob(['a,b\n1,2\n'], { type: 'text/csv' }), { name: 's.csv' })
    await (eng as any).xlsx.loadSheet(0, () => {})
    await eng.call('xlsx.set', [0, [{ r: 1_048_576, c: 0, input: 'x' }]])
    await expect(eng.call('save', [])).rejects.toThrow(/1,048,577 rows: an Excel workbook holds at most 1,048,576/)
    const csv = await ((await eng.call('xlsx.text', [0, ','])) as Blob).text()
    expect(csv.endsWith('x,\r\n')).toBe(true)
  })
})

// ---------------------------------------------------------------- nothing of a large sheet is left out

/** `id,name` and `n` rows of a paged sheet's kind: row r (from 0) holds r in column A */
const numbered = (n: number, note = 'n') => 'id,name,note\n' + Array.from({ length: n }, (_, i) => `${i + 1},Item ${i + 1},${note}`).join('\n') + '\n'
/** a note long enough that a file of a thousand rows comes in several reads: only then does it stay in the file */
const NOTE = 'n'.repeat(400)

/** an engine with the text open and its sheet loaded; `paged`: 100 pages of 50 rows with room for `budget` cells */
async function sheetOf(text: string | Uint8Array, paged: boolean | number = true) {
  const warnings: string[] = []
  const eng = new Engine((e, data: any) => void (e === 'warning' && warnings.push(data.text)))
  const budget = typeof paged === 'number' ? paged : 2000
  await eng.open(new Blob(['a\n'], { type: 'text/csv' }), { name: 'big.csv' })
  // (in reads of a fixed size: a small Blob comes in one, and then the whole of it is in memory)
  const wb = (eng as any).xlsx
  const source = new Chunked(typeof text === 'string' ? enc(text) : text, 1 << 14)
  wb.loaders.set(wb.sheets[0].path, (d: SheetData, r: LoadReport) => loadDelimited(d, { source, ...(paged ? { budget, pageRows: 50 } : {}) }, r))
  await wb.loadSheet(0, () => {})
  const d: SheetData = (eng as any).xlsx.sheetsData.get(0)
  expect(!!d.pages).toBe(!!paged)
  /** the sheet as CSV lines, without the empty fields and lines at their ends */
  const lines = async (of: Engine = eng) => {
    const out = (await ((await of.call('xlsx.text', [0, ','])) as Blob).text()).split('\r\n').map((l) => l.replace(/,+$/, ''))
    while (out.length && !out[out.length - 1]) out.pop()
    return out
  }
  const set = (r: number, c: number, input: string) => eng.call('xlsx.set', [0, [{ r, c, input }]])
  const op = (o: unknown) => eng.call('xlsx.sheetOp', [0, o as never])
  const value = async (r: number, c: number) => ((await eng.call('xlsx.cell', [0, r, c])) as { value?: string } | undefined)?.value
  /** the lines of the workbook saved and opened again */
  const saved = async () => {
    const again = new Engine(() => {})
    await again.open((await eng.call('save', [])) as Blob, { name: 'x.xlsx' })
    await (again as any).xlsx.loadSheet(0, () => {})
    return lines(again)
  }
  return { eng, d, lines, set, op, value, saved, warnings }
}

describe('a sheet read by pages keeps every edit', () => {
  const TEXT = numbered(1000, NOTE)

  test('rows typed or formatted past the last row of the file are exported and saved (#596)', async () => {
    const s = await sheetOf(TEXT)
    await s.set(1001, 1, 'Total')
    await s.set(1002, 1, 'Checked')
    // (in a page the file has nothing of)
    await s.set(1200, 0, 'Far')
    await s.eng.call('xlsx.format', [0, { r0: 1210, c0: 0, r1: 1210, c1: 0 }, { b: true }])
    for (const out of [await s.lines(), await s.lines(), await s.saved()]) {
      expect(out.slice(1000, 1003)).toEqual([`1000,Item 1000,${NOTE}`, ',Total', ',Checked'])
      expect(out[1200]).toBe('Far')
    }
    // the file's rows of the page that was typed past are still there
    expect((await s.lines())[970]).toBe(`970,Item 970,${NOTE}`)
    // undone and redone, after the pages were gone through
    await s.eng.call('xlsx.undo', [])
    await s.eng.call('xlsx.undo', [])
    await s.eng.call('xlsx.undo', [])
    expect((await s.lines()).slice(1001)).toEqual([',Total'])
    await s.eng.call('xlsx.redo', [])
    expect((await s.lines()).slice(1001)).toEqual([',Total', ',Checked'])
  })

  test('every kind of write gives what the same file held in memory gives, its pages gone through in between', async () => {
    const paged = await sheetOf(TEXT)
    const whole = await sheetOf(TEXT, false)
    const block = (await whole.eng.call('xlsx.copy', [0, { r0: 1, c0: 0, r1: 2, c1: 2 }])) as any
    const range = (r0: number, r1 = r0, c0 = 0, c1 = 2) => ({ r0, c0, r1, c1 })
    const steps: [string, unknown[]][] = [
      ['xlsx.set', [0, [{ r: 300, c: 1, input: 'typed' }, { r: 999, c: 3, input: '=A1000*2' }]]],
      ['xlsx.sheetOp', [0, { op: 'paste', range: range(400, 401), from: { sheet: block.sheet, r0: 1, c0: 0 }, cells: block.cells }]],
      ['xlsx.sheetOp', [0, { op: 'fill', range: range(500, 510, 1, 1), dir: 'down', mode: 'copy' }]],
      ['xlsx.sheetOp', [0, { op: 'clear', range: range(600, 605, 1, 2) }]],
      ['xlsx.format', [0, range(700, 702, 0, 0), { numFmt: '0.00' }]],
      ['xlsx.sheetOp', [0, { op: 'sort', range: range(800, 820), col: 0, desc: true }]],
      ['xlsx.replace', [0, 'Item 90', 'Thing 90', {}]],
      ['xlsx.undo', []],
      ['xlsx.undo', []],
      ['xlsx.redo', []],
      ['xlsx.redo', []],
      // as a room applies another's operation
    ]
    for (const [method, args] of steps) {
      for (const s of [paged, whole]) await s.eng.call(method as never, structuredClone(args) as never)
      // (reads every page, so that those without edits are dropped)
      expect([method, await paged.lines()]).toEqual([method, await whole.lines()])
    }
    expect(await paged.saved()).toEqual(await whole.saved())
  })
})

describe('pages with edits leave room for the rest (#657)', () => {
  const TEXT = numbered(3000, NOTE)

  test('an edit that would fill the memory is refused before it is made; save and export work, before and after Undo', async () => {
    const s = await sheetOf(TEXT)
    const clear = (r0: number, r1: number) => s.op({ op: 'clear', range: { r0, c0: 1, r1, c1: 1 } })
    await expect(clear(1, 3000)).rejects.toThrow(/no room for this many more \(about [\d,]+ more rows\)/)
    expect(await s.value(1, 1)).toBe('Item 1')
    // as many smaller ones as fit, then one more
    let done = 0
    await expect(
      (async () => {
        for (let r = 1; r < 3000; r += 100, done++) await clear(r, r)
      })(),
    ).rejects.toThrow(/no room/)
    expect(done).toBeGreaterThan(5)
    const out = await s.lines()
    expect(out.length).toBe(3001)
    expect(out[101]).toBe(`101,,${NOTE}`)
    expect((await s.saved())[3000]).toBe(`3000,Item 3000,${NOTE}`)
    // the end of the file can be shown, and a row already edited edited again
    expect(await s.value(3000, 1)).toBe('Item 3000')
    await s.set(1, 1, 'again')
    await s.eng.call('xlsx.undo', [])
    await s.eng.call('xlsx.undo', [])
    expect((await s.lines()).length).toBe(3001)
    expect((await s.saved()).length).toBe(3001)
  })
})

describe('copies of a room that hold other rows of a sheet agree on it', () => {
  const TEXT = numbered(3000, NOTE)
  const digest = (s: Awaited<ReturnType<typeof sheetOf>>) => xlsxDigest((s.eng as any).xed())
  const format = (s: Awaited<ReturnType<typeof sheetOf>>, range: unknown, patch: unknown) => s.eng.call('xlsx.format', [0, range as never, patch as never])

  test('a dynamic array over formatted cells that only one of them could fill', async () => {
    const [some, all] = [await sheetOf(TEXT), await sheetOf(TEXT, false)]
    for (const s of [some, all]) {
      await format(s, { r0: 1, c0: 4, r1: 1, c1: 4 }, { b: true })
      await s.set(0, 4, '=SEQUENCE(300)')
    }
    expect([await some.value(0, 4), await all.value(0, 4)]).toEqual(['#SPILL!', '1'])
    expect(await digest(some)).toBe(await digest(all))
  })

  test('a format of a whole column, over cells with formats of their own', async () => {
    const [some, all] = [await sheetOf(TEXT), await sheetOf(TEXT, false)]
    const column = { r0: 0, c0: 1, r1: 1_048_575, c1: 1 }
    for (const s of [some, all]) {
      await format(s, column, { b: true })
      await format(s, { r0: 5, c0: 1, r1: 6, c1: 1 }, { i: true })
      await format(s, column, { numFmt: '0.00' })
    }
    expect(await digest(some)).toBe(await digest(all))
  })
})

describe('rows an edit has brought into memory stay until it is made', () => {
  const TEXT = numbered(3000, 'n'.repeat(100))
  const sum = String((1000 + 1299) * 150)

  /** `edit` while a view scrolls, the rows the edit wants coming slowly */
  async function whileScrolling(edit: (s: Awaited<ReturnType<typeof sheetOf>>) => Promise<unknown>, typed: boolean, from = 0) {
    const s = await sheetOf(TEXT, 1500)
    if (typed) await s.set(0, 3, '=SUM(A1001:A1300)')
    const block = (r: number) => s.eng.call('xlsx.block', [0, r, r + 10])
    // (some of those rows in memory and the first to leave, the others not)
    await s.lines()
    await s.eng.call('xlsx.block', [0, 1000, 1100])
    for (let k = 0; k < 6; k++) await block(2000 + k * 50)
    const pages = s.d.pages as any
    const read = pages.read
    pages.read = async (p: number) => {
      await new Promise((r) => setTimeout(r, p >= 20 && p < 30 ? 15 : 0))
      return read(p)
    }
    let done = false
    const view = (async () => {
      for (let i = from; !done; i++) {
        await new Promise((r) => setTimeout(r, 1))
        await block(((i * 7) % 15) * 50 + 100)
      }
    })()
    try {
      await edit(s)
    } finally {
      done = true
      await view
    }
    return s
  }

  test('a formula and a value set at once are both made', async () => {
    // (which pages the view has asked for when the edit's arrive differs from one start to the next)
    for (let from = 0; from < 8; from++) {
      const s = await whileScrolling((s) => s.eng.call('xlsx.set', [0, [{ r: 0, c: 3, input: '=SUM(A1001:A1300)' }, { r: 1000, c: 0, input: '7' }]]), false, from)
      expect(await s.value(0, 3)).toBe(String(Number(sum) - 1000 + 7))
      await s.eng.call('xlsx.undo', [])
      expect((await s.lines())[1000]).toStartWith('1000,')
    }
  })

  test('a formula that fits is computed, not #VALUE!', async () => {
    const s = await whileScrolling((s) => s.op({ op: 'sort', range: { r0: 10, c0: 0, r1: 20, c1: 2 }, col: 0, desc: true }), true)
    expect(await s.value(0, 3)).toBe(sum)
    expect(s.warnings).toEqual([])
  })
})

describe('a whole column of a sheet read by pages is formatted by the column', () => {
  const TEXT = numbered(3000, NOTE)
  const column = { r0: 0, c0: 0, r1: 1_048_575, c1: 0 }

  test('every row of it, without room for them, and Undo and Redo of it', async () => {
    const s = await sheetOf(TEXT)
    const format = (range: unknown, patch: unknown) => s.eng.call('xlsx.format', [0, range as never, patch as never])
    // (cells with a format of their own, in pages kept for their edits)
    await s.set(100, 0, '7')
    await format({ r0: 200, c0: 0, r1: 200, c1: 0 }, { numFmt: '0%' })
    const before = await s.lines()
    await format(column, { numFmt: '0.00' })
    const want = before.map((l, i) => (i ? l.replace(/^[^,]*/, `${i === 100 ? 7 : i}.00`) : l))
    expect(await s.lines()).toEqual(want)
    expect(await s.saved()).toEqual(want)
    await s.eng.call('xlsx.undo', [])
    expect(await s.lines()).toEqual(before)
    await s.eng.call('xlsx.redo', [])
    expect(await s.lines()).toEqual(want)
    await format(column, { clear: true })
    expect(await s.lines()).toEqual(before.map((l, i) => (i === 200 ? l.replace(/^[^,]*/, '200') : l)))
    await s.eng.call('xlsx.undo', [])
    expect(await s.lines()).toEqual(want)
  })
})

describe('formulas of a sheet read by pages keep their values (#660)', () => {
  const TEXT = numbered(2000, NOTE)
  const sum = String((101 + 200) * 50)

  test('a sort elsewhere, its undo and its redo, after the pages the formula reads were dropped', async () => {
    const s = await sheetOf(TEXT)
    await s.set(0, 4, '=SUM(A102:A201)')
    await s.set(1, 4, '=IFERROR(E1*2,"no")')
    await s.lines()
    expect(s.d.pages!.has(150)).toBe(false)
    await s.op({ op: 'sort', range: { r0: 10, c0: 0, r1: 20, c1: 2 }, col: 0, desc: true })
    expect([await s.value(0, 4), await s.value(1, 4)]).toEqual([sum, String(Number(sum) * 2)])
    for (const m of ['xlsx.undo', 'xlsx.redo'] as const) {
      await s.lines()
      await s.eng.call(m, [])
      expect((await s.lines())[0]).toBe(`id,name,note,,${sum}`)
    }
    expect((await s.saved())[1]).toBe(`1,Item 1,${NOTE},,${Number(sum) * 2}`)
    expect(s.warnings).toEqual([])
  })

  test('a paste and a change of what a formula reads load its other rows', async () => {
    const s = await sheetOf(TEXT)
    await s.set(0, 4, '=A2+SUM(A1002:A1101)')
    await s.lines()
    const from = (await s.eng.call('xlsx.copy', [0, { r0: 1, c0: 0, r1: 1, c1: 0 }])) as any
    await s.lines()
    await s.op({ op: 'paste', range: { r0: 1, c0: 0, r1: 1, c1: 0 }, from: { sheet: from.sheet, r0: 1, c0: 0 }, cells: [[[0, 7, 0]]] })
    expect(await s.value(0, 4)).toBe(String(7 + (1001 + 1100) * 50))
  })

  test('rows that cannot be told beforehand (INDIRECT) are read as the formula names them', async () => {
    const s = await sheetOf(TEXT)
    // (typed while its rows are not in memory: there is no value to keep)
    await s.set(0, 4, '=SUM(INDIRECT("A102:A201"))')
    await s.set(0, 5, '=IFERROR(SUM(INDIRECT("A102:A201")),"none")')
    await s.set(0, 6, '=E1+1')
    expect([await s.value(0, 4), await s.value(0, 5), await s.value(0, 6)]).toEqual([sum, sum, String(Number(sum) + 1)])
    await s.lines()
    await s.op({ op: 'sort', range: { r0: 10, c0: 0, r1: 20, c1: 2 }, col: 0, desc: true })
    expect([await s.value(0, 4), await s.value(0, 5)]).toEqual([sum, sum])
    expect(s.warnings).toEqual([])
  })

  test('an operation a room takes back computes the formulas with their rows', async () => {
    const s = await sheetOf(TEXT)
    await s.set(0, 4, '=A2+SUM(A1002:A1101)')
    const sheet = (s.eng as any).xlsx.sheets[0].path
    const { rec } = (await s.eng.call('collab.xlsx.apply', [{ id: 'a.1.x', t: 'set', sheet, cells: [{ r: 1, c: 0, input: '7' }] }, 'local'] as never)) as any
    expect(await s.value(0, 4)).toBe(String(7 + (1001 + 1100) * 50))
    await s.lines()
    await s.eng.call('collab.xlsx.revert', [rec])
    expect(await s.value(0, 4)).toBe(String(1 + (1001 + 1100) * 50))
    expect(s.warnings).toEqual([])
  })

  test('a formula and the one it reads are computed in turn where their rows do not fit together', async () => {
    const s = await sheetOf(TEXT)
    await s.set(0, 5, '=SUM(A1002:A1501)')
    await s.lines()
    await s.set(0, 4, '=SUM(A102:A601)+F1')
    const want = [String((101 + 600) * 250 + (1001 + 1500) * 250), String((1001 + 1500) * 250)]
    await s.lines()
    await s.op({ op: 'sort', range: { r0: 10, c0: 0, r1: 20, c1: 2 }, col: 0, desc: true })
    expect([await s.value(0, 4), await s.value(0, 5)]).toEqual(want)
    expect(s.warnings).toEqual([])
  })

  test('formulas whose rows do not fit show #VALUE! and a warning says so, in the export too; the others are right', async () => {
    const s = await sheetOf(numbered(3000, NOTE), 7000)
    // D1 reads more than can be held once rows elsewhere have edits, F1 reads D1, E1 and G1 read a few rows
    await s.set(0, 3, '=SUM(A2:A1501)')
    await s.set(0, 4, '=SUM(A2:A101)')
    await s.set(0, 5, '=D1+1')
    await s.set(0, 6, '=SUM(A102:A201)')
    expect(await s.value(0, 3)).toBe(String((1500 * 1501) / 2))
    for (let r = 2000; r < 2900; r += 50) await s.op({ op: 'clear', range: { r0: r, c0: 1, r1: r, c1: 1 } })
    const from = (await s.eng.call('xlsx.copy', [0, { r0: 2, c0: 2, r1: 2, c1: 2 }])) as any
    const check = async (step: string) => {
      const lines = await s.lines()
      const a = lines.slice(1, 201).map((l) => Number(l.split(',')[0]) || 0)
      const sumA = (from: number, to: number) => String(a.slice(from, to).reduce((x, y) => x + y, 0))
      expect([step, ...lines[0]!.split(',').slice(3)]).toEqual([step, '#VALUE!', sumA(0, 100), '#VALUE!', sumA(100, 200)])
      expect([step, s.warnings.splice(0)]).toEqual([step, ['Some formulas read more rows than can be held in memory: they show #VALUE!']])
    }
    await s.op({ op: 'paste', range: { r0: 100, c0: 0, r1: 100, c1: 0 }, from: { sheet: from.sheet, r0: 2, c0: 2 }, cells: from.cells })
    await check('paste')
    await s.op({ op: 'fill', range: { r0: 98, c0: 0, r1: 101, c1: 0 }, dir: 'down', mode: 'copy' })
    await check('fill')
    await s.op({ op: 'sort', range: { r0: 90, c0: 0, r1: 110, c1: 0 }, col: 0, desc: true })
    await check('sort')
    for (const m of ['xlsx.undo', 'xlsx.redo'] as const) {
      await s.eng.call(m, [])
      await check(m)
    }
  })
})

describe('circular references in a sheet read by pages', () => {
  const TEXT = numbered(2000, NOTE)
  /** the sum of the ids (column A) of rows `from` to `to`, counted from 1 */
  const ids = (from: number, to: number) => ((from - 1 + to - 1) * (to - from + 1)) / 2
  const WARNING = 'Some formulas read more rows than can be held in memory: they show #VALUE!'
  type Sheet = Awaited<ReturnType<typeof sheetOf>>
  const calcOf = (s: Sheet) => (s.eng as any).xlsx.calc
  const iterated = (s: Sheet) => ((s.eng as any).xlsx.iterate = { count: 100, delta: 1e-9 })
  /** nothing is left open by the computing */
  const closed = (s: Sheet) => expect([calcOf(s).found.length, [...calcOf(s).openCells.values()].reduce((n: number, m: Map<number, unknown>) => n + m.size, 0)]).toEqual([0, 0])
  /** two formulas reading one another, each with rows of its own: typed, their rows dropped, and computed again */
  async function circle(budget: number | false, iterate: boolean, range = (a: string) => a) {
    const s = await sheetOf(TEXT, budget)
    if (iterate) iterated(s)
    await s.set(0, 4, `=SUM(${range('A102:A601')})+F1/2`)
    await s.lines()
    await s.set(0, 5, `=SUM(${range('A1002:A1501')})+E1/2`)
    await s.lines()
    s.warnings.splice(0)
    await s.op({ op: 'sort', range: { r0: 10, c0: 0, r1: 20, c1: 2 }, col: 0, desc: true })
    closed(s)
    return s
  }
  const values = async (s: Sheet) => [await s.value(0, 4), await s.value(0, 5)]

  test('one whose rows fit together shows 0, or is iterated, as in a sheet held whole', async () => {
    const [a, b] = [ids(102, 601), ids(1002, 1501)]
    for (const iterate of [false, true]) {
      const whole = await circle(false, iterate)
      const paged = await circle(4000, iterate)
      const want = await values(whole)
      if (iterate) expect(Math.abs(Number(want[0]) - (a + b / 2) / 0.75)).toBeLessThan(1e-3)
      else expect(want).toEqual(['0', '0'])
      expect([iterate, ...(await values(paged))]).toEqual([iterate, ...want])
      expect(paged.warnings).toEqual([])
    }
  })

  test('one whose rows do not fit together ends in #VALUE! with a warning, and nothing stays open', async () => {
    for (const iterate of [false, true]) {
      // (INDIRECT: what it reads is not known before, or the second formula would be refused for want of room)
      const s = await circle(2000, iterate, (a) => `INDIRECT("${a}")`)
      expect([iterate, ...(await values(s))]).toEqual([iterate, '#VALUE!', '#VALUE!'])
      expect(s.warnings).toContain(WARNING)
      // the next edits compute right: the circle broken, then one that fits
      await s.set(0, 4, '=SUM(A102:A201)')
      expect(await values(s)).toEqual([String(ids(102, 201)), expect.any(String)])
      await s.set(0, 5, '=E1*2')
      expect(await values(s)).toEqual([String(ids(102, 201)), String(ids(102, 201) * 2)])
      await s.set(1, 4, '=E3+1')
      await s.set(2, 4, '=E2')
      expect([await s.value(1, 4), await s.value(2, 4)]).toEqual(iterate ? [expect.any(String), expect.any(String)] : ['0', '0'])
      closed(s)
    }
  })

  test('a chain is computed link by link, however many rows its links want between them', async () => {
    const K = 30
    // (the ids in rows 61, 121, …, each in a page of its own: together far more than the room for them)
    const want = Array.from({ length: K }, (_, i) => String(Array.from({ length: K - i }, (_, k) => 60 * (i + k + 1)).reduce((a, b) => a + b, 0)))
    for (const indirect of [false, true]) {
      const s = await sheetOf(TEXT)
      const link = (i: number) => `=${indirect ? `INDIRECT("A${60 * (i + 1) + 1}")` : `A${60 * (i + 1) + 1}`}+${i < K - 1 ? `D${i + 2}` : '0'}`
      // plain references: each entered on its own, or what they read at once is refused
      if (indirect) await s.eng.call('xlsx.set', [0, Array.from({ length: K }, (_, i) => ({ r: i, c: 3, input: link(i) }))])
      else for (let i = K - 1; i >= 0; i--) await s.set(i, 3, link(i))
      const values = () => Promise.all(want.map((_, i) => s.value(i, 3)))
      expect([indirect, await values()]).toEqual([indirect, want])
      await s.lines()
      await s.op({ op: 'sort', range: { r0: 1900, c0: 0, r1: 1910, c1: 2 }, col: 0, desc: true })
      expect([indirect, await values()]).toEqual([indirect, want])
      expect(s.warnings).toEqual([])
      closed(s)
    }
  })

  test('an iteration does not start from what stands for rows not read yet', async () => {
    const run = async (paged: boolean, cells: [number, number, string][]) => {
      const s = await sheetOf(TEXT, paged)
      iterated(s)
      await s.eng.call('xlsx.set', [0, cells.map(([r, c, input]) => ({ r, c, input }))])
      expect(s.warnings).toEqual([])
      closed(s)
      return Promise.all(cells.map(([r, c]) => s.value(r, c)))
    }
    for (const cells of [
      [[3, 3, '=INDIRECT("A1677")+D4']],
      [
        [3, 3, '=INDIRECT("A1677")+E4'],
        [3, 4, '=D4*0.5'],
      ],
    ] as [number, number, string][][]) {
      const whole = await run(false, cells)
      expect(Number(whole[0])).toBeGreaterThan(1000)
      expect(await run(true, cells)).toEqual(whole)
    }
  })

  test('a circle that did not fit is iterated anew once it does', async () => {
    const s = await sheetOf(TEXT)
    iterated(s)
    // (read through INDIRECT: typed, it is not refused for the room its rows take)
    await s.set(0, 7, '600')
    await s.set(0, 3, '=SUM(INDIRECT("A2:A"&H1))+E1/2')
    await s.set(0, 4, '=SUM(INDIRECT("A1002:A"&(1000+H1)))+D1/2')
    expect([await s.value(0, 3), await s.value(0, 4)]).toEqual(['#VALUE!', '#VALUE!'])
    await s.set(0, 7, '100')
    const [a, b] = [ids(2, 100), ids(1002, 1100)]
    expect(Math.abs(Number(await s.value(0, 3)) - (a + b / 2) / 0.75)).toBeLessThan(1e-3)
    closed(s)
  })

  test('the same edits give the same values paged and held whole: circles and spills; a whole column does not fit', async () => {
    for (const iterate of [false, true]) {
      const run = async (paged: number | false) => {
        const s = await sheetOf(TEXT, paged)
        if (iterate) iterated(s)
        const seen: string[][] = []
        const look = async () => {
          // (the rows with formulas; the ids of the others are in what the formulas give)
          seen.push((await s.lines()).slice(0, 8).map((l) => l.split(NOTE).join('')))
          closed(s)
        }
        await s.set(0, 4, '=SUM(A102:A201)+F1/4')
        await s.set(0, 5, '=SUM(A1002:A1101)+E1/4')
        await s.set(1, 6, '=A102:A104*2+E1')
        await s.set(1, 7, '=SUM(G2:G4)')
        await s.set(5, 4, '=IFERROR(SUM(A1502:A1601)+F6,0)')
        await s.set(5, 5, '=E6/2+H2')
        await look()
        await s.set(101, 0, '5000')
        await look()
        await s.set(1001, 0, '7000')
        await look()
        await s.op({ op: 'sort', range: { r0: 101, c0: 0, r1: 110, c1: 2 }, col: 0, desc: true })
        await look()
        await s.set(2100, 0, '9')
        await look()
        await s.eng.call('xlsx.undo', [])
        await look()
        expect(s.warnings).toEqual([])
        // a whole column needs every row at once, which a sheet read by pages has no room for
        const column = await s.set(6, 4, '=SUM(A:A)').then(
          () => s.value(6, 4),
          (e: Error) => e.message.slice(0, 19),
        )
        closed(s)
        return { seen, column }
      }
      const [paged, whole] = [await run(2500), await run(false)]
      expect([iterate, paged.seen]).toEqual([iterate, whole.seen])
      expect(whole.seen[0]![0]).toMatch(/,,\d/)
      expect([/^\d+$/.test(whole.column!), paged.column]).toEqual([true, 'More rows at once t'])
    }
  }, 60000)
})

describe('a CSV longer than Excel’s 1,048,576 rows', () => {
  const N = 1_048_600
  const TEXT = 'n\n' + Array.from({ length: N - 1 }, (_, i) => i + 1).join('\n') + '\n'
  /** what row r (from 0) holds */
  const sumOf = (a: number, b: number) => String(((a + b) * (b - a + 1)) / 2)

  test('a range that ends at or past that row ends where it says (#647)', async () => {
    const s = await sheetOf(TEXT, false)
    const cases: [string, string][] = [
      ['=SUM(A1048590:A1048592)', sumOf(1048589, 1048591)],
      ['=COUNT(A1048590:A1048592)', '3'],
      ['=SUM(A1048576:A1048577)', sumOf(1048575, 1048576)],
      ['=SUM(A1048575:A1048576)', sumOf(1048574, 1048575)],
      ['=SUM(A1048570:A1048575)', sumOf(1048569, 1048574)],
      ['=A1048590*2', String(1048589 * 2)],
      ['=SUM(A2:A1048576)', sumOf(1, 1048575)],
      ['=SUM(A2:A1048577)', sumOf(1, 1048576)],
      ['=SUM(A:A)', sumOf(1, N - 1)],
    ]
    for (const [i, [f, want]] of cases.entries()) {
      await s.set(i, 2, f)
      expect([f, await s.value(i, 2)]).toEqual([f, want])
    }
    // a change in a range past the last row of Excel is followed (it was in no list of what is read)
    await s.set(1048590, 0, '0')
    expect(await s.value(0, 2)).toBe(String(Number(cases[0][1]) - 1048590))
    expect(await s.value(8, 2)).toBe(String(Number(cases[8][1]) - 1048590))
  }, 30000)

  test('a whole column is cleared and copied to the last row', async () => {
    const s = await sheetOf(TEXT, false)
    const column = { r0: 0, c0: 0, r1: 1_048_575, c1: 0 }
    const clip = (await s.eng.call('xlsx.copy', [0, column])) as any
    expect(clip.cells.length).toBe(N)
    // (a row the filter hides there is left as it is, as anywhere else)
    await s.op({ op: 'filter', range: { r0: 0, c0: 0, r1: N - 1, c1: 0 }, exact: true })
    s.d.rowAttrs.set(N - 2, { hidden: true })
    await s.op({ op: 'clear', range: column })
    expect((await s.lines()).filter(Boolean)).toEqual([String(N - 2)])
  }, 30000)

  test('a whole column is filled and sorted to the last row, and the rows an operation leaves out may be past it', async () => {
    const s = await sheetOf(TEXT, false)
    const column = (c: number) => ({ r0: 0, c0: c, r1: 1_048_575, c1: c })
    await s.set(0, 1, 'x')
    await s.op({ op: 'fill', range: column(1), dir: 'down', mode: 'copy' })
    expect(await s.value(N - 1, 1)).toBe('x')
    expect(((await s.eng.call('xlsx.region', [0, column(0)])) as any).range.r1).toBe(N - 1)
    await s.op({ op: 'sort', range: column(0), col: 0, desc: false })
    expect([await s.value(0, 0), await s.value(N - 2, 0), await s.value(N - 1, 0)]).toEqual(['1', String(N - 1), 'n'])
    // (as another copy of a room says which rows its filter hid)
    await s.op({ op: 'clear', range: column(0), skip: [[1_048_590, 1_048_591]] })
    expect((await s.lines()).map((l) => l.split(',')[0]).filter(Boolean)).toEqual(['1048591', '1048592'])
  }, 60000)

  test('rows are inserted and deleted: merges, heights, the filter and references past that row move with them', async () => {
    const s = await sheetOf(TEXT, false)
    const last = N - 1
    await s.set(0, 2, '=A1048576')
    await s.set(last, 1, 'end')
    await s.op({ op: 'merge', range: { r0: last - 2, c0: 1, r1: last - 1, c1: 2 }, mode: 'all' })
    await s.op({ op: 'rowHeight', r0: last, r1: last, px: 40 })
    await s.op({ op: 'filter', range: { r0: 0, c0: 0, r1: last, c1: 0 }, exact: true })
    const state = () => ({ rows: s.d.maxRow + 1, merges: s.d.merges.map((m) => [m.r0, m.r1]), heights: [...s.d.rowAttrs.keys()], filter: s.d.filter?.r1, formula: s.d.formulas.get(2) })
    const before = state()
    expect(before).toEqual({ rows: N, merges: [[last - 2, last - 1]], heights: [last], filter: last, formula: 'A1048576' })
    await s.op({ op: 'insertRows', at: 1, n: 3 })
    expect(state()).toEqual({ rows: N + 3, merges: [[last + 1, last + 2]], heights: [last + 3], filter: last + 3, formula: 'A1048579' })
    expect(await s.value(N + 2, 1)).toBe('end')
    await s.op({ op: 'deleteRows', at: 1, n: 4 })
    expect(state()).toEqual({ rows: N - 1, merges: [[last - 3, last - 2]], heights: [last - 1], filter: last - 1, formula: 'A1048575' })
    for (const m of ['xlsx.undo', 'xlsx.undo'] as const) await s.eng.call(m, [])
    expect(state()).toEqual(before)
    expect(await s.value(last, 1)).toBe('end')
  }, 60000)

  test('validations near that row move past it with rows inserted above', async () => {
    const s = await sheetOf(TEXT, false)
    await s.op({ op: 'validate', range: { r0: 1_048_570, c0: 0, r1: 1_048_575, c1: 0 }, rule: { values: ['a'] } })
    const rows = () => s.d.validations.flatMap((v) => v.ranges.map((g) => [g.r0, g.r1]))
    const before = rows()
    await s.op({ op: 'insertRows', at: 1, n: 10 })
    expect(rows()).toEqual(before.map(([a, b]) => [a! + 10, b! + 10]))
  }, 30000)

  test('in a room, an edit past that row is taken back, on both copies', async () => {
    const hub = new CollabHub()
    const open = async (name: string) => {
      const client = await DocumentClient.open(new Blob([TEXT], { type: 'text/csv' }), { worker: false, name: 'long.csv' })
      await client.call('xlsx.load', 0)
      // (nothing is edited before the last row has arrived)
      for (let i = 0; ; i++) {
        try {
          await client.call('xlsx.set', 0, [])
          break
        } catch (e) {
          if (i > 500) throw e
          await sleep(20)
        }
      }
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'long', user: { name } }) }
    }
    const copies = [await open('a'), await open('b')]
    const settle = async () => {
      for (let i = 0; i < 2000; i++) {
        await sleep(5)
        await Promise.all(copies.map((c) => c.collab.session.idle()))
        if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
      }
      throw new Error('the room did not settle')
    }
    await settle()
    const FAR = 1_048_590
    const state = () =>
      Promise.all(
        copies.map(async ({ client }) => {
          const d = (client as any).engine.xlsx.sheetsData.get(0) as SheetData
          const cells = [1, FAR, FAR + 1, N - 1].map((r) => [...(d.rows[r] ?? [])])
          return JSON.stringify([d.maxRow, cells, d.rowAttrs.get(FAR) ?? null, d.merges, d.colInfo])
        }),
      )
    const a = copies[0]!.client
    const column = { r0: 0, c0: 0, r1: 1_048_575, c1: 0 }
    const op = (o: any) => () => a.call('xlsx.sheetOp', 0, o)
    const edits: [string, () => Promise<unknown>][] = [
      ['a typed value', () => a.call('xlsx.set', 0, [{ r: FAR, c: 0, input: 'typed' }])],
      ['a cell format', () => a.call('xlsx.format', 0, { r0: FAR, c0: 0, r1: FAR, c1: 0 }, { b: true })],
      ['a row height', op({ op: 'rowHeight', r0: FAR, r1: FAR, px: 40 })],
      ['a merge', op({ op: 'merge', range: { r0: FAR, c0: 0, r1: FAR + 1, c1: 1 }, mode: 'all' })],
      ['replace all', () => a.call('xlsx.replace', 0, '1048590', 'z', {})],
      ['a whole column cleared', op({ op: 'clear', range: column })],
      ['a whole column formatted', () => a.call('xlsx.format', 0, column, { b: true })],
    ]
    for (const [name, edit] of edits) {
      const before = await state()
      await edit()
      await settle()
      const after = await state()
      expect([name, after[0] === before[0], after[1]]).toEqual([name, false, after[0]!])
      expect([name, await a.call('xlsx.undo')]).not.toEqual([name, null])
      await settle()
      expect([name, ...(await state())]).toEqual([name, ...before])
    }
    for (const c of copies) {
      c.collab.close()
      c.client.destroy()
    }
  }, 120000)
  test('in a room, what another’s rows moved past that row is taken back where it is now', async () => {
    const hub = new CollabHub()
    const open = async (name: string) => {
      const client = await DocumentClient.open(new Blob([TEXT], { type: 'text/csv' }), { worker: false, name: 'long.csv' })
      await client.call('xlsx.load', 0)
      for (let i = 0; ; i++) {
        try {
          await client.call('xlsx.set', 0, [])
          break
        } catch (e) {
          if (i > 500) throw e
          await sleep(20)
        }
      }
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'moved', user: { name } }) }
    }
    const copies = [await open('a'), await open('b')]
    const settle = async () => {
      for (let i = 0; i < 2000; i++) {
        await sleep(5)
        await Promise.all(copies.map((c) => c.collab.session.idle()))
        if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
      }
      throw new Error('the room did not settle')
    }
    await settle()
    const [a, b] = copies.map((c) => c.client) as [DocumentClient, DocumentClient]
    /** what is on 4 rows from `r`, on each copy */
    const state = (r: number) =>
      Promise.all(
        copies.map(async ({ client }) => {
          await client.call('xlsx.block', 0, r, r + 4)
          const d = (client as any).engine.xlsx.sheetsData.get(0) as SheetData
          const rows = [0, 1, 2, 3].map((k) => [[...(d.rows[r + k] ?? [])], d.formulas.get((r + k) * 16384 + 1)?.replace(/A(\d+)/, (_, x) => `A@${Number(x) - 1 - r}`) ?? null, d.rowAttrs.get(r + k) ?? null])
          return JSON.stringify([rows, d.merges.map((m) => [m.r0 - r, m.c0, m.r1 - r, m.c1])])
        }),
      )
    const op = (o: any) => () => a.call('xlsx.sheetOp', 0, o)
    const typed = (r: number) => a.call('xlsx.set', 0, [{ r, c: 0, input: 'typed' }])
    const insert = { by: 10, op: { op: 'insertRows', at: 1, n: 10 }, back: { op: 'deleteRows', at: 1, n: 10 } } as const
    const remove = { by: -2, op: { op: 'deleteRows', at: 1, n: 2 }, back: { op: 'insertRows', at: 1, n: 2 } } as const
    // one row that the insert takes past Excel's last, one past it already
    const [near, past] = [1_048_571, 1_048_581]
    const cases: [string, number, typeof insert | typeof remove, (r: number) => Promise<unknown>][] = [
      ['a typed value', near, insert, typed],
      ['a cell format', near, insert, (r) => a.call('xlsx.format', 0, { r0: r, c0: 0, r1: r, c1: 0 }, { b: true })],
      ['a merge', near, insert, op({ op: 'merge', range: { r0: near, c0: 0, r1: near + 1, c1: 1 }, mode: 'all' })],
      ['a sort', past, insert, op({ op: 'sort', range: { r0: past, c0: 0, r1: past + 3, c1: 1 }, col: 0, desc: true })],
      ['a typed value', past, remove, typed],
    ]
    for (const start of [near, past]) await a.call('xlsx.set', 0, [0, 1, 2, 3].map((k) => ({ r: start + k, c: 1, input: `=A${start + k + 1}*2` })))
    await settle()
    for (const [what, start, shift, edit] of cases) {
      const before = await state(start)
      await edit(start)
      await settle()
      await b.call('xlsx.sheetOp', 0, shift.op as never)
      await settle()
      const undone = await a.call('xlsx.undo')
      await settle()
      expect([what, start, shift.by, undone === null, ...(await state(start + shift.by))]).toEqual([what, start, shift.by, false, ...before])
      // (the rows back where they were for the next)
      await b.call('xlsx.sheetOp', 0, shift.back as never)
      await settle()
    }
    for (const c of copies) {
      c.collab.close()
      c.client.destroy()
    }
  }, 120000)
})

describe('a load that failed (#598)', () => {
  test('nothing is written from a sheet that has only some of its rows', async () => {
    const bytes = enc(numbered(20000))
    class Breaks extends Chunked {
      override stream(offset: number, length: number) {
        const from = super.stream(offset, length).getReader()
        let sent = 0
        return new ReadableStream<Uint8Array>({
          async pull(c) {
            if (sent > bytes.length / 2) return c.error(new Error('Range request not honoured (HTTP 503)'))
            const { done, value } = await from.read()
            if (done) return c.close()
            sent += value.length
            c.enqueue(value)
          },
        })
      }
    }
    for (const budget of [undefined, 2000]) {
      const eng = new Engine(() => {})
      await eng.open(new Blob(['a\n'], { type: 'text/csv' }), { name: 'o.csv' })
      const wb = (eng as any).xlsx
      wb.loaders.set(wb.sheets[0].path, (d: SheetData, r: LoadReport) => loadDelimited(d, { source: new Breaks(bytes, 4096), budget, pageRows: 50 }, r))
      // saved before the sheet was ever shown: the load it starts fails
      await expect(eng.call('save', [])).rejects.toThrow(/did not load completely \([\d,]+ rows arrived: Range request/)
      await expect(eng.call('xlsx.text', [0, ','])).rejects.toThrow(/did not load completely/)
      await expect(eng.call('xlsx.copy', [0, { r0: 0, c0: 0, r1: 1_048_575, c1: 16383 }])).rejects.toThrow(/did not load completely/)
      // the rows that are there can still be copied, and an edit does not make the sheet whole
      await eng.call('xlsx.copy', [0, { r0: 0, c0: 0, r1: 3, c1: 2 }])
      await eng.call('xlsx.set', [0, [{ r: 1, c: 1, input: 'x' }]])
      await expect(eng.call('save', [])).rejects.toThrow(/did not load completely/)
    }
  })

  test('the rows that arrived are a sheet like any other: nothing waits for the rest (#652, #739, #740)', async () => {
    const bytes = enc(numbered(20000))
    class Breaks extends Chunked {
      override stream() {
        let sent = false
        return new ReadableStream<Uint8Array>({
          pull(c) {
            if (sent) return c.error(new Error('gone'))
            sent = true
            c.enqueue(bytes.subarray(0, bytes.length >> 1))
          },
        })
      }
    }
    const eng = new Engine(() => {})
    await eng.open(new Blob(['a\n'], { type: 'text/csv' }), { name: 'o.csv' })
    const wb = (eng as any).xlsx
    wb.loaders.set(wb.sheets[0].path, (d: SheetData, r: LoadReport) => loadDelimited(d, { source: new Breaks(bytes, 4096) }, r))
    await wb.loadSheet(0, () => {})
    const d = wb.sheetsData.get(0) as SheetData
    expect([d.done, !!d.error]).toEqual([true, true])
    const found = (await eng.call('xlsx.findPart', [0, 'Item', {}, {}])) as { done: boolean; total: number }
    expect([found.done, found.total > 0]).toEqual([true, true])
    await expect(eng.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])).rejects.toThrow(/did not load completely/)
    await eng.call('xlsx.sheetOp', [0, { op: 'clear', range: { r0: 0, c0: 1, r1: 1_048_575, c1: 1 } }])
    expect(((await eng.call('xlsx.stats', [0, { r0: 0, c0: 1, r1: 1_048_575, c1: 1 }])) as { count: number }).count).toBe(0)
  })

  test('nor is it printed or written as a web page', async () => {
    const layout = { done: true, error: 'Range request not honoured', rows: 1500 }
    await expect(sheetPrintable(null as never, () => 0, layout as never, null as never, en)).rejects.toThrow(/did not load completely \(1,500 rows arrived\)/)
  })
})

describe('a quote that is never closed (#656)', () => {
  test('a field of more lines than a call takes arguments opens, and the row of the quote is named', async () => {
    const warnings: string[] = []
    const text = 'code,name\n1,Pipe\n2,"6 inch\n' + 'x\n'.repeat(1_300_000)
    for (const budget of [undefined, 1]) {
      const d = new SheetData()
      await loadDelimited(d, { source: new Chunked(enc(text), 1 << 16), budget, pageRows: 2, onWarning: (t) => warnings.push(t) }, quiet)
      expect(d.maxRow).toBe(2)
    }
    const quote = 'A quote in row 3 of the file is never closed: everything after it is in one cell. Correct that row and open the file again.'
    // (and that one cell is more than a cell holds: said in the same message)
    expect(warnings.map((w) => w.slice(0, quote.length))).toEqual([quote, quote])
    expect(warnings[0]).toContain('Cell B3 of the file holds 2,600,007 characters')
    await load(enc('a,"end"'), 2, {}, quiet)
  }, 30000)

  test('as many lines after a table of a web page become rows below it', () => {
    const [sheet] = htmlToSheets(`<table><tr><td>a</td></tr></table><pre>${'x\n'.repeat(1_300_000)}</pre>`)
    expect(sheet.rows.length).toBe(1_300_001)
  }, 30000)

  test('the same text turned into a workbook', async () => {
    await sheetsToXlsx([{ rows: [['x\n'.repeat(1_300_000)]] }])
  }, 30000)
})

describe('a byte that is not UTF-8 among the rows that stay in the file (#659)', () => {
  const rows = enc(numbered(3000))
  const after = (...more: number[]) => new Uint8Array([...rows, ...more])
  const latin = (s: string) => [...s].map((c) => c.charCodeAt(0))

  test('the file is read again in its encoding', async () => {
    for (const chunk of [777, 5000]) {
      let resets = 0
      const d = await load(after(...latin('3001,Café,x\n')), chunk, { budget: 1000, pageRows: 50 }, { chunk: async () => {}, reset: () => resets++ })
      expect([resets, (await d.pages!.peek(60))[1]?.[6]]).toEqual([1, 'Café'])
    }
  })

  test('a character the file ends in the middle of; UTF-8 past the pages in memory stays as it is', async () => {
    let resets = 0
    const report = { chunk: async () => {}, reset: () => resets++ }
    await load(after(...latin('3001,Caf'), 0xc3), 777, { budget: 1000, pageRows: 50 }, report)
    expect(resets).toBe(1)
    const d = await load(after(...enc('3001,Café – naïve,x\n')), 7, { budget: 1000, pageRows: 50 }, report)
    expect([resets, (await d.pages!.peek(60))[1]?.[6]]).toEqual([1, 'Café – naïve'])
  })
})

describe('a text a view measures for a column (#854)', () => {
  test('it is no width of the column: CELL says what it says of any other, and a shared import sends none', async () => {
    const TEXT = 'ab,123456789,long header here\n'
    const s = await sheetOf(TEXT, false)
    await s.set(1, 0, '=CELL("width",A1)')
    await s.set(1, 1, '=CELL("width",B1)')
    expect(await s.value(1, 1)).toBe(await s.value(1, 0))
    const fields = (await s.eng.call('collab.xlsx.fields', [new Blob([TEXT]), { name: 'a' }])) as { cols: unknown[] }
    expect(fields.cols).toEqual([{ min: 2, max: 2, w: 18 * 7 }])
  })

  test('a width set by hand takes its place; the default width is not written; copies read in other pieces agree', async () => {
    const s = await sheetOf('id,long header here,n\n123456789,a,1\n', false)
    const of = () => (s.eng as any).xlsx.sheetsData.get(0).colInfo as { min: number; max: number; w: number; fit?: string }[]
    expect(of()).toEqual([
      { min: 0, max: 0, w: 64, fit: '123456789' },
      { min: 1, max: 1, w: 18 * 7, fit: 'long header here' },
    ])
    // (column A has the default width: nothing of it is written)
    const xml = async () => strFromU8(unzipSync(new Uint8Array(await ((await s.eng.call('save', [])) as Blob).arrayBuffer()))['xl/worksheets/sheet1.xml'])
    expect([...(await xml()).matchAll(/<col [^>]*>/g)].map((m) => /min="\d+"/.exec(m[0])![0])).toEqual(['min="2"'])
    await s.op({ op: 'colWidth', c0: 0, c1: 1, px: 40 })
    expect(of().map((c) => c.fit)).toEqual([undefined])
    await s.eng.call('xlsx.undo', [])
    expect(of().map((c) => c.fit)).toEqual(['123456789', 'long header here'])
  })
})
