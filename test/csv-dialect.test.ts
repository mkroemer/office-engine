/** A CSV or TSV is downloaded in the form it was opened in: separator, decimal mark, quotes, line breaks, encoding (#404) */
import { describe, expect, test } from 'bun:test'
import { convert } from '../packages/convert/src/convert'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { parseCsv } from '../src/core/convert'
import { encoderOf } from '../src/core/textfile'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import type { OpenParams } from '../src/core/worker/protocol'
import type { ShownSigns } from '../src/core/xlsx/numfmt'
import { book, rows } from './xlsx-builder'

const DE: ShownSigns = { decimal: ',', group: '.', date: 'dd.mm.yyyy' }

async function open(file: string | Uint8Array | Blob, name = 'a.csv', params: OpenParams = {}) {
  const engine = new Engine(() => {})
  await engine.open(new File([file as BlobPart], name), params)
  const loaded = async (sheet: number) => {
    await engine.call('xlsx.load', [sheet])
    while (!(engine as any).xlsx.sheetsData.get(sheet)?.done) await new Promise((r) => setTimeout(r, 2))
  }
  await loaded(0)
  const blob = async (as = 'csv', sheet = 0, signs?: ShownSigns) => {
    await loaded(sheet)
    return (await engine.call('xlsx.text', [sheet, as, undefined, signs])) as Blob
  }
  const bytes = async (as?: string, sheet?: number) => new Uint8Array(await (await blob(as, sheet)).arrayBuffer())
  /** the text with its byte order mark, which `Blob.text()` leaves out */
  const text = async (as?: string, sheet?: number, signs?: ShownSigns) => new TextDecoder('utf-8', { ignoreBOM: true }).decode(await (await blob(as, sheet, signs)).arrayBuffer())
  const set = (r: number, c: number, input: string, sheet = 0) => engine.call('xlsx.set', [sheet, [{ r, c, input }]])
  return { engine, blob, bytes, text, set }
}

describe('a CSV that was opened, downloaded as CSV', () => {
  test('a separator in the first row stays in its field when the file is opened again (#1155)', async () => {
    for (const value of ['a;b', 'a\tb', 'a|b']) {
      const file = '"' + value + '"\nc'
      const saved = await (await open(file)).text()
      expect(parseCsv(saved)).toEqual([[value], ['c']])
    }
    const o = await open('name,note\nAna,x;y\n')
    await o.set(0, 1, 'a;b;c')
    const saved = await o.text()
    expect(parseCsv(saved)).toEqual([['name', 'a;b;c'], ['Ana', 'x;y']])
  })

  test('no extra quotes when the same separator would be detected (#1155)', async () => {
    for (const file of ['Name;Price, EUR\nPen;1,5\n', 'Name,Size|Color\nPen,3|red\n', 'a|b\nc']) {
      expect(await (await open(file)).text()).toBe(file)
    }
    expect(await (await open('a;b\nc', 'a.tsv')).text('tsv')).toBe('a;b\nc')
  })

  test('text below titles stays in one column even when it looks like a table (#1155)', async () => {
    const file = '2026-01-02\nPrice\na b\n"a|b"\n"n|1"'
    const saved = await (await open(file)).text()
    expect(parseCsv(saved)).toEqual([['2026-01-02'], ['Price'], ['a b'], ['a|b'], ['n|1']])
    expect(await (await open(saved)).text()).toBe(saved)
  })

  test('only the sampled rows need protection, even across pages', async () => {
    const file = Array.from({ length: 500 }, (_, i) => 'row' + i).join('\n')
    const o = await open(file, 'a.csv', { residentCells: 200, pageRows: 10 })
    await o.set(0, 0, 'a;b')
    await o.set(39, 0, 'x;y')
    await o.set(40, 0, 'x;y')
    const lines = (await o.text()).split('\n')
    expect([lines[0], lines[39], lines[40]]).toEqual(['"a;b"', '"x;y"', 'x;y'])
  })

  test('the sample ends at 64 KiB even in the middle of a line of multibyte text', async () => {
    const file = 'name\n"a|b"\n"1|2"\n' + '漢'.repeat(23000)
    expect(await (await open(file)).text() === file).toBe(true)
  })

  test('the separator is guessed after leading blank lines, even on another page', async () => {
    const file = Array.from({ length: 500 }, (_, i) => 'row' + i).join('\n')
    const o = await open(file, 'a.csv', { residentCells: 200, pageRows: 25 })
    await o.engine.call('xlsx.sheetOp', [0, { op: 'clear', range: { r0: 0, c0: 0, r1: 24, c1: 0 } } as never])
    await o.set(25, 0, 'x;y')
    expect(await o.text()).toBe('\n'.repeat(25) + '"x;y"\n' + file.slice(file.indexOf('row26')))
  })

  test('nothing changed: the same file', async () => {
    for (const file of [
      'name;price\nAlpha;12,5\n',
      'name;price\r\nAlpha;12,5\r\n',
      '\uFEFFname;price\r\nAlpha;12,5\r\n',
      'name;price\nAlpha;12.5\nBeta;3\n',
      'name,price\nAlpha,12.5\n',
      'name,price\rAlpha,12.5\r',
      'name,price\nAlpha,12.5',
      '"name";"price"\n"Alpha";"12,5"\n"";"3"\n',
      '"name","price"\n"Alpha",12.5\n"007",3\n',
      'name,"a, b"\nx,1\n',
      '"a, b"\n"c, d"\n',
      'Größe;1\n',
      'one',
    ])
      expect([file, await (await open(file)).text()]).toEqual([file, file])
    const tsv = 'name\tprice\nAlpha\t12.5\nBeta\t1,5\n'
    expect(await (await open(tsv, 'a.tsv')).text('tsv')).toBe(tsv)
  })

  test('what is typed, computed or given a format is written with the decimal mark of the file', async () => {
    const o = await open('name;price\nAlpha;12,5\nBeta;2\n')
    await o.set(3, 0, 'Sum')
    await o.set(3, 1, '=SUM(B2:B3)')
    await o.set(4, 1, '1234.5')
    await o.engine.call('xlsx.format', [0, { r0: 4, c0: 1, r1: 4, c1: 1 }, { numFmt: '#,##0.00' }])
    await o.set(5, 0, 'a;b')
    expect(await o.text()).toBe('name;price\nAlpha;12,5\nBeta;2\nSum;14,5\n;1.234,50\n"a;b";\n')
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    expect(await o.text()).toBe('name;price\nAlpha;12,5\nBeta;2\nSum;14,5\n;1234,5\n')
  })

  test('a number with the other decimal mark keeps it: 1.234 among decimal commas is no 1,234', async () => {
    const file = 'item;amount;version\na;12,5;1.5\nb;1.234;2.25\nc;7,25;1.5\nd;0,75;3,5\ne;1,75;4,5\n'
    const o = await open(file)
    expect(await o.text()).toBe(file)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 1, c0: 0, r1: 5, c1: 2 }, col: 0, desc: true } as never])
    expect((await o.text()).trim().split('\n').slice(1).reverse()).toEqual(file.trim().split('\n').slice(1))
  })

  test('two cells with the same number, each with its own decimal mark', async () => {
    // (a zero at the end of a number is kept by its format, with the mark of its cell)
    for (const [file, out = file] of [
      ['a;b\n1.500;x\n1,5;y\n3,5;z\n'],
      ['id;section;price\n1;2.10;5,5\n2;3.1;2,1\n3;4;3,2\n'],
      ['v;amount\n1.5;x\n2.0;1,5\n3.1;2,5\n4.2;3,5\n'],
    ])
      expect(await (await open(file)).text()).toBe(out)
  })

  test('60,000 rows with both marks, without an edit', async () => {
    const file = 'n;price;version\n' + Array.from({ length: 60_000 }, (_, i) => `n;${i},5;${i}.25\n`).join('')
    expect((await (await open(file)).text()) === file).toBe(true)
    const paged = await open(file, 'a.csv', { residentCells: 6000, pageRows: 100 })
    expect((await paged.text()) === file).toBe(true)
  }, 30_000)

  test('what is typed has the mark of the file, the same number too; Undo and Redo', async () => {
    const o = await open('artikel;preis;version\nA;12,5;2.5\nB;3,75;1.0\n')
    await o.set(1, 1, '2.5')
    expect(await o.text()).toBe('artikel;preis;version\nA;2,5;2.5\nB;3,75;1.0\n')
    await o.set(1, 2, '2.5')
    expect(await o.text()).toBe('artikel;preis;version\nA;2,5;2,5\nB;3,75;1.0\n')
    await o.engine.call('xlsx.undo', [])
    expect((await o.text()).split('\n')[1]).toBe('A;2,5;2.5')
    await o.engine.call('xlsx.redo', [])
    expect((await o.text()).split('\n')[1]).toBe('A;2,5;2,5')
    // (emptied, then typed again)
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'clear', range: { r0: 1, c0: 2, r1: 1, c1: 2 } } as never])
    await o.set(1, 2, '2.5')
    expect((await o.text()).split('\n')[1]).toBe('A;2,5;2,5')
    await o.set(1, 2, '=5/2')
    expect((await o.text()).split('\n')[1]).toBe('A;2,5;2,5')
  })

  test('the mark goes with its cell: rows and columns, sort, copy, cut, fill, a format, a duplicate', async () => {
    const file = 'n;v;p\na;1.5;1,5\nb;2.5;2,5\nc;3.5;3,5\nd;x;4,5\n'
    const o = await open(file)
    const op = (x: object) => o.engine.call('xlsx.sheetOp', [0, x as never])
    const lines = async () => (await o.text()).trim().split('\n').slice(1)
    const undo = async () => {
      await o.engine.call('xlsx.undo', [])
      expect(await o.text()).toBe(file)
    }
    await op({ op: 'insertRows', at: 1, n: 1 })
    expect(await lines()).toEqual([';;', 'a;1.5;1,5', 'b;2.5;2,5', 'c;3.5;3,5', 'd;x;4,5'])
    await undo()
    await op({ op: 'deleteRows', at: 1, n: 1 })
    expect(await lines()).toEqual(['b;2.5;2,5', 'c;3.5;3,5', 'd;x;4,5'])
    await undo()
    await op({ op: 'insertCols', at: 1, n: 1 })
    expect((await lines())[0]).toBe('a;;1.5;1,5')
    await undo()
    await op({ op: 'sort', range: { r0: 1, c0: 0, r1: 4, c1: 2 }, col: 0, desc: true })
    expect(await lines()).toEqual(['d;x;4,5', 'c;3.5;3,5', 'b;2.5;2,5', 'a;1.5;1,5'])
    await undo()
    const clip = async (range: object) => ((await o.engine.call('xlsx.copy' as never, [0, range] as never)) as { cells: unknown[] }).cells
    const B2 = { r0: 1, c0: 1, r1: 1, c1: 2 }
    await op({ op: 'paste', range: { r0: 5, c0: 1, r1: 5, c1: 2 }, cells: await clip(B2), from: { sheet: 0, r0: 1, c0: 1 } })
    expect((await lines())[4]).toBe(';1.5;1,5')
    await undo()
    // (over a cell with a mark: it has that of what is pasted)
    await op({ op: 'paste', range: { r0: 2, c0: 1, r1: 2, c1: 1 }, cells: await clip({ r0: 2, c0: 2, r1: 2, c1: 2 }), from: { sheet: 0, r0: 2, c0: 2 } })
    expect((await lines())[1]).toBe('b;2,5;2,5')
    await undo()
    await op({ op: 'fill', range: { r0: 1, c0: 1, r1: 2, c1: 2 }, dir: 'down' })
    expect((await lines())[1]).toBe('b;1.5;1,5')
    await undo()
    await o.engine.call('xlsx.format', [0, B2, { bold: true }])
    expect(await o.text()).toBe(file)
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 } as never])
    expect(await o.text('csv', 1)).toBe(file)
    // nothing of it is in the workbook that is saved
    const saved = await open((await o.engine.call('save', [])) as Blob, 'a.xlsx')
    expect(await saved.text(';')).toBe('\uFEFF' + file.replace(/\./g, ',').replace(/\n/g, '\r\n'))
  })

  test('a sheet read by pages: the form does not depend on what was looked at; a mark is there again when its rows are', async () => {
    const file = 'n;v\n' + Array.from({ length: 3000 }, (_, i) => (i < 400 ? `a;${i},5` : `a;${i}.5`)).join('\n') + '\n'
    const o = await open(file, 'a.csv', { residentCells: 600, pageRows: 50 })
    for (let k = 0; k < 3; k++) for (let r = 0; r < 3000; r += 300) await o.engine.call('xlsx.block', [0, r, r + 50])
    await o.set(1, 1, '7.5')
    await o.set(2900, 1, '8.5')
    const want = file.replace('a;0,5', 'a;7.5').replace('a;2899.5', 'a;8.5')
    expect((await o.text()) === want).toBe(true)
    await o.engine.call('xlsx.undo', [])
    expect((await o.text()) === file.replace('a;0,5', 'a;7.5')).toBe(true)
    // (those of the rows that left the memory left with them)
    expect((o.engine as any).xlsx.sheetsData.get(0).xtra.size).toBeLessThan(300)
  })

  test('blank fields in quotes, where every text has them', async () => {
    for (const file of ['"n","m",1\n"Ann","",1\n', '"n";"";"1,5"\n', 'n,m\n"",x\n', '"n","m",1\n"Ann",,1\n']) expect(await (await open(file)).text()).toBe(file)
  })

  test('the encoding: Windows-1252, Windows-1258, UTF-16; a letter it does not have makes it UTF-8 with its mark', async () => {
    const vi = 'Họ tên;Điểm\nChị Hạnh;8,5\nBị cụ;9\n'.normalize('NFC')
    for (const [encoding, text] of [['windows-1252', 'Café;n\nMüller;12,5\nZoë;3\n'], ['windows-1258', vi]] as const) {
      const bytes = encoderOf(encoding)!(text)!
      const o = await open(bytes)
      expect(new TextDecoder(encoding).decode(await o.bytes()).normalize('NFC')).toBe(text)
      expect((await o.blob()).type).toBe(`text/csv;charset=${encoding}`)
      await o.set(3, 0, '€ 東')
      const now = await o.text()
      expect(now).toBe('\uFEFF' + text + '€ 東;\n')
      expect((await o.blob()).type).toBe('text/csv')
    }
    const wide = encoderOf('utf-16le')!('\uFEFFname;Größe\r\na;1,5\r\n')!
    expect([...(await (await open(wide)).bytes())]).toEqual([...wide])
  })

  test('a file of ASCII letters gets the mark with the first other letter, so that Excel reads it', async () => {
    const o = await open('name,n\nAda,1\n')
    await o.set(2, 0, 'Müller')
    expect(await o.text()).toBe('\uFEFFname,n\nAda,1\nMüller,\n')
    const u = await open('name,n\nZoë,1\n')
    await u.set(2, 0, 'Müller')
    expect(await u.text()).toBe('name,n\nZoë,1\nMüller,\n')
  })

  test('a sheet read by pages, its later rows too', async () => {
    const file = 'name;n;m\r\n'.replace(/\w+/g, '"$&"') + Array.from({ length: 3000 }, (_, i) => `"row ${i}";${i % 7},5;${i === 2900 ? '1.234' : '2,25'}`).join('\r\n')
    const o = await open(file, 'a.csv', { residentCells: 600, pageRows: 50 })
    expect(await o.text()).toBe(file)
    const letters = await open(file + '\r\n"Zoë";1,5;1', 'a.csv', { residentCells: 600, pageRows: 50 })
    expect(await letters.text()).toBe(file + '\r\n"Zoë";1,5;1')
  })

  test('a duplicate, a new sheet and an imported one', async () => {
    const o = await open('a;b\n1,5;2\n')
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 } as never])
    expect(await o.text('csv', 1)).toBe('a;b\n1,5;2\n')
    await o.engine.call('xlsx.bookOp', [{ op: 'add', after: 1 } as never])
    await o.set(0, 0, '1.5', 2)
    await o.set(0, 1, 'x', 2)
    expect(await o.text('csv', 2)).toBe('1,5;x\n')
    await o.engine.call('xlsx.import', [2, new File(['p,q\n1.5,2\n'], 'more.csv') as never, { name: 'more' }])
    expect(await o.text('csv', 3)).toBe('p,q\n1.5,2\n')
  })

  test('as the other kind of file, or with a separator asked for: as it was', async () => {
    const o = await open('a;b\n1,5;2\n')
    expect(await o.text('tsv')).toBe('\uFEFFa\tb\r\n1.5\t2\r\n')
    expect(await o.text(',')).toBe('\uFEFFa,b\r\n1.5,2\r\n')
    expect(await o.text(';')).toBe('\uFEFFa;b\r\n1,5;2\r\n')
    expect(await (await open('a\tb\n1.5\t2\n', 'a.tsv')).text()).toBe('\uFEFFa,b\r\n1.5,2\r\n')
  })

  test('random files, in every form, come out as they went in', async () => {
    let seed = 404
    const rnd = (n: number) => (seed = (seed * 1664525 + 1013904223) % 4294967296) % n
    const pick = <T,>(a: readonly T[]) => a[rnd(a.length)]
    for (let k = 0; k < 400; k++) {
      const sep = pick([',', ';', '\t'])
      const decimal = sep === ';' ? pick([',', '.']) : '.'
      const eol = pick(['\n', '\r\n', '\r'])
      const quotes = pick(['needed', 'texts', 'all'])
      const cols = 2 + rnd(3)
      const field = (v: string | number) => {
        const t = typeof v === 'number' ? String(v).replace('.', decimal) : v
        return quotes === 'all' || (quotes === 'texts' && typeof v === 'string') || t.includes(sep) || /["\r\n]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t
      }
      const text = () => 'T' + Array.from({ length: rnd(9) }, () => pick(['a', ' b', '"', ',', ';', '\n', 'é', 'x', '\t'])).join('') + '.'
      // (a head with the most of the separator, and a decimal, so that the form can be told)
      const grid: (string | number)[][] = [Array.from({ length: cols }, (_, c) => `h${c}`), Array.from({ length: cols }, () => rnd(100) + 0.5)]
      for (let r = rnd(12); r > 0; r--) grid.push(Array.from({ length: cols }, () => (rnd(2) ? text() : (rnd(2e6) - 1e6) / 100)))
      const file = (rnd(2) ? '\uFEFF' : '') + grid.map((r) => r.map(field).join(sep)).join(eol) + (rnd(3) ? eol : '')
      const tsv = sep === '\t'
      expect(await (await open(file, tsv ? 'a.tsv' : 'a.csv')).text(tsv ? 'tsv' : 'csv')).toBe(file)
    }
  }, 60_000)
})

describe('a CSV with a `sep=` line', () => {
  test('the line survives a download even when the file has no data rows (#1155)', async () => {
    for (const file of ['sep=;', 'sep=,\n', '\uFEFFsep=|\r\n']) expect(await (await open(file)).text()).toBe(file)
  })

  test('is downloaded with it, first, whatever was changed and read again', async () => {
    for (const file of ['sep=;\r\nname;price\r\nAlpha;12,5\r\n', '\uFEFFsep=|\nname|price\nAlpha|12.5\n', 'sep=\t\nname\tprice\nAlpha\t2\n', 'sep=,\r\na,b']) {
      expect([file, await (await open(file)).text()]).toEqual([file, file])
    }
    const o = await open('sep=|\nname|note\nAlpha|x\n')
    await o.set(0, 0, 'sep=;')
    await o.set(1, 1, 'a|b')
    const saved = await o.text()
    expect(saved).toBe('sep=|\nsep=;|note\nAlpha|"a|b"\n')
    expect(await (await open(saved)).text()).toBe(saved)
  })

  test('also from a sheet read by pages', async () => {
    const file = 'sep=;\r\n' + Array.from({ length: 30_000 }, (_, i) => `${i};x${i}`).join('\r\n') + '\r\n'
    const o = await open(file, 'a.csv', { residentCells: 100, pageRows: 1000 })
    expect((o.engine as any).xlsx.sheetsData.get(0).pages).toBeDefined()
    expect(await o.text()).toBe(file)
  })

  test('in UTF-16, and as a tab file', async () => {
    const file = encoderOf('utf-16le')!('\uFEFFsep=;\r\na;b\r\n1,5;2\r\n') as Uint8Array
    expect(await (await open(file)).bytes()).toEqual(new Uint8Array(file))
    const tsv = 'sep=\t\nname\tprice\n'
    expect(await (await open(tsv, 'a.tsv')).text('tsv')).toBe(tsv)
  })

  test('a cell that reads as one, first in a file without it, is written in quotes', async () => {
    const o = await open('a\nb\n')
    await o.set(0, 0, 'sep=;')
    const saved = await o.text()
    expect(saved).toBe('"sep=;"\nb\n')
    expect(await (await open(saved)).text()).toBe(saved)
  })
})

describe('a workbook that was no text file', () => {
  const make = () => book({ sheets: [{ name: 'S', rows: rows([['name', 'price'], ['a;b', 12.5]]) }] })

  test('has semicolons and decimal commas for a reader with a decimal comma, else commas and points', async () => {
    const o = await open(await make(), 'a.xlsx')
    expect(await o.text()).toBe('\uFEFFname,price\r\na;b,12.5\r\n')
    expect(await o.text('csv', 0, { decimal: '.', group: ',' })).toBe('\uFEFFname,price\r\na;b,12.5\r\n')
    expect(await o.text('csv', 0, DE)).toBe('\uFEFFname;price\r\n"a;b";12,5\r\n')
    // (read again, 12,5 between tabs would be a text)
    expect(await o.text('tsv', 0, DE)).toBe('\uFEFFname\tprice\r\na;b\t12.5\r\n')
    await o.set(2, 0, '2024-03-31')
    await o.set(2, 1, '-1234.5')
    await o.engine.call('xlsx.format', [0, { r0: 2, c0: 1, r1: 2, c1: 1 }, { numFmt: '#,##0.00' }])
    expect((await o.text('csv', 0, DE)).split('\r\n')[2]).toBe('2024-03-31;-1.234,50')
  })
})

test('the converter: csv to csv', async () => {
  const file = 'name;price\nAlpha;12,5\n'
  const out = await convert(new TextEncoder().encode(file), { name: 'prices.csv', to: 'csv' })
  expect(new TextDecoder('utf-8', { ignoreBOM: true }).decode(out.data)).toBe(file)
})

test.each(['', 'sep=;\n'])('in a room every copy that opened the file writes it so (%j)', async (line) => {
  const hub = new CollabHub()
  const join = async (name: string) => {
    const client = await DocumentClient.open(new File([line + 'a;b\n1,5;2.5\n3,5;4.5\n5,5;6,5\n'], 'a.csv'), { worker: false } as never)
    await client.call('xlsx.load', 0)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name } }) }
  }
  const [a, b] = [await join('Ann'), await join('Bo')]
  const settled = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
    }
  }
  await settled()
  const both = async (want: string) => {
    await settled()
    for (const x of [a, b]) expect(await ((await x.client.call('xlsx.text', 0, 'csv')) as Blob).text()).toBe(line + want)
  }
  await a.client.call('xlsx.set', 0, [{ r: 4, c: 0, input: '7.25' }])
  await both('a;b\n1,5;2.5\n3,5;4.5\n5,5;6,5\n7,25;\n')
  // a number typed again has the mark of the file in every copy, and its own again after Undo
  await b.client.call('xlsx.set', 0, [{ r: 1, c: 1, input: '2.5' }])
  await both('a;b\n1,5;2,5\n3,5;4.5\n5,5;6,5\n7,25;\n')
  await a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 1, n: 1 })
  await settled()
  await b.client.call('xlsx.undo')
  await both('a;b\n;\n1,5;2.5\n3,5;4.5\n5,5;6,5\n7,25;\n')
  const { cells } = await a.client.call('xlsx.copy', 0, { r0: 3, c0: 1, r1: 3, c1: 1 })
  await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: 6, c0: 1, r1: 6, c1: 1 }, cells, from: { sheet: 'S', r0: 3, c0: 1 } })
  await both('a;b\n;\n1,5;2.5\n3,5;4.5\n5,5;6,5\n7,25;\n;4.5\n')
  expect(await a.client.direct('collab.digest')).toEqual(await b.client.direct('collab.digest'))
  for (const x of [a, b]) x.collab.close()
})
