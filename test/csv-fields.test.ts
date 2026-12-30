/** what a text file has stays so: a code or a phone number as text, an amount or a `1.10` as a number that is written that way (#232) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { FIELD_FORMATS, fieldForm, fieldSigns, parseCsv, rowsToXlsx } from '../src/core/convert'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { formatValue } from '../src/core/xlsx/numfmt'
import { book, rows } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const enc = (s: string) => new TextEncoder().encode(s)

async function read(engine: Engine, sheet: number, sep = ',') {
  await engine.call('xlsx.load', [sheet])
  const wb = (engine as any).xlsx
  for (let i = 0; i < 200 && !wb.sheetsData.get(sheet)?.done; i++) await sleep(10)
  const block: any = await engine.call('xlsx.block', [sheet, 0, 40])
  const cells: [string, number][][] = block.rows.map((r: any) => r.cells.map((c: any) => [c[1], c[3]]))
  const out = (await ((await engine.call('xlsx.text', [sheet, sep])) as Blob).text()).replace(/^\uFEFF/, '').replace(/\r/g, '')
  return { cells, out }
}
/** the file opened, imported into a workbook, and converted as a whole */
async function every(src: string) {
  const open = new Engine(() => {})
  await open.open(enc(src), { name: 't.csv' })
  const imported = new Engine(() => {})
  await imported.open(await book({ sheets: [{ name: 'S', rows: rows([['a']]) }] }), { name: 'b.xlsx' })
  await imported.call('xlsx.import', [0, new Blob([src]), { name: 'imp' }])
  const sep = src.split('\n')[0].includes(';') ? ';' : ','
  const converted = new Engine(() => {})
  await converted.open(await rowsToXlsx(parseCsv(src, sep), 'S', sep === ';'), { name: 'c.xlsx' })
  const all = [await read(open, 0), await read(imported, 1), await read(converted, 0)]
  return all
}
/** text is 0, a number 1 */
const T = 0
const N = 1

describe('a text file with `,` between its fields', () => {
  test('a phone number and product codes stay text, and the export has them as the file did', async () => {
    const src = '+84912345678,1E5,12E3,0123,0912345678,4111111111111111,+12.5\n'
    for (const { cells, out } of await every(src)) {
      expect(cells[0].map((c) => c[1])).toEqual([T, T, T, T, T, T, N])
      expect(out).toBe("+84912345678,1E5,12E3,0123,0912345678,4111111111111111,+12.5\n")
    }
  })

  test('trailing zeros, grouped numbers, percentages and amounts are numbers written as they were', async () => {
    const src = '1.10,100.00,-2.50,"1,234.50","1,000,000",12%,7.5%,$5.00,"€1,200.50",-$3\n'
    for (const { cells, out } of await every(src)) {
      expect(cells[0].map((c) => c[1])).toEqual(Array(10).fill(N))
      expect(cells[0].map((c) => c[0])).toEqual(['1.10', '100.00', '-2.50', '1,234.50', '1,000,000', '12%', '7.5%', '$5.00', '€1,200.50', '-$3'])
      expect(out).toBe(src)
    }
  })

  test('SUM counts the formatted numbers', async () => {
    const e = new Engine(() => {})
    await e.open(enc('amount,rate,price\n"1,234.50",12%,$5.00\n100,8%,$7.00\n'), { name: 't.csv' })
    await read(e, 0)
    await e.call('xlsx.set', [0, [0, 1, 2].map((c) => ({ r: 3, c, input: `=SUM(${'ABC'[c]}2:${'ABC'[c]}3)` }))])
    const block: any = await e.call('xlsx.block', [0, 3, 4])
    expect(block.rows[0].cells.map((c: any) => c[1])).toEqual(['1,334.50', '20%', '$12.00'])
  })
})

describe('a text file with `;` between its fields', () => {
  test('a point between groups of three is a thousands separator', async () => {
    const src = '1.000;25.000;1.234,56;1.000.000;12,50;50 ₫;+84912345678\n'
    for (const { cells } of await every(src)) {
      expect(cells[0].map((c) => c[0])).toEqual(['1,000', '25,000', '1,234.56', '1,000,000', '12.50', '50 ₫', '+84912345678'])
      expect(cells[0].map((c) => c[1])).toEqual([N, N, N, N, N, N, T])
    }
  })

  test('unless its numbers have the point as their decimal mark', async () => {
    const src = 'a;1.5;1.000;"2,000";0.25\n'
    for (const { cells } of await every(src)) expect(cells[0].map((c) => c[0])).toEqual(['a', '1.5', '1.000', '2,000', '0.25'])
  })
})

test('each format writes the field it is for', () => {
  const signs = fieldSigns(',', '')
  for (const f of ['1.10', '0.000000000000000' + '', '-7.0', '1,000', '1,234.567000', '12%', '12.3450%', '$5', '€5.00', '£1,000', '¥1,000.00', '5 €', '1,000.00 €', '50 ₫', '1,000 ₫']) {
    const { k, fmt } = fieldForm(f, signs)
    expect([f, typeof k, fmt > 0]).toEqual([f, 'number', true])
    expect(formatValue(k as number, FIELD_FORMATS[fmt - 1], false).text).toBe(f)
  }
  // (what no format writes is read as before)
  for (const f of ['.50', '-0.00', '1,00', '12,3456', '1,234.5.6', '$abc', '1.000000000000000000']) expect(fieldForm(f, signs).fmt).toBe(0)
})

test('rows read from the file later, past those kept in memory, have the same formats', async () => {
  const e = new Engine(() => {})
  await e.open(enc(Array.from({ length: 3000 }, (_, i) => `${i},1.10,"1,234"`).join('\n')), { name: 't.csv', residentCells: 600, pageRows: 256 } as never)
  await read(e, 0)
  const block: any = await e.call('xlsx.block', [0, 2900, 2901])
  expect(block.rows[0].cells.map((c: any) => c[1])).toEqual(['2900', '1.10', '1,234'])
})

test('imported in a shared session, everyone has the numbers with their formats', async () => {
  const hub = new CollabHub()
  const blob = await book({ sheets: [{ name: 'S', rows: rows([['a']]) }] })
  const open = async (name: string) => {
    const client = await DocumentClient.open(blob, { worker: false })
    await client.call('xlsx.load', 0)
    await sleep(30)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 5), room: 't', user: { name } }) }
  }
  const [a, b] = [await open('Ann'), await open('Bo')]
  await sleep(100)
  await a.client.call('xlsx.import', 0, new Blob(['1,10;25.000;+84912345678\n']), { name: 'imp' })
  for (let i = 0; i < 200 && !(b.client.info.xlsx!.sheets.length === 2 && a.collab.pending === 0); i++) await sleep(10)
  await sleep(100)
  for (const x of [a, b]) {
    await x.client.call('xlsx.load', 1)
    await sleep(30)
    const block = await x.client.call('xlsx.block', 1, 0, 1)
    expect(block.rows[0].cells.map((c) => c[1])).toEqual(['1.10', '25,000', '+84912345678'])
  }
  for (const x of [a, b]) x.collab.close(), x.client.destroy()
})

describe('one rule for the decimal mark, to read a file and to write it', () => {
  const open = async (src: string, name = 't.csv') => {
    const e = new Engine(() => {})
    await e.open(enc(src), { name })
    return e
  }

  test('a large file of thousands, wherever the sample that says the mark is cut', async () => {
    for (let pad = 0; pad < 10; pad++) {
      const src = `${'x'.repeat(pad)}h;n\n` + 'a;25.000\n'.repeat(9000)
      const { cells } = await read(await open(src), 0, ';')
      expect([pad, cells[1][1][0]]).toEqual([pad, '25,000'])
      const converted = new Engine(() => {})
      await converted.open(await rowsToXlsx(parseCsv(src, ';'), 'S', true), { name: 'c.xlsx' })
      expect([pad, (await read(converted, 0, ';')).cells[1][1][0]]).toEqual([pad, '25,000'])
    }
  }, 60_000)

  test('a download gives back the numbers of the file, and a typed one is written in its signs', async () => {
    for (const src of ['a;b;c\n1.000;12,50;+1,5\n25.000;2.10;+7\n1.234,50;1,0;-3,5\n', 'a;b;c\n1,000;12.50;+1.5\n1,000,000;2,5;+7\n']) {
      expect((await read(await open(src), 0, 'csv')).out).toBe(src)
    }
    const e = await open('a;b\n1.000;12,50\n')
    await read(e, 0)
    await e.call('xlsx.set', [0, [{ r: 1, c: 1, input: '2000.5' }]])
    expect((await read(e, 0, 'csv')).out).toBe('a;b\n1.000;2000,50\n')
  })

  test('`;` asked of a workbook writes nothing that reads back as another number', async () => {
    const e = new Engine(() => {})
    await e.open(await book({ sheets: [{ name: 'S', rows: rows([['a', 'b', 'c'], [1000, 1.234, 7]]) }] }), { name: 'b.xlsx' })
    await e.call('xlsx.load', [0])
    await e.call('xlsx.format', [0, { r0: 1, c0: 0, r1: 1, c1: 0 }, { numFmt: '#,##0' }])
    const out = await (await ((await e.call('xlsx.text', [0, ';'])) as Blob).text())
    const again = await open(out.replace(/^\uFEFF/, ''))
    await again.call('xlsx.load', [0])
    await sleep(30)
    expect((again as any).xlsx.sheetsData.get(0).rows[1].filter((_: unknown, i: number) => i % 4 === 2)).toEqual([1000, 1.234, 7])
  })

  test('a sign before a short number or decimals is a number; before seven digits, a telephone number', () => {
    const signs = fieldSigns(',', '')
    for (const [f, k] of [['+1.5', 1.5], ['+7', 7], ['+123456', 123456], ['+1234567', null], ['+84912345678', null]] as const) expect([f, fieldForm(f, signs).k]).toEqual([f, k])
    expect(FIELD_FORMATS[fieldForm('+1.50', signs).fmt - 1]).toBe('+0.00;-0.00')
  })
})

describe('a download of a text file loses no digit', () => {
  const run = async (src: string, edits: { r: number; c: number; input: string }[]) => {
    const e = new Engine(() => {})
    await e.open(enc(src), { name: 't.csv' })
    await read(e, 0, 'csv')
    await e.call('xlsx.set', [0, edits])
    return (await read(e, 0, 'csv')).out
  }

  test('a typed or computed number has the form of its cell and all its decimals', async () => {
    const got = await run('a,b,c,d,e,f\n$5,"1,200",12%,1.10,$5.00,"€1,000"\n', [
      { r: 1, c: 0, input: '$5.50' },
      { r: 1, c: 1, input: '1200.75' },
      { r: 1, c: 2, input: '12.5%' },
      { r: 1, c: 3, input: '1.105' },
      { r: 1, c: 4, input: '$5.5' },
      { r: 1, c: 5, input: '=A2*1.1' },
      { r: 2, c: 0, input: '7' },
    ])
    expect(got).toBe('a,b,c,d,e,f\n$5.5,"1,200.75",12.5%,1.105,$5.50,€6.05\n7,,,,,\n'.replace('€6.05', '"€6.05"').replace('"€6.05"', '€6.05'))
  })

  test('with `;` between the fields too; a field nobody edited is as it was', async () => {
    expect(await run('a;b\n25.000;12,50\n', [{ r: 1, c: 0, input: '25000.4' }])).toBe('a;b\n25.000,4;12,50\n')
  })

  test('in a file with the point as its mark, a comma before three digits groups them', async () => {
    const e = new Engine(() => {})
    await e.open(enc('a;b\n1,235;2.5\n0.5;7.25\n'), { name: 't.csv' })
    await read(e, 0, 'csv')
    expect((e as any).xlsx.sheetsData.get(0).rows[1][2]).toBe(1235)
  })
})

describe('what looks grouped and is not', () => {
  const values = async (src: string) => {
    const e = new Engine(() => {})
    await e.open(enc(src), { name: 't.csv' })
    await read(e, 0, 'csv')
    return (e as any).xlsx.sheetsData.get(0).rows.map((row: unknown[]) => row.filter((_, i) => i % 4 === 2))
  }

  test('an address is text, and says nothing of the decimal mark', async () => {
    expect(await values('h;ip;v\nsrv;192.168.100.101;2.5\nsrv;10.100.200.250;1.000.000.000\n')).toEqual([['h', 'ip', 'v'], ['srv', '192.168.100.101', 2.5], ['srv', '10.100.200.250', 1000000000]])
    // (padded to three digits, as some programs list them; an amount of thousands of millions is none)
    expect(await values('h;ip;v\nsrv;192.168.001.010;1.200.000.000\nsrv;10.001.001.001;25.000\n')).toEqual([['h', 'ip', 'v'], ['srv', '192.168.001.010', 1_200_000_000], ['srv', '10.001.001.001', 25_000]])
    expect(await values('h;v\nsrv;1.000.000.000\n')).toEqual([['h', 'v'], ['srv', 1000000000]])
    expect(await values('h;v\nx;123.456.789\n')).toEqual([['h', 'v'], ['x', 123456789]])
  })

  test('with a `0.…` and no decimal comma the point is the mark, however many numbers have three decimals', async () => {
    expect(await values('a;b;c;d\n3.140;12.345;0.125;1.005\n')).toEqual([['a', 'b', 'c', 'd'], [3.14, 12.345, 0.125, 1.005]])
    expect(await values('a;b;c;d\n25.000;30.000;0.125;1,5\n')).toEqual([['a', 'b', 'c', 'd'], [25000, 30000, 0.125, 1.5]])
  })
})
