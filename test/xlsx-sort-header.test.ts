/** The header of a list that is sorted: a filter's first row, words over dates or numbers held as text, or a question (#616) */
import { describe, expect, test } from 'bun:test'
import { namesColumn, textKind } from '../src/core/xlsx/header'
import type { Region } from '../src/core/xlsx/types'
import { DocumentClient } from '../src/core/worker/client'
import { book, openBook, rows } from './xlsx-builder'

type Cells = Parameters<typeof rows>[0]
const open = async (cells: Cells, tail = '') => openBook(await book({ sheets: [{ name: 'S', rows: rows(cells), tail }] }))
const region = async (o: Awaited<ReturnType<typeof open>>, r: number, c: number, r1 = r, c1 = c) => (await o.engine.call('xlsx.region', [0, { r0: r, c0: c, r1, c1 }])) as Region
const csv = async (text: string) => {
  const client = await DocumentClient.open(new Blob([text]), { worker: false, name: 'list.csv' } as never)
  await client.call('xlsx.load', 0)
  await Bun.sleep(20)
  return client.call('xlsx.region', 0, { r0: 1, c0: 0, r1: 1, c1: 0 })
}
const TEAMS: Cells = [['Name', 'Team'], ['Dora', 'North'], ['Alice', 'South'], ['Carl', 'North'], ['Bob', 'South']]

describe('a list with a filter', () => {
  const filter = '<autoFilter ref="A1:B5"/>'
  test('is the cells of the filter, its first row the header, from any cell, rows or columns of it', async () => {
    const o = await open([...TEAMS, ['Total', '4']], filter)
    const list = { range: { r0: 0, c0: 0, r1: 4, c1: 1 }, header: true }
    for (const [r, c, r1, c1] of [[2, 0, 2, 0], [0, 1, 0, 1], [1, 0, 3, 1], [0, 0, 1_048_575, 0]]) expect(await region(o, r, c, r1, c1)).toEqual(list)
  })
  test('cells beside it: the block of filled cells, the row of the header still one', async () => {
    const o = await open([['Name', 'Team', 'Note'], ['Dora', 'North', 'x'], ['Alice', 'South', 'y']], '<autoFilter ref="A1:B3"/>')
    expect(await region(o, 1, 2)).toEqual({ range: { r0: 0, c0: 0, r1: 2, c1: 2 }, header: true })
  })
  test('a column written beside the filter is part of its rows, from any cell of them (review of #925)', async () => {
    const noted: Cells = [['Name', 'Qty', 'Note'], ['Cara', 3, 'note-Cara'], ['Ada', 1, 'note-Ada'], ['Ben', 2, 'note-Ben'], ['Total', 6]]
    // the filter on two of the columns, or on the names alone; the row of totals under it stays out
    for (const ref of ['A1:B4', 'A1:A4', 'B1:B4']) {
      const o = await open(noted, `<autoFilter ref="${ref}"/>`)
      for (const c of [0, 1, 2]) expect([ref, c, await region(o, 1, c)]).toEqual([ref, c, { range: { r0: 0, c0: 0, r1: 3, c1: 2 }, header: true }])
    }
    const o = await open(noted, '<autoFilter ref="A1:B4"/>')
    const { range } = await region(o, 1, 0)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { ...range, r0: range.r0 + 1 }, col: 0 }])
    const shown = async (r: number) => [await o.shown(0, r, 0), await o.shown(0, r, 1), await o.shown(0, r, 2)].join(' ')
    expect([await shown(1), await shown(2), await shown(3)]).toEqual(['Ada 1 note-Ada', 'Ben 2 note-Ben', 'Cara 3 note-Cara'])
    expect(await o.shown(0, 4, 0)).toBe('Total')
  })
  test('an empty column of the filter does not end the list; a title over it is not part of it', async () => {
    const o = await open([['Stock'], ['Name', null, 'Team'], ['Dora', null, 'North'], ['Alice', null, 'South']], '<autoFilter ref="A2:C4"/>')
    expect(await region(o, 2, 0)).toEqual({ range: { r0: 1, c0: 0, r1: 3, c1: 2 }, header: true })
  })
  test('a filter on the header alone: the list goes down as far as cells are filled (review of #925)', async () => {
    const o = await open([['Stock'], ['Name', 'Qty', 'Note'], ['Cara', 3], ['Ada', 1, 'x'], [null, 2], [], ['far', 5]], '<autoFilter ref="A2:C2"/>')
    for (const r of [1, 2, 4]) expect(await region(o, r, 0)).toEqual({ range: { r0: 1, c0: 0, r1: 4, c1: 2 }, header: true })
    expect((await region(o, 6, 0)).range).toEqual({ r0: 6, c0: 0, r1: 6, c1: 1 })
  })
  test('elsewhere on the sheet it says nothing', async () => {
    const o = await open([['Name', 'Team', null, 'x'], ['Dora', 'North', null, 'b'], ['Alice', 'South', null, 'a']], '<autoFilter ref="A1:B3"/>')
    expect(await region(o, 1, 3)).toEqual({ range: { r0: 0, c0: 3, r1: 2, c1: 3 }, header: false, unsure: ['x'] })
  })
})

describe('a list of texts', () => {
  test('words over dates, over phone numbers, over addresses: a header', async () => {
    expect(await csv('Name,Phone,Joined\nCara,0912345678,2026-05-02\nAda,0913000111,2025-11-20\nBen,0987654321,2026-01-15\n')).toMatchObject({ header: true })
    for (const [head, a, b] of [['Phone', '0912345678', '+84 913 000 111'], ['Joined', '2 May 2026', '20-Nov-25'], ['Mail', 'ada@example.com', 'ben@example.com'], ['Từ ngày', '02/05/2026', '20/11/2025']]) {
      expect([head, (await region(await open([['Name', head], ['Cara', a], ['Ada', b]]), 1, 0)).header]).toEqual([head, true])
    }
  })
  test('all words: not known, and what the first row shows', async () => {
    expect(await region(await open(TEAMS), 2, 0)).toEqual({ range: { r0: 0, c0: 0, r1: 4, c1: 1 }, header: false, unsure: ['Name', 'Team'] })
  })
  test('a first row with a date or a number of its own is a row like the others', async () => {
    expect(await region(await open([['Cara', '0912345678'], ['Ada', '0913000111'], ['Ben', '0987654321']]), 1, 0)).toEqual({ range: { r0: 0, c0: 0, r1: 2, c1: 1 }, header: false })
  })
  test('is found soon also over hundreds of columns that say nothing (review of #925)', async () => {
    const head = Array.from({ length: 800 }, (_, c) => `Field ${String.fromCharCode(65 + (c % 26))}`)
    const o = await open([head, ...Array.from({ length: 1000 }, () => head.map(() => '-'))])
    const t0 = performance.now()
    expect((await region(o, 1, 0)).unsure?.length).toBe(800)
    // (it took 1.3 s when each cell was looked up from the start of its row)
    expect(performance.now() - t0).toBeLessThan(500)
  }, 20_000)
  test('a cell that is empty or not known says nothing; one that is a word does', async () => {
    const of = async (a: string | null, b: string, c: string) => (await region(await open([['Name', 'Phone'], ['Cara', a], ['Ada', b], ['Ben', c]]), 1, 0)).header
    expect([await of('n/a', '0913000111', '0987654321'), await of(null, '0913000111', '0987654321'), await of('ask Ben', '0913000111', '0987654321')]).toEqual([true, true, false])
    // (the first row has a value that is not known: no name of a column)
    expect((await region(await open([['Cara', 'n/a'], ['Ada', '0913000111'], ['Ben', '0987654321']]), 1, 0)).header).toBe(false)
  })
})

/** a list of 40,000 rows (more than comes of a file at once) with room for a few pages of it: the note of every row says what its number is */
async function paged(first = '') {
  const lines = Array.from({ length: 40_000 }, (_, i) => `${50_000 - i},${i === 30_000 ? 'odd' : i > 2100 && i < 2200 ? i : ''},note ${50_000 - i}${' '.repeat(60)}.`)
  const client = await DocumentClient.open(new Blob([first + lines.join('\n')]), { worker: false, name: 'list.csv', residentCells: 3000, pageRows: 100 } as never)
  const read = new Promise<boolean | undefined>((done) => client.on('xlsx:progress', (p) => p.done && done(p.paged)))
  await client.call('xlsx.load', 0)
  expect(await read).toBe(true)
  const shown = async (r: number) => ((await client.call('xlsx.block', 0, r, r + 1)).rows[0]?.cells ?? []).map((c) => String(c[1])).filter(Boolean)
  const of = async (r0: number, c0: number, r1: number, c1: number) => client.call('xlsx.region', 0, { r0, c0, r1, c1 })
  return { client, shown, of }
}

describe('a list read from its file by pages', () => {
  test('its header is the first row of the file, or one under an empty row; not a row that others are over', async () => {
    const o = await paged('Prices\n\nNo,Odd,Note\nn/a,,x\n')
    expect(await o.of(2, 0, 20, 0)).toEqual({ range: { r0: 2, c0: 0, r1: 20, c1: 2 }, header: true })
    expect(await o.of(3, 0, 20, 0)).toEqual({ range: { r0: 3, c0: 0, r1: 20, c1: 2 }, header: false })
    o.client.destroy()
    const p = await paged('No,Odd,Note\n')
    expect(await p.of(0, 0, 20, 0)).toEqual({ range: { r0: 0, c0: 0, r1: 20, c1: 2 }, header: true })
    p.client.destroy()
  })
  test('a selection of one column is sorted as whole rows, its own ones', async () => {
    const o = await paged()
    // (the second column is filled in few rows, the first of those selected has none, which does not make it a header)
    for (const [c0, c1] of [[0, 0], [1, 1], [2, 2], [0, 1]]) expect(await o.of(2100, c0, 2110, c1)).toEqual({ range: { r0: 2100, c0: 0, r1: 2110, c1: 2 }, header: false })
    expect((await o.of(0, 0, 1_048_575, 0)).range).toEqual({ r0: 0, c0: 0, r1: 39_999, c1: 2 })
    const { range } = await o.of(2100, 0, 2110, 0)
    await o.client.call('xlsx.sheetOp', 0, { op: 'sort', range, col: 0 })
    // (every other page is read once, so that those not edited leave the memory)
    for (let r = 0; r < 40_000; r += 100) await o.shown(r)
    for (let r = 2095; r < 2116; r++) {
      const cells = await o.shown(r)
      expect([r, cells.at(-1)!.split(' ')[1]]).toEqual([r, cells[0]])
    }
    expect([(await o.shown(2099))[0], (await o.shown(2100))[0], (await o.shown(2110))[0], (await o.shown(2111))[0]]).toEqual(['47901', '47890', '47900', '47889'])
    o.client.destroy()
  })
  test('so is one of a filter that is on some of the columns', async () => {
    const o = await paged('No,Odd,Note\n')
    await o.client.call('xlsx.sheetOp', 0, { op: 'filter', range: { r0: 0, c0: 0, r1: 200, c1: 0 } })
    for (const c of [0, 1, 2]) expect(await o.of(10, c, 20, c)).toEqual({ range: { r0: 0, c0: 0, r1: 200, c1: 2 }, header: true })
    expect(await o.of(300, 0, 310, 0)).toEqual({ range: { r0: 300, c0: 0, r1: 310, c1: 2 }, header: false })
    o.client.destroy()
  })
})

test('what a text is', () => {
  for (const t of ['0912', '(024) 3825 1234', '1.234,50 €', '$12', '10:30', '45%', '-5', "'007"]) expect([t, textKind(t)]).toEqual([t, 'digits'])
  for (const t of ['2 May 2026', '02-May-26', 'May 2, 2026', '3. März 2026']) expect([t, textKind(t)]).toEqual([t, 'date'])
  for (const t of ['', 'Name', 'Room 12', 'A-001', '2nd floor', 'Q1 2026', 'x'.repeat(200)]) expect([t, textKind(t)]).toEqual([t, undefined])
  expect(namesColumn('Phone', ['0912'])).toBe(false)
  expect(namesColumn('Phone', ['0912', '2 May 2026'])).toBe(false)
  expect(namesColumn('2026', ['5', '6'])).toBe(false)
  const t0 = performance.now()
  textKind('1 '.repeat(40) + 'x')
  textKind('a'.repeat(79) + '@')
  expect(performance.now() - t0).toBeLessThan(50)
})
