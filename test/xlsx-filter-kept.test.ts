/** Rows hidden by a filter criterion that is not set here (a comparison, dates, a top 10, a color) when another column's changes (#615) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { xlsxDigest } from '../src/collab/xlsx-worker'
import { openSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { restoreDelta } from '../src/core/xlsx/layout'
import type { RowAttrs } from '../src/core/xlsx/types'
import type { SheetData } from '../src/core/xlsx/workbook'
import type { XlsxEditor } from '../src/core/xlsx/editor'
import { ZipArchive } from '../src/core/zip'
import { criterionTest, dateGroup, limits, type Criterion } from '../src/core/xlsx/criteria'
import { book, openBook, rows, type Opened } from './xlsx-builder'

type Cells = Parameters<typeof rows>[0]
const LIST: Cells = [['Qty', 'City', null, { f: 'SUBTOTAL(9,A2:A6)', v: 90 }], [5, 'Rome'], [20, 'Rome'], [7, 'Oslo'], [30, 'Oslo'], [40, 'Rome']]
/** the list with `criterion` on its first column, `more` on the others; `hidden`: the rows (from 1) the file hides */
const open = async (criterion: string, hidden: number[], cells = LIST, more = '', ref = 'A1:B6', pr?: string) => {
  let xml = rows(cells)
  for (const r of hidden) xml = xml.replace(`<row r="${r}">`, `<row r="${r}" hidden="1">`)
  return openBook(await book({ pr, sheets: [{ name: 'S', rows: xml, tail: `<autoFilter ref="${ref}"><filterColumn colId="0">${criterion}</filterColumn>${more}</autoFilter>` }] }))
}
const op = (o: Opened, x: unknown) => o.engine.call('xlsx.sheetOp', [0, x]) as Promise<any>
const hidden = (res: any) => (res.layout.rowSizes as [number, number][]).filter(([, px]) => px === 0).map(([r]) => r + 1).sort((a, b) => a - b)
const cities = async (o: Opened, shown: string[] | null, col = 1) => hidden(await op(o, { op: 'filterBy', col, shown }))
const TEN = '<customFilters><customFilter operator="greaterThanOrEqual" val="10"/></customFilters>'

describe('a comparison kept as the file has it', () => {
  test('hides its rows whatever the values of another column are, there and back', async () => {
    const o = await open(TEN, [2, 4])
    expect(await cities(o, ['Rome'])).toEqual([2, 4, 5])
    expect(await o.shown(0, 0, 3)).toBe('60')
    expect(await cities(o, null)).toEqual([2, 4])
    expect(await o.shown(0, 0, 3)).toBe('90')
    expect(await cities(o, ['Rome'])).toEqual([2, 4, 5])
    expect(await cities(o, ['Oslo'])).toEqual([2, 3, 4, 6])
    expect(await o.shown(0, 0, 3)).toBe('30')
    for (let i = 0; i < 4; i++) await o.engine.call('xlsx.undo', [])
    expect(await cities(o, ['Oslo'])).toEqual([2, 3, 4, 6])
    const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
    expect(xml).toContain(TEN)
    expect([...xml.matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => +m[1])).toEqual([2, 3, 4, 6])
    expect(xml).not.toContain('kept')
  })
  test('a file saved with both: the rows that fail both stay hidden when the values go', async () => {
    const o = await open(TEN, [2, 4, 5], LIST, '<filterColumn colId="1"><filters><filter val="Rome"/></filters></filterColumn>')
    expect(await cities(o, null)).toEqual([2, 4])
  })
  test('the list of the other column leaves out what it hides altogether', async () => {
    const p = await open(TEN, [2, 4, 6], [...LIST.slice(0, 5), [3, 'Paris']])
    await cities(p, ['Rome'])
    expect((await p.engine.call('xlsx.filterValues', [0, 1])) as unknown).toMatchObject({ values: ['Oslo', 'Rome'], shown: ['Rome'] })
  })
  test('values set on its own column take its place: its rows are back', async () => {
    const o = await open(TEN, [2, 4])
    await cities(o, ['Rome'])
    expect(await cities(o, ['5', '20', '7', '30', '40'], 0)).toEqual([4, 5])
    expect(await cities(o, null)).toEqual([])
  })
  test('of two comparisons one replaced: the rows of the other stay hidden', async () => {
    const o = await open(TEN, [2, 3, 4], [['Qty', 'City', 'N'], [5, 'Rome', 1], [20, 'Rome', 1], [7, 'Oslo', 9], [30, 'Oslo', 9], [40, 'Rome', 9]], '<filterColumn colId="2"><customFilters><customFilter operator="greaterThan" val="5"/></customFilters></filterColumn>', 'A1:C6')
    expect(await cities(o, null, 0)).toEqual([2, 3])
  })
})

test('a color, which is not looked at: its rows are remembered through the other changes, rows put in and Undo', async () => {
  const o = await open('<colorFilter dxfId="0"/>', [2, 4])
  expect(await cities(o, ['Rome'])).toEqual([2, 4, 5])
  await op(o, { op: 'insertRows', at: 2, n: 1 })
  expect(await cities(o, ['Oslo'])).toEqual([2, 3, 4, 5, 7])
  expect(await cities(o, null)).toEqual([2, 5])
  await o.engine.call('xlsx.undo', [])
  expect(await cities(o, null)).toEqual([2, 5])
})

test('a row hidden by a criterion, shown again by hand: shown', async () => {
  const o = await open('<colorFilter dxfId="0"/>', [2, 4])
  await cities(o, ['Rome'])
  await op(o, { op: 'hideRows', a: 3, b: 3, hidden: false })
  expect(await cities(o, null)).toEqual([2])
})

test('dates by month and a top 10', async () => {
  const dates: Cells = [['Day', 'City'], [46023, 'Rome'], [46054, 'Rome'], [46054.5, 'Oslo'], [46023, 'Oslo']]
  // 46023: 1 Jan 2026, 46054: 1 Feb 2026
  let o = await open('<filters><dateGroupItem year="2026" month="2" dateTimeGrouping="month"/></filters>', [2, 5], dates, '', 'A1:B5')
  await cities(o, ['Rome'])
  expect(await cities(o, ['Oslo'])).toEqual([2, 3, 5])
  o = await open('<top10 val="3" filterVal="20"/>', [2, 4])
  await cities(o, ['Rome'])
  expect(await cities(o, null)).toEqual([2, 4])
})

describe('a workbook with the 1904 date system (review of #926)', () => {
  const ROME = '<filterColumn colId="1"><filters><filter val="Rome"/></filters></filterColumn>'
  // 1 Jan, 1, 20 and 28 Feb, 2 Mar 2026 as the 1904 system counts them, saved with Rome as well
  const days = [46023, 46054, 46073, 46081, 46083].map((n) => n - 1462)
  const cells: Cells = [['Day', 'City'], ...days.map((n, i) => [n, i === 2 || i === 4 ? 'Oslo' : 'Rome'])]
  const saved = async (criterion: string, hidden = [2, 4, 6]) => open(criterion, hidden, cells, ROME, 'A1:B6', 'date1904="1"')
  test('dates of a month, of a day, every February, the first quarter: the rows they let through come back', async () => {
    const group = (a: string) => `<filters><dateGroupItem ${a}/></filters>`
    expect(await cities(await saved(group('year="2026" month="2" dateTimeGrouping="month"')), null)).toEqual([2, 6])
    expect(await cities(await saved(group('year="2026" month="2" day="20" dateTimeGrouping="day"')), null)).toEqual([2, 6])
    expect(await cities(await saved('<dynamicFilter type="M2"/>'), null)).toEqual([2, 6])
    expect(await cities(await saved('<dynamicFilter type="Q1"/>', [4, 6]), null)).toEqual([])
    const file = await (await (await saved(group('year="2026" month="2" dateTimeGrouping="month"'))).save()).text('xl/workbook.xml')
    expect(file).toContain('date1904="1"')
  })
})

test('values chosen on the column of the criterion, undone: its rows are known as before (review of #926)', async () => {
  const o = await open('<colorFilter dxfId="0"/>', [2, 4])
  for (const v of [['Oslo'], null, ['Rome']]) await cities(o, v)
  // (row 4 is hidden before as after: only what hides it changes)
  await cities(o, ['5', '20', '40'], 0)
  await o.engine.call('xlsx.undo', [])
  expect(await cities(o, null)).toEqual([2, 4])
  // and that taken back and made again: the same rows
  await o.engine.call('xlsx.undo', [])
  await o.engine.call('xlsx.redo', [])
  expect(await cities(o, ['Oslo'])).toEqual([2, 3, 4, 6])
  // the values stand in for it: its rows are back
  expect(await cities(o, ['5', '20', '7', '30', '40'], 0)).toEqual([2, 3, 6])
})

describe('what a criterion asks', () => {
  const custom = (op: string, val: string) => criterionTest({ custom: [{ op, val }], and: false }, false)
  test('comparisons', () => {
    expect([10, 9.99, NaN].map((n) => custom('greaterThanOrEqual', '10')(Number.isNaN(n) ? 'ten' : String(n), n))).toEqual([true, false, false])
    expect(['Apple', 'apricot', 'Banana', ''].map((t) => custom('equal', 'a*')(t, NaN))).toEqual([true, true, false, false])
    expect(['Apple', 'Banana', ''].map((t) => custom('notEqual', '*an*')(t, NaN))).toEqual([true, false, true])
    expect([custom('notEqual', ' ')('', NaN), custom('notEqual', ' ')('x', NaN), custom('equal', '')('', NaN)]).toEqual([false, true, true])
    expect([custom('equal', '5')('5', 5), custom('equal', '5')('5.00', 5), custom('equal', '5')('5', NaN), custom('notEqual', '5')('5.00', 5), custom('equal', '5*')('50', 50)]).toEqual([true, true, true, false, false])
    expect([custom('greaterThan', 'M')('north', NaN), custom('greaterThan', 'M')('5', 5), custom('lessThan', 'M')('', NaN)]).toEqual([true, false, false])
    const both = (and: boolean) => criterionTest({ custom: [{ op: 'greaterThan', val: '5' }, { op: 'lessThan', val: '9' }], and }, false)
    expect([both(true)('10', 10), both(true)('7', 7), both(false)('10', 10)]).toEqual([false, true, true])
  })
  test('dates, averages, tops, months; what cannot be told is said so', () => {
    const at = (c: Criterion | undefined, n: number, text = 'd') => c && criterionTest(c, false)(text, n)
    const day = { dates: [dateGroup({ year: '2026', month: '1', day: '1', dateTimeGrouping: 'day' })!, dateGroup({ year: '2025', dateTimeGrouping: 'year' })!], shown: [''] }
    expect([at(day, 46023), at(day, 46023.99), at(day, 46024), at(day, 45800), at(day, NaN, ''), at(day, NaN, 'x')]).toEqual([true, true, false, true, true, false])
    expect(dateGroup({ year: '2026', dateTimeGrouping: 'month' })).toBeUndefined()
    expect([at(limits('top10', { top: '0', filterVal: '5' }), 5), at(limits('top10', { top: '0', filterVal: '5' }), 6), limits('top10', { val: '3' })]).toEqual([true, false, undefined])
    expect([at(limits('dynamicFilter', { type: 'aboveAverage', val: '5' }), 5), at(limits('dynamicFilter', { type: 'belowAverage', val: '5' }), 4)]).toEqual([false, true])
    expect([at(limits('dynamicFilter', { type: 'thisMonth', val: '46023', maxVal: '46054' }), 46053.9), at(limits('dynamicFilter', { type: 'thisMonth', val: '46023', maxVal: '46054' }), 46054)]).toEqual([true, false])
    expect([at(limits('dynamicFilter', { type: 'Q1' }), 46054), at(limits('dynamicFilter', { type: 'M1' }), 46054), limits('dynamicFilter', { type: 'today' })]).toEqual([true, false, undefined])
  })
})

/** the list open for two people, with `criterion` on its first column that hides the rows `out` */
async function room(criterion: string, out: number[]) {
  const hub = new CollabHub()
  let xml = rows(LIST)
  for (const r of out) xml = xml.replace(`<row r="${r}">`, `<row r="${r}" hidden="1">`)
  const file = await book({ sheets: [{ name: 'S', rows: xml, tail: `<autoFilter ref="A1:B6"><filterColumn colId="0">${criterion}</filterColumn></autoFilter>` }] })
  const join = async (name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    await Bun.sleep(30)
    const ed = (client as unknown as { engine: { xed(): XlsxEditor } }).engine.xed()
    return { client, ed, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 20), room: 'x', user: { name } }) }
  }
  const [a, b] = [await join('A'), await join('B')]
  const same = async (says: number[]) => {
    for (let i = 0; i < 300; i++) {
      await Bun.sleep(10)
      await Promise.all([a, b].map((c) => c.collab.session.idle()))
      if ([a, b].every((c) => c.collab.pending === 0 && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) break
    }
    expect(await xlsxDigest(a.ed)).toBe(await xlsxDigest(b.ed))
    for (const c of [a, b]) {
      const zip = await ZipArchive.open(await openSource(await c.client.call('save')))
      const sheet = new TextDecoder().decode(await zip.bytes('xl/worksheets/sheet1.xml'))
      expect([...sheet.matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => +m[1])).toEqual(says)
    }
  }
  const close = () => {
    for (const c of [a, b]) {
      c.collab.close()
      c.client.destroy()
    }
  }
  return { a, b, same, close }
}

test('in a room both have the same rows: values chosen on one side, a row deleted on the other, then all of them again', async () => {
  const { a, b, same, close } = await room(TEN, [2, 4])
  await same([2, 4])
  await Promise.all([a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 1, shown: ['Rome'] }), b.client.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 1, n: 1 })])
  await same([3, 4])
  await b.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 1, shown: null })
  await same([3])
  close()
})

describe('in a room: a step of one, and what a filter of the other notes of the same row later (review of #926)', () => {
  const start = async () => {
    const r = await room('<colorFilter dxfId="0"/>', [2])
    await r.same([2])
    const op = (c: typeof r.a, x: unknown) => c.client.call('xlsx.sheetOp', 0, x as never)
    return { ...r, op, all: () => op(r.b, { op: 'filterBy', col: 1, shown: null }) }
  }
  test('a row hidden by hand, all cities chosen by the other: Undo shows it, Redo hides it, for both', async () => {
    const { a, b, same, close, op, all } = await start()
    await op(a, { op: 'hideRows', a: 2, b: 2, hidden: true })
    await same([2, 3])
    await all()
    await same([2, 3])
    await a.client.call('xlsx.undo')
    await same([2])
    await a.client.call('xlsx.redo')
    await same([2, 3])
    await a.client.call('xlsx.undo')
    await same([2])
    // (the choice of the other undone after it: nothing of the row comes back)
    await b.client.call('xlsx.undo')
    await same([2])
    close()
  })
  test('the other way round: the choice undone first, then the hidden row', async () => {
    const { a, b, same, close, op, all } = await start()
    await op(a, { op: 'hideRows', a: 2, b: 2, hidden: true })
    await same([2, 3])
    await all()
    await same([2, 3])
    await b.client.call('xlsx.undo')
    await same([2, 3])
    await a.client.call('xlsx.undo')
    await same([2])
    close()
  })
  test('a row that stays hidden keeps what is noted of it; a step that changed that is undone only where it is as left', () => {
    const undo = (cur: RowAttrs | null, before: RowAttrs | null, after: RowAttrs | null, which: 'prev' | 'next' = 'prev') =>
      restoreDelta({ rowAttrs: new Map(cur ? [[2, cur]] : []) } as SheetData, { rows: [{ r: 2, before, after }] }, which)?.rows?.[0].after
    const [h, k] = [{ hidden: true }, { hidden: true, kept: true }]
    // a height given while the row was hidden
    expect(undo({ ...k, ht: 40 }, h, { ...h, ht: 40 })).toEqual(k)
    expect(undo({ ...h, ht: 40 }, k, { ...k, ht: 40 })).toEqual(h)
    expect(undo(k, h, { ...h, ht: 40 }, 'next')).toEqual({ ...k, ht: 40 })
    // hidden by the step: shown, whatever is noted
    expect(undo(k, null, h)).toBeNull()
    expect(undo(k, { ht: 40 }, h)).toEqual({ ht: 40 })
    // the note is the step's own
    expect(undo(k, h, k)).toEqual(h)
    expect(undo(h, h, k)).toBeUndefined()
    // another height by now is somebody else's
    expect(undo({ ...k, ht: 50 }, h, { ...h, ht: 40 })).toBeUndefined()
  })
})
