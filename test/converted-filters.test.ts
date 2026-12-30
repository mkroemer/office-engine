/** A filter in use in an .xls or .ods file is the workbook's filter, with its conditions: the rows it hides are its own. */
import { describe, expect, test } from 'bun:test'
import { convertCfb, convertFlatOdf } from '../src/core/legacy'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import type { FilterValues } from '../src/core/xlsx/types'
import { ZipArchive } from '../src/core/zip'
import { cat, label, number, ptg, rec, u16, u32, u8, xlsFile } from './xls-builder'

const sheetXml = async (file: Blob) => (await ZipArchive.open(new BlobSource(file))).text('xl/worksheets/sheet1.xml')
const autoFilter = (xml: string) => /<autoFilter\b[^>]*\/>|<autoFilter\b[\s\S]*<\/autoFilter>/.exec(xml)?.[0]
const hiddenRows = (xml: string) => [...xml.matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => Number(m[1]))

async function open(file: Blob) {
  let done = false
  const engine = new Engine((event, data) => (done ||= event === 'xlsx:progress' && !!(data as { done?: boolean }).done))
  await engine.open(file, { name: 'a.xlsx' })
  await engine.call('xlsx.load', [0])
  for (let i = 0; i < 1000 && !done; i++) await new Promise((r) => setTimeout(r, 5))
  const values = async (col: number) => (await engine.call('xlsx.filterValues', [0, col])) as FilterValues
  const set = (col: number, shown: string[] | null) => engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col, shown }])
  const save = async () => sheetXml((await engine.call('save', [])) as Blob)
  return { engine, values, set, save }
}

/** names and amounts: the header and four rows */
const DATA: [string, number][] = [['apple', 10], ['pear', 30], ['plum', 20], ['fig', 40]]

// ---------------------------------------------------------------- ODS

const ODS_NS =
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" ' +
  'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"'

async function ods(filter: string, hidden: number[] = []) {
  const cell = (v: string | number) =>
    typeof v === 'number' ? `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>` : `<table:table-cell office:value-type="string"><text:p>${v}</text:p></table:table-cell>`
  const rows = [['Name', 'N'], ...DATA].map(([a, b], i) => `<table:table-row${hidden.includes(i + 1) ? ' table:visibility="filter"' : ''}>${cell(a)}${cell(b)}</table:table-row>`).join('')
  const xml =
    `<office:document ${ODS_NS}><office:body><office:spreadsheet><table:table table:name="S">${rows}</table:table>` +
    `<table:database-ranges><table:database-range table:name="__Anonymous_Sheet_DB__0" table:target-range-address="S.A1:S.B5" table:display-filter-buttons="true">${filter}</table:database-range></table:database-ranges>` +
    '</office:spreadsheet></office:body></office:document>'
  return (await convertFlatOdf(new TextEncoder().encode(xml))).file
}

const cond = (field: number, op: string, value = '', more = '', items: string[] = []) =>
  `<table:filter-condition table:field-number="${field}" table:operator="${op}" table:value="${value}" ${more}>${items.map((v) => `<table:filter-set-item table:value="${v}"/>`).join('')}</table:filter-condition>`
const filter = (inner: string) => `<table:filter>${inner}</table:filter>`
const and = (...c: string[]) => `<table:filter-and>${c.join('')}</table:filter-and>`
const or = (...c: string[]) => `<table:filter-or>${c.join('')}</table:filter-or>`
const NUM = 'table:data-type="number"'

describe('.ods: the conditions of a filter', () => {
  const columns = async (inner: string) => autoFilter(await sheetXml(await ods(filter(inner))))

  test('each kind of condition as a filterColumn', async () => {
    const col = (id: number, x: string) => `<autoFilter ref="A1:B5"><filterColumn colId="${id}">${x}</filterColumn></autoFilter>`
    const custom = (inner: string, both = '') => `<customFilters${both}>${inner}</customFilters>`
    const cases: [string, string][] = [
      [cond(0, '=', 'apple'), col(0, '<filters><filter val="apple"/></filters>')],
      [cond(0, '=', 'apple', '', ['apple', 'fig', '']), col(0, '<filters blank="1"><filter val="apple"/><filter val="fig"/></filters>')],
      [or(cond(0, '=', 'a'), cond(0, '=', 'b'), cond(0, '=', 'c')), col(0, '<filters><filter val="a"/><filter val="b"/><filter val="c"/></filters>')],
      [cond(1, '=', '10', NUM), col(1, custom('<customFilter val="10"/>'))],
      [cond(1, '!=', '10', NUM), col(1, custom('<customFilter operator="notEqual" val="10"/>'))],
      [and(cond(1, '>', '15', NUM), cond(1, '<=', '30', NUM)), col(1, custom('<customFilter operator="greaterThan" val="15"/><customFilter operator="lessThanOrEqual" val="30"/>', ' and="1"'))],
      [or(cond(1, '<', '15', NUM), cond(1, '>=', '40', NUM)), col(1, custom('<customFilter operator="lessThan" val="15"/><customFilter operator="greaterThanOrEqual" val="40"/>'))],
      [cond(0, 'begins', 'p*'), col(0, custom('<customFilter val="p~**"/>'))],
      [cond(0, 'does-not-contain', 'a'), col(0, custom('<customFilter operator="notEqual" val="*a*"/>'))],
      [cond(0, 'ends', 'r'), col(0, custom('<customFilter val="*r"/>'))],
      [cond(0, 'match', '^p.*m$'), col(0, custom('<customFilter val="p*m"/>'))],
      [cond(0, '!match', 'a\\.b'), col(0, custom('<customFilter operator="notEqual" val="a.b"/>'))],
      [cond(0, 'empty'), col(0, '<filters blank="1"></filters>')],
      [cond(0, '!empty'), col(0, custom('<customFilter operator="notEqual" val=" "/>'))],
      [cond(1, 'top values', '2'), col(1, '<top10 val="2" filterVal="30"/>')],
      [cond(1, 'bottom percent', '50'), col(1, '<top10 top="0" percent="1" val="50" filterVal="20"/>')],
    ]
    for (const [inner, want] of cases) expect([inner, await columns(inner)]).toEqual([inner, want])
  })

  test('what a workbook cannot say leaves the column without a criterion', async () => {
    const bare = '<autoFilter ref="A1:B5"/>'
    for (const inner of [
      or(cond(0, '=', 'a'), cond(1, '>', '1', NUM)),
      cond(0, 'match', 'a|b'),
      or(and(cond(0, '=', 'a'), cond(0, '=', 'b')), cond(0, '=', 'c')),
      and(cond(0, 'begins', 'a'), cond(0, 'ends', 'b'), cond(0, 'contains', 'c')),
      or(cond(0, 'begins', 'a'), cond(0, 'ends', 'b'), cond(0, 'contains', 'c')),
      cond(9, '=', 'a'),
      cond(0, 'top values', 'many'),
      cond(0, '=', '#ff0000', 'table:data-type="background-color"'),
    ])
      expect([inner, await columns(inner)]).toEqual([inner, bare])
    // (the columns it can say keep theirs)
    expect(await columns(and(cond(0, 'match', 'a|b'), cond(1, '>', '1', NUM)))).toContain('colId="1"')
    let deep = cond(0, '=', 'a')
    for (let i = 0; i < 200; i++) deep = and(deep)
    expect(await columns(deep)).toBe(bare)
  })

  test('the filter is on, its values are those selected, and clearing it shows its rows', async () => {
    const file = await ods(filter(cond(0, '=', 'apple', '', ['apple', 'plum'])), [3, 5])
    const book = await open(file)
    expect(await book.values(0)).toEqual({ values: ['apple', 'fig', 'pear', 'plum'], shown: ['apple', 'plum'] })
    expect(hiddenRows(await book.save())).toEqual([3, 5])
    await book.set(0, null)
    const xml = await book.save()
    expect(hiddenRows(xml)).toEqual([])
    expect(autoFilter(xml)).toBe('<autoFilter ref="A1:B5"/>')
  })

  test('rows of a custom filter stay hidden when another column is filtered', async () => {
    const book = await open(await ods(filter(cond(1, 'top values', '2')), [2, 4]))
    await book.set(0, ['apple', 'pear', 'fig'])
    expect(hiddenRows(await book.save())).toEqual([2, 4])
  })
})

// ---------------------------------------------------------------- XLS

const str = (s: string) => [u8(0), [...s].map((c) => c.charCodeAt(0))].flat()
type Doper = { op?: number; text?: string; num?: number; vt?: number }
const OPS: Record<string, number> = { '<': 1, '=': 2, '<=': 3, '>': 4, '!=': 5, '>=': 6 }
const f64 = (n: number) => [...new Uint8Array(new Float64Array([n]).buffer)]
const doper = (d: Doper) =>
  d.text !== undefined ? [6, d.op ?? 2, 0, 0, 0, 0, d.text.length, /[*?]/.test(d.text) ? 0 : 1, 0, 0] : d.num !== undefined ? [4, d.op ?? 2, ...f64(d.num)] : [d.vt ?? 0, d.op ?? 0, 0, 0, 0, 0, 0, 0, 0, 0]

/** `AutoFilter` of column `entry` */
const filterRec = (entry: number, a: Doper, b: Doper = {}, bits = 0) =>
  rec(0x009e, u16(entry), u16(bits), doper(a), doper(b), ...[a, b].flatMap((d) => (d.text === undefined ? [] : [str(d.text)])))

/** `AutoFilter12` of column `entry`, with its `ContinueFrt12` records */
function filter12(entry: number, o: { values?: string[]; dates?: number[][]; ft?: number; cft?: number } = {}) {
  const { values = [], dates = [] } = o
  const frt = (type: number) => cat(u16(type), u16(1), u16(0), u16(4), u16(0), u16(1))
  return cat(
    rec(0x087e, frt(0x087e), u16(entry), u32(0), u32(o.ft ?? 0), u32(o.cft ?? 0), u32(values.length), u32(dates.length), u16(8), u32(0), u32(0xffffffff), Array(16).fill(0)),
    ...values.map((v) => rec(0x087f, frt(0x087f), [6, 2, v.length, 1, 0, 0, 0, 0, 0, 0], str(v))),
    ...dates.map((d) => rec(0x087f, frt(0x087f), u16(d[0]), u16(d[1] ?? 1), u32(d[2] ?? 1), u16(0), u16(0), u16(0), u16(0), u32(0), u32(d.length - 1))),
  )
}

async function xlsBytes(records: number[][], hidden: number[] = [], below: number[][] = []) {
  const bytes = xlsFile({
    extra: [
      rec(0x01ae, u16(1), u16(0x0401)),
      rec(0x0017, u16(1), u16(0), u16(0), u16(0)),
      rec(0x0018, u16(0x20), u8(0), u8(1), u16(11), u16(0), u16(1), u32(0), [0, 0x0d], ptg.area3d(0, 0, 4, 0, 1, false)),
    ],
    sheets: [
      {
        name: 'S',
        records: [
          ...hidden.map((r) => rec(0x0208, u16(r - 1), u16(0), u16(2), u16(255), u16(0), u16(0), u16(0x0120), u16(15))),
          rec(0x009b),
          rec(0x009d, u16(2)),
          ...records,
          label(0, 0, 'Name'),
          label(0, 1, 'N'),
          ...DATA.flatMap(([a, b], i) => [label(i + 1, 0, a), number(i + 1, 1, b)]),
          ...below,
        ],
      },
    ],
  })
  return bytes
}

const xls = async (records: number[][], hidden: number[] = []) => (await convertCfb(await xlsBytes(records, hidden))).file

describe('.xls: the conditions of a filter', () => {
  const columns = async (...records: number[][]) => autoFilter(await sheetXml(await xls(records)))
  const col = (id: number, x: string) => `<autoFilter ref="A1:B5"><filterColumn colId="${id}">${x}</filterColumn></autoFilter>`

  test('AutoFilter records', async () => {
    const cases: [number[], string][] = [
      [filterRec(0, { text: 'apple' }), col(0, '<filters><filter val="apple"/></filters>')],
      [filterRec(0, { text: 'apple' }, { text: 'fig' }, 1), col(0, '<filters><filter val="apple"/><filter val="fig"/></filters>')],
      [filterRec(0, { text: 'a*' }), col(0, '<customFilters><customFilter val="a*"/></customFilters>')],
      [filterRec(1, { num: 15, op: OPS['>'] }, { num: 30, op: OPS['<='] }), col(1, '<customFilters and="1"><customFilter operator="greaterThan" val="15"/><customFilter operator="lessThanOrEqual" val="30"/></customFilters>')],
      [filterRec(0, { vt: 0x0c }), col(0, '<filters blank="1"></filters>')],
      [filterRec(0, { vt: 0x0e }), col(0, '<customFilters><customFilter operator="notEqual" val=" "/></customFilters>')],
      [filterRec(1, {}, {}, 0x10 | 0x20 | (2 << 7)), col(1, '<top10 val="2" filterVal="30"/>')],
    ]
    for (const [record, want] of cases) expect(await columns(record)).toBe(want)
  })

  test('AutoFilter12 records', async () => {
    expect(await columns(filter12(0, { values: ['apple', 'fig', 'plum'] }))).toBe(col(0, '<filters><filter val="apple"/><filter val="fig"/><filter val="plum"/></filters>'))
    expect(await columns(filter12(1, { dates: [[2026, 3]] }))).toBe(col(1, '<filters><dateGroupItem year="2026" month="3" dateTimeGrouping="month"/></filters>'))
    expect(await columns(filter12(1, { cft: 1 }))).toBe(col(1, '<dynamicFilter type="aboveAverage" val="25"/>'))
    // a color filter cannot be said
    expect(await columns(filter12(1, { ft: 1 }))).toBe('<autoFilter ref="A1:B5"/>')
  })

  test('the filter is on, and clearing it shows its rows', async () => {
    const book = await open(await xls([filterRec(0, { text: 'apple' })], [3, 4, 5]))
    expect(await book.values(0)).toEqual({ values: ['apple', 'fig', 'pear', 'plum'], shown: ['apple'] })
    await book.set(0, null)
    expect(hiddenRows(await book.save())).toEqual([])
  })

  test('a list of more than two values has no patterns', async () => {
    expect(await columns(filter12(0, { values: ['a*', 'fig?', '~'] }))).toBe(col(0, '<filters><filter val="a*"/><filter val="fig?"/><filter val="~"/></filters>'))
  })

  test('top 10 records repeated do not read the sheet again each', async () => {
    const time = async (n: number) => {
      const top = filterRec(1, {}, {}, 0x10 | 0x20 | (2 << 7))
      const bytes = await xlsBytes(Array(n).fill(top), [], Array.from({ length: n * 4 }, (_, i) => number(i + 5, 3, i)))
      const from = performance.now()
      await convertCfb(bytes)
      return performance.now() - from
    }
    await time(500)
    const small = await time(1000)
    // eight times as many of both: once per record would be some sixty times as long
    expect((await time(8000)) / small).toBeLessThan(28)
  })

  test('damaged records are passed over', async () => {
    const short = rec(0x009e, u16(0), u16(0), doper({ text: 'apple' }))
    const beyond = filterRec(200, { text: 'apple' })
    const counts = rec(0x087e, u16(0x087e), u16(1), Array(8).fill(0), u16(0), u32(0), u32(0), u32(0), u32(0xffffffff), u32(0), u16(8), u32(0), u32(0xffffffff), Array(16).fill(0))
    expect(await columns(short, beyond, counts, rec(0x087e, u16(0x087e)))).toBe('<autoFilter ref="A1:B5"/>')
  })
})
