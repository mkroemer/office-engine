/** `<sheetFormatPr zeroHeight>`: the rows the file has no element for are hidden (ECMA-376, 18.3.1.81) (#1156) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { openSource } from '../src/core/source'
import { measureOf } from '../src/core/xlsx/anchors'
import { rowSizesOf } from '../src/core/xlsx/workbook'
import { ZipArchive } from '../src/core/zip'
import { book, openBook, type Opened } from './xlsx-builder'

const t = (ref: string, text: string) => `<c r="${ref}" t="inlineStr"><is><t>${text}</t></is></c>`
const HEAD = '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>'
// rows 1, 2 and 4 are listed (2 is empty), 5 is hidden, 3 and everything from 6 on is not listed
const ROWS = `<row r="1">${t('A1', 'one')}<c r="B1"><f>SUBTOTAL(103,A1:A9)</f></c></row><row r="2"/><row r="4">${t('A4', 'four')}</row><row r="5" hidden="1">${t('A5', 'five')}</row>`
const open = async () => openBook(await book({ sheets: [{ name: 'S', head: HEAD, rows: ROWS }] }))
const data = (o: Opened) => (o.engine as any).xlsx.sheetsData.get(0)
/** which of the first nine rows are shown, by their numbers */
const shown = (o: Opened) => [1, 2, 3, 4, 5, 6, 7, 8, 9].filter((r) => !data(o).rowHidden(r - 1)).join(' ')
const op = (o: Opened, what: object) => o.engine.call('xlsx.sheetOp', [0, what as never]) as Promise<any>
const saved = async (o: Opened) => {
  const file = await o.save()
  return { again: await openBook(file.blob), xml: await file.text('xl/worksheets/sheet1.xml') }
}

describe('rows a file does not list, under zeroHeight', () => {
  test('are hidden, those listed without hidden are shown, and the view is told both', async () => {
    const o = await open()
    expect(shown(o)).toBe('1 2 4')
    expect(rowSizesOf(data(o)).sort((a, b) => a[0] - b[0])).toEqual([[0, 20], [1, 20], [3, 20], [4, 0]])
    const header = o.events.find((e) => e.event === 'xlsx:progress' && e.data.defaultRowH !== undefined)!.data
    expect(header.zeroHeight).toBe(true)
    // (SUBTOTAL 103 leaves hidden rows out: 5 is one)
    await o.set(0, 'C1', 'x')
    expect(await o.shown(0, 0, 1)).toBe('2')
  })

  test('are not drawn in the pages', async () => {
    const o = await open()
    await o.set(0, 'A3', 'three')
    const pages = JSON.stringify(await o.engine.call('pages.svg', [] as never))
    expect([pages.includes('one'), pages.includes('four'), pages.includes('three'), pages.includes('five')]).toEqual([true, true, false, false])
  })

  test('stay hidden in the saved file, with what was written into one', async () => {
    const o = await open()
    await o.set(0, 'A3', 'three')
    await o.set(0, 'A8', 'eight')
    await o.set(0, 'A4', 'FOUR')
    const { again, xml } = await saved(o)
    expect([shown(o), shown(again)]).toEqual(['1 2 4', '1 2 4'])
    expect(xml).toMatch(/<row r="3" hidden="1">/)
    expect(xml).toMatch(/<row r="8" hidden="1">/)
    expect(xml).toMatch(/zeroHeight="1"/)
  })

  test('unhidden, a row is shown here and in the file; hidden again and taken back too', async () => {
    const o = await open()
    await op(o, { op: 'hideRows', a: 1, b: 6, hidden: false })
    expect(shown(o)).toBe('1 2 3 4 5 6 7')
    expect(shown((await saved(o)).again)).toBe('1 2 3 4 5 6 7')
    await o.engine.call('xlsx.undo', [])
    expect(shown(o)).toBe('1 2 4')
    expect(shown((await saved(o)).again)).toBe('1 2 4')
    await o.engine.call('xlsx.redo', [])
    await op(o, { op: 'hideRows', a: 0, b: 1, hidden: true })
    expect(shown(o)).toBe('3 4 5 6 7')
    expect(shown((await saved(o)).again)).toBe('3 4 5 6 7')
  })

  test('rows inserted are shown; the rows after an insert or a delete keep what they were', async () => {
    const o = await open()
    await op(o, { op: 'insertRows', at: 1, n: 2 })
    expect(shown(o)).toBe('1 2 3 4 6')
    expect(shown((await saved(o)).again)).toBe('1 2 3 4 6')
    await o.engine.call('xlsx.undo', [])
    expect(shown(o)).toBe('1 2 4')
    await op(o, { op: 'deleteRows', at: 0, n: 2 })
    expect(shown(o)).toBe('2')
    expect(shown((await saved(o)).again)).toBe('2')
    await o.engine.call('xlsx.undo', [])
    expect(shown(o)).toBe('1 2 4')
  })

  test('a height given to a row shows it; a sort and a duplicated sheet keep the rows hidden', async () => {
    const o = await open()
    await op(o, { op: 'rowHeight', r0: 5, r1: 5, px: 40 })
    expect(shown(o)).toBe('1 2 4 6')
    expect(shown((await saved(o)).again)).toBe('1 2 4 6')
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    await o.load(1)
    const copy = (o.engine as any).xlsx.sheetsData.get(1)
    expect([0, 1, 2, 3, 4, 5, 6].filter((r) => !copy.rowHidden(r))).toEqual([0, 1, 3, 5])
  })

  test('the digest tells a row that was unhidden from one that was not', async () => {
    const [a, b] = [await open(), await open()]
    const digest = async (o: Opened) => JSON.stringify(await o.engine.call('collab.digest', [] as never))
    expect(await digest(a)).toBe(await digest(b))
    await op(a, { op: 'hideRows', a: 2, b: 2, hidden: false })
    expect(await digest(a)).not.toBe(await digest(b))
  })
})

test('in a room: rows unhidden and taken back are the same on every copy', async () => {
  const file = await book({ sheets: [{ name: 'S', head: HEAD, rows: ROWS }] })
  const hub = new CollabHub()
  const join = async (name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'zero', user: { name } }) }
  }
  const [a, b] = [await join('Ann'), await join('Bo')]
  const settled = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
    }
  }
  const both = () => Promise.all([a, b].map(async (x) => (await x.client.call('collab.digest')) as string))
  await settled()
  const [was] = await both()
  await a.client.call('xlsx.sheetOp', 0, { op: 'hideRows', a: 2, b: 2, hidden: false })
  await settled()
  const [one, two] = await both()
  expect([one === two, one === was]).toEqual([true, false])
  await a.client.call('xlsx.undo')
  await settled()
  expect(await both()).toEqual([was, was])
  // (every row: said of the sheet, not of each row)
  await a.client.call('xlsx.sheetOp', 0, { op: 'hideRows', a: 0, b: 1_048_575, hidden: false })
  await settled()
  const [all, too] = await both()
  expect([all === too, all === was]).toEqual([true, false])
  for (const x of [a, b]) expect((await x.client.call('xlsx.block', 0, 0, 9) as any).rows.length).toBeGreaterThan(0)
  const xml = async (x: typeof a) => new TextDecoder().decode(await (await ZipArchive.open(await openSource(await x.client.call('save')))).bytes('xl/worksheets/sheet1.xml'))
  expect([(await xml(a)).includes('zeroHeight'), (await xml(b)).includes('zeroHeight')]).toEqual([false, false])
  await a.client.call('xlsx.undo')
  await settled()
  expect(await both()).toEqual([was, was])
  expect([(await xml(a)).includes('zeroHeight'), (await xml(b)).includes('zeroHeight')]).toEqual([true, true])
  for (const x of [a, b]) {
    x.collab.close()
    x.client.destroy()
  }
})

/** a row with a measured height (no `customHeight`) that an edit takes away again stays a row the file lists, and shown */
describe('a measured height taken away under zeroHeight', () => {
  const styles =
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf><alignment wrapText="1"/></xf></cellXfs></styleSheet>'
  const open = async () =>
    openBook(await book({ styles, sheets: [{ name: 'S', head: HEAD, rows: `<row r="1">${t('A1', 'one')}</row><row r="2" ht="45"><c r="A2" s="1" t="inlineStr"><is><t>a text long enough to wrap</t></is></c></row>` }] }))

  test('by typing over the wrapped text', async () => {
    const o = await open()
    await o.set(0, 'A2', 'short')
    expect(shown(o)).toBe('1 2')
    const { again, xml } = await saved(o)
    expect(xml).not.toContain('hidden="1"')
    expect(shown(again)).toBe('1 2')
    await o.engine.call('xlsx.undo', [])
    expect(shown(o)).toBe('1 2')
  })

  test('by widening its column', async () => {
    const o = await open()
    await op(o, { op: 'colWidth', c0: 0, c1: 0, px: 400 })
    expect(shown(o)).toBe('1 2')
    expect(shown((await saved(o)).again)).toBe('1 2')
  })
})

/** all that asks whether a row is hidden asks the sheet, which knows of the rows its file does not list */
describe('rows a file does not list, for what goes over rows', () => {
  test('a filter leaves them hidden where a criterion it keeps hides them', async () => {
    const n = (ref: string, v: number) => `<c r="${ref}"><v>${v}</v></c>`
    const rows = `<row r="1">${t('A1', 'n')}${t('B1', 't')}</row><row r="2">${n('A2', 1)}${t('B2', 'x')}</row><row r="4" hidden="1">${n('A4', 200)}${t('B4', 'x')}</row>`
    const tail = '<autoFilter ref="A1:B4"><filterColumn colId="0"><customFilters><customFilter operator="lessThan" val="10"/></customFilters></filterColumn></autoFilter>'
    const o = await openBook(await book({ sheets: [{ name: 'S', head: HEAD, rows, tail }] }))
    await op(o, { op: 'filterBy', col: 1, shown: ['x', ''] })
    expect(shown(o)).toBe('1 2')
  })

  test('the stripes of a table go by the rows that show', async () => {
    const rows = [1, 2, 3, 5, 6].map((r) => `<row r="${r}">${t(`A${r}`, r === 1 ? 'h' : `v${r}`)}</row>`)
    const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    const fills = async (head: string, extra: string) => {
      const all = [...rows.slice(0, 3), extra, ...rows.slice(3)].join('')
      const o = await openBook(
        await book({
          sheets: [{ name: 'S', head, rows: all, tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
          types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
          parts: {
            'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
            'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="T" displayName="T" ref="A1:A6"><tableColumns count="1"><tableColumn id="1" name="h"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>`,
          },
        }),
      )
      const block = (await o.engine.call('xlsx.block', [0, 0, 6] as never)) as any
      return block.rows.filter((r: any) => r.r !== 3).map((r: any) => `${r.r}:${r.cf?.[0]?.[2].css.background ?? '-'}`)
    }
    expect(await fills(HEAD, '')).toEqual(await fills('<sheetFormatPr defaultRowHeight="15"/>', '<row r="4" hidden="1"/>'))
  })

  test('a drawing over them is as high as the rows that show', async () => {
    const o = await open()
    const measure = measureOf(data(o))
    // rows 1, 2 and 4 show
    expect([0, 1, 2, 3, 4, 9].map((r) => measure.row.size(r) / 9525)).toEqual([20, 20, 0, 20, 0, 0])
    expect(measure.row.find(60 * 9525)[0]).toBeLessThan(10)
  })
})

/** *Unhide rows* over the whole sheet is said of the sheet, not of each of its million rows */
describe('unhiding everything under zeroHeight', () => {
  const ALL = 1_048_576
  const sheetXml = async (o: Opened) => (await (await o.save()).text('xl/worksheets/sheet1.xml'))

  test('shows every row, keeps little, and Undo hides them again', async () => {
    const o = await open()
    await op(o, { op: 'hideRows', a: 0, b: ALL - 1, hidden: false })
    expect(shown(o)).toBe('1 2 3 4 5 6 7 8 9')
    expect(data(o).rowAttrs.size).toBeLessThan(5)
    const xml = await sheetXml(o)
    expect(xml).not.toContain('zeroHeight')
    expect(xml.length).toBeLessThan(3000)
    expect(shown((await saved(o)).again)).toBe('1 2 3 4 5 6 7 8 9')
    await o.engine.call('xlsx.undo', [])
    expect(shown(o)).toBe('1 2 4')
    expect(await sheetXml(o)).toContain('zeroHeight="1"')
    expect(shown((await saved(o)).again)).toBe('1 2 4')
    await o.engine.call('xlsx.redo', [])
    expect(shown(o)).toBe('1 2 3 4 5 6 7 8 9')
  })

  test('from a row on: the rows above it that did not show are marked hidden', async () => {
    const o = await open()
    await op(o, { op: 'hideRows', a: 5, b: ALL - 1, hidden: false })
    expect(shown(o)).toBe('1 2 4 6 7 8 9')
    expect(data(o).rowAttrs.size).toBeLessThan(8)
    expect(shown((await saved(o)).again)).toBe('1 2 4 6 7 8 9')
    await o.engine.call('xlsx.undo', [])
    expect(shown(o)).toBe('1 2 4')
    expect(shown((await saved(o)).again)).toBe('1 2 4')
  })
})
