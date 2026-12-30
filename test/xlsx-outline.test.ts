/** Grouped rows and columns (#197): the groups, what folding shows, and what it writes */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { foldGroup, foldLevel, groupsOf, type OutlineLine } from '../src/core/xlsx/outline'
import { book, openBook, unzip } from './xlsx-builder'

const line = (i: number, level: number, collapsed = false): OutlineLine => ({ i, level, collapsed, hidden: false, px: 20 })

/** rows 2–5 one group, rows 3–4 a group in it, stood for by the rows below */
const grouped = (head = '', tail = '') =>
  book({
    sheets: [
      {
        name: 'S',
        head: head + '<cols><col min="2" max="3" width="10" outlineLevel="1" customWidth="1"/></cols>',
        rows:
          '<row r="1"><c r="A1"><v>1</v></c></row>' +
          '<row r="2" outlineLevel="1"><c r="A2"><v>2</v></c></row>' +
          '<row r="3" outlineLevel="2"><c r="A3"><v>3</v></c></row>' +
          '<row r="4" outlineLevel="2" ht="30" customHeight="1"><c r="A4"><v>4</v></c></row>' +
          '<row r="5" outlineLevel="1"><c r="A5"><v>5</v></c></row>' +
          '<row r="6"><c r="A6"><v>6</v></c></row>',
        tail,
      },
    ],
  })

describe('groups', () => {
  const lines = [line(1, 1), line(2, 2), line(3, 2), line(4, 1)]

  test('the runs of each level, stood for by the row after or before them', () => {
    expect(groupsOf(lines, true)).toEqual([
      { level: 2, a: 2, b: 3, at: 4 },
      { level: 1, a: 1, b: 4, at: 5 },
    ])
    expect(groupsOf(lines, false).map((g) => g.at)).toEqual([1, 0])
    // rows apart are groups apart, however deep
    expect(groupsOf([line(0, 2), line(5, 1)], true)).toEqual([
      { level: 2, a: 0, b: 0, at: 1 },
      { level: 1, a: 0, b: 0, at: 1 },
      { level: 1, a: 5, b: 5, at: 6 },
    ])
  })

  test('a group opened leaves the collapsed ones in it shut; a level shows down to it', () => {
    const groups = groupsOf(lines, true)
    const shut = lines.map((l) => (l.i === 4 ? { ...l, collapsed: true } : l))
    expect(foldGroup(shut, groups, groups[1], true)).toEqual({ hide: [], show: [[1, 1], [4, 4]], marks: [[5, false]] })
    expect(foldGroup(lines, groups, groups[1], false)).toEqual({ hide: [[1, 4]], show: [], marks: [[5, true]] })
    expect(foldLevel(lines, groups, 2)).toEqual({ hide: [[2, 3]], show: [[1, 1], [4, 4]], marks: [[4, true], [5, false]] })
  })
})

describe('in the workbook', () => {
  const op = (o: object) => ({ op: 'outline', axis: 'rows', hide: [], show: [], marks: [], ...o })

  test('read with what a row is when shown; folded, saved and undone in one step', async () => {
    const wb = await openBook(await grouped('<sheetPr><outlinePr summaryRight="0"/></sheetPr>'))
    const o: any = await wb.engine.call('xlsx.outline', [0])
    expect(o).toMatchObject({ below: true, right: false })
    expect(o.rows.map((l: any) => [l.i, l.level, l.px])).toEqual([[1, 1, 20], [2, 2, 20], [3, 2, 40], [4, 1, 20]])
    expect(o.cols.map((l: any) => [l.i, l.level])).toEqual([[1, 1], [2, 1]])
    await wb.engine.call('xlsx.sheetOp', [0, op({ hide: [[1, 4]], marks: [[5, true]] })])
    await wb.engine.call('xlsx.sheetOp', [0, { ...op({ hide: [[1, 2]], marks: [[3, true]] }), axis: 'cols' }])
    let xml = await (await wb.save()).text('xl/worksheets/sheet1.xml')
    expect(xml.match(/<row [^>]*>/g)!.map((r) => [/ r="(\d+)"/.exec(r)![1], / hidden="1"/.test(r), / collapsed="1"/.test(r)])).toEqual([
      ['1', false, false], ['2', true, false], ['3', true, false], ['4', true, false], ['5', true, false], ['6', false, true],
    ])
    expect(xml).toMatch(/<col min="4" max="4"[^>]* collapsed="1"/)
    await wb.engine.call('xlsx.undo', [])
    await wb.engine.call('xlsx.undo', [])
    xml = await (await wb.save()).text('xl/worksheets/sheet1.xml')
    expect(xml).not.toMatch(/hidden="1"|collapsed="1"/)
    await expect(wb.engine.call('xlsx.sheetOp', [0, op({ hide: [[0, 2e9]] })])).rejects.toThrow('Not rows or columns to fold')
  })

  test('a row the filter hides stays hidden when its group opens', async () => {
    const wb = await openBook(await grouped('', '<autoFilter ref="A1:A6"/>'))
    await wb.engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 0, shown: ['2', '4', '5', '6'] }])
    await wb.engine.call('xlsx.sheetOp', [0, op({ hide: [[1, 4]] })])
    const res: any = await wb.engine.call('xlsx.sheetOp', [0, op({ show: [[1, 4]] })])
    expect(res.layout.rowSizes.filter((x: [number, number]) => x[1] === 0).map((x: [number, number]) => x[0])).toEqual([2])
    const o: any = await wb.engine.call('xlsx.outline', [0])
    expect(o.rows.filter((l: any) => l.filtered).map((l: any) => l.i)).toEqual([2])
  })

  test('a row the filter of a table hides stays hidden, one it keeps opens again', async () => {
    const value = (r: number, v: string) => `<row r="${r}"${r > 1 && r < 5 ? ' outlineLevel="1" hidden="1"' : ''}><c r="A${r}" t="inlineStr"><is><t>${v}</t></is></c></row>`
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const src = (criterion: string) =>
      book({
        sheets: [{ name: 'S', rows: value(1, 'head') + value(2, 'keep') + value(3, 'out') + value(4, 'keep') + value(5, 'sum'), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
        parts: {
          'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/table" Target="../tables/table1.xml"/></Relationships>`,
          'xl/tables/table1.xml': `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:A5"><autoFilter ref="A1:A5"><filterColumn colId="0">${criterion}</filterColumn></autoFilter><tableColumns count="1"><tableColumn id="1" name="head"/></tableColumns></table>`,
        },
      })
    // by values, by a condition, and by a color (which no cell can be asked: every row stays)
    for (const [criterion, stay] of [
      ['<filters><filter val="keep"/><filter val="sum"/></filters>', [2]],
      ['<customFilters><customFilter operator="notEqual" val="out"/></customFilters>', [2]],
      // (its group is shut as the file is opened, and nothing says what hid its rows: they come back)
      ['<colorFilter dxfId="0"/>', []],
    ] as const) {
      const wb = await openBook(await src(criterion))
      const o: any = await wb.engine.call('xlsx.outline', [0])
      expect(o.rows.filter((l: any) => l.filtered).map((l: any) => l.i)).toEqual([...stay])
      const res: any = await wb.engine.call('xlsx.sheetOp', [0, op({ show: [[1, 3]] })])
      expect(res.layout.rowSizes.filter((x: [number, number]) => x[1] === 0).map((x: [number, number]) => x[0])).toEqual([...stay])
    }
  })

  test('a filter with no criterion keeps no row from opening', async () => {
    const wb = await openBook(await grouped('', '<autoFilter ref="A1:A6"/>'))
    await wb.engine.call('xlsx.sheetOp', [0, op({ hide: [[1, 4]] })])
    const res: any = await wb.engine.call('xlsx.sheetOp', [0, op({ show: [[1, 4]] })])
    expect(res.layout.rowSizes.filter((x: [number, number]) => x[1] === 0)).toEqual([])
  })

  test('in a room every copy folds alike', async () => {
    const hub = new CollabHub()
    const src = await grouped()
    const copies = await Promise.all(
      [0, 1].map(async (i) => {
        const client = await DocumentClient.open(src, { worker: false })
        return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 5 * (i + 1)), room: 'x', user: { name: `u${i}` } }) }
      }),
    )
    const settle = async () => {
      const cs: Collab[] = copies.map((c) => c.collab)
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 10))
        await Promise.all(cs.map((c) => c.session.idle()))
        if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    await settle()
    await copies[0].client.call('xlsx.sheetOp', 0, op({ hide: [[1, 4]], marks: [[5, true]] }) as any)
    await settle()
    for (const { client } of copies) {
      await client.call('xlsx.load', 0)
      await new Promise((r) => setTimeout(r, 50))
      const o = await client.call('xlsx.outline', 0)
      expect(o!.rows.filter((l) => l.hidden).map((l) => l.i)).toEqual([1, 2, 3, 4])
      expect(o!.rows.find((l) => l.i === 5)?.collapsed).toBe(true)
    }
  })
})

describe('a fold remembers what it found hidden', () => {
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const op = (o: object) => ({ op: 'outline' as const, axis: 'rows' as const, hide: [] as [number, number][], show: [] as [number, number][], marks: [] as [number, boolean][], ...o })
  const COLOR = '<colorFilter dxfId="0"/>'
  const VALUES = '<filters><filter val="keep"/><filter val="end"/></filters>'
  const VALUES_WIDE = '<filters><filter val="keep"/><filter val="end"/><filter val="out"/></filters>'
  type On = 'sheet' | 'table'

  /** a head, then `values` from row 2; `levels` by row index; `hidden`: rows the file has hidden; a filter over all of it */
  const list = (on: On, criterion: string, values: string[], levels: Record<number, number>, hidden: number[] = []) => {
    const ref = `A1:A${values.length + 1}`
    const filter = `<autoFilter ref="${ref}"><filterColumn colId="0">${criterion}</filterColumn></autoFilter>`
    const rows = ['head', ...values].map((v, i) => `<row r="${i + 1}"${levels[i] ? ` outlineLevel="${levels[i]}"` : ''}${hidden.includes(i) ? ' hidden="1"' : ''}><c r="A${i + 1}" t="inlineStr"><is><t>${v}</t></is></c></row>`).join('')
    return book({
      sheets: [{ name: 'S', rows, tail: on === 'sheet' ? filter : '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
      ...(on === 'sheet'
        ? {}
        : {
            parts: {
              'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/table" Target="../tables/table1.xml"/></Relationships>`,
              'xl/tables/table1.xml': `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="${ref}">${filter}<tableColumns count="1"><tableColumn id="1" name="head"/></tableColumns></table>`,
            },
          }),
    })
  }
  type Book = Awaited<ReturnType<typeof openBook>>
  /** the indexes of the rows the saved file has hidden */
  const hiddenIn = (xml: string) => [...xml.matchAll(/<row r="(\d+)"[^>]*? hidden="1"/g)].map((m) => Number(m[1]) - 1)
  const hidden = async (wb: Book) => hiddenIn(await (await wb.save()).text('xl/worksheets/sheet1.xml'))
  const fold = (wb: Book, a: number, b: number) => wb.engine.call('xlsx.sheetOp', [0, op({ hide: [[a, b]], marks: [[b + 1, true]] })])
  const open = (wb: Book, show: [number, number][], at: number) => wb.engine.call('xlsx.sheetOp', [0, op({ show, marks: [[at, false]] })])
  const four = { 1: 1, 2: 1, 3: 1, 4: 1 }

  for (const on of ['sheet', 'table'] as const) {
    test(`under a color filter that hides nothing a folded group opens again (${on})`, async () => {
      const wb = await openBook(await list(on, COLOR, ['a', 'b', 'c', 'd', 'end'], four))
      await fold(wb, 1, 4)
      expect(await hidden(wb)).toEqual([1, 2, 3, 4])
      await open(wb, [[1, 4]], 5)
      expect(await hidden(wb)).toEqual([])
    })

    test(`a row shown when its group folded comes back, whatever its cell holds by now (${on})`, async () => {
      const wb = await openBook(await list(on, VALUES, ['keep', 'out', 'keep', 'keep', 'end'], four, [2]))
      await wb.set(0, 'A2', 'changed')
      await fold(wb, 1, 4)
      await open(wb, [[1, 4]], 5)
      expect(await hidden(wb)).toEqual([2])
    })

    test(`saved while folded and opened again: the criteria are asked, and a color gives the rows back (${on})`, async () => {
      for (const [criterion, stay] of [[VALUES, [2]], [COLOR, []]] as const) {
        const wb = await openBook(await list(on, criterion, ['keep', 'out', 'keep', 'keep', 'end'], four, [2]))
        await fold(wb, 1, 4)
        const again = await openBook((await wb.engine.call('save', [])) as Blob)
        await open(again, [[1, 4]], 5)
        expect(await hidden(again)).toEqual([...stay])
      }
    })

    test(`two nested groups with a filtered row in each, folded and opened one by one (${on})`, async () => {
      // rows 2..7 of level 1, rows 4..5 of level 2 within; a row of each is filtered out
      const wb = await openBook(await list(on, COLOR, ['a', 'b', 'c', 'd', 'e', 'f', 'end'], { 1: 1, 2: 1, 3: 2, 4: 2, 5: 1, 6: 1 }, [2, 4]))
      await fold(wb, 3, 4)
      await fold(wb, 1, 6)
      expect(await hidden(wb)).toEqual([1, 2, 3, 4, 5, 6])
      // the outer one opens, the inner one stays shut
      await open(wb, [[1, 2], [5, 6]], 7)
      expect(await hidden(wb)).toEqual([2, 3, 4])
      await open(wb, [[3, 4]], 5)
      expect(await hidden(wb)).toEqual([2, 4])
    })

    test(`fold and unfold are undone and made again with what was remembered (${on})`, async () => {
      const wb = await openBook(await list(on, COLOR, ['a', 'b', 'c', 'd', 'end'], four, [2]))
      await fold(wb, 1, 4)
      await open(wb, [[1, 4]], 5)
      expect(await hidden(wb)).toEqual([2])
      await wb.engine.call('xlsx.undo', [])
      expect(await hidden(wb)).toEqual([1, 2, 3, 4])
      await open(wb, [[1, 4]], 5)
      expect(await hidden(wb)).toEqual([2])
      await wb.engine.call('xlsx.undo', [])
      await wb.engine.call('xlsx.undo', [])
      expect(await hidden(wb)).toEqual([2])
      await wb.engine.call('xlsx.redo', [])
      await wb.engine.call('xlsx.redo', [])
      expect(await hidden(wb)).toEqual([2])
    })
  }

  test('the filter taken off after a fold leaves nothing to stay hidden, and a filter set after it decides its rows', async () => {
    const wb = await openBook(await list('sheet', VALUES, ['keep', 'out', 'keep', 'keep', 'end'], four, [2]))
    await fold(wb, 1, 4)
    await wb.engine.call('xlsx.sheetOp', [0, { op: 'filter', range: null }])
    expect(await hidden(wb)).toEqual([])
    await open(wb, [[1, 4]], 5)
    expect(await hidden(wb)).toEqual([])

    const other = await openBook(await list('sheet', VALUES_WIDE, ['keep', 'out', 'keep', 'keep', 'end'], four))
    await fold(other, 1, 4)
    await other.engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 0, shown: ['keep', 'end'] }])
    await fold(other, 1, 4)
    await open(other, [[1, 4]], 5)
    expect(await hidden(other)).toEqual([2])
  })

  test('rows put in above a folded group move what it remembers with them', async () => {
    const wb = await openBook(await list('sheet', COLOR, ['a', 'b', 'c', 'd', 'end'], four, [2]))
    await fold(wb, 1, 4)
    await wb.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 1, n: 2 }])
    await open(wb, [[3, 6]], 7)
    expect(await hidden(wb)).toEqual([4])
  })

  test('in a room of two, folding and opening leave the same rows on both', async () => {
    const hub = new CollabHub()
    const src = await list('sheet', VALUES, ['keep', 'out', 'keep', 'keep', 'end'], four, [2])
    const copies = await Promise.all(
      [0, 1].map(async (i) => {
        const client = await DocumentClient.open(src, { worker: false })
        return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 5 * (i + 1)), room: 'y', user: { name: `u${i}` } }) }
      }),
    )
    const settle = async () => {
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 10))
        await Promise.all(copies.map((c) => c.collab.session.idle()))
        if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    const both = () => Promise.all(copies.map(async (c) => hiddenIn(await (await unzip((await c.client.call('save')) as Blob)).text('xl/worksheets/sheet1.xml'))))
    await settle()
    await copies[0].client.call('xlsx.sheetOp', 0, op({ hide: [[1, 4]], marks: [[5, true]] }))
    await settle()
    await copies[1].client.call('xlsx.sheetOp', 0, op({ show: [[1, 4]], marks: [[5, false]] }))
    await settle()
    expect(await both()).toEqual([[2], [2]])
    // folded by one as the other opens: alike on both
    await Promise.all([copies[0].client.call('xlsx.sheetOp', 0, op({ hide: [[1, 4]], marks: [[5, true]] })), copies[1].client.call('xlsx.sheetOp', 0, { op: 'hideRows', a: 3, b: 3, hidden: true })])
    await settle()
    const [a, b] = await both()
    expect(a).toEqual(b)
    await copies[1].client.call('xlsx.sheetOp', 0, op({ show: [[1, 4]], marks: [[5, false]] }))
    await settle()
    const [c, d] = await both()
    expect(c).toEqual(d)
    await copies[1].client.call('xlsx.undo')
    await settle()
    const [e, f] = await both()
    expect(e).toEqual(f)
    for (const x of copies) x.collab.close()
  })
})

describe('a large outline', () => {
  /** the time to open an outer group over shut groups of nine rows, of `n` rows */
  const time = (n: number) => {
    const lines = Array.from({ length: n }, (_, i) => ({ ...line(i, i % 10 === 9 ? 1 : 2), collapsed: i % 10 === 9 }))
    const groups = groupsOf(lines, true)
    const outer = groups.find((g) => g.level === 1)!
    let best = Infinity
    for (let k = 0; k < 3; k++) {
      const t = performance.now()
      foldGroup(lines, groups, outer, true)
      best = Math.min(best, performance.now() - t)
    }
    return best
  }

  test('a group opens in one walk over its rows: four times the rows take about four times the time', () => {
    time(20_000)
    expect(time(100_000)).toBeLessThan(Math.max(time(25_000), 1) * 10)
  })
})
