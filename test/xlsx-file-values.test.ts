import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import type { Snapshot } from '../src/collab/protocol'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { cat, formula, number, ptg, rec, u16, u32, u8, xlsFile } from './xls-builder'
import { at, book, openBook, rows, unzip, type Opened } from './xlsx-builder'

const shown = (o: Opened, refs: string[], sheet = 0) => Promise.all(refs.map((x) => o.shown(sheet, at(x).r, at(x).c)))
const SHEET = 'xl/worksheets/sheet1.xml'
const op = (o: Opened, x: object) => o.engine.call('xlsx.sheetOp', [0, x])
const undo = (o: Opened) => o.engine.call('xlsx.undo', [])
const redo = (o: Opened) => o.engine.call('xlsx.redo', [])
/** copies `from` (A1:B2) and pastes it at `to` */
async function copyPaste(o: Opened, from: string, to: string) {
  const [a, b] = from.split(':').map(at)
  const clip: any = await o.engine.call('xlsx.copy', [0, { r0: a.r, c0: a.c, r1: (b ?? a).r, c1: (b ?? a).c }])
  const p = at(to)
  await op(o, { op: 'paste', range: { r0: p.r, c0: p.c, r1: p.r + clip.cells.length - 1, c1: p.c + clip.cells[0].length - 1 }, cells: clip.cells, from: { sheet: clip.sheet, r0: a.r, c0: a.c } })
}

const link = (data: string, sheets = ['Sheet1', 'My Data']) => ({
  rels: '<Relationship Id="rIdX" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>',
  parts: {
    'xl/externalLinks/externalLink1.xml':
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">' +
      `<sheetNames>${sheets.map((n) => `<sheetName val="${n}"/>`).join('')}</sheetNames><sheetDataSet>${data}</sheetDataSet></externalBook></externalLink>`,
  },
})
const DATA =
  '<sheetData sheetId="0"><row r="1"><cell r="A1"><v>42</v></cell></row><row r="2"><cell r="A2"><v>10</v></cell></row><row r="3"><cell r="A3"><v>8</v></cell></row></sheetData>' +
  '<sheetData sheetId="1"><row r="2"><cell r="B2"><v>4</v></cell><cell r="C2" t="str"><v>x</v></cell></row></sheetData>'

/** a book whose workbook part lists external links, as `book` writes none */
async function linked(sheetRows: string, data = DATA, calcPr?: string) {
  const l = link(data)
  const blob = await book({ sheets: [{ name: 'S', rows: sheetRows }], ...(calcPr ? { calcPr } : {}), rels: l.rels, parts: l.parts })
  const { ZipArchive } = await import('../src/core/zip')
  const { BlobSource } = await import('../src/core/source')
  const { writeZip } = await import('../src/core/zipwrite')
  const zip = await ZipArchive.open(new BlobSource(blob))
  const parts = new Map<string, string>()
  for (const e of zip.list()) parts.set(e.name, await zip.text(e.name))
  parts.set('xl/workbook.xml', parts.get('xl/workbook.xml')!.replace('</sheets>', '</sheets><externalReferences><externalReference r:id="rIdX"/></externalReferences>'))
  return writeZip(parts, blob.type)
}
const EXT = rows([
  [{ f: '[1]Sheet1!A1', v: 42 }, { f: 'SUM([1]Sheet1!A1:A3)', v: 60 }, 5],
  [{ f: "'[1]My Data'!B2*2", v: 8 }],
])

describe('#645 references to another workbook', () => {
  test('inserting a row keeps and computes them from the values the file keeps of the other workbook', async () => {
    const o = await openBook(await linked(EXT))
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    expect(await shown(o, ['A2', 'B2', 'A3'])).toEqual(['42', '60', '8'])
    const z = await o.save()
    expect(await z.text(SHEET)).not.toContain('#REF!')
    expect(await z.text(SHEET)).toContain("<f>'[1]My Data'!B2*2</f><v>8</v>")
  })

  test('saved after an edit and opened again (computed on load), and one typed', async () => {
    const o = await openBook(await linked(EXT))
    await o.set(0, 'C1', '6')
    await o.set(0, 'D1', '=[1]Sheet1!A1*C1')
    await o.set(0, 'D2', "=VLOOKUP(10,[1]Sheet1!A1:A3,1,FALSE)+'[1]My Data'!B2")
    expect(await shown(o, ['D1', 'D2'])).toEqual(['252', '14'])
    const re = await openBook((await o.save()).blob)
    expect(await shown(re, ['A1', 'B1', 'A2', 'D1'])).toEqual(['42', '60', '8', '252'])
  })

  test('a cell the file keeps no value of: the value of the file stays; typed, it is an error a formula catches', async () => {
    const o = await openBook(await linked(rows([[{ f: '[1]Sheet1!Z9+C1', v: 7 }, { f: '[2]Sheet1!A1', v: 3 }, 1]])))
    await o.set(0, 'C1', '2')
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    expect(await shown(o, ['A2', 'B2'])).toEqual(['7', '3'])
    await o.set(0, 'D1', '=[1]Sheet1!Z9')
    await o.set(0, 'E1', '=IFERROR([1]Sheet1!Z9,"none")')
    await o.set(0, 'F1', '=[1]Nope!A1')
    expect(await shown(o, ['D1', 'E1', 'F1'])).toEqual(['#REF!', 'none', '#REF!'])
  })
})

const DUMMY = (arg: string, v: number) => ({ f: `IFERROR(__xludf.DUMMYFUNCTION("${arg}"),${v})`, v })
const sheets = () =>
  book({
    sheets: [{ name: 'S', rows: rows([[DUMMY('IMPORTRANGE(""x"",""A1"")', 1200)], [DUMMY('""COMPUTED_VALUE""', 300)], [{ f: 'SUM(A1:A2)', v: 1500 }]]) }],
  })

describe('#613 a function or name the engine does not have', () => {
  test('the placeholder of Google Sheets is #NAME? that IFERROR catches: pasted and entered again', async () => {
    const o = await openBook(await sheets())
    await copyPaste(o, 'A1:A3', 'A5')
    expect(await shown(o, ['A5', 'A6', 'A7'])).toEqual(['1200', '300', '1500'])
    const f = (await o.formula(0, 0, 0))!
    expect(f).toContain('__xludf.DUMMYFUNCTION')
    await o.set(0, 'A1', f)
    expect(await shown(o, ['A1', 'A3'])).toEqual(['1200', '1500'])
    expect(await o.formula(0, 0, 0)).toBe(f)
    const xml = await (await o.save()).text(SHEET)
    expect(xml).toContain('__xludf.DUMMYFUNCTION')
    expect(xml).not.toContain('__XLUDF')
    expect(xml).not.toContain('#NAME?')
  })

  test('typed: IFERROR and ISERROR see the #NAME? of a `_xludf.` function and of a name there is not, and follow the cells', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    await o.set(0, 'B1', '=IFERROR(_xludf.NOSUCH(1),"fallback")')
    await o.set(0, 'B2', '=IFERROR(NoName,"fallback")')
    await o.set(0, 'B3', '=ISERROR(NoName)')
    await o.set(0, 'B4', '=IFERROR(NoName,A1)')
    await o.set(0, 'B5', '=NoName+A1')
    expect(await shown(o, ['B1', 'B2', 'B3', 'B4', 'B5'])).toEqual(['fallback', 'fallback', 'TRUE', '1', '#NAME?'])
    await o.set(0, 'A1', '9')
    expect(await shown(o, ['B4'])).toEqual(['9'])
    await undo(o)
    expect(await shown(o, ['B4'])).toEqual(['1'])
    await redo(o)
    expect(await shown(o, ['B4'])).toEqual(['9'])
    // any other function may be a macro's or an add-in's: the whole formula is #NAME?
    await o.set(0, 'B6', '=IFERROR(NOSUCH(1),"fallback")')
    expect(await shown(o, ['B6'])).toEqual(['#NAME?'])
  })

  const kept = (sheetRows: string, extra: Partial<Parameters<typeof book>[0]> = {}) => book({ sheets: [{ name: 'S', rows: sheetRows }], ...extra })
  const VBA = {
    rels: '<Relationship Id="rIdV" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>',
    parts: { 'xl/vbaProject.bin': 'x' },
  }

  test('a function not known here may be answered elsewhere: the value of the file stays; typed, the formula is #NAME?', async () => {
    const list = [
      'BDP(A1)', 'CONTOSO.ADD(A1,1)', '_xll.BDP(A1)', '_xldudf_CONTOSO_ADD(A1)', '_xlfn.NOTYETKNOWN(A1)', 'MYMACRO(A1)', 'USDOLLAR(A1)', 'DATESTRING(A1)', 'Macro1(A1)', 'RTD("a",,A1)', 'NOSUCH(A1)',
    ].map((x) => `IF(ISERROR(${x}),0,${x})`)
    const extra = { names: '<definedName name="Macro1" function="1" xlm="1">#NAME?</definedName>' }
    const src = () => kept(rows([[1, ...list.map((f) => ({ f, v: 500 }))]]), extra)
    const cols = list.map((_, i) => `${'BCDEFGHIJKL'[i]}1`)
    const want = list.map(() => '500')
    const o = await openBook(await src())
    await o.set(0, 'A1', '2')
    expect(await shown(o, cols)).toEqual(want)
    const re = await openBook((await o.save()).blob)
    await re.set(0, 'A1', '3')
    expect(await shown(re, cols)).toEqual(want)
    for (const [i, f] of list.entries()) await re.set(0, `A${i + 3}`, `=${f}`)
    expect(await shown(re, list.map((_, i) => `A${i + 3}`))).toEqual(list.map(() => '#NAME?'))
    const full = await openBook(await kept(rows([[1, ...list.map((f) => ({ f, v: 500 }))]]), { ...extra, calcPr: '<calcPr fullCalcOnLoad="1"/>' }))
    expect(await shown(full, cols)).toEqual(want)
  })

  test('a function converted from .xls keeps its value, and so does a name in such a file, saved as .xlsx too', async () => {
    const macro = rec(0x0018, u16(0x0e), u8(0), u8(5), u16(0), u16(0), u16(0), u32(0), [0, ...[...'MyUdf'].map((c) => c.charCodeAt(0))])
    const call = cat(ptg.name(1), ptg.ref(0, 0), ptg.funcVar(255, 2))
    // IF(ISERROR(MyUdf(A1)),0,MyUdf(A1)), its value 500
    const f = cat(call, ptg.func(3), ptg.int(0), call, ptg.funcVar(1, 3))
    const file = xlsFile({ sheets: [{ name: 'S', records: [number(0, 0, 1), formula(0, 1, f, 500)] }], extra: [macro] })
    const o = await openBook(new Blob([file]))
    expect(await o.formula(0, 0, 1)).toBe('=IF(ISERROR(MyUdf(A1)),0,MyUdf(A1))')
    await o.set(0, 'A1', '2')
    expect(await shown(o, ['B1'])).toEqual(['500'])
    const saved = (await o.save()).blob
    const re = await openBook(saved)
    await re.set(0, 'A1', '3')
    expect(await shown(re, ['B1'])).toEqual(['500'])
    // a name it does not find may have been lost on the way
    for (const c of [o, re]) {
      await c.set(0, 'C1', '=IFERROR(LostName,A1)')
      expect(await shown(c, ['C1'])).toEqual(['#NAME?'])
    }
  })

  test('a name the workbook does not have, or has for another sheet: caught, in a file, typed, saved and opened again', async () => {
    const src = (extra: Partial<Parameters<typeof book>[0]> = {}) =>
      book({
        sheets: [
          { name: 'S', rows: rows([[1, { f: 'IFERROR(NoName,A1)', v: 55 }, { f: 'IFERROR(Theirs,A1)', v: 55 }, { f: 'NoName+1', v: 9 }]]) },
          { name: 'T', rows: rows([[7]]) },
        ],
        names: '<definedName name="Theirs" localSheetId="1">T!$A$1</definedName>',
        ...extra,
      })
    const o = await openBook(await src())
    await o.set(0, 'A1', '2')
    await o.set(0, 'E1', '=IFERROR(Theirs,A1)')
    expect(await shown(o, ['B1', 'C1', 'D1', 'E1'])).toEqual(['2', '2', '9', '2'])
    const re = await openBook((await o.save()).blob)
    await re.set(0, 'A1', '3')
    expect(await shown(re, ['B1', 'C1', 'D1', 'E1'])).toEqual(['3', '3', '9', '3'])
    // with macros, any of them may be one
    const vba = await openBook(await src(VBA))
    await vba.set(0, 'A1', '2')
    await vba.set(0, 'E1', '=IFERROR(NoName,A1)')
    expect(await shown(vba, ['B1', 'C1', 'E1'])).toEqual(['55', '55', '#NAME?'])
  })

  const typed = async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[null]]) }, { name: 'T', rows: rows([[1], [2]]) }] }))
    await o.set(0, 'B1', '=IFERROR(NoName,T!A1)')
    await o.set(0, 'B2', '=IFERROR(_xludf.NOSUCH(1),SUM(T!A:A))')
    return o
  }

  test('saved and opened again, a typed one follows the cells as before', async () => {
    const o = await typed()
    const re = await openBook((await o.save()).blob)
    await re.set(1, 'A1', '9')
    expect(await shown(re, ['B1', 'B2'])).toEqual(['9', '11'])
  })

  test('and after the sheet it reads is renamed (also undone), rows and columns go into it, or its own is copied', async () => {
    const o = await typed()
    const book_ = (x: object) => o.engine.call('xlsx.bookOp', [x])
    await book_({ op: 'rename', index: 1, name: 'U' })
    await o.set(1, 'A1', '5')
    expect(await shown(o, ['B1', 'B2'])).toEqual(['5', '7'])
    await undo(o)
    await undo(o)
    await o.set(1, 'A1', '6')
    expect(await shown(o, ['B1', 'B2'])).toEqual(['6', '8'])
    await o.engine.call('xlsx.sheetOp', [1, { op: 'insertRows', at: 0, n: 1 }])
    await o.engine.call('xlsx.sheetOp', [1, { op: 'insertCols', at: 0, n: 1 }])
    await o.set(1, 'B2', '7')
    expect(await shown(o, ['B1', 'B2'])).toEqual(['7', '9'])
    await book_({ op: 'duplicate', index: 0 })
    await o.set(2, 'B2', '8')
    expect(await shown(o, ['B1', 'B2'], 0)).toEqual(['8', '10'])
    expect(await shown(o, ['B1', 'B2'], 1)).toEqual(['8', '10'])
  })

  test('typed, typed again over itself, and undone', async () => {
    const o = await typed()
    await o.set(0, 'B1', '=IFERROR(NoName,T!A2)')
    await o.set(0, 'B1', '=IFERROR(NoName,T!A2)')
    await o.set(1, 'A2', '30')
    expect(await shown(o, ['B1'])).toEqual(['30'])
    await undo(o)
    await undo(o)
    await undo(o)
    await o.set(1, 'A1', '4')
    expect(await shown(o, ['B1'])).toEqual(['4'])
  })

  test('in a room, a copy that joined from a snapshot computes what the others do', async () => {
    const file = await book({ sheets: [{ name: 'S', rows: rows([[1], [null, { f: 'IFERROR(NoName,A1)', v: 55 }]]) }] })
    const hub = new CollabHub()
    const copies: { client: DocumentClient; collab: Collab }[] = []
    const join = async (name: string, src: Blob, base = 0) => {
      const client = await DocumentClient.open(src, { worker: false })
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name }, base })
      for (let i = 0; i < 300 && collab.status !== 'live'; i++) await new Promise((r) => setTimeout(r, 5))
      copies.push({ client, collab })
      return client
    }
    const settle = async () => {
      for (let i = 0; i < 400; i++) {
        await new Promise((r) => setTimeout(r, 5))
        await Promise.all(copies.map((c) => c.collab.session.idle()))
        if (copies.every((c) => c.collab.pending === 0) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    const a = await join('a', file)
    await join('b', file)
    await a.call('xlsx.set', 0, [{ r: 0, c: 1, input: '=IFERROR(NoName,A1)' }])
    await settle()
    const server = await DocumentClient.open(file, { worker: false })
    const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('r')!.log })))
    const saved = await server.call('save')
    server.destroy()
    expect(hub.snapshot('r', snap)).toBe(true)
    await join('late', saved, snap.seq)
    await a.call('xlsx.set', 0, [{ r: 0, c: 0, input: '9' }])
    await settle()
    const values = await Promise.all(
      copies.map(async (c) => {
        const xml = await (await unzip(await c.client.call('save'))).text(SHEET)
        return ['B1', 'B2'].map((r) => new RegExp(`<c r="${r}"[^>]*>.*?<v>([^<]*)</v>`).exec(xml)?.[1])
      }),
    )
    // (typed, and of the file)
    expect(values).toEqual([['9', '9'], ['9', '9'], ['9', '9']])
    copies.forEach((c) => c.client.destroy())
  })
})

const names = () =>
  book({
    sheets: [
      {
        name: 'S',
        rows: rows([
          ['Pay', 'Rate'],
          [1000, 1, null, { f: 'RowPay*RowRate', v: 1000 }],
          [2000, 1, null, { f: 'RowPay*RowRate', v: 2000 }],
          [3000, 2, null, { f: 'RowPay*RowRate', v: 6000 }],
          [null, null, null, null],
          [null, null, null, { f: 'SUM(D2:D4)', v: 9000 }],
        ]),
      },
    ],
    names: '<definedName name="RowPay">S!$A1</definedName><definedName name="RowRate">S!$B1</definedName><definedName name="Above">S!$A1048576</definedName><definedName name="Base">S!$A$2</definedName>',
  })

describe('#612 relative parts of a defined name move with the cell that uses it', () => {
  test('evaluated, followed by what changes, typed, wrapped around the edge, and after a row is inserted', async () => {
    const o = await openBook(await names())
    await o.set(0, 'A2', '1100')
    expect(await shown(o, ['D2', 'D3', 'D4', 'D6'])).toEqual(['1100', '2000', '6000', '9100'])
    await o.set(0, 'D5', '=RowPay')
    await o.set(0, 'E3', '=Above')
    await o.set(0, 'E4', '=SUM(Above)+Base')
    expect(await shown(o, ['D5', 'E3', 'E4'])).toEqual(['0', '1100', '3100'])
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    await o.set(0, 'A3', '1200')
    expect(await shown(o, ['D3', 'D4', 'D5', 'D7'])).toEqual(['1200', '2000', '6000', '9200'])
    const wb = await (await o.save()).text('xl/workbook.xml')
    expect(wb).toContain('<definedName name="RowPay">S!$A1</definedName>')
    expect(wb).toContain('S!$A$3')
  })
})

describe('#612 cells cut and pasted elsewhere', () => {
  test('leave the relative parts of names as they are; a name of a fixed cell follows it', async () => {
    const o = await openBook(await names())
    const cut = async (from: string, to: string) => {
      const p = at(to)
      const q = at(from)
      const clip: any = await o.engine.call('xlsx.copy', [0, { r0: q.r, c0: q.c, r1: q.r, c1: q.c }])
      await op(o, { op: 'paste', range: { r0: p.r, c0: p.c, r1: p.r, c1: p.c }, cells: clip.cells, from: { sheet: clip.sheet, r0: q.r, c0: q.c }, moved: true })
    }
    await cut('A1', 'G10')
    await cut('A2', 'H10')
    expect(await shown(o, ['D3', 'D4'])).toEqual(['2000', '6000'])
    const wb = await (await o.save()).text('xl/workbook.xml')
    expect(wb).toContain('<definedName name="RowPay">S!$A1</definedName>')
    expect(wb).toContain('<definedName name="Base">S!$H$10</definedName>')
  })
})

describe('#612 relative names in rules', () => {
  test('a validation list and a conditional format read the name from their own cell', async () => {
    const styles =
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'
    const tail =
      '<conditionalFormatting sqref="C1:C3"><cfRule type="expression" dxfId="0" priority="1"><formula>Mine&gt;1</formula></cfRule></conditionalFormatting>' +
      '<dataValidations count="1"><dataValidation type="list" sqref="D1:D3"><formula1>Choices</formula1></dataValidation></dataValidations>'
    const o = await openBook(await book({ styles, names: '<definedName name="Mine">S!$A1</definedName><definedName name="Choices">S!$A1:$B1</definedName>', sheets: [{ name: 'S', rows: rows([[1, 2], [3, 4], [1, 6]]), tail }] }))
    const list: any = await o.engine.call('xlsx.listValues', [0, 1, 3])
    expect(JSON.stringify(list)).toContain('"3"')
    expect(JSON.stringify(list)).toContain('"4"')
    expect(JSON.stringify(list)).not.toContain('"2"')
    const b: any = await o.engine.call('xlsx.block', [0, 0, 3, true])
    const filled = b.rows.filter((r: any) => r.cf?.some(([c0, , look]: any) => c0 === 2 && look.css?.background === '#ffc7ce')).map((r: any) => r.r)
    expect(filled).toEqual([1])
  })
})

const plain = () =>
  book({ sheets: [{ name: 'S', rows: rows([[1], [2, null, { f: 'SUM(A1:A3*2)', v: 4 }, { f: 'A1:A3*2', v: 4 }], [3]]) }] })

describe('#641 a formula of a file without an array mark takes one value where one value goes', () => {
  test('inside functions as at the top', async () => {
    const o = await openBook(await plain())
    await o.set(0, 'A2', '5')
    await o.set(0, 'A2', '2')
    expect(await shown(o, ['C2', 'D2'])).toEqual(['4', '4'])
  })

  test('each kind of argument, and the arguments that take arrays', async () => {
    const f = (x: string) => ({ f: x, v: 0 })
    const list = [
      'SUM(A1:A3*2)', 'MAX(IF(A1:A3>1,A1:A3))', 'SUM(ABS(A1:A3))', 'SUM(-A1:A3)', 'SUM(LEN(A1:A3)*A1:A3)',
      'SUMPRODUCT(A1:A3*2)', 'SUMPRODUCT(ABS(A1:A3))', 'LOOKUP(2,1/(A1:A3<>""),A1:A3)', 'SUM(A1:A3)', 'SUM(COUNTIF(A1:A3,A1:A3))',
      'SUM(INDEX(A1:A3*2,0))', 'SUM(IFERROR(A1:A3*2,0))', 'AND(A1:A3>1)', 'SUM(A1:A3*{1;2;3})',
      'SUM(VLOOKUP(2,CHOOSE({1,2},A1:A3,A1:A3),2,FALSE))',
    ]
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1], [2, ...list.map(f)], [3]]) }] }))
    await o.set(0, 'A1', '1.5')
    await o.set(0, 'A1', '1')
    expect(await shown(o, list.map((_, i) => `${'BCDEFGHIJKLMNOPQ'[i]}2`))).toEqual(['4', '3', '2', '-2', '2', '12', '6', '3', '6', '1', '12', '4', 'TRUE', '12', '2'])
  })

  test('the arguments of the fits and of the functions of add-ins take arrays; N and T give the first cell of a range', async () => {
    const list: [string, string][] = [
      ['SUM(LINEST(A1:A3*1,A1:A3*1))', '1'], ['SUM(TREND(A1:A3*1,A1:A3*1))', '12'], ['ROUND(SUM(GROWTH(A1:A3*1,A1:A3*1)),2)', '12.03'], ['ROUND(SUM(LOGEST(A1:A3*1,A1:A3*1)),2)', '2.53'],
      ['SUM(FREQUENCY(A1:A3*1,A1:A2*1))', '3'], ['GCD(A1:A3*1)', '2'], ['LCM(A1:A3*1)', '12'], ['MULTINOMIAL(A1:A3*1)', '13860'], ['SERIESSUM(1,0,1,A1:A3*1)', '12'],
      ['ROUND(XNPV(0.1,A1:A3*1,A1:A3*1),3)', '11.992'], ['ROUND(FVSCHEDULE(1,A1:A3*0.01),3)', '1.124'],
      ['N(A1:A3)', '2'], ['SUM(N(A1:A3))', '2'], ['T(B1:B3)', 'a'],
      // (one value goes to each of these)
      ['CONCAT(A1:A3&"x")', '#VALUE!'], ['TEXTJOIN(",",TRUE,A1:A3&"x")', '#VALUE!'],
    ]
    const at0 = 9
    const sheet = [[2, 'a'], [4, 'b'], [6, 'c'], ...Array.from({ length: at0 - 3 }, () => []), ...list.map(([f]) => [null, null, { f, v: 0 }])]
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(sheet as Parameters<typeof rows>[0]) }], calcPr: '<calcPr fullCalcOnLoad="1"/>' }))
    const got = await shown(o, list.map((_, i) => `C${at0 + i + 1}`))
    expect(Object.fromEntries(list.map(([f], i) => [f, got[i]]))).toEqual(Object.fromEntries(list))
  })

  test('in a row the range does not cross: #VALUE!', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1], [2], [3], [], [], [null, null, { f: 'SUM(A1:A3*2)', v: 12 }]]) }] }))
    await o.set(0, 'A1', '1.5')
    expect(await shown(o, ['C6'])).toEqual(['#VALUE!'])
  })
})

describe('#611 a table column whose name has brackets', () => {
  const table = () =>
    book({
      sheets: [{ name: 'S', rows: rows([['Item', 'Price [USD]', null, { f: "SUM(T[Price '[USD']])", v: 63 }], ['a', 10, null, { f: "SUM(T[[Price '[USD']]])", v: 63 }], ['b', 20], ['c', 33]]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
      types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
        'xl/tables/table1.xml': '<?xml version="1.0"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:B4"><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Price [USD]"/></tableColumns></table>',
      },
    })

  test('both forms follow the cells, and one typed computes', async () => {
    const o = await openBook(await table())
    await o.set(0, 'B2', '1000')
    await o.set(0, 'E1', "=SUM(T[Price '[USD']])")
    await o.set(0, 'E2', "=T[@Price '[USD']]*2")
    await o.set(0, 'E3', "=SUM(T[@[Price '[USD']]])")
    expect(await shown(o, ['D1', 'D2', 'E1', 'E2', 'E3'])).toEqual(['1053', '1053', '1053', '2000', '20'])
    // the header renamed: the column is found in either form and followed
    await o.set(0, 'B1', 'Cost')
    expect([await o.formula(0, 0, 3), await o.formula(0, 0, 4)]).toEqual(['=SUM(T[Cost])', '=SUM(T[Cost])'])
  })
})

describe('#614 rows hidden or shown by hand', () => {
  const totals = () => book({ sheets: [{ name: 'S', rows: rows([[10, null, { f: 'SUBTOTAL(109,A1:A3)', v: 60 }], [20, null, { f: 'AGGREGATE(9,5,A1:A3)', v: 60 }], [30, null, { f: 'SUBTOTAL(9,A1:A3)', v: 60 }]]) }] })
  const C = ['C1', 'C2', 'C3']

  test('hide, undo, redo, show; a row of height 0', async () => {
    const o = await openBook(await totals())
    await op(o, { op: 'hideRows', a: 1, b: 1, hidden: true })
    expect(await shown(o, ['C1', 'C3'])).toEqual(['40', '60'])
    await undo(o)
    expect(await shown(o, C)).toEqual(['60', '60', '60'])
    await redo(o)
    expect(await shown(o, ['C1', 'C3'])).toEqual(['40', '60'])
    await op(o, { op: 'hideRows', a: 1, b: 1, hidden: false })
    expect(await shown(o, C)).toEqual(['60', '60', '60'])
    await op(o, { op: 'rowHeight', r0: 0, r1: 0, px: 0 })
    await op(o, { op: 'hideRows', a: 1, b: 1, hidden: true })
    const xml = await (await o.save()).text(SHEET)
    expect(xml).toContain('<f>SUBTOTAL(109,A1:A3)</f><v>30</v>')
  })
})

describe('in a room, every copy computes the same', () => {
  test('rows hidden by one person, their undo, names, intersection and a typed fallback', async () => {
    const src = await book({
      names: '<definedName name="Mine">S!$A1</definedName>',
      sheets: [{ name: 'S', rows: rows([[10, { f: 'SUBTOTAL(109,A1:A3)', v: 60 }, { f: 'Mine*2', v: 20 }], [20, { f: 'SUM(A1:A3*2)', v: 40 }], [30]]) }],
    })
    const hub = new CollabHub()
    const copies: { client: DocumentClient; collab: Collab }[] = []
    for (const name of ['a', 'b']) {
      const client = await DocumentClient.open(src, { worker: false })
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } })
      for (let i = 0; i < 300 && collab.status !== 'live'; i++) await new Promise((r) => setTimeout(r, 5))
      copies.push({ client, collab })
    }
    const settle = async () => {
      for (let i = 0; i < 400; i++) {
        await new Promise((r) => setTimeout(r, 5))
        await Promise.all(copies.map((c) => c.collab.session.idle()))
        if (copies.every((c) => c.collab.pending === 0) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    const [a, b] = copies.map((c) => c.client)
    const values = async () => {
      const out: string[][] = []
      for (const c of [a, b]) {
        const xml = await (await unzip(await c.call('save'))).text(SHEET)
        out.push(['B1', 'B2', 'C1', 'D1'].map((r) => new RegExp(`<c r="${r}"[^>]*>.*?<v>([^<]*)</v>`).exec(xml)?.[1] ?? ''))
      }
      return out
    }
    await a.call('xlsx.set', 0, [{ r: 0, c: 3, input: '=IFERROR(NoName,A1)' }])
    await a.call('xlsx.sheetOp', 0, { op: 'hideRows', a: 1, b: 1, hidden: true })
    await b.call('xlsx.set', 0, [{ r: 0, c: 0, input: '7' }])
    await settle()
    expect(await values()).toEqual([['37', '40', '14', '7'], ['37', '40', '14', '7']])
    await a.call('xlsx.undo')
    await settle()
    expect(await values()).toEqual([['57', '40', '14', '7'], ['57', '40', '14', '7']])
    copies.forEach((c) => c.client.destroy())
  })
  test('dates written in a formula, whatever the locale of each, and in the copy a server makes', async () => {
    const src = await book({ sheets: [{ name: 'S', rows: rows([[46037, 100], [46361, 1000], [46376, 2000], [46154, 50]]) }] })
    const hub = new CollabHub()
    const copies: { client: DocumentClient; collab: Collab }[] = []
    for (const name of ['a', 'b']) {
      const client = await DocumentClient.open(src, { worker: false })
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } })
      for (let i = 0; i < 300 && collab.status !== 'live'; i++) await new Promise((r) => setTimeout(r, 5))
      copies.push({ client, collab })
    }
    const [a, b] = copies.map((c) => c.client)
    await a.call('xlsx.set', 0, [{ r: 0, c: 3, input: '=SUMIFS(B1:B4,A1:A4,">=01/12/2026",A1:A4,"<=31/12/2026")' }], { locale: 'en-GB' })
    await b.call('xlsx.set', 0, [{ r: 1, c: 3, input: '=SUMIF(A1:A4,">=05/12/2026",B1:B4)' }, { r: 3, c: 1, input: '60' }], { locale: 'en-US' })
    for (let i = 0; i < 400; i++) {
      await new Promise((r) => setTimeout(r, 5))
      await Promise.all(copies.map((c) => c.collab.session.idle()))
      if (copies.every((c) => c.collab.pending === 0) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) break
    }
    const server = await DocumentClient.open(src, { worker: false })
    await compact(server, { batches: hub.rooms.get('r')!.log })
    const values = await Promise.all([a, b, server].map(async (c) => {
      const xml = await (await unzip(await c.call('save'))).text(SHEET)
      return ['D1', 'D2'].map((r) => new RegExp(`<c r="${r}"[^>]*>.*?<v>([^<]*)</v>`).exec(xml)?.[1] ?? '')
    }))
    expect(values).toEqual([['3000', '3060'], ['3000', '3060'], ['3000', '3060']])
    // the file saved and opened again computes them alike
    const o = await openBook(await a.call('save') as Blob)
    await o.set(0, 'B4', '70')
    expect(await shown(o, ['D1', 'D2'])).toEqual(['3000', '3070'])
    ;[a, b, server].forEach((c) => c.destroy())
  })
})

test('dates in the names of a workbook and of a sheet, by their own definition', async () => {
  const names = '<definedName name="Cutoff">DATEVALUE("12/25/2026")</definedName><definedName name="Next" localSheetId="0">DATEVALUE("12/25/2026")+S!$A1</definedName><definedName name="Source">INDIRECT("S!A"&amp;DAY("02/03/2026"))</definedName>'
  const styles =
    '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs></styleSheet>'
  const tail =
    '<conditionalFormatting sqref="A1:A3"><cfRule type="expression" dxfId="0" priority="1"><formula>AND($A1&gt;0,Cutoff&gt;0,DAY("25/12/2026")=25)</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="C1"><formula1>IF(DAY("25/12/2026")=25,Source)</formula1></dataValidation></dataValidations>'
  const src = await book({ sheets: [{ name: 'S', rows: rows([[1], [2], [3]]), tail }], names, styles })
  const c = await DocumentClient.open(src, { worker: false })
  await c.call('xlsx.set', 0, ['=IF(DAY("25/12/2026")=25,Cutoff,0)', '=IF(DAY("25/12/2026")=25,Next,0)'].map((input, r) => ({ r, c: 1, input })))
  expect([(await c.call('xlsx.cell', 0, 0, 1))?.value, (await c.call('xlsx.cell', 0, 1, 1))?.value]).toEqual(['46381', '46383'])
  expect((await c.call('xlsx.block', 0, 0, 4, true)).rows.map((r) => !!(r as { cf?: unknown }).cf)).toEqual([true, true, true])
  expect((await c.call('xlsx.listValues', 0, 0, 2))?.inputs).toEqual(['3'])
  c.destroy()
})
