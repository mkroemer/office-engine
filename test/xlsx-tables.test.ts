/**
 * A table's part keeps describing the cells it lies on: its header cells are the names of its columns, and rows,
 * columns and sheets changed under it change its counts, filter, sort and formulas with them.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { columnRenamer } from '../src/core/xlsx/formula'
import { compact } from '../src/collab/compact'
import { carryCut, cutEdited, pasteCut, pendingCut } from '../src/core/xlsx/clip'
import { at, book, cell, openBook, unzip, type BookSpec, type Opened } from './xlsx-builder'
import { transformX, type XOp } from '../src/collab/xlsx-ops'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const rels = (list: [string, string][]) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`
const TABLE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml'

const F = (row: number) => `T[[#This Row],[Qty]]*$H$${row}`
/** T on A1:C4: Item, Qty (summed in the totals row), Cost (calculated); two rows of data, the totals row */
const ROWS =
  `<row r="1">${cell('A1', 'Item')}${cell('B1', 'Qty')}${cell('C1', 'Cost')}${cell('H1', 2)}</row>` +
  `<row r="2">${cell('A2', 'x')}${cell('B2', 3)}${cell('C2', { f: F(1) })}</row>` +
  `<row r="3">${cell('A3', 'y')}${cell('B3', 4)}${cell('C3', { f: F(1) })}</row>` +
  `<row r="4">${cell('A4', 'Total')}${cell('B4', { f: 'SUBTOTAL(109,T[Qty])' })}</row>` +
  `<row r="6">${cell('A6', { f: 'SUM(T[Qty])' })}${cell('B6', { f: 'SUM(T[[Qty]:[Cost]])' })}</row>`

interface Spec {
  /** what follows the cells of the second sheet */
  other?: string
  styles?: string
  /** elements of the table before its columns */
  filter?: string
  formula?: string
  rows?: string
  ref?: string
  /** the sheet's own filter */
  autoFilter?: string
}

const table = ({ filter = '<autoFilter ref="A1:C3"/>', formula = F(1), ref = 'A1:C4' }: Spec = {}) =>
  `<table xmlns="${NS}" id="1" name="T" displayName="T" ref="${ref}" totalsRowCount="1">${filter}<tableColumns count="3"><tableColumn id="1" name="Item" totalsRowLabel="Total"/><tableColumn id="2" name="Qty" totalsRowFunction="sum"/><tableColumn id="3" name="Cost"><calculatedColumnFormula>${formula}</calculatedColumnFormula></tableColumn></tableColumns></table>`

const spec = (s: Spec = {}): BookSpec => ({
  sheets: [
    {
      name: 'Data',
      rows: s.rows ?? ROWS,
      tail:
        (s.autoFilter ?? '') +
        '<conditionalFormatting sqref="E1"><cfRule type="expression" priority="1"><formula>SUM(T[Qty])&gt;0</formula></cfRule></conditionalFormatting>' +
        '<dataValidations count="1"><dataValidation type="whole" operator="lessThan" sqref="E2"><formula1>SUM(T[Qty])</formula1></dataValidation></dataValidations>' +
        `<tableParts count="1"><tablePart r:id="rId1"/></tableParts>`,
    },
    { name: 'Rates', rows: `<row r="1">${cell('A1', { f: 'SUM(T[Qty])' })}</row>`, ...(s.other ? { tail: s.other } : {}) },
  ],
  ...(s.styles ? { styles: s.styles } : {}),
  names: '<definedName name="total">SUM(T[Qty])</definedName>',
  types: `<Override PartName="/xl/tables/table1.xml" ContentType="${TABLE_TYPE}"/>`,
  parts: { 'xl/worksheets/_rels/sheet1.xml.rels': rels([['table', '../tables/table1.xml']]), 'xl/tables/table1.xml': table(s) },
})

const open = async (s: Spec = {}) => {
  const o = await openBook(await book(spec(s)))
  await o.load(1)
  return o
}

const op = (o: Opened, x: unknown) => o.engine.call('xlsx.sheetOp', [0, x]) as Promise<any>
const undo = (o: Opened) => o.engine.call('xlsx.undo', [])
const redo = (o: Opened) => o.engine.call('xlsx.redo', [])
const part = async (o: Opened) => (await o.save()).text('xl/tables/table1.xml')
/** every part of the saved file that says something of the table, as one text */
const all = async (o: Opened) => {
  const f = await o.save()
  const paths = ['xl/workbook.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', ...(f.has('xl/tables/table1.xml') ? ['xl/tables/table1.xml'] : [])]
  return (await Promise.all(paths.map((p) => f.text(p)))).join('\n')
}
const formulas = async (o: Opened) => [await o.formula(0, 1, 2), await o.formula(0, 3, 1), await o.formula(0, 5, 0), await o.formula(0, 5, 1), await o.formula(1, 0, 0)]
const names = (xml: string) => [...xml.matchAll(/<tableColumn [^>]*?\bname="([^"]*)"/g)].map((m) => m[1])
const header = async (o: Opened) => Promise.all([0, 1, 2].map((c) => o.shown(0, 0, c)))

describe('a header cell of a table and the name of its column are one thing', () => {
  test('a new text renames the column in the table and in all that names it; undo and redo take it back whole', async () => {
    const o = await open()
    const before = await all(o)
    await o.set(0, 'B1', 'Amount')
    expect(names(await part(o))).toEqual(['Item', 'Amount', 'Cost'])
    expect(await part(o)).toContain('T[[#This Row],[Amount]]*$H$1')
    expect(await formulas(o)).toEqual(['=T[@Amount]*$H$1', '=SUBTOTAL(109,T[Amount])', '=SUM(T[Amount])', '=SUM(T[[Amount]:[Cost]])', '=SUM(T[Amount])'])
    expect([await o.shown(0, 5, 0), await o.shown(1, 0, 0), await o.shown(0, 3, 1)]).toEqual(['7', '7', '7'])
    const after = await all(o)
    expect(after).not.toContain('Qty')
    expect(after).toContain('<definedName name="total">SUM(T[Amount])</definedName>')
    expect(after).toContain('<formula>SUM(T[Amount])&gt;0</formula>')
    expect(after).toContain('<formula1>SUM(T[Amount])</formula1>')
    await undo(o)
    const back = await all(o)
    expect(back).not.toContain('Amount')
    expect(names(back)).toEqual(['Item', 'Qty', 'Cost'])
    for (const text of ['<definedName name="total">SUM(T[Qty])</definedName>', '<formula>SUM(T[Qty])&gt;0</formula>', '<formula1>SUM(T[Qty])</formula1>']) {
      expect(before).toContain(text)
      expect(back).toContain(text)
    }
    await redo(o)
    expect(await all(o)).toBe(after)
  })

  test('a number is kept as the text typed, an emptied header gets a name, one like another gets a number', async () => {
    const o = await open()
    await o.set(0, 'B1', '2024')
    expect([names(await part(o))[1], await o.shown(0, 0, 1), await o.formula(0, 5, 0)]).toEqual(['2024', '2024', '=SUM(T[2024])'])
    expect(await all(o)).toMatch(/<c r="B1"[^>]*t="(s|str|inlineStr)"/)
    await o.set(0, 'B1', '007')
    expect(names(await part(o))[1]).toBe('007')
    await o.set(0, 'B1', '')
    expect([names(await part(o))[1], await o.shown(0, 0, 1), await o.formula(0, 5, 0)]).toEqual(['Column1', 'Column1', '=SUM(T[Column1])'])
    await o.set(0, 'C1', 'item')
    expect([names(await part(o))[2], await o.shown(0, 0, 2)]).toEqual(['item2', 'item2'])
    await o.set(0, 'B1', '=1+1')
    expect([names(await part(o))[1], await o.formula(0, 0, 1), await o.shown(0, 5, 0)]).toEqual(['=1+1', undefined, '7'])
    expect(await o.formula(0, 5, 0)).toBe('=SUM(T[[=1+1]])')
  })

  test('two names swapped in one edit', async () => {
    const o = await open()
    await o.engine.call('xlsx.set', [0, [{ ...at('B1'), input: 'Cost' }, { ...at('C1'), input: 'Qty' }]])
    expect(names(await part(o))).toEqual(['Item', 'Cost', 'Qty'])
    expect(await o.formula(0, 5, 0)).toBe('=SUM(T[Cost])')
  })

  test('paste, fill, clear, replace and cut write headers as typing does', async () => {
    const paste = await open()
    const clip: any = await paste.engine.call('xlsx.copy', [0, { r0: 1, c0: 1, r1: 1, c1: 2 }])
    await op(paste, { op: 'paste', range: { r0: 0, c0: 1, r1: 0, c1: 2 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 1, c0: 1 } })
    expect([names(await part(paste)), await header(paste), await paste.formula(0, 0, 2)]).toEqual([['Item', '3', '6'], ['Item', '3', '6'], undefined])
    const fill = await open()
    await op(fill, { op: 'fill', range: { r0: 0, c0: 0, r1: 0, c1: 2 }, dir: 'right' })
    expect(names(await part(fill))).toEqual(['Item', 'Item2', 'Item3'])
    const clear = await open()
    await op(clear, { op: 'clear', range: { r0: 0, c0: 0, r1: 0, c1: 2 } })
    expect([names(await part(clear)), await header(clear)]).toEqual([['Column1', 'Column2', 'Column3'], ['Column1', 'Column2', 'Column3']])
    await undo(clear)
    expect(names(await part(clear))).toEqual(['Item', 'Qty', 'Cost'])
    const replace = await open()
    await replace.engine.call('xlsx.replace', [0, 'Qty', 'Number', {}])
    expect([names(await part(replace))[1], await replace.formula(0, 5, 0)]).toEqual(['Number', '=SUM(T[Number])'])
    await undo(replace)
    expect(await replace.formula(0, 5, 0)).toBe('=SUM(T[Qty])')
  })

  test('characters a name cannot hold as they are in a reference; the file read again computes the same', async () => {
    const o = await open()
    await o.set(0, 'B1', "Net [kg] #1's,\nok")
    expect(await o.formula(0, 5, 0)).toBe("=SUM(T[[Net '[kg'] '#1''s,\nok]])")
    expect(await part(o)).toContain('name="Net [kg] #1\'s,_x000a_ok"')
    const again = await openBook((await o.save()).blob)
    await again.set(0, 'B2', '10')
    expect(await again.shown(0, 5, 0)).toBe('14')
  })

  test('a header row is not sorted into the data, and goes only with its table', async () => {
    const o = await open()
    const before = await all(o)
    await expect(op(o, { op: 'sort', range: { r0: 0, c0: 0, r1: 2, c1: 2 }, col: 1, desc: true })).rejects.toThrow(/header row of a table/)
    await expect(op(o, { op: 'deleteRows', at: 0, n: 1 })).rejects.toThrow(/header row of a table/)
    await expect(op(o, { op: 'deleteRows', at: 0, n: 3 })).rejects.toThrow(/header row of a table/)
    expect(await all(o)).toBe(before)
    await op(o, { op: 'sort', range: { r0: 1, c0: 0, r1: 2, c1: 2 }, col: 1, desc: true })
    expect(await o.shown(0, 1, 0)).toBe('y')
  })
})

const FILTER = '<autoFilter ref="A1:C3"><filterColumn colId="2"><filters><filter val="6"/></filters></filterColumn></autoFilter><sortState ref="A2:C3"><sortCondition ref="C2:C3"/></sortState>'

describe('the name a header gives its column', () => {
  const styled = (code: string) =>
    `<?xml version="1.0"?><styleSheet xmlns="${NS}"><numFmts count="1"><numFmt numFmtId="164" formatCode="${code}"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>`
  const rows = ['A1', 'B1', 'C1'].map((ref, i) => `<c r="${ref}" s="1" t="inlineStr"><is><t>${['Item', 'Qty', 'Cost'][i]}</t></is></c>`).join('')

  test('a text is the name as it is, whatever its format shows around it or hides', async () => {
    for (const code of ['_(* #,##0_);_(* (#,##0);_(* &quot;-&quot;_);_(@_)', '@&quot; (kg)&quot;', ';;;']) {
      const o = await open({ styles: styled(code), rows: `<row r="1">${rows}</row><row r="2">${cell('B2', 3)}</row>` })
      await o.set(0, 'B1', 'Qty')
      expect(names(await part(o))).toEqual(['Item', 'Qty', 'Cost'])
      await o.set(0, 'B1', 'Total')
      expect(names(await part(o))).toEqual(['Item', 'Total', 'Cost'])
      expect((await (await o.save()).text('xl/worksheets/sheet1.xml')).match(/<c r="B1"[^>]*>.*?<\/c>/)![0]).toContain('>Total</t>')
    }
  })

  test('cut at 255 characters, never through the middle of one', async () => {
    const o = await open()
    await o.set(0, 'B1', 'a'.repeat(254) + '\u{1F600}')
    expect(names(await part(o))[1]).toBe('a'.repeat(254))
  })

  test('header cells cut: formulas among the cells cut name the columns as they are called once cleared', async () => {
    for (const range of [{ r0: 0, c0: 1, r1: 0, c1: 1 }, { r0: 0, c0: 0, r1: 2, c1: 2 }]) {
      const o = await open()
      const clip = (await o.engine.call('xlsx.copy', [0, range])) as any
      const before = pendingCut(clip.cells, clip.sheet, 'Data', range.r0, range.c0)
      const res = await op(o, { op: 'clear', range, hidden: true })
      const cut = carryCut(before, { kind: 'columns', renames: res.renamed }, () => undefined)
      const to = { r0: 7, c0: 4, r1: 7 + range.r1 - range.r0, c1: 4 + range.c1 - range.c0 }
      await op(o, { op: 'paste', range: to, cells: pasteCut(cut, cut.at!, 'Data'), from: { sheet: clip.sheet, r0: range.r0, c0: range.c0 }, moved: true })
      expect(await all(o)).not.toContain('#REF!')
      if (range.r1) expect(await o.formula(0, 8, 6)).toBe('=T[@Column2]*$H$1')
      // (a pending cut is told of the renames by the edits' results, too: here the Undo of the clear)
      await undo(o)
      await undo(o)
      expect(names(await part(o))).toEqual(['Item', 'Qty', 'Cost'])
      const told = cutEdited(cut, { sheet: 0, range: to, recalc: [], renamed: res.renamed.map((x: any) => ({ ...x, from: x.to, to: x.from })) }, [{ path: clip.sheet, name: 'Data' }])
      if (range.r1) expect(told.cells[1][2]![3]).toBe('T[[#This Row],[Qty]]*$H$1')
    }
  })

  test('header cells cut and pasted in one go: the same, and one step back', async () => {
    const range = { r0: 0, c0: 0, r1: 2, c1: 2 }
    const o = await open()
    const clip = (await o.engine.call('xlsx.copy', [0, range, true])) as any
    await op(o, { op: 'paste', range: { r0: 7, c0: 4, r1: 9, c1: 6 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true })
    expect(await all(o)).not.toContain('#REF!')
    expect(await o.formula(0, 8, 6)).toBe('=T[@Column2]*$H$1')
    await undo(o)
    expect(names(await part(o))).toEqual(['Item', 'Qty', 'Cost'])
    expect(await o.formula(0, 1, 2)).toBe('=T[@Qty]*$H$1')
  })

  test('a selection wider than the table names its header rows, for a sort to leave them out', async () => {
    const o = await open()
    const found = (await o.engine.call('xlsx.region', [0, { r0: 0, c0: 0, r1: 2, c1: 4 }])) as any
    expect(found.headerRows).toEqual([0])
  })

  test('its sheet deleted: formats and validations of other sheets that name it read #REF!', async () => {
    const other =
      '<conditionalFormatting sqref="E1"><cfRule type="expression" priority="1"><formula>SUM(T[Qty])&gt;0</formula></cfRule></conditionalFormatting>' +
      '<dataValidations count="1"><dataValidation type="whole" operator="lessThan" sqref="E2"><formula1>SUM(T[Qty])</formula1></dataValidation></dataValidations>'
    const o = await open({ other })
    await o.engine.call('xlsx.bookOp', [{ op: 'delete', index: 0 }])
    const xml = await (await o.save()).text('xl/worksheets/sheet2.xml')
    expect(xml).not.toContain('T[')
    expect(xml).toContain('<formula>SUM(#REF!)&gt;0</formula>')
    expect(xml).toContain('<formula1>SUM(#REF!)</formula1>')
  })
})

describe('rows and columns changed under a table change its part with them', () => {
  test('the totals row deleted', async () => {
    const o = await open()
    await op(o, { op: 'deleteRows', at: 3, n: 1 })
    expect(await part(o)).toContain('ref="A1:C3">')
    expect(await part(o)).not.toContain('totalsRowCount')
    await undo(o)
    expect(await part(o)).toContain('ref="A1:C4" totalsRowCount="1"')
  })

  test('all of it deleted: the part, what leads to it and what names it go; undo brings them back', async () => {
    const o = await open()
    const before = await all(o)
    await op(o, { op: 'deleteRows', at: 0, n: 4 })
    const f = await o.save()
    expect(f.has('xl/tables/table1.xml')).toBe(false)
    expect(f.has('xl/worksheets/_rels/sheet1.xml.rels') ? await f.text('xl/worksheets/_rels/sheet1.xml.rels') : '').not.toContain('table1')
    expect(await f.text('[Content_Types].xml')).not.toContain('table1')
    expect(await f.text('xl/worksheets/sheet1.xml')).not.toContain('tablePart')
    expect(await o.formula(1, 0, 0)).toBe('=SUM(#REF!)')
    expect(await o.formula(0, 1, 0)).toBe('=SUM(#REF!)')
    expect(await f.text('xl/workbook.xml')).toContain('>SUM(#REF!)</definedName>')
    // (read again: a file without the table)
    await openBook(f.blob)
    await undo(o)
    expect((await o.save()).has('xl/tables/table1.xml')).toBe(true)
    expect(await (await o.save()).text('[Content_Types].xml')).toContain('table1')
    expect(await all(o)).toContain('<tableParts count="1"><tablePart r:id="rId1"/></tableParts>')
    expect(await o.formula(1, 0, 0)).toBe('=SUM(T[Qty])')
    expect(names(await part(o))).toEqual(names(before))
    await redo(o)
    expect((await o.save()).has('xl/tables/table1.xml')).toBe(false)
    expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).not.toContain('tablePart')
  })

  test('all its data rows deleted: one stays, empty but for the calculated column, and what reads it gives 0 (#722)', async () => {
    const o = await open()
    const cells = async () => [await part(o), await o.shown(0, 1, 0), await o.shown(0, 2, 1), await o.formula(0, 2, 2), await o.shown(0, 3, 0), await o.shown(1, 0, 0)]
    const before = await cells()
    await op(o, { op: 'deleteRows', at: 1, n: 2 })
    expect(await part(o)).toContain('ref="A1:C3" totalsRowCount="1"')
    expect([await o.shown(0, 1, 0), await o.shown(0, 1, 1), await o.formula(0, 1, 2), await o.shown(0, 2, 0)]).toEqual(['', '', '=T[@Qty]*$H$1', 'Total'])
    expect([await o.formula(1, 0, 0), await o.shown(1, 0, 0), await o.shown(0, 4, 0)]).toEqual(['=SUM(T[Qty])', '0', '0'])
    await o.set(0, 'B2', '5')
    expect([await o.shown(1, 0, 0), await o.shown(0, 1, 2)]).toEqual(['5', '10'])
    await undo(o)
    await undo(o)
    expect(await cells()).toEqual(before)
    await redo(o)
    expect(await part(o)).toContain('ref="A1:C3" totalsRowCount="1"')
    // read again: the same
    const again = await openBook((await o.save()).blob)
    await again.load(1)
    expect(await again.shown(1, 0, 0)).toBe('0')
  })

  test('the only data row left deleted: it is emptied and stays; the totals row with the data rows: one empty row and no totals', async () => {
    const o = await open()
    await op(o, { op: 'deleteRows', at: 1, n: 2 })
    await o.set(0, 'B2', '5')
    await op(o, { op: 'deleteRows', at: 1, n: 1 })
    expect([await part(o), await o.shown(0, 1, 1), await o.shown(1, 0, 0)]).toEqual([expect.stringContaining('ref="A1:C3"'), '', '0'])
    const t = await open()
    await op(t, { op: 'deleteRows', at: 1, n: 3 })
    expect(await part(t)).toContain('ref="A1:C2">')
    expect(await part(t)).not.toContain('totalsRowCount')
    expect(await t.formula(1, 0, 0)).toBe('=SUM(T[Qty])')
  })

  test('its columns deleted, all of them, take it too', async () => {
    const o = await open()
    await op(o, { op: 'deleteCols', at: 0, n: 3 })
    expect((await o.save()).has('xl/tables/table1.xml')).toBe(false)
    expect(await o.formula(1, 0, 0)).toBe('=SUM(#REF!)')
  })

  test('a column inserted before the filtered one: the filter and the sort stay on their column', async () => {
    const o = await open({ filter: FILTER })
    await op(o, { op: 'insertCols', at: 1, n: 1 })
    const xml = await part(o)
    expect(xml).toContain('<filterColumn colId="3">')
    expect(xml).toContain('<sortState ref="A2:D3"><sortCondition ref="D2:D3"/></sortState>')
    await op(o, { op: 'insertCols', at: 0, n: 1 })
    expect(await part(o)).toContain('<filterColumn colId="3">')
    expect(await part(o)).toContain('<sortCondition ref="E2:E3"/>')
  })

  test('the filtered and sorted column deleted: its filter and sort go, and formulas naming it read #REF!', async () => {
    const o = await open({ filter: FILTER })
    await op(o, { op: 'deleteCols', at: 2, n: 1 })
    const xml = await part(o)
    expect(xml).toContain('ref="A1:B4"')
    expect(xml).not.toContain('filterColumn')
    expect(xml).not.toContain('sortState')
    expect(await o.formula(0, 5, 1)).toBe('=SUM(#REF!)')
    expect(await o.formula(0, 5, 0)).toBe('=SUM(T[Qty])')
  })

  test('rows inserted above and a sheet renamed: the formulas of the table read as those of its cells', async () => {
    const o = await open()
    await op(o, { op: 'insertRows', at: 0, n: 2 })
    expect(await part(o)).toContain('<calculatedColumnFormula>T[[#This Row],[Qty]]*$H$3</calculatedColumnFormula>')
    expect(await o.formula(0, 3, 2)).toBe('=T[@Qty]*$H$3')
    const r = await open({ formula: 'T[[#This Row],[Qty]]*Rates!$A$1' })
    await r.engine.call('xlsx.bookOp', [{ op: 'rename', index: 1, name: 'FX' }])
    expect(await part(r)).toContain('<calculatedColumnFormula>T[[#This Row],[Qty]]*FX!$A$1</calculatedColumnFormula>')
  })

  test('cells cut that the formula of a column reads: it reads them where they went', async () => {
    const o = await open({ formula: 'T[[#This Row],[Qty]]*Rates!$A$1' })
    const clip: any = await o.engine.call('xlsx.copy', [1, { r0: 0, c0: 0, r1: 0, c1: 0 }])
    await o.engine.call('xlsx.sheetOp', [1, { op: 'paste', range: { r0: 4, c0: 0, r1: 4, c1: 0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true }])
    expect(await part(o)).toContain('Rates!$A$5</calculatedColumnFormula>')
  })

  test('a relative formula of a column goes on from the first row of data left', async () => {
    const o = await open({ formula: 'B2*$H$3' })
    await op(o, { op: 'deleteRows', at: 1, n: 1 })
    expect(await part(o)).toContain('<calculatedColumnFormula>B2*$H$2</calculatedColumnFormula>')
  })

  test('its sheet deleted: what named it on other sheets reads #REF!', async () => {
    const o = await open()
    await o.engine.call('xlsx.bookOp', [{ op: 'delete', index: 0 }])
    expect(await o.formula(0, 0, 0)).toBe('=SUM(#REF!)')
    const f = await o.save()
    expect(f.has('xl/tables/table1.xml')).toBe(false)
    expect(await f.text('xl/workbook.xml')).toContain('>SUM(#REF!)</definedName>')
  })
})

test('a reference without a table name is of the table it is in; a parameter of LAMBDA is no column', () => {
  const rename = columnRenamer([{ table: 'T', from: 'y', to: 'why' }])
  expect(rename('[@y]+[y]+U[y]+T[#All]', 'T')).toBe('[@why]+[why]+U[y]+T[#All]')
  expect(rename('[@y]', 'U')).toBe('[@y]')
  expect(rename('LAMBDA([y], y+1)(2)', 'T')).toBe('LAMBDA([y], y+1)(2)')
  expect(rename('t[@[Y]]&"T[y]"')).toBe('t[@[why]]&"T[y]"')
})

describe('the row a table keeps when all its data rows are deleted (#722)', () => {
  const part = (id: number, name: string, ref: string, col: string) => `<table xmlns="${NS}" id="${id}" name="${name}" displayName="${name}" ref="${ref}"><tableColumns count="1"><tableColumn id="1" name="${col}"/></tableColumns></table>`
  /** A on A1:A2 (one row of data), B beside it on C1:C4, a note beside the row in E2, a link in the table and one beside */
  const two = (a = 'A1:A2', filtered = false) =>
    book({
      sheets: [
        {
          name: 'S',
          rows:
            `<row r="1">${cell('A1', 'a')}${cell('C1', 'b')}</row><row r="2"${filtered ? ' hidden="1"' : ''}>${cell('A2', 1)}${cell('C2', 2)}${cell('E2', 'beside')}</row>` +
            `<row r="3">${cell('C3', 3)}</row><row r="4">${cell('C4', 4)}</row><row r="5">${cell('A5', 'below')}</row>`,
          tail: '<hyperlinks><hyperlink ref="A2" location="S!A1"/><hyperlink ref="E2" location="S!A1"/></hyperlinks><tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId2"/></tableParts>',
        },
      ],
      types: `<Override PartName="/xl/tables/table1.xml" ContentType="${TABLE_TYPE}"/><Override PartName="/xl/tables/table2.xml" ContentType="${TABLE_TYPE}"/>`,
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': rels([['table', '../tables/table1.xml'], ['table', '../tables/table2.xml']]),
        'xl/tables/table1.xml': part(1, 'A', a, 'a'),
        'xl/tables/table2.xml': part(2, 'B', 'C1:C4', 'b'),
      },
    })
  const links = async (o: Opened) => [...(await (await o.save()).text('xl/worksheets/sheet1.xml')).matchAll(/<hyperlink ref="(\w+)"/g)].map((m) => m[1])
  const column = async (o: Opened, c: number, n = 5) => Promise.all(Array.from({ length: n }, (_, r) => o.shown(0, r, c)))

  test('only its own cells are emptied: the table beside keeps its row, what stands beside stays; its link goes, and undo brings it back', async () => {
    const o = await openBook(await two())
    await op(o, { op: 'deleteRows', at: 1, n: 1 })
    expect(await column(o, 0)).toEqual(['a', '', '', '', 'below'])
    expect(await column(o, 2)).toEqual(['b', '2', '3', '4', ''])
    expect(await o.shown(0, 1, 4)).toBe('beside')
    expect(await links(o)).toEqual(['E2'])
    await undo(o)
    expect(await o.shown(0, 1, 0)).toBe('1')
    expect((await links(o)).sort()).toEqual(['A2', 'E2'])
  })

  test('with more rows deleted, the table beside loses the rows after the one kept', async () => {
    const o = await openBook(await two('A1:A3'))
    await op(o, { op: 'deleteRows', at: 1, n: 2 })
    expect(await column(o, 0, 4)).toEqual(['a', '', '', 'below'])
    expect(await column(o, 2, 4)).toEqual(['b', '2', '4', ''])
  })

  test('cells cut from the row are no longer moved, those cut below it are', async () => {
    for (const [table, n] of [['A1:A2', 1], ['A1:A3', 2]] as const) {
      const o = await openBook(await two(table))
      const cut = async (r: number) => {
        const clip = (await o.engine.call('xlsx.copy', [0, { r0: r, c0: 0, r1: r, c1: 0 }])) as { cells: any[][]; sheet: string }
        return pendingCut(clip.cells, clip.sheet, 'S', r, 0)
      }
      const [inside, below] = [await cut(1), await cut(4)]
      const res = await op(o, { op: 'deleteRows', at: 1, n })
      const sheets = [{ path: inside.sheet, name: 'S' }]
      expect([table, cutEdited(inside, res, sheets).at, cutEdited(below, res, sheets).at?.r0]).toEqual([table, null, 5 - n])
    }
  })

  test('a row a filter had hidden is shown', async () => {
    const o = await openBook(await two('A1:A2', true))
    await op(o, { op: 'deleteRows', at: 1, n: 1 })
    expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).not.toMatch(/<row r="2"[^>]*hidden/)
  })
})

describe('in a shared session', () => {
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
  async function join(hub: CollabHub, name: string, file: Blob, base?: number) {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    await client.call('xlsx.load', 1)
    await sleep(20)
    let held = false
    const queue: (() => void)[] = []
    // (what a copy hears from the room waits while it is held, so that two edit at the same moment)
    let wrapped = false
    const transport = new (class extends MemoryTransport {
      override connect() {
        const heard = this.onMessage!
        if (!wrapped) this.onMessage = (m) => (held ? queue.push(() => heard(m)) : heard(m))
        wrapped = true
        super.connect()
      }
    })(hub, () => 0)
    const collab = startCollab(client, { transport, room: 'x', user: { name }, ...(base === undefined ? {} : { base }) })
    return {
      client,
      collab,
      hold: () => (held = true),
      release: () => ((held = false), queue.splice(0).forEach((f) => f())),
      /** the connection lost, with what was on its way; `connect` brings it back */
      drop: () => (queue.splice(0), transport.drop()),
      connect: () => transport.connect(),
    }
  }
  async function settle(cs: Collab[]) {
    for (let i = 0; i < 300; i++) {
      await sleep(10)
      await Promise.all(cs.map((c) => c.session.idle()))
      if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  const saved = async (client: DocumentClient) => {
    const f = await unzip(await client.call('save'))
    return (await Promise.all(['xl/workbook.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/tables/table1.xml'].map((p) => f.text(p)))).join('\n')
  }
  async function room(s: Spec = {}) {
    const hub = new CollabHub()
    const file = await book(spec(s))
    const a = await join(hub, 'Ann', file)
    const b = await join(hub, 'Bo', file)
    const settled = () => settle([a.collab, b.collab])
    await settled()
    return { a, b, settled, hub, file }
  }
  const type = (c: DocumentClient, ref: string, input: string) => c.call('xlsx.set', 0, [{ ...at(ref), input }])

  /** `first` reaches the hub before `second`, neither having heard of the other */
  async function together(first: (c: DocumentClient) => Promise<unknown>, second: (c: DocumentClient) => Promise<unknown>, s: Spec = {}) {
    const t = await room(s)
    t.a.hold()
    t.b.hold()
    // (rows and columns are applied only once the hub has ordered them: their calls end after it is heard again)
    const one = first(t.a.client)
    await sleep(30)
    const two = second(t.b.client)
    await sleep(30)
    t.a.release()
    t.b.release()
    await Promise.all([one, two])
    await t.settled()
    const xml = await saved(t.a.client)
    expect(await saved(t.b.client)).toBe(xml)
    return { ...t, xml }
  }
  test('inserted rows that are by now all the data of the table stay: undo and redo leave the same rows everywhere (#722)', async () => {
    const t = await room()
    await t.a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 2, n: 2 })
    await t.settled()
    // (the two rows there were go, the inserted ones are left as the table's data)
    await t.b.client.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 1, n: 1 })
    await t.b.client.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 3, n: 1 })
    await t.settled()
    const before = await saved(t.a.client)
    await t.a.client.call('xlsx.undo').catch(() => {})
    await t.settled()
    await t.a.client.call('xlsx.redo').catch(() => {})
    await t.settled()
    expect(await saved(t.a.client)).toBe(before)
    expect(await saved(t.b.client)).toBe(before)
  })

  test('the data rows deleted while the other types in them and below: one row stays in every copy (#722)', async () => {
    const del = (c: DocumentClient) => c.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 1, n: 2 })
    const below = (c: DocumentClient) => type(c, 'A6', 'below')
    for (const [first, second] of [[del, below], [below, del]]) {
      const t = await together(first, second)
      expect(t.xml).toContain('ref="A1:C3" totalsRowCount="1"')
      expect(t.xml).toContain('<f>SUM(T[Qty])</f>')
      // (the row typed in went up by the one row that was deleted)
      const got = (await t.b.client.call('xlsx.block', 0, 4, 5)).rows[0].cells.find((x) => x[0] === 0)?.[1]
      expect(got).toBe('below')
    }
    // and each deletes one of the two rows at once: the second takes the last one, which stays
    const top = (c: DocumentClient) => c.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 1, n: 1 })
    const low = (c: DocumentClient) => c.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 2, n: 1 })
    const t = await together(top, low)
    expect(t.xml).toContain('ref="A1:C3" totalsRowCount="1"')
    expect(t.xml).toContain('<f>SUM(T[Qty])</f>')
  })

  const rename = (c: DocumentClient) => type(c, 'B1', 'Amount')
  const formula = (c: DocumentClient) => type(c, 'E6', '=MAX(T[Qty])')

  /** rows 2 and 3 of data and no totals: the first of the data rows (row 2) filtered out, the block of a paste goes past it */
  const FILTERED: Spec = { autoFilter: '<autoFilter ref="A1:C3"/>', rows: ROWS.replace('<row r="2">', '<row r="2" hidden="1">') }
  const over = (c: DocumentClient) =>
    c.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: 0, c0: 1, r1: 1, c1: 1 }, cells: [[[2, 'Amount', 0]], [[0, 10, 0]]], from: { sheet: '', r0: 0, c0: 1 } })

  test('a block pasted over a header and past a hidden row, with a formula typed meanwhile or rows inserted above', async () => {
    for (const [first, second] of [[over, formula], [formula, over]]) {
      const t = await together(first, second, FILTERED)
      expect(names(t.xml)).toEqual(['Item', 'Amount', 'Cost'])
      expect(t.xml).toContain('<f>MAX(T[Amount])</f>')
      const data = async (c: DocumentClient) => (await c.call('xlsx.block', 0, 1, 3)).rows.map((r) => r.cells.find((x) => x[0] === 1)?.[1])
      expect(await data(t.a.client)).toEqual(['3', '10'])
    }
    const insert = (c: DocumentClient) => c.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 2 })
    for (const [first, second] of [[over, insert], [insert, over]]) {
      const t = await together(first, second, FILTERED)
      expect(names(t.xml)).toEqual(['Item', 'Amount', 'Cost'])
      const col = async (c: DocumentClient) => (await c.call('xlsx.block', 0, 2, 5)).rows.map((r) => r.cells.find((x) => x[0] === 1)?.[1])
      expect(await col(t.a.client)).toEqual(['Amount', '3', '10'])
    }
  })

  test('a header renamed while another types a formula that names the column: it names it as it is called now', async () => {
    for (const [first, second] of [[rename, formula], [formula, rename]]) {
      const { xml } = await together(first, second)
      expect(xml).toContain('<f>MAX(T[Amount])</f>')
      expect(xml).not.toContain('Qty')
    }
  })

  test('a header renamed while another inserts a column in the table', async () => {
    const insert = (c: DocumentClient) => c.call('xlsx.sheetOp', 0, { op: 'insertCols', at: 1, n: 1 })
    for (const [first, second] of [[rename, insert], [insert, rename]]) {
      const { xml } = await together(first, second)
      expect(names(xml)).toEqual(['Item', 'Column4', 'Amount', 'Cost'])
      expect(xml).not.toContain('Qty')
    }
  })

  test('two headers typed alike at once: one keeps the name, the same one for both', async () => {
    const { xml } = await together((c) => type(c, 'A1', 'N'), (c) => type(c, 'C1', 'N'))
    expect(names(xml).sort()).toEqual(['N', 'N2', 'Qty'])
  })

  test('one column renamed twice at once: the references follow to the last name', async () => {
    const { xml } = await together(rename, (c) => type(c, 'B1', 'Count'))
    expect(names(xml)[1]).toBe('Count')
    expect(xml).toContain('SUM(T[Count])')
    expect(xml).not.toContain('Amount')
  })

  test('a header written as it was while another renames the column: it keeps that name, and so does a formula typed next', async () => {
    const same = async (c: DocumentClient) => {
      await type(c, 'B1', 'Qty')
      await formula(c)
    }
    for (const [first, second] of [[rename, same], [same, rename]]) {
      const { xml } = await together(first, second)
      const name = first === rename ? 'Qty' : 'Amount'
      expect(names(xml)).toEqual(['Item', name, 'Cost'])
      expect(xml).toContain(`<f>MAX(T[${name}])</f>`)
      expect(xml).not.toContain('#REF!')
    }
  })

  test('what a peer sends in place of the columns it renamed is no reason to stop', () => {
    const set = (id: string, input: string): XOp => ({ t: 'set', id, sheet: 's', cells: [{ r: 5, c: 4, input }] })
    const insert: XOp = { t: 'sheet', id: 'i', sheet: 's', op: { op: 'insertRows', at: 0, n: 1 } }
    for (const renamed of ['abc', 3, {}, [null], [{}], [{ table: 'T', from: 1, to: 'x', sheet: 's', area: null }], [{ table: 'T', from: 'Qty', to: 'x', sheet: 's' }]]) {
      const sent = { ...set('a', 'x'), renamed } as unknown as XOp
      expect(transformX(set('b', '=MAX(T[Qty])'), sent)).toEqual(set('b', '=MAX(T[Qty])'))
      expect(transformX(sent, { ...set('c', 'y'), renamed: [{ table: 'T', from: 'Qty', to: 'x', sheet: 's', area: { r0: 0, c0: 0, r1: 3, c1: 2 } }] })).toMatchObject({ id: 'a' })
      expect(transformX(sent, insert)).toMatchObject({ id: 'a', cells: [{ r: 6 }] })
    }
  })

  test('a rename undone takes back the names, also in a formula typed since by another', async () => {
    const t = await room()
    const before = await saved(t.a.client)
    await rename(t.a.client)
    await t.settled()
    await type(t.b.client, 'F6', '=MIN(T[Amount])')
    await t.settled()
    await t.a.client.call('xlsx.undo')
    await t.settled()
    const xml = await saved(t.a.client)
    expect(await saved(t.b.client)).toBe(xml)
    expect(names(xml)).toEqual(names(before))
    expect(xml).toContain('<f>MIN(T[Qty])</f>')
    expect(xml).not.toContain('Amount')
    await t.a.client.call('xlsx.redo')
    await t.settled()
    expect(await saved(t.b.client)).toBe(await saved(t.a.client))
    expect(await saved(t.a.client)).toContain('<f>MIN(T[Amount])</f>')
  })

  /** every column of the table is called what its header cell holds, in the copy and in the file it saves */
  async function agree(cs: { client: DocumentClient }[]) {
    const xml = await saved(cs[0].client)
    for (const c of cs.slice(1)) expect(await saved(c.client)).toBe(xml)
    const file = await openBook(await cs[0].client.call('save'))
    await file.load(1)
    const table = xml.slice(xml.lastIndexOf('<table '))
    const [, col, row] = /<table [^>]*?\bref="([A-Z])(\d+):/.exec(table) ?? []
    if (!col || /headerRowCount="0"/.test(table)) return xml
    const held = names(table).map((n) => n.replace(/&apos;/g, "'").replace(/&amp;/g, '&'))
    for (const [i, name] of held.entries()) {
      const c = col.charCodeAt(0) - 65 + i
      expect(await file.shown(0, Number(row) - 1, c)).toBe(name)
      const block = (await cs[0].client.call('xlsx.block', 0, Number(row) - 1, Number(row))) as any
      expect(block.rows[0]?.cells.find((x: any) => x[0] === c)?.[1]).toBe(name)
    }
    return xml
  }

  test('a rename undone after another renamed another column: each column keeps the name in its cell', async () => {
    const t = await room()
    await rename(t.a.client)
    await t.settled()
    await type(t.b.client, 'A1', 'Name')
    await t.settled()
    await t.a.client.call('xlsx.undo')
    await t.settled()
    expect(names(await agree([t.a, t.b]))).toEqual(['Name', 'Qty', 'Cost'])
    await t.a.client.call('xlsx.redo')
    await t.settled()
    expect(names(await agree([t.a, t.b]))).toEqual(['Name', 'Amount', 'Cost'])
  })

  test('a formula typed meanwhile follows the name the column really got, also for a copy that joins later', async () => {
    const t = await room()
    const c = await join(t.hub, 'Cy', t.file)
    await settle([t.a.collab, t.b.collab, c.collab])
    for (const x of [t.a, t.b, c]) x.hold()
    await type(t.b.client, 'A1', 'N')
    await sleep(30)
    await type(t.a.client, 'B1', 'N')
    await sleep(30)
    await formula(c.client)
    await sleep(30)
    for (const x of [t.a, t.b, c]) x.release()
    await settle([t.a.collab, t.b.collab, c.collab])
    const xml = await agree([t.a, t.b, c])
    expect(names(xml)).toEqual(['N', 'N2', 'Cost'])
    expect(xml).toContain('<f>MAX(T[N2])</f>')
    const late = await join(t.hub, 'Di', t.file)
    await settle([t.a.collab, late.collab])
    await agree([t.a, late])
    // and one that joins from a snapshot, whose context is of the operations as they were applied
    const upload = await DocumentClient.open(t.file, { worker: false })
    const snap = await compact(upload, { batches: t.hub.rooms.get('x')!.log })
    const sent = snap.ctx.flatMap((e) => e.ops as { renamed?: { to: string }[] }[]).flatMap((o) => o.renamed ?? [])
    expect(sent.map((x) => x.to)).toEqual(['N', 'N2'])
    upload.destroy()
  })

  test('a column deleted while another types a formula that names it: the formula reads #REF!', async () => {
    const drop = (c: DocumentClient) => c.call('xlsx.sheetOp', 0, { op: 'deleteCols', at: 1, n: 1 })
    const { xml } = await together(drop, formula)
    expect(xml).not.toContain('T[Qty]')
    expect(xml).toContain('<f>MAX(#REF!)</f>')
  })

  test('random edits of two copies with lost connections: they end alike, each column called as its header cell', async () => {
    const WORDS = ['N', 'Qty', 'Item', 'Cost', '', 'M', '12', 'x y', 'a]b']
    for (let seed = 1; seed <= 30; seed++) {
      let state = seed * 2654435761
      const rnd = (n: number) => {
        state = (Math.imul(state, 1664525) + 1013904223) >>> 0
        return (state >>> 8) % n
      }
      const t = await room()
      const two = [t.a, t.b]
      const lost = new Set<(typeof two)[number]>()
      const running: Promise<unknown>[] = []
      for (let step = 1; step <= 18; step++) {
        const x = two[rnd(2)]
        const sheetOp = (o: unknown) => x.client.call('xlsx.sheetOp', 0, o as never)
        const what = rnd(12)
        const edit =
          what < 3 ? x.client.call('xlsx.set', 0, [{ r: 0, c: rnd(4), input: WORDS[rnd(WORDS.length)] }])
          : what === 3 ? sheetOp({ op: 'clear', range: { r0: 0, c0: rnd(3), r1: rnd(2), c1: 3 } })
          : what === 4 ? sheetOp({ op: 'fill', range: { r0: 0, c0: rnd(3), r1: 0, c1: 3 }, dir: 'right' })
          : what === 5 ? sheetOp({ op: ['insertCols', 'deleteCols', 'insertRows', 'deleteRows'][rnd(4)], at: rnd(4), n: 1 })
          : what === 6 ? x.client.call('xlsx.undo')
          : what === 7 ? x.client.call('xlsx.redo')
          : what === 8 ? x.client.call('xlsx.set', 0, [{ r: 6 + rnd(3), c: rnd(3), input: `=SUM(T[${WORDS[rnd(3)]}])` }])
          : undefined
        // (refused where it is made: a header row is not deleted alone)
        if (edit) running.push(edit.catch(() => {}))
        else if (what === 9) x.hold()
        else if (what === 10) x.release()
        else lost.add((x.drop(), x))
        await sleep(rnd(3) * 8)
        if (step % 6) continue
        for (const y of two) y.release()
        for (const y of lost) y.connect()
        lost.clear()
        await Promise.all(running.splice(0))
        await t.settled()
        await agree(two)
      }
      for (const x of two) (x.collab.close(), x.client.destroy())
    }
  }, 120_000)
})

// A sheet's filter over the cells of a table (a table's own filter is not one the commands know of)
describe('a table in a filtered list: a command on a selection goes around the hidden rows and keeps its header', () => {
  const row = (r: number, item: string, qty: number, hidden = false) =>
    `<row r="${r}"${hidden ? ' hidden="1"' : ''}>${cell(`A${r}`, item)}${cell(`B${r}`, qty)}</row>`
  /** T on A1:C5, three rows of data and the totals row; the second of the data rows filtered out */
  const LIST: Spec = {
    ref: 'A1:C5',
    autoFilter: '<autoFilter ref="A1:C4"/>',
    filter: '',
    rows: `<row r="1">${cell('A1', 'Item')}${cell('B1', 'Qty')}${cell('C1', 'Cost')}</row>` + row(2, 'x', 3) + row(3, 'y', 4, true) + row(4, 'z', 1) + `<row r="5">${cell('A5', 'Total')}${cell('B5', { f: 'SUBTOTAL(109,T[Qty])' })}</row>`,
  }
  const block = async (o: Opened, col: number) => Promise.all([0, 1, 2, 3].map((r) => o.shown(0, r, col)))
  const pasting = (cells: string[]) => ({ op: 'paste', range: { r0: 0, c0: 1, r1: cells.length - 1, c1: 1 }, cells: cells.map((v) => [[/^\d+$/.test(v) ? 0 : 2, /^\d+$/.test(v) ? Number(v) : v, 0]]), from: { sheet: '', r0: 0, c0: 1 } })

  test('a formula pasted past a hidden row follows a rename in the table it lands in', () => {
    const paste: XOp = { t: 'sheet', id: 'p', sheet: 's', op: { op: 'paste', range: { r0: 0, c0: 0, r1: 1, c1: 0 }, cells: [[[0, 1, 0]], [[0, 0, 0, '[@Qty]']]], from: { sheet: 's', r0: 0, c0: 0 }, skip: [[1, 1]] } }
    // (its second line goes to row 3, the first of the table's)
    const renamed: XOp = { t: 'set', id: 'r', sheet: 's', cells: [], renamed: [{ table: 'T', from: 'Qty', to: 'Amount', sheet: 's', area: { r0: 2, c0: 0, r1: 4, c1: 2 } }] }
    expect(JSON.stringify(transformX(paste, renamed))).toContain('[@Amount]')
  })

  test('a header typed, a block pasted over the header and on, a sort, a clear', async () => {
    const o = await open(LIST)
    await o.set(0, 'B1', 'Count')
    expect(names(await part(o))).toEqual(['Item', 'Count', 'Cost'])
    const res = await op(o, pasting(['Amount', '10', '20']))
    expect(res.skipped).toEqual([[2, 2]])
    expect(res.renamed).toMatchObject([{ from: 'Count', to: 'Amount' }])
    expect(names(await part(o))).toEqual(['Item', 'Amount', 'Cost'])
    expect(await block(o, 1)).toEqual(['Amount', '10', '4', '20'])
    expect(await o.formula(0, 4, 1)).toBe('=SUBTOTAL(109,T[Amount])')
    await op(o, { op: 'sort', range: { r0: 1, c0: 0, r1: 3, c1: 2 }, col: 1, desc: true })
    expect(await block(o, 0)).toEqual(['Item', 'z', 'y', 'x'])
    await op(o, { op: 'clear', range: { r0: 0, c0: 1, r1: 3, c1: 1 } })
    expect(names(await part(o))).toEqual(['Item', 'Column1', 'Cost'])
    expect(await block(o, 1)).toEqual(['Column1', '', '4', ''])
    for (let i = 0; i < 4; i++) await undo(o)
    expect(names(await part(o))).toEqual(['Item', 'Qty', 'Cost'])
    expect(await block(o, 1)).toEqual(['Qty', '3', '4', '1'])
  })
})
