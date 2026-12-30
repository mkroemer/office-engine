import { describe, expect, test } from 'bun:test'
import { bareDocx, para } from './docx-builder'
import { caret, load, looks, paras, tableAt } from './docx-table-harness'

const style = (id: string, inner: string, extra = '') => `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/>${extra}${inner}</w:style>`
const line = (side: string, color = '000000', sz = 4) => `<w:${side} w:val="single" w:sz="${sz}" w:space="0" w:color="${color}"/>`
const cond = (type: string, o: { pPr?: string; rPr?: string; tcPr?: string }) => `<w:tblStylePr w:type="${type}">${o.pPr ? `<w:pPr>${o.pPr}</w:pPr>` : ''}${o.rPr ? `<w:rPr>${o.rPr}</w:rPr>` : ''}<w:tblPr/>${o.tcPr ? `<w:tcPr>${o.tcPr}</w:tcPr>` : ''}</w:tblStylePr>`
const shd = (fill: string) => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`
const look = (o: Partial<Record<'firstRow' | 'lastRow' | 'firstColumn' | 'lastColumn' | 'noHBand' | 'noVBand', 0 | 1>>) =>
  `<w:tblLook ${Object.entries({ firstRow: 0, lastRow: 0, firstColumn: 0, lastColumn: 0, noHBand: 1, noVBand: 1, ...o }).map(([k, v]) => `w:${k}="${v}"`).join(' ')}/>`
const tbl = (styleId: string, rows: string[][], tblLook = look({ firstRow: 1 }), tcPr: (r: number, c: number) => string = () => '', tblPr = '') =>
  `<w:tbl><w:tblPr><w:tblStyle w:val="${styleId}"/>${tblPr}<w:tblW w:w="0" w:type="auto"/>${tblLook}</w:tblPr><w:tblGrid>${rows[0].map(() => `<w:gridCol w:w="${Math.floor(9360 / rows[0].length)}"/>`).join('')}</w:tblGrid>${rows.map((r, ri) => `<w:tr>${r.map((t, c) => `<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/>${tcPr(ri, c)}</w:tcPr>${para(t)}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`

const open = async (body: string, styles: string, parts = {}) => load(await bareDocx(body + para('z'), { styles, ...parts }))

describe('what a table style gives to a part of a table (#753)', () => {
  const lines = style('Lines', cond('firstRow', { pPr: '<w:jc w:val="center"/>', rPr: '<w:b/>', tcPr: `<w:tcBorders><w:bottom w:val="single" w:sz="12" w:space="0" w:color="FF0000"/></w:tcBorders>${shd('DDEEFF')}<w:vAlign w:val="bottom"/><w:tcMar><w:left w:w="200" w:type="dxa"/></w:tcMar>` }))

  test('lines, alignment, margins and vertical alignment of the first row', async () => {
    const d = await open(tbl('Lines', [['Head', 'b'], ['c', 'd']]), lines)
    const t = tableAt(d.blocks)
    const [[head, next]] = [t.rows[0].cells]
    expect(head.shd).toBe('#ddeeff')
    expect(head.borders.b).toBe('1.5pt solid #ff0000')
    // the cell below shares the line
    expect(t.rows[1].cells[0].borders.t).toBe('1.5pt solid #ff0000')
    expect(head.vAlign).toBe('bottom')
    expect(head.pad).toEqual([0, 5.4, 0, 10])
    expect(next.borders.r).toBeUndefined()
    expect(paras(t)[0][0].ps.align).toBe('center')
    expect((paras(t)[0][0].runs[0] as any).s.b).toBe(true)
    expect(paras(t)[1][0].ps.align).toBeUndefined()
    d.close()
  })

  test('the order: whole table, bands, first column, first row, corner, then the cell', async () => {
    const all = style(
      'All',
      cond('wholeTable', { tcPr: shd('000001') }) +
        cond('band1Horz', { tcPr: shd('000002') }) +
        cond('firstCol', { tcPr: shd('000003') }) +
        cond('firstRow', { tcPr: shd('000004') }) +
        cond('nwCell', { tcPr: shd('000005') }),
    )
    const d = await open(tbl('All', [['a', 'b'], ['c', 'd'], ['e', 'f'], ['g', 'h']], look({ firstRow: 1, firstColumn: 1, noHBand: 0 }), (r, c) => (r === 3 && c === 1 ? shd('000006') : '')), all)
    expect(tableAt(d.blocks).rows.map((r) => r.cells.map((c) => c.shd))).toEqual([
      ['#000005', '#000004'],
      ['#000003', '#000002'],
      ['#000003', '#000001'],
      ['#000003', '#000006'],
    ])
    d.close()
  })

  test('no line in one cell does not take away its neighbour’s', async () => {
    const s = style(
      'Nil',
      `<w:tblPr><w:tblBorders>${line('insideH', '111111')}</w:tblBorders></w:tblPr>` + cond('firstRow', { tcPr: `<w:tcBorders><w:bottom w:val="nil"/></w:tcBorders>` }),
    )
    const d = await open(tbl('Nil', [['a', 'b'], ['c', 'd']]), s)
    const t = tableAt(d.blocks)
    expect(t.rows[0].cells.map((c) => c.borders.b)).toEqual(['none', 'none'])
    expect(t.rows[1].cells.map((c) => c.borders.t)).toEqual(['0.5pt solid #111111', '0.5pt solid #111111'])
    d.close()
  })

  test('lines inside a part, and at its edges; a band of two rows; nil over an earlier part', async () => {
    const s = style(
      'Band',
      `<w:tblPr><w:tblStyleRowBandSize w:val="2"/><w:tblBorders>${line('top', '111111')}${line('bottom', '111111')}${line('insideH', '111111')}${line('insideV', '111111')}</w:tblBorders></w:tblPr>` +
        cond('band1Horz', { tcPr: `<w:tcBorders>${line('top', 'AA0000')}${line('bottom', 'AA0000')}<w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tcBorders>` }),
    )
    const d = await open(tbl('Band', [['a', 'b'], ['c', 'd'], ['e', 'f'], ['g', 'h']], look({ noHBand: 0 })), s)
    const rows = tableAt(d.blocks).rows
    const red = '0.5pt solid #aa0000'
    expect([rows[0].cells[0].borders.t, rows[0].cells[0].borders.b, rows[1].cells[0].borders.b]).toEqual([red, 'none', red])
    expect([rows[0].cells[0].borders.r, rows[2].cells[0].borders.r]).toEqual(['none', '0.5pt solid #111111'])
    expect(rows[2].cells[0].borders.t).toBe(red)
    d.close()
  })

  test('a style based on another, one that is missing, one without conditions, and hostile band sizes', async () => {
    const base = style('Base', cond('firstRow', { tcPr: shd('ABCDEF') }))
    const child = style('Child', cond('firstRow', { rPr: '<w:i/>' }), '<w:basedOn w:val="Base"/>')
    const d = await open(tbl('Child', [['a'], ['b']]) + para('') + tbl('Gone', [['a'], ['b']]), base + child)
    expect(tableAt(d.blocks).rows[0].cells[0].shd).toBe('#abcdef')
    expect((paras(tableAt(d.blocks))[0][0].runs[0] as any).s.i).toBe(true)
    expect(tableAt(d.blocks, 1).rows[0].cells[0].shd).toBeUndefined()
    d.close()
    for (const size of ['0', '-3', '999999999999', 'x']) {
      const h = style('H', cond('band1Horz', { tcPr: shd('FF0000') }) + cond('band2Horz', { tcPr: shd('00FF00') }), `<w:tblPr><w:tblStyleRowBandSize w:val="${size}"/></w:tblPr>`)
      const e = await open(tbl('H', [['a'], ['b'], ['c']], look({ noHBand: 0 })), h)
      expect(tableAt(e.blocks).rows[0].cells[0].shd).toBe('#ff0000')
      e.close()
    }
  })

  test('the older w:tblLook bit mask', async () => {
    const d = await open(tbl('Lines', [['Head'], ['x']], '<w:tblLook w:val="0020"/>'), lines)
    expect(tableAt(d.blocks).rows[0].cells[0].shd).toBe('#ddeeff')
    d.close()
  })
})

/** the table after each command shows what the saved file shows when it is opened again */
async function same(d: Awaited<ReturnType<typeof load>>) {
  await d.settle()
  const again = await d.reopen()
  const now = tableAt(d.blocks) ? looks(tableAt(d.blocks)) : null
  expect(now).toEqual(tableAt(again.blocks) ? looks(tableAt(again.blocks)) : null)
  again.close()
  return now!
}

describe('after a command the page shows what the saved file shows (#859)', () => {
  const styles =
    style(
      'Grid4',
      `<w:tblPr><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => line(s, '999999')).join('')}</w:tblBorders></w:tblPr>` +
        cond('firstRow', { pPr: '<w:jc w:val="center"/>', rPr: '<w:b/><w:color w:val="FFFFFF"/>', tcPr: `${shd('0000FF')}<w:tcBorders>${line('bottom', 'FF0000', 12)}</w:tcBorders>` }) +
        cond('lastRow', { rPr: '<w:i/>' }) +
        cond('firstCol', { rPr: '<w:b/>' }) +
        cond('band1Horz', { tcPr: shd('EEEEEE') }),
    ) + style('TableGrid', `<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => line(s)).join('')}</w:tblBorders></w:tblPr>`)
  const rows = [['Month', 'v'], ['r1', '1'], ['r2', '2'], ['r3', '3'], ['r4', '4']]
  const body = () => tbl('Grid4', rows, look({ firstRow: 1, firstColumn: 1, lastRow: 1, noHBand: 0 }))

  const commands: [string, string, Parameters<Awaited<ReturnType<typeof load>>['ed']['tableOp']>[0]][] = [
    ['a row below the first', '0.0.0.0', 'rowBelow'],
    ['a row above the first', '0.0.0.0', 'rowAbove'],
    ['a row below a middle one', '0.2.0.0', 'rowBelow'],
    ['a row below the last', '0.4.0.0', 'rowBelow'],
    ['the first row deleted', '0.0.0.0', 'delRow'],
    ['a middle row deleted', '0.2.0.0', 'delRow'],
    ['the last row deleted', '0.4.0.0', 'delRow'],
    ['a column at the left', '0.1.0.0', 'colLeft'],
    ['a column at the right', '0.1.1.0', 'colRight'],
    ['the first column deleted', '0.1.0.0', 'delCol'],
  ]
  for (const [name, pa, kind] of commands)
    test(name, async () => {
      const d = await open(body(), styles)
      const was = looks(tableAt(d.blocks))
      d.ed.input.lastSel = caret(pa)
      d.ed.tableOp(kind)
      await same(d)
      d.ed.undo()
      await d.settle()
      expect(looks(tableAt(d.blocks))).toEqual(was)
      await same(d)
      d.ed.redo()
      await same(d)
      d.close()
    })

  test('merged and split cells, lines and a fill the user sets', async () => {
    const d = await open(body(), styles)
    d.ed.input.lastSel = { a: { pa: '0.0.0.0', o: 0 }, f: { pa: '0.1.1.0', o: 0 } }
    expect(d.ed.mergeCells()).toBe(true)
    await same(d)
    d.ed.input.lastSel = caret('0.0.0.0')
    d.ed.mergeCells()
    await same(d)
    d.ed.input.lastSel = caret('0.2.0.0')
    d.ed.setCellBorders('outer', '1.5pt solid #00ff00')
    await same(d)
    d.ed.setCellShade('#123456')
    await same(d)
    d.ed.tableOp('rowAbove')
    await same(d)
    d.ed.input.lastSel = caret('0.0.0.0')
    d.ed.tableOp('delRow')
    await same(d)
    d.close()
  })

  test('a new table takes the spacing and the lines of the table style from the start', async () => {
    const d = await open('', styles, { pPrDefault: '<w:spacing w:after="160" w:line="259" w:lineRule="auto"/>' })
    d.ed.input.lastSel = caret('0')
    d.ed.insertTable(3, 3)
    const now = await same(d)
    expect(now[1][1].ps[0]!.after).toBe(0)
    expect(now[1][1].ps[0]!.line).toBe(1)
    d.ed.tableOp('rowBelow')
    await same(d)
    d.close()
  })
})
