import { describe, expect, test } from 'bun:test'
import { book, openBook } from './xlsx-builder'
import type { FmtBlock, Range } from '../src/core/xlsx/types'

/** xf 1: bold, blue fill; 2: italic, red; 3: a bottom border */
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><i/><sz val="11"/><color rgb="FFFF0000"/><name val="Calibri"/></font></fonts>' +
  '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0000FF"/></patternFill></fill></fills>' +
  '<borders count="2"><border/><border><bottom style="thin"/></border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>' +
  '<cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="1"/></cellXfs></styleSheet>'

const t = (ref: string, v: string, s: number) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t>${v}</t></is></c>`
const R = (r0: number, c0: number, r1 = r0, c1 = c0): Range => ({ r0, c0, r1, c1 })
const ALL_ROWS = 1_048_575

async function open(rows: string, head = '') {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows, head }], styles: STYLES }))
  const call = (name: string, ...args: unknown[]) => (o.engine.call as (n: string, a: unknown[]) => Promise<any>)(name, args)
  return {
    ...o,
    /** paint format: the formats of `from`, given to `to` */
    async paint(from: Range, to: Range) {
      const block: FmtBlock = await call('xlsx.formats', 0, from)
      await call('xlsx.format', 0, to, { block })
    },
    call,
    /** the style index of each cell of a column, over `n` rows */
    async styles(c: number, n: number) {
      const b = await call('xlsx.block', 0, 0, n)
      return Array.from({ length: n }, (_, r) => {
        const row = b.rows.find((x: any) => x.r === r)
        return row?.cells.find((x: any) => x[0] === c)?.[2] ?? row?.s ?? 0
      })
    },
  }
}

const source = `<row r="1">${t('A1', 'head', 1)}</row><row r="2">${t('A2', 'body', 2)}</row><row r="3">${t('A3', 'total', 3)}</row>`

describe('paint format from several cells (#718)', () => {
  test('cell by cell, repeated over a larger range, as one step of Undo', async () => {
    const o = await open(source)
    await o.paint(R(0, 0, 1, 0), R(0, 2, 1, 2))
    expect(await o.styles(2, 3)).toEqual([1, 2, 0])
    await o.paint(R(0, 0, 2, 0), R(0, 3, 5, 3))
    expect(await o.styles(3, 7)).toEqual([1, 2, 3, 1, 2, 3, 0])
    await o.call('xlsx.undo')
    expect(await o.styles(3, 6)).toEqual([0, 0, 0, 0, 0, 0])
    await o.call('xlsx.redo')
    expect(await o.styles(3, 6)).toEqual([1, 2, 3, 1, 2, 3])
  })

  test('the empty cells of the block take their formats too: those of their row and column', async () => {
    const o = await open(source + '<row r="4" s="2" customFormat="1"/>' + `<row r="6">${t('C6', 'had', 1)}</row>`)
    await o.paint(R(0, 0, 4, 0), R(1, 2, 5, 2))
    // (the row of its own shows in the block's fourth line, and C6, which had a format, takes the fifth: none)
    expect(await o.styles(2, 7)).toEqual([0, 1, 2, 3, 2, 0, 0])
    // and an empty place painted on a formatted cell takes its format away
    await o.paint(R(20, 0), R(1, 2))
    expect((await o.styles(2, 3))[1]).toBe(0)
  })

  test('rows a filter hides are not of the block, and not painted over', async () => {
    const o = await open(source)
    await o.call('xlsx.sheetOp', 0, { op: 'filter', range: R(0, 0, 2, 0) })
    await o.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 0, shown: ['total'] })
    await o.paint(R(0, 0, 2, 0), R(0, 2, 3, 2))
    expect(await o.styles(2, 4)).toEqual([1, 0, 3, 1])
  })

  test('whole columns: the column’s own format, and the cells that differ from it', async () => {
    const o = await open(`<row r="1">${t('A1', 'head', 1)}<c r="C1"/></row><row r="9">${t('C9', 'x', 0)}</row>`, '<cols><col min="1" max="1" width="12" style="2" customWidth="1"/></cols>')
    await o.paint(R(0, 0, ALL_ROWS, 0), R(0, 2, ALL_ROWS, 2))
    // A2 is empty and italic as its column is; C9 had a cell, and takes the column's format
    expect(await o.styles(2, 3)).toEqual([1, 0, 0])
    expect((await o.styles(2, 9))[8]).toBe(2)
    const xml = await (await (await import('../src/core/zip')).ZipArchive.open(new (await import('../src/core/source')).BlobSource((await o.call('save')) as Blob))).text('xl/worksheets/sheet1.xml')
    expect(xml).toMatch(/<col min="3" max="3"[^>]*style="2"/)
  })

  test('one cell on a whole column is its column’s format, as before', async () => {
    const o = await open(source)
    await o.paint(R(0, 0), R(0, 2, ALL_ROWS, 2))
    await o.call('xlsx.set', 0, [{ r: 40, c: 2, input: 'late' }])
    expect((await o.styles(2, 41))[40]).toBe(1)
  })

  test('a block said by a peer that is none of this workbook’s is read as no format, and nothing is no block', async () => {
    const o = await open(source)
    await o.call('xlsx.format', 0, R(0, 2, 1, 2), { block: { xfs: [[99], ['x']] } })
    expect(await o.styles(2, 2)).toEqual([0, 0])
    await expect(o.call('xlsx.format', 0, R(0, 2), { block: { xfs: [] } })).rejects.toThrow()
  })
})
