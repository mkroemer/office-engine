import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import type { XlsxEditResult } from '../src/core/xlsx/types'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { book } from './xlsx-builder'

/** xf 1: wrapped; 2: font of 24 pt */
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><sz val="24"/><name val="Calibri"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders>' +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyAlignment="1"><alignment wrapText="1"/></xf><xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1"/></cellXfs></styleSheet>'

const t = (ref: string, v: string, s = 0) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t>${v}</t></is></c>`
/** a row as LibreOffice writes one: a height that nobody set by hand */
const auto = (r: number, cells: string, ht = 45) => `<row r="${r}" ht="${ht}" customHeight="false">${cells}</row>`
const hand = (r: number, cells: string) => `<row r="${r}" ht="45" customHeight="1">${cells}</row>`

async function open(rows: string, head = '', tail = '') {
  const engine = new Engine(() => {})
  await engine.open(await book({ sheets: [{ name: 'S', rows, head, tail }], styles: STYLES }), {})
  const call = (name: string, ...args: unknown[]) => (engine.call as (n: string, a: unknown[]) => Promise<any>)(name, args)
  return {
    set: (r: number, c: number, input: string): Promise<XlsxEditResult> => call('xlsx.set', 0, [{ r, c, input }]),
    format: (r: number, c: number, patch: object): Promise<XlsxEditResult> => call('xlsx.format', 0, { r0: r, c0: c, r1: r, c1: c }, patch),
    op: (op: object): Promise<XlsxEditResult> => call('xlsx.sheetOp', 0, op),
    undo: () => call('xlsx.undo'),
    redo: () => call('xlsx.redo'),
    /** what the saved file says of the height of each row: '' for nothing */
    async heights() {
      const xml = await (await ZipArchive.open(new BlobSource((await call('save')) as Blob))).text('xl/worksheets/sheet1.xml')
      const out: Record<number, string> = {}
      for (const [, r, attrs] of xml.matchAll(/<row r="(\d+)"([^>]*?)\/?>/g)) {
        const ht = / ht="([^"]*)"/.exec(attrs)?.[1]
        out[Number(r)] = ht === undefined ? '' : / customHeight="(1|true)"/.test(attrs) ? `${ht} by hand` : ht
      }
      return out
    }
  }
}

describe('a height nobody set by hand follows what the row holds (#726)', () => {
  test('Wrap text writes none, and takes the measured one; one set by hand stays; Undo puts it back', async () => {
    const o = await open(`<row r="1">${t('A1', 'alpha beta')}</row>` + auto(2, t('A2', 'alpha beta'), 15) + hand(3, t('A3', 'alpha beta')))
    for (const r of [0, 1, 2]) await o.format(r, 0, { wrap: true })
    expect(await o.heights()).toEqual({ 1: '', 2: '', 3: '45 by hand' })
    for (let i = 0; i < 3; i++) await o.undo()
    expect(await o.heights()).toEqual({ 1: '', 2: '15', 3: '45 by hand' })
  })

  test('a text typed into a wrapped cell, and one taken out; a plain cell beside it says nothing of the height', async () => {
    const o = await open(auto(1, t('A1', 'alpha beta gamma delta', 1)) + auto(2, t('A2', 'x', 1)) + hand(3, t('A3', 'x', 1)) + auto(4, t('A4', 'x', 1) + t('B4', 'y')))
    await o.set(0, 0, 'a')
    await o.set(1, 0, '')
    await o.set(2, 0, 'a')
    await o.set(3, 1, 'another')
    expect(await o.heights()).toEqual({ 1: '', 2: '', 3: '45 by hand', 4: '45' })
    await o.undo()
    await o.undo()
    await o.undo()
    await o.undo()
    expect(await o.heights()).toEqual({ 1: '45', 2: '45', 3: '45 by hand', 4: '45' })
    for (let i = 0; i < 4; i++) await o.redo()
    expect(await o.heights()).toEqual({ 1: '', 2: '', 3: '45 by hand', 4: '45' })
  })

  test('a font size, of a cell with nothing too; a fill takes nothing', async () => {
    const o = await open(auto(1, t('A1', 'x')) + auto(2, '<c r="A2" s="2"/>') + auto(3, t('A3', 'x', 1)))
    await o.format(0, 0, { sz: 20 })
    await o.format(1, 0, { sz: 11 })
    await o.format(2, 0, { fill: '#ff0000' })
    expect(await o.heights()).toEqual({ 1: '', 2: '', 3: '45' })
  })

  test('a column made wider or narrower takes it from the rows with a wrapped cell there', async () => {
    const o = await open(auto(1, t('A1', 'alpha beta', 1)) + auto(2, t('A2', 'plain')) + hand(3, t('A3', 'alpha', 1)) + auto(4, t('B4', 'alpha', 1)))
    await o.op({ op: 'colWidth', c0: 0, c1: 0, px: 400 })
    expect(await o.heights()).toEqual({ 1: '', 2: '45', 3: '45 by hand', 4: '45' })
    await o.undo()
    expect(await o.heights()).toEqual({ 1: '45', 2: '45', 3: '45 by hand', 4: '45' })
    // hidden and shown again, a column is as wide as it was
    await o.op({ op: 'hideCols', a: 0, b: 0, hidden: true })
    await o.op({ op: 'hideCols', a: 0, b: 0, hidden: false })
    expect((await o.heights())[1]).toBe('45')
  })

  test('a paste, a fill, clear and sort', async () => {
    const o = await open(auto(1, t('A1', 'long text of words', 1)) + auto(2, t('A2', 'x', 1)) + auto(3, t('A3', 'b', 1)) + auto(4, t('A4', 'a', 1)) + auto(5, t('A5', 'x', 1)))
    await o.op({ op: 'fill', range: { r0: 0, c0: 0, r1: 1, c1: 0 }, dir: 'down' })
    await o.op({ op: 'sort', range: { r0: 2, c0: 0, r1: 3, c1: 0 }, col: 0 })
    await o.op({ op: 'clear', range: { r0: 4, c0: 0, r1: 4, c1: 0 } })
    expect(await o.heights()).toEqual({ 1: '45', 2: '', 3: '', 4: '', 5: '' })
  })

  test('two lines typed in a cell: no height is written, but where the sheet’s default was set by hand', async () => {
    const o = await open(`<row r="1">${t('A1', 'x')}</row>` + auto(2, t('A2', 'x'), 15))
    await o.set(0, 0, 'one\ntwo')
    await o.set(1, 0, 'one\ntwo')
    expect(await o.heights()).toEqual({ 1: '', 2: '' })
    const set = await open(`<row r="1">${t('A1', 'x')}</row>`, '<sheetFormatPr defaultRowHeight="15" customHeight="1"/>')
    await set.set(0, 0, 'one\ntwo')
    expect((await set.heights())[1]).toEndWith('by hand')
  })
})

describe('the rule is where the cells of a row change, whatever changes them (#726)', () => {
  const long = 'alpha beta gamma delta'

  test('a merge that clears a wrapped text, or takes it into a merged cell, and taking one apart', async () => {
    const o = await open(auto(1, t('A1', 'x') + t('B1', long, 1)) + auto(2, t('A2', long, 1)) + auto(3, t('A3', 'x') + t('B3', 'y')) + auto(4, t('A4', long, 1)), '')
    for (const r of [0, 1, 2]) await o.op({ op: 'merge', range: { r0: r, c0: 0, r1: r, c1: 1 } })
    expect(await o.heights()).toEqual({ 1: '', 2: '', 3: '45', 4: '45' })
    for (let i = 0; i < 3; i++) await o.undo()
    expect(await o.heights()).toEqual({ 1: '45', 2: '45', 3: '45', 4: '45' })
    for (let i = 0; i < 3; i++) await o.redo()
    expect(await o.heights()).toEqual({ 1: '', 2: '', 3: '45', 4: '45' })
    const merged = await open(auto(1, t('A1', long, 1)), '', '<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>')
    await merged.op({ op: 'unmerge', range: { r0: 0, c0: 0, r1: 0, c1: 1 } })
    expect(await merged.heights()).toEqual({ 1: '' })
  })

  test('a column deleted with the text, and one deleted under a merged cell; Undo and Redo', async () => {
    const o = await open(auto(1, t('A1', 'x') + t('B1', long, 1)) + auto(2, t('A2', long, 1) + t('B2', 'x')) + auto(3, t('B3', 'plain')) + hand(4, t('B4', long, 1)))
    await o.op({ op: 'deleteCols', at: 1, n: 1 })
    expect(await o.heights()).toEqual({ 1: '', 2: '45', 3: '45', 4: '45 by hand' })
    await o.undo()
    expect(await o.heights()).toEqual({ 1: '45', 2: '45', 3: '45', 4: '45 by hand' })
    await o.redo()
    expect(await o.heights()).toEqual({ 1: '', 2: '45', 3: '45', 4: '45 by hand' })
    const merged = await open(auto(1, t('A1', long, 1)), '', '<mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells>')
    await merged.op({ op: 'deleteCols', at: 1, n: 2 })
    expect(await merged.heights()).toEqual({ 1: '' })
  })

  test('a text cut and pasted elsewhere leaves its row, and the one it comes to', async () => {
    const o = await open(auto(1, t('A1', long, 1)) + auto(2, t('A2', 'x', 1)))
    await o.op({ op: 'paste', range: { r0: 1, c0: 0, r1: 1, c1: 0 }, cells: [[[2, long, 1]]], from: { sheet: 'xl/worksheets/sheet1.xml', r0: 0, c0: 0 }, moved: true, clears: true })
    expect(await o.heights()).toEqual({ 1: '', 2: '' })
  })
})

test('a restyle of many rows in a sheet of many merged cells takes time that grows with them, not with their square (#726)', async () => {
  const time = async (n: number) => {
    const rows = Array.from({ length: n }, (_, i) => auto(i + 1, t(`A${i + 1}`, 'words', 1))).join('')
    const merges = `<mergeCells count="${n}">${Array.from({ length: n }, (_, i) => `<mergeCell ref="C${i + 1}:D${i + 1}"/>`).join('')}</mergeCells>`
    const engine = new Engine(() => {})
    await engine.open(await book({ sheets: [{ name: 'S', rows, tail: merges }], styles: STYLES }), {})
    const call = (name: string, ...args: unknown[]) => (engine.call as (x: string, a: unknown[]) => Promise<unknown>)(name, args)
    let best = Infinity
    for (let i = 0; i < 3; i++) {
      const from = performance.now()
      await call('xlsx.format', 0, { r0: 0, c0: 0, r1: n - 1, c1: 0 }, { b: i % 2 === 0 })
      best = Math.min(best, performance.now() - from)
      await call('xlsx.undo')
    }
    return best
  }
  await time(2500)
  const small = await time(2500)
  // 8 times the rows and merged cells: some 8 times the time when it grows with them, over 60 with their square
  expect((await time(20_000)) / small).toBeLessThan(24)
}, 120_000)

describe('heights are taken away, as AutoFit does (#721)', () => {
  const take = { op: 'rowHeight', r0: 0, r1: 1_048_575 }

  test('of every row that is shown, in one step; a hidden row keeps its own, Undo and Redo', async () => {
    const hidden = `<row r="3" ht="45" customHeight="1" hidden="1">${t('A3', 'x')}</row>`
    const o = await open(hand(1, t('A1', 'x')) + auto(2, t('A2', 'x')) + hidden + hand(9000, ''))
    const was = await o.heights()
    await o.op(take)
    expect(await o.heights()).toEqual({ 1: '', 2: '', 3: '45 by hand' })
    await o.undo()
    expect(await o.heights()).toEqual(was)
    await o.redo()
    expect(await o.heights()).toEqual({ 1: '', 2: '', 3: '45 by hand' })
  })

  test('where no row has one there is no step, and what can be redone stays', async () => {
    const o = await open(`<row r="1">${t('A1', 'x')}</row>`)
    await o.set(0, 0, 'y')
    await o.undo()
    const res = await o.op(take)
    expect(res.step).toBeUndefined()
    expect((res as any).history).toEqual({ undo: 0, redo: 1 })
  })

  test('a row of no height is hidden, and keeps it', async () => {
    const zero = `<row r="2" ht="0" customHeight="1">${t('A2', 'x')}</row>`
    const o = await open(hand(1, t('A1', 'x')) + zero + hand(3, t('A3', 'x')))
    await o.op(take)
    expect(await o.heights()).toEqual({ 1: '', 2: '0 by hand', 3: '' })
    await o.undo()
    expect(await o.heights()).toEqual({ 1: '45 by hand', 2: '0 by hand', 3: '45 by hand' })
  })

  test('where rows without an element are hidden (zeroHeight), a row that is nothing but its height keeps it', async () => {
    const head = '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>'
    const o = await open(hand(1, t('A1', 'x')) + '<row r="2" ht="30" customHeight="1"/>' + hand(3, t('A3', 'x')), head)
    await o.op(take)
    expect(await o.heights()).toEqual({ 1: '', 2: '30 by hand', 3: '' })
  })
})
