/**
 * A workbook can have tens of thousands of formats (Excel allows 65,490). Changing the format of its cells reads the
 * table of formats a few times, not once for each format that is changed (#847). The reads of its entries are counted,
 * so that the test says the same on any machine.
 */
import { describe, expect, test } from 'bun:test'
import type { FmtPatchX } from '../src/core/xlsx/editor'
import { book, openBook, unzip } from './xlsx-builder'

const X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const SHEET = 'xl/worksheets/sheet1.xml'

/** `n` cells in ten columns, each with a font and a number format of its own */
function many(n: number): Promise<Blob> {
  const list = (one: (i: number) => string) => Array.from({ length: n }, (_, i) => one(i)).join('')
  const styles =
    `<styleSheet xmlns="${X}"><numFmts count="${n}">${list((i) => `<numFmt numFmtId="${164 + i}" formatCode="0&quot; no ${i}&quot;"/>`)}</numFmts>` +
    `<fonts count="${n + 1}"><font><sz val="11"/></font>${list((i) => `<font><sz val="11"/><color rgb="FF${i.toString(16).padStart(6, '0')}"/></font>`)}</fonts>` +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders>' +
    `<cellXfs count="${n + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>${list((i) => `<xf numFmtId="${164 + i}" fontId="${i + 1}" fillId="0" borderId="0"/>`)}</cellXfs></styleSheet>`
  const row = (r: number) => `<row r="${r + 1}">${Array.from({ length: 10 }, (_, c) => `<c r="${'ABCDEFGHIJ'[c]}${r + 1}" s="${r * 10 + c + 1}"><v>${r}</v></c>`).join('')}</row>`
  return book({ sheets: [{ name: 'S', rows: Array.from({ length: n / 10 }, (_, r) => row(r)).join('') }], styles })
}

const SECTIONS = ['numFmts', 'fonts', 'fills', 'borders', 'cellXfs']

/** what `run` reads of the table of formats: entries read, for each entry the table has after it */
async function reads(engine: any, run: () => Promise<unknown>): Promise<number> {
  let n = 0
  const sections = () => engine.xlsxEd.styleEd.root.c.filter((x: any) => SECTIONS.includes(x.q))
  const counted = (list: unknown[]) => new Proxy(list, { get: (t, k, self) => (typeof k === 'string' && /^\d+$/.test(k) && n++, Reflect.get(t, k, self)) })
  const plain = new Map<unknown, unknown[]>()
  for (const x of sections()) {
    const list = x.c
    x.c = counted(list)
    plain.set(x.c, list)
  }
  await run()
  const read = n
  const entries = sections().reduce((a: number, x: any) => a + x.c.length, 0)
  // (a section entries were taken out of has another list by now)
  for (const x of sections()) x.c = plain.get(x.c) ?? x.c
  return read / entries
}

const PATCHES: [string, FmtPatchX][] = [['bold', { b: true }], ['italic', { i: true }], ['a border', { border: 'all' }], ['a number format', { numFmt: '0.000' }], ['wrapped text', { wrap: true }]]
const FEW = 12

describe('changing the format of cells that have very many formats (#847)', () => {
  test('the table of formats is read a few times, however many of them change', async () => {
    for (const n of [200, 800]) {
      const { engine } = await openBook(await many(n))
      const range = { r0: 0, c0: 0, r1: n / 10 - 1, c1: 9 }
      await engine.call('xlsx.format', [0, { r0: 0, c0: 11, r1: 0, c1: 11 }, { b: true }])
      for (const [what, patch] of PATCHES) {
        const read = await reads(engine, () => engine.call('xlsx.format', [0, range, patch]))
        expect([what, n, read < FEW ? 'a few' : read]).toEqual([what, n, 'a few'])
      }
    }
  })

  test('in a shared session too: its Undo and Redo, which carry the formats, and a change rolled back', async () => {
    for (const n of [200, 800]) {
      const { engine } = await openBook(await many(n))
      const range = { r0: 0, c0: 0, r1: n / 10 - 1, c1: 9 }
      const apply = (op: any) => engine.call('collab.xlsx.apply', [{ sheet: SHEET, ...op }]) as Promise<any>
      await apply({ t: 'fmt', id: 'a:1', range, patch: { b: true } })
      let rec = 0
      for (const [what, run] of [
        ['undo', () => apply({ t: 'revert', id: 'a:2', target: 'a:1', which: 'prev' })],
        ['redo', () => apply({ t: 'revert', id: 'a:3', target: 'a:1', which: 'next' })],
        ['a change', async () => (rec = (await apply({ t: 'fmt', id: 'a:4', range, patch: { i: true } })).rec)],
        ['rolled back', () => engine.call('collab.xlsx.revert', [rec])],
      ] as [string, () => Promise<unknown>][]) {
        const read = await reads(engine, run)
        expect([what, n, read < FEW ? 'a few' : read]).toEqual([what, n, 'a few'])
      }
    }
  })

  test('formats added after others were taken out again are those of a copy that never had them', async () => {
    const file = await many(20)
    const range = { r0: 0, c0: 0, r1: 1, c1: 9 }
    const later: FmtPatchX[] = [{ i: true, numFmt: '0.0"b"' }, { border: 'all', fill: '#00ff00' }, { numFmt: '0" no 3"', b: true }]
    const saved = async (first: FmtPatchX[]) => {
      const { engine } = await openBook(file)
      const fmt = async (id: string, patch: FmtPatchX) => ((await engine.call('collab.xlsx.apply', [{ t: 'fmt', id, sheet: SHEET, range, patch }])) as any).rec as number
      const recs: number[] = []
      for (const [i, patch] of first.entries()) recs.push(await fmt(`a:${i}`, patch))
      for (const rec of recs.reverse()) await engine.call('collab.xlsx.revert', [rec])
      for (const [i, patch] of later.entries()) await fmt(`b:${i}`, patch)
      const zip = await unzip((await engine.call('save', [])) as Blob)
      return [await zip.text('xl/styles.xml'), await zip.text(SHEET)]
    }
    expect(await saved([{ b: true, numFmt: '0.0"a"' }, { border: 'all', fill: '#ff0000' }, { i: true }])).toEqual(await saved([]))
  })

  test('of two number formats with one code, or one number, the first is taken', async () => {
    const codes = [[170, '0.0'], [171, '0.0'], [173, '0.00'], [172, '0.000'], [172, '0.00']]
    const styles =
      `<styleSheet xmlns="${X}"><numFmts count="5">${codes.map(([id, code]) => `<numFmt numFmtId="${id}" formatCode="${code}"/>`).join('')}</numFmts>` +
      '<fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf numFmtId="172"/></cellXfs></styleSheet>'
    const { engine } = await openBook(await book({ sheets: [{ name: 'S', rows: '<row r="1"><c r="A1" s="1"><v>1</v></c></row>' }], styles }))
    const apply = (op: any) => engine.call('collab.xlsx.apply', [{ sheet: SHEET, ...op }])
    /** the number of the format A1 has in the file saved */
    const number = async () => {
      const zip = await unzip((await engine.call('save', [])) as Blob)
      const s = Number(/<c r="A1" s="(\d+)"/.exec(await zip.text(SHEET))![1])
      return [...(await zip.text('xl/styles.xml')).split('<cellXfs')[1].matchAll(/<xf[^>]*?numFmtId="(\d+)"|<xf/g)][s][1]
    }
    await apply({ t: 'fmt', id: 'a:1', range: { r0: 0, c0: 0, r1: 0, c1: 0 }, patch: { numFmt: '0.0' } })
    expect(await number()).toBe('170')
    // (what goes back is the code: that of the first 172, not the other one, which 173 has too)
    await apply({ t: 'revert', id: 'a:2', target: 'a:1', which: 'prev' })
    expect(await number()).toBe('172')
  })
})
