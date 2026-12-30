/** cells copied, brought through many changes at once: as through each on its own, at a cost that does not grow with them */
import { describe, expect, test } from 'bun:test'
import { book, openBook, rows } from './xlsx-builder'
import { COPY_CHANGES, carriedCopy, carryCut, copiedBlock, cutEdited, noteChange, pendingCut, type CopyChanges, type PendingCut } from '../src/core/xlsx/clip'
import type { ClipCell, XlsxEditResult } from '../src/core/xlsx/types'

const sheets = [{ path: 's1', name: 'S' }]
const none = (): CopyChanges => ({ list: [], sealed: 0 })
const carried = (copy: PendingCut, changes: CopyChanges) => {
  const turns = carriedCopy(copy, changes.list)
  for (;;) {
    const next = turns.next()
    if (next.done) return next.value
  }
}
const column = (n: number, formula: (i: number) => string) =>
  copiedBlock({ text: '', sheet: 's1', range: { r0: 0, c0: 0, r1: n - 1, c1: 0 }, cells: Array.from({ length: n }, (_, i): ClipCell[] => [[3, '', 0, formula(i)]]) }, 'S')
const shift = (at: number, n: number, more: Partial<XlsxEditResult> = {}) =>
  ({ res: { relocated: { kind: 'shift' as const, sheet: 's1', axis: 'row' as const, at, n }, ...more }, sheets })
const formulas = (c: PendingCut) => c.cells.map((r) => r[0]![3])

describe('the changes noted for cells copied', () => {
  test('rows that others put in one after another, or take out, are kept as one change', () => {
    const changes = none()
    for (let i = 0; i < 50; i++) noteChange(changes, shift(2 + i, 1, { remote: true }))
    for (let i = 0; i < 20; i++) noteChange(changes, shift(1, -1, { remote: true }))
    expect(changes.list.map((x) => x.res.relocated)).toEqual([expect.objectContaining({ at: 2, n: 50 }), expect.objectContaining({ at: 1, n: -20 })])
  })

  test('an Undo takes the last one back, unless someone else changed cells since', () => {
    const changes = none()
    noteChange(changes, shift(0, 1))
    noteChange(changes, shift(0, -1, { undone: true }))
    expect(changes.list).toEqual([])
    noteChange(changes, shift(0, 1))
    noteChange(changes, { res: { remote: true }, sheets })
    noteChange(changes, shift(0, -1, { undone: true }))
    expect(changes.list.length).toBe(2)
  })

  test(`past ${COPY_CHANGES} of them the cells are told no longer`, () => {
    const changes = none()
    for (let i = 0; i <= COPY_CHANGES; i++) noteChange(changes, shift(i * 3, 1, { remote: true }))
    expect([changes.lost, changes.list.length]).toEqual([true, 0])
    expect(noteChange(changes, shift(0, 1))).toBe(false)
  })
})

test('many changes at once give what one after another gives', async () => {
  let seed = 7
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  const L = 'ABCDEFGH'
  const ref = () => (rnd(3) === 0 ? '$' : '') + L[rnd(8)] + (rnd(3) === 0 ? '$' : '') + (1 + rnd(8))
  const term = () => {
    const p = ['', '', '', 'S!', 'Other!'][rnd(5)]
    return p + [ref() + ':' + ref(), L[rnd(8)] + ':' + L[rnd(8)], 1 + rnd(8) + ':' + (1 + rnd(8)), ref(), ref()][rnd(5)]
  }
  for (let round = 0; round < 60; round++) {
    const grid = () => Array.from({ length: 6 }, () => Array.from({ length: 6 }, () => ({ f: `SUM(${term()},${term()})`, v: 0 })))
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid()) }, { name: 'Other', rows: rows(grid()) }] }))
    await o.load(1)
    const call = (m: string, ...a: any[]) => o.engine.call(m as any, a as any) as Promise<any>
    let list = (o.info.xlsx!.sheets as { path: string; name: string }[]).map((x) => ({ path: x.path, name: x.name }))
    const [r0, c0] = [rnd(4), rnd(4)]
    const copy = copiedBlock(await call('xlsx.copy', 0, { r0, c0, r1: r0 + rnd(3), c1: c0 + rnd(3) }), 'S')
    let one = copy
    const changes = none()
    for (let k = 0, n = 1 + rnd(8); k < n; k++) {
      const [si, kind] = [rnd(list.length), rnd(10)]
      let res: XlsxEditResult | null
      try {
        if (kind < 5) res = await call('xlsx.sheetOp', si, { op: ['insertRows', 'deleteRows', 'insertCols', 'deleteCols'][rnd(4)], at: rnd(8), n: 1 + rnd(3) })
        else if (kind === 5) res = await call('xlsx.bookOp', { op: 'rename', index: si, name: `N${rnd(1000)}` })
        else if (kind === 6) res = await call('xlsx.bookOp', { op: 'delete', index: si })
        else res = await call(kind < 9 ? 'xlsx.undo' : 'xlsx.redo')
      } catch {
        continue
      }
      if (!res) continue
      // (some of them as if someone else had made them: those are never taken back, and are merged)
      const made = rnd(4) === 0 ? { ...res, remote: true } : res
      if (made.relocated || made.renamed || made.sheets || made.remote) one = cutEdited(one, made, list)
      noteChange(changes, { res: made, sheets: list })
      if (made.sheets) list = made.sheets.map((x: { path: string; name: string }) => ({ path: x.path, name: x.name }))
    }
    const all = carried(copy, changes)
    expect({ round, sheet: all.sheet, name: all.name, lines: all.lines, cells: all.cells }).toEqual({ round, sheet: one.sheet, name: one.name, lines: one.lines, cells: one.cells })
  }
})

test('the formulas are read once however many changes there were', () => {
  for (const cells of [2_000, 20_000]) {
    const copy = column(cells, (i) => `B${i + 1}*$D$${cells + 5}+SUM(A$1:A${i + 1})`)
    const took = (n: number) => {
      const changes = none()
      // (apart from each other, so that they stay as many)
      for (let i = 0; i < n; i++) noteChange(changes, shift((i * 37) % cells, 1))
      const t = performance.now()
      carried(copy, changes)
      return performance.now() - t
    }
    took(1)
    // (one reading of the formulas each time, not a hundred)
    const [few, many] = [Math.min(took(1), took(1), took(1)), Math.min(took(100), took(100), took(100))]
    expect(many / few).toBeLessThan(30)
  }
}, 60_000)

test('as each on its own, with rows put in among the copied ones', () => {
  const copy = column(5, (i) => `B${i + 1}+$A$${i + 1}`)
  const changes = none()
  let one = copy
  for (const c of [shift(2, 2), shift(0, -1), shift(3, 1)]) {
    noteChange(changes, c)
    one = cutEdited(one, c.res as XlsxEditResult, sheets)
  }
  expect(formulas(carried(copy, changes))).toEqual(formulas(one))
})

test('in a sheet of more rows than Excel has, a reference moved past the last of Excel stays one, copied and cut', () => {
  const change = { kind: 'shift' as const, sheet: 's1', axis: 'row' as const, at: 5, n: 1, rows: 6_000_000 }
  const copy = column(1, () => 'SUM(A1048576,$A$1048576)')
  const changes = none()
  noteChange(changes, { res: { relocated: change }, sheets })
  expect(formulas(carried(copy, changes))).toEqual(['SUM(A1048577,$A$1048577)'])
  const cut = pendingCut(copy.cells, 's1', 'S', 0, 0)
  expect(formulas(carryCut(cut, change, () => undefined))).toEqual(['SUM(A1048577,$A$1048577)'])
  // (Excel's own end is the end elsewhere)
  expect(formulas(carryCut(cut, { ...change, rows: undefined }, () => undefined))).toEqual(['SUM(#REF!,#REF!)'])
})

test('a `$` end that follows its cell past the other one, the copied cell gone: the ends stay in order', () => {
  const copy = copiedBlock({ text: '', sheet: 's1', range: { r0: 0, c0: 5, r1: 0, c1: 5 }, cells: [[[0, 0, 0, 'SUM(E1:$E4)']]] }, 'S')
  const changes = none()
  for (const [at, n] of [[5, -1], [0, -2], [0, -3]]) noteChange(changes, { res: { relocated: { kind: 'shift', sheet: 's1', axis: 'col', at, n } }, sheets })
  expect(formulas(carried(copy, changes))).toEqual(['SUM($A1:E4)'])
})

test('copied cells deleted, then more rows and columns: at once as one after another', () => {
  let seed = 11
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  const ref = () => (rnd(2) ? '$' : '') + 'ABCDEFGH'[rnd(8)] + (rnd(2) ? '$' : '') + (1 + rnd(8))
  for (let round = 0; round < 3000; round++) {
    const [r0, c0] = [rnd(6), rnd(6)]
    const copy = copiedBlock({ text: '', sheet: 's1', range: { r0, c0, r1: r0 + 1, c1: c0 }, cells: [[[0, 0, 0, `SUM(${ref()}:${ref()})`]], [[0, 0, 0, `SUM(${ref()}:${ref()},${ref()})`]]] }, 'S')
    const axis = () => (rnd(2) ? ('row' as const) : ('col' as const))
    const first = axis()
    // (the first row, or the column, of what was copied is taken out, then more)
    const list = [{ axis: first, at: first === 'row' ? r0 : c0, n: -1 }, ...Array.from({ length: 1 + rnd(5) }, () => ({ axis: axis(), at: rnd(8), n: (rnd(3) ? -1 : 1) * (1 + rnd(3)) }))]
    const changes = none()
    let one = copy
    for (const c of list) {
      const change = { res: { relocated: { kind: 'shift' as const, sheet: 's1', ...c } }, sheets }
      noteChange(changes, change)
      one = cutEdited(one, change.res as XlsxEditResult, sheets)
    }
    expect({ round, list, cells: carried(copy, changes).cells }).toEqual({ round, list, cells: one.cells })
  }
})
