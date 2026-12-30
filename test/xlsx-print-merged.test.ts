/** Merged cells in the printed sheet and the web page: every value stands in its own column, hidden rows and columns or not (#589) */
import { expect, test } from 'bun:test'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DocumentClient } from '../src/core/worker/client'
import type { Merge, WorkbookMeta } from '../src/core/xlsx/types'
import { Axis } from '../src/react/xlsx/axis'
import { sheetPrintable } from '../src/react/xlsx/print'
import { en } from '../src/react/strings/en'
import { book, openBook } from './xlsx-builder'

const name = (r: number, c: number) => `${String.fromCharCode(65 + c)}${r + 1}`

/** what the page shows, place by place; each cell of the sheet holds its own name */
async function printed(rows: number, cols: number, merges: Merge[], hiddenRows: number[], hiddenCols: number[]) {
  const cells = Array.from({ length: rows }, (_, r) => `<row r="${r + 1}">${Array.from({ length: cols }, (_, c) => `<c r="${name(r, c)}" t="str"><v>${name(r, c)}</v></c>`).join('')}</row>`).join('')
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: cells }] }))
  const client = { call: (method: string, ...args: unknown[]) => o.engine.call(method as never, args as never) } as unknown as DocumentClient
  const meta = (await o.engine.call('xlsx.load' as never, [0] as never)) as unknown as WorkbookMeta
  const [rowAxis, colAxis] = [new Axis(20), new Axis(64)]
  for (const r of hiddenRows) rowAxis.set(r, 0)
  for (const c of hiddenCols) colAxis.set(c, 0)
  const out = await sheetPrintable(client, () => 0, { rows, cols, rowAxis, colAxis, merges, colStyles: [], gridLines: true, done: true }, { ...meta, sheets: [], styles: [{}], baseFont: {} }, en)
  const at: string[][] = []
  let r = 0
  for (const [tr] of renderToStaticMarkup(out.node as never).matchAll(/<tr[\s>].*?<\/tr>/g)) {
    let c = 0
    for (const [, attrs, text] of tr.matchAll(/<td([^>]*)>(.*?)<\/td>/g)) {
      const span = (what: string) => Number(new RegExp(`${what}="(\\d+)"`, 'i').exec(attrs)?.[1] ?? 1)
      while (at[r]?.[c] !== undefined) c++
      for (let y = 0; y < span('rowspan'); y++) for (let x = 0; x < span('colspan'); x++) (at[r + y] ??= [])[c + x] = text
      c += span('colspan')
    }
    r++
  }
  return at
}

/** what stands at each place shown: the cell's name, or that of the merged cell over it */
const expected = (rows: number, cols: number, merges: Merge[], hiddenRows: number[], hiddenCols: number[]) =>
  Array.from({ length: rows }, (_, r) => r)
    .filter((r) => !hiddenRows.includes(r))
    .map((r) =>
      Array.from({ length: cols }, (_, c) => c)
        .filter((c) => !hiddenCols.includes(c))
        .map((c) => {
          const m = merges.find((m) => r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1)
          return m ? name(m.r0, m.c0) : name(r, c)
        }),
    )

test('a merged cell that begins in a hidden row or column', async () => {
  const down = [{ r0: 0, c0: 0, r1: 2, c1: 0 }]
  expect(await printed(4, 3, down, [0], [])).toEqual([['A1', 'B2', 'C2'], ['A1', 'B3', 'C3'], ['A4', 'B4', 'C4']])
  const across = [{ r0: 0, c0: 0, r1: 0, c1: 2 }]
  expect(await printed(2, 4, across, [], [0])).toEqual([['A1', 'A1', 'D1'], ['B2', 'C2', 'D2']])
  // (hidden as a whole: nothing of it)
  expect(await printed(3, 3, [{ r0: 0, c0: 0, r1: 1, c1: 1 }], [0, 1], [])).toEqual([['A3', 'B3', 'C3']])
})

test('any merged cells, any hidden rows and columns', async () => {
  let seed = 5
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  for (let k = 0; k < 150; k++) {
    const [rows, cols] = [2 + rnd(6), 2 + rnd(5)]
    const merges: Merge[] = []
    for (let i = rnd(4); i > 0; i--) {
      const [r0, c0] = [rnd(rows), rnd(cols)]
      const m = { r0, c0, r1: Math.min(rows - 1, r0 + rnd(4)), c1: Math.min(cols - 1, c0 + rnd(3)) }
      if ((m.r1 > r0 || m.c1 > c0) && !merges.some((x) => x.r0 <= m.r1 && m.r0 <= x.r1 && x.c0 <= m.c1 && m.c0 <= x.c1)) merges.push(m)
    }
    const some = (n: number) => Array.from({ length: n }, (_, i) => i).filter(() => rnd(4) === 0)
    const hidden: [number[], number[]] = [some(rows), some(cols)]
    if (hidden[0].length === rows || hidden[1].length === cols) continue
    expect({ k, at: await printed(rows, cols, merges, ...hidden) }).toEqual({ k, at: expected(rows, cols, merges, ...hidden) })
  }
}, 30_000)
