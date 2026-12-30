/** A cell of right-to-left text: the grid puts its characters in the order and at the side the PDF does (#648) */
import { expect, test } from 'bun:test'
import { printBook, row, S } from '../test/xlsx-print-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

/** a cell of each row, its format, and its characters as they are seen from the left (no spaces), at which side */
const CELLS: [string, number, string, 'left' | 'right'][] = [
  ['שלום עולם', 0, 'םלועםולש', 'right'],
  // (the characters themselves: a bracket of the right-to-left text is drawn as its mirror image)
  ['שלום 50% abc (אב)', 0, ')בא(abc50%םולש', 'right'],
  ['123 שלום.', 0, '123םולש.', 'left'],
  ['مرحبا 12', 0, '12ابحرم', 'right'],
  ['abc.', S.readsRtl, '.abc', 'right'],
  ['שלום.', S.readsLtr, 'םולש.', 'left'],
  ['שלום.', S.left, '.םולש', 'left'],
]

test('the grid shows right-to-left text as the PDF draws it', async () => {
  const blob = await printBook({ sheets: [{ name: 'S', head: '<cols><col min="1" max="1" width="30" customWidth="1"/></cols>', rows: CELLS.map(([v, s], i) => row(i + 1, [s ? { v, s } : v])).join('') }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'rtl.xlsx' })
  await v.waitShown('A1', CELLS[0][0])
  for (const [i, [text, , order, side]] of CELLS.entries()) {
    const got = await v.page.evaluate((text) => {
      const cell = [...document.querySelectorAll('.de-grid [role=gridcell]')].find((c) => c.textContent === text && !(c as HTMLElement).dataset.seen) as HTMLElement
      cell.dataset.seen = '1'
      const node = document.createTreeWalker(cell, NodeFilter.SHOW_TEXT).nextNode() as Text
      const range = document.createRange()
      const chars = [...text].map((ch, i) => {
        range.setStart(node, i)
        range.setEnd(node, i + 1)
        return { ch, box: range.getBoundingClientRect() }
      })
      const box = cell.getBoundingClientRect()
      chars.sort((a, b) => a.box.left - b.box.left)
      return { order: chars.map((c) => c.ch).join('').replaceAll(' ', ''), before: chars[0].box.left - box.left, after: box.right - chars.at(-1)!.box.right }
    }, text)
    expect([i, got.order, got[side === 'left' ? 'before' : 'after'] < 8]).toEqual([i, order, true])
  }
  expect(v.errors).toEqual([])
})

test('a format that fills the width has its parts at the same edges in the grid as in the PDF', async () => {
  const blob = await printBook({ sheets: [{ name: 'S', head: '<cols><col min="1" max="1" width="30" customWidth="1"/></cols>', rows: row(1, [{ v: 5, s: S.dottedSum }]) + row(2, [{ v: 12, s: S.dotted }]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'fill.xlsx' })
  await v.page.locator('.de-grid .de-spread').nth(1).waitFor()
  const got = await v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-grid .de-spread')].map((s) => {
      const box = s.getBoundingClientRect()
      const [first, , last] = [...s.children].map((c) => c.getBoundingClientRect())
      return [box.right - first.right < 2, last.width === 0 || last.left - box.left < 2]
    }),
  )
  // (the first part of the format, at the right)
  expect(got).toEqual([[true, true], [true, true]])
  expect(v.errors).toEqual([])
})
