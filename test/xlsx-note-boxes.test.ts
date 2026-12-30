/** Notes set to stay visible (`x:Visible` in the VML): their boxes, and which are still drawn (#354) */
import { expect, test } from 'bun:test'
import type { CommentThread } from '../src/core/comments'
import { threadsOf } from '../src/core/comments'
import { cutNotes, type NoteBox } from '../src/core/xlsx/comments'
import { shownNotes } from '../src/react/xlsx/Notes'
import { openBook, type Opened } from './xlsx-builder'
import { notesBook } from './notes-builder'

const boxes = (o: Opened, sheet = 0) => o.engine.call('xlsx.noteBoxes', [sheet]) as Promise<NoteBox[]>
const threads = async (o: Opened): Promise<CommentThread[]> => threadsOf((await o.engine.call('comments.list', [] as never)) as never)
const drawn = async (o: Opened, sheet = 0) => shownNotes(await boxes(o, sheet), await threads(o)).map((n) => [n.r, n.c, n.from.r, n.from.c, n.to.r, n.to.c, n.author ?? '', n.text])

const NOTES = [
  { ref: 'B2', text: 'Ann:\nFill in &amp; send', author: 'Ann', visible: '<x:Visible/>', anchor: '3, 15, 1, 2, 5, 15, 5, 16', fill: '#cfc' },
  { ref: 'B4', text: 'hidden one', author: 'Ann' },
  { ref: 'D9', text: 'no name', author: 'Bo', visible: '<x:Visible>True</x:Visible>', anchor: '4,10,8,5,6,20,11,7', fill: 'infoBackground [80]' },
  { ref: 'E9', text: 'said to be hidden', author: 'Bo', visible: '<x:Visible>False</x:Visible>' },
]

test('the boxes of the notes that stay visible: place, text, name, fill', async () => {
  const o = await openBook(await notesBook(NOTES))
  expect(await boxes(o)).toEqual([
    { id: expect.any(String), r: 1, c: 1, from: { c: 3, dx: 15, r: 1, dy: 2 }, to: { c: 5, dx: 15, r: 5, dy: 16 }, text: 'Fill in & send', named: true, fill: '#ccffcc' },
    { id: expect.any(String), r: 8, c: 3, from: { c: 4, dx: 10, r: 8, dy: 5 }, to: { c: 6, dx: 20, r: 11, dy: 7 }, text: 'no name' },
  ])
  expect(await boxes(o, 1)).toEqual([])
  expect(await boxes(o, 7)).toEqual([])
})

test('a box goes with its cell, comes back with Undo, and is there after a save', async () => {
  const o = await openBook(await notesBook(NOTES))
  await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 2 } as never])
  expect(await drawn(o)).toEqual([[3, 1, 3, 3, 7, 5, 'Ann', 'Fill in & send'], [10, 3, 10, 4, 13, 6, '', 'no name']])
  const again = await openBook((await o.save()).blob)
  expect(await drawn(again)).toEqual(await drawn(o))
  await o.engine.call('xlsx.undo', [] as never)
  expect((await drawn(o))[0].slice(0, 6)).toEqual([1, 1, 1, 3, 5, 5])
  await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }] as never)
  expect(await drawn(o, 1)).toEqual(await drawn(o))
})

test('a note answered, changed or deleted is drawn no more', async () => {
  const o = await openBook(await notesBook(NOTES))
  const all = await threads(o)
  const [first, third] = ['Fill in & send', 'no name'].map((x) => all.find((t) => t.root.text === x)!)
  await o.engine.call('comments.set', [first.root.id, { ...first.root, text: 'changed' }] as never)
  await o.engine.call('comments.set', [third.root.id, null] as never)
  expect(await drawn(o)).toEqual([])
  expect(await boxes(o)).toEqual([])
})

test('the note shapes of a drawing are what one pattern over all of it found, tags left open included', () => {
  const PATTERN = /<v:shape\b(?:(?!<\/v:shape>)[\s\S])*?ObjectType=["']Note["'][\s\S]*?<\/v:shape>/g
  const PARTS = ['<v:shape id="a">', '<v:shapetype id="t">', '</v:shape>', '<x:ClientData ObjectType="Note">', "<x:ClientData ObjectType='Note'>", '<x:ClientData ObjectType="Pict">', '\n', 'text', '</xml>', '<v:shape/>']
  let seed = 7
  const next = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  for (let i = 0; i < 3000; i++) {
    const vml = Array.from({ length: next(14) }, () => PARTS[next(PARTS.length)]).join('')
    expect(cutNotes(vml)).toEqual({ notes: vml.match(PATTERN) ?? [], rest: vml.replace(PATTERN, '') })
  }
})

test('tags never closed, and many notes that stay visible, take time in proportion', () => {
  const took = (run: () => unknown) => Math.min(...[1, 2, 3, 4, 5].map(() => ((from) => (run(), performance.now() - from))(performance.now())))
  const open = (n: number) => '<v:shape id="x" style="a">'.repeat(n)
  const [few, many] = [open(20_000), open(160_000)]
  cutNotes(few)
  // (eight times as many: begun again at each of them, it would take sixty-four times as long)
  expect(took(() => cutNotes(many))).toBeLessThan(Math.max(1, took(() => cutNotes(few))) * 30)
  // each thread is looked at a few times, however many boxes there are
  let looks = 0
  const n = 3000
  const at = (i: number) => ({ sheet: 'x', r: i, c: 0 })
  const list = Array.from({ length: n }, (_, i) => {
    const root = { id: `n${i}`, text: 't', at: at(i), author: { name: 'A' }, time: '' }
    return { get root() { looks++; return root }, replies: [] } as unknown as CommentThread
  })
  const drawnBoxes = Array.from({ length: n }, (_, i) => ({ id: `n${i}`, r: i, c: 0, from: { r: i, c: 1, dx: 0, dy: 0 }, to: { r: i + 2, c: 3, dx: 0, dy: 0 }, text: 't' }))
  expect(shownNotes(drawnBoxes, list)).toHaveLength(n)
  expect(looks).toBeLessThan(n * 10)
})
