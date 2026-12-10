import { afterEach, beforeEach, expect, test } from 'bun:test'
import { RichInput } from '../src/react/edit/input'

// A select-all holds the whole document while the DOM range covers only the pages drawn. A page cut again under it (the
// layout going on after a long paste) replaces the nodes of that range, and the browser leaves it collapsed somewhere
// in the text. That is not the reader's doing, and the select-all stays: it was dropped as if the reader had put a
// caret there, and Bold right after it went to that caret alone. A key or a press before the change is the reader's.

type Fn = (e?: unknown) => void
type Sel = { a: { pa: string; o: number }; f: { pa: string; o: number } }
const g = globalThis as Record<string, unknown>
const saved: Record<string, unknown> = {}
let frames: Fn[] = []
let selChange: Fn | null = null

beforeEach(() => {
  for (const k of ['document', 'requestAnimationFrame', 'cancelAnimationFrame']) saved[k] = g[k]
  frames = []
  selChange = null
  g.document = {
    addEventListener: (type: string, fn: Fn) => type === 'selectionchange' && (selChange = fn),
    removeEventListener: (type: string, fn: Fn) => type === 'selectionchange' && selChange === fn && (selChange = null),
  }
  g.requestAnimationFrame = (fn: Fn) => frames.push(fn)
  g.cancelAnimationFrame = (id: number) => void (frames[id - 1] = () => {})
})
afterEach(() => {
  for (const k of Object.keys(saved)) g[k] = saved[k]
})

const ALL: Sel = { a: { pa: '0', o: 0 }, f: { pa: '150', o: 8 } }
const at = (pa: string, o = 0): Sel => ({ a: { pa, o }, f: { pa, o } })

/** an input in a root that has the focus, its DOM selection read from `dom` (what restore puts there) */
function setup() {
  const on: Record<string, Fn> = {}
  const root = {
    addEventListener: (type: string, fn: Fn) => (on[type] = fn),
    removeEventListener() {},
    contains: (n: unknown) => n === root,
    querySelectorAll: () => [],
  } as Record<string, unknown>
  root.getRootNode = () => ({ activeElement: root })
  root.ownerDocument = { activeElement: root, getSelection: () => null }
  const told: (Sel | null)[] = []
  const input = new RichInput({ all: () => ALL, para: () => ({ runs: [] }), onSelection: (s: Sel | null) => told.push(s) } as never)
  input.attach(root as unknown as HTMLElement)
  let dom: Sel | null = null
  input.readSel = () => dom
  input.restore = (s: Sel | null) => {
    dom = s
    return true
  }
  const selectAll = () => on.keydown({ key: 'a', ctrlKey: true, metaKey: false, altKey: false, shiftKey: false, isComposing: false, preventDefault() {} })
  /** the DOM selection becomes `s` (a selectionchange, followed a frame later) */
  const domIs = (s: Sel | null) => {
    dom = s
    selChange!()
    for (const f of frames.splice(0)) f()
  }
  return { input, on, told, selectAll, domIs }
}

test('a select-all left collapsed in the text by pages drawn again stays the whole document', () => {
  const t = setup()
  t.selectAll()
  expect(t.input.selectingAll).toBe(true)
  t.domIs(at('103'))
  expect(t.input.selectingAll).toBe(true)
  expect(t.told.at(-1)).toEqual(ALL)
})

test('after a press in the text, a caret where the select-all was is the reader’s: the select-all is gone', () => {
  const t = setup()
  t.selectAll()
  t.on.mousedown()
  t.domIs(at('103', 2))
  expect(t.input.selectingAll).toBe(false)
  expect(t.told.at(-1)).toEqual(at('103', 2))
})

test('a range made without a key or a press (the handles of a touch selection) is the reader’s too', () => {
  const t = setup()
  t.selectAll()
  const range: Sel = { a: { pa: '103', o: 0 }, f: { pa: '110', o: 4 } }
  t.domIs(range)
  expect(t.input.selectingAll).toBe(false)
  expect(t.told.at(-1)).toEqual(range)
})
