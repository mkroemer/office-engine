/**
 * The text being typed on a slide is drawn as the slide read after each write shows it, and only drawn so: the same
 * keys with the same pauses write the same slide, in the same number of undo steps, as when nothing is read back.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync, writeFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { lookTyped, opBackspace, opEnter, opInsert, ordered } from '../src/react/edit/input'
import { plen, type Sel } from '../src/react/edit/rich'
import { PptxEditor } from '../src/react/pptx/PptxEditor'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))

const run = (text: string, rPr = '') => `<a:r><a:rPr lang="en-US"${rPr}/><a:t>${text}</a:t></a:r>`
const para = (runs: string, pPr = '') => `<a:p>${pPr}${runs}</a:p>`
const lvl = (n: number, sz: number, bu: string) => `<a:lvl${n}pPr marL="${n * 342900}" indent="-342900">${bu}<a:defRPr sz="${sz}"/></a:lvl${n}pPr>`
const DOT = '<a:buChar char="•"/>'
const NUM = '<a:buAutoNum type="arabicPeriod"/>'

/** list styles and paragraphs: levels of other sizes, with and without a marker, levels the style does not define */
const BOXES = [
  { style: lvl(1, 3200, DOT) + lvl(2, 1800, DOT), paras: para(run('Note: ', ' sz="1800"') + run('details')) },
  { style: lvl(1, 3200, DOT) + lvl(2, 1800, DOT), paras: para(run('spaced', ' sz="1800" spc="300"') + run('plain')) },
  { style: lvl(1, 2800, DOT) + lvl(2, 2400, '<a:buNone/>'), paras: para(run('one')) + para(run('two')) },
  { style: lvl(1, 2800, NUM) + lvl(2, 2000, '<a:buNone/>') + lvl(3, 1600, NUM), paras: para(run('Alpha')) + para(run('Beta', ' sz="1600"') + run(' rest')) },
  { style: lvl(1, 3200, DOT), paras: '<a:p><a:endParaRPr lang="en-US"/></a:p>' },
  { style: '', paras: para(run('left ', ' b="1"') + run('right', ' sz="2000"'), '<a:pPr algn="ctr"/>') + para(run('below')) },
  { style: lvl(1, 3200, DOT) + lvl(2, 1800, DOT), paras: para(run('hello world')) },
  { style: lvl(1, 3200, DOT) + lvl(2, 1800, DOT), paras: para(run('shrunk')), body: '<a:normAutofit fontScale="50000"/>' },
]

function deck(box: { style: string; paras: string; body?: string }) {
  const z = { ...SAMPLE }
  const shape =
    '<p:sp><p:nvSpPr><p:cNvPr id="900" name="L"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5000000" cy="4000000"/></a:xfrm></p:spPr>' +
    `<p:txBody><a:bodyPr>${box.body ?? ''}</a:bodyPr><a:lstStyle>${box.style}</a:lstStyle>${box.paras}</p:txBody></p:sp>`
  z['ppt/slides/slide1.xml'] = strToU8(strFromU8(z['ppt/slides/slide1.xml']).replace('</p:spTree>', shape + '</p:spTree>'))
  return zipSync(z)
}

type Key =
  | 'type'
  | 'enter'
  | 'tab'
  | 'shiftTab'
  | 'backspace'
  | 'left'
  | 'right'
  | 'extend'
  | 'smaller'
  | 'larger'
  | 'pause'
  | 'bold'
  | 'size'
  | 'bullets'
  | 'numbers'
  | 'spacing'
  | 'undo'
  | 'redo'

/** an editor on the box of a deck, driven as the keys and buttons drive it */
async function session(box: number, readBack: boolean) {
  const engine = new Engine(() => {})
  await engine.open(new Blob([deck(BOXES[box]) as BlobPart]), { name: 'a.pptx' })
  const client = { call: (m: string, ...a: unknown[]) => engine.call(m as 'save', a) } as unknown as DocumentClient
  const editor = new PptxEditor(client)
  // (without it nothing is taken from the slide read after a write: the editor as it goes by its own state only)
  if (!readBack) (editor as unknown as { adopt: () => void }).adopt = () => {}
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const el = model.els.find((e) => e.t === 'shape' && e.sid === 900)
  if (el?.t !== 'shape' || !el.text) throw new Error('no box')
  editor.begin(0, 900, el.text)
  const end = () => ({ pa: String(editor.paras.length - 1), o: plen(editor.paras[editor.paras.length - 1].runs) })
  editor.input.lastSel = { a: end(), f: end() }

  /** the size drawn where the toolbar reads its own: at the start of the selection, or the one set for what is typed */
  const shown = (): number | undefined => {
    const sel = editor.input.lastSel!
    const [a] = ordered(editor, sel)
    const p = editor.para(a.pa)!
    const whole = sel.a.pa === sel.f.pa && sel.a.o === sel.f.o
    const at = whole ? a.o : a.o + 1
    const pending = (editor as unknown as { pend: { s: { sz?: number } } | null }).pend?.s.sz
    // (in a box that shrinks its text the size is told as the file counts it, without the shrinking)
    const file = (drawn: number) => Math.round((drawn / (el.text!.fontScale ?? 1)) * 100) / 100
    // (what the editor holds is in the file's sizes; what it draws, `text()`, is shrunk)
    if (whole && pending !== undefined) return Math.round(pending * 100) / 100
    // (text was deleted there: what is typed goes on in its look, #745. The size that is drawn at once typed)
    const kept = whole ? lookTyped(editor, a) : undefined
    if (kept?.text === '') {
      const was = editor.paras
      editor.paras = was.map((q) => (q === p ? { ...p, runs: [{ ...kept, text: 'x' }] } : q))
      const { sz } = editor.text()!.paras[Number(a.pa)].runs[0]
      editor.paras = was
      return file(sz)
    }
    // the text run before `at`, as `runAt` picks it
    let from = 0
    let i = -1
    for (const [k, r] of p.runs.entries()) {
      if (r.t === 'text' && (i < 0 || from < at)) i = k
      from += plen([r])
    }
    const drawn = editor.text()!.paras[Number(a.pa)]
    // (a paragraph without text has the size of its end)
    return file(i < 0 ? drawn.endSz : drawn.runs[i].sz)
  }

  /** `step`: the size a press of the size buttons sets, when it is not reckoned from what is drawn here */
  const key = async (k: Key, text = 'x', step?: number) => {
    const sel = editor.input.lastSel!
    const { pa, o } = sel.f
    const at = (pa: string, o: number): Sel => ({ a: { pa, o }, f: { pa, o } })
    editor.pendingSel = null
    if (k === 'type') opInsert(editor, sel, text)
    else if (k === 'enter') opEnter(editor, sel)
    else if (k === 'backspace') opBackspace(editor, sel)
    else if (k === 'tab' || k === 'shiftTab') {
      // (Tab is a level at the start of an item, and with lines selected: within one it types a tab, #380)
      const where = sel.a.pa === sel.f.pa ? at(sel.a.pa, 0) : sel
      editor.input.lastSel = where
      const level = editor.tab(where, k === 'shiftTab')
      editor.input.lastSel = sel
      // (the caret stays where it was)
      if (level) editor.pendingSel = editor.pendingSel && sel
      else if (k === 'tab') opInsert(editor, sel, '\t')
    } else if (k === 'left') editor.input.lastSel = o > 0 ? at(pa, o - 1) : editor.prev(pa) ? at(editor.prev(pa)!, plen(editor.para(editor.prev(pa)!)!.runs)) : sel
    else if (k === 'right') editor.input.lastSel = o < plen(editor.para(pa)!.runs) ? at(pa, o + 1) : editor.next(pa) ? at(editor.next(pa)!, 0) : sel
    else if (k === 'extend') editor.input.lastSel = o > 0 ? { a: sel.a, f: { pa, o: o - 1 } } : sel
    else if (k === 'smaller' || k === 'larger') {
      const from = shown()
      // the toolbar says the size drawn
      if (readBack) expect(editor.state()?.sz).toBe(from)
      const to = step ?? (from === undefined ? undefined : from + (k === 'larger' ? 1 : -1))
      if (to !== undefined) editor.setSize(to)
      return to
    } else if (k === 'pause') await editor.flush()
    else if (k === 'bold') editor.toggle('b')
    else if (k === 'size') editor.setSize(24)
    else if (k === 'bullets') editor.toggleBullet('bullet')
    else if (k === 'numbers') editor.toggleBullet('number')
    else if (k === 'spacing') editor.setLineSpacing(1.5)
    else if (k === 'undo') editor.undo()
    else editor.redo()
    // (an edit says where the caret goes: the view puts it there)
    if (editor.pendingSel) editor.input.lastSel = editor.pendingSel
  }

  /** what the keys so far have written: the slide's XML and the steps Undo has */
  const written = async () => {
    await editor.flush()
    const history = (await engine.call('pptx.history', [])) as { undo: number }
    const zip = await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))
    return { xml: await zip.text('ppt/slides/slide1.xml'), undo: history.undo }
  }
  return { editor, key, written }
}

const KEYS: Key[] = ['type', 'type', 'type', 'type', 'enter', 'tab', 'tab', 'shiftTab', 'shiftTab', 'backspace', 'left', 'right', 'extend', 'extend', 'smaller', 'larger', 'pause', 'pause', 'pause', 'pause', 'bold', 'size', 'bullets', 'numbers', 'spacing', 'undo', 'redo']

function sequence(seed: number): [Key, string][] {
  let n = seed * 7919 + 1
  const rnd = (k: number) => (n = (n * 48271) % 2147483647) % k
  return Array.from({ length: 12 + rnd(30) }, () => [KEYS[rnd(KEYS.length)], 'abc .'[rnd(5)]])
}

/** plays the keys; `steps`: the sizes the size buttons set, by the place of the key (filled in when empty) */
async function play(box: number, keys: [Key, string][], readBack: boolean, steps: (number | undefined)[]) {
  const s = await session(box, readBack)
  for (const [i, [k, text]] of keys.entries()) steps[i] = await s.key(k, text, steps[i])
  return s.written()
}

describe('what is read back after a write is only drawn', () => {
  test('the same keys write the same slide in the same undo steps (600 sequences)', async () => {
    const all: string[] = []
    for (let seed = 0; seed < 600; seed++) {
      const box = seed % BOXES.length
      const keys = sequence(seed)
      // (the size buttons start from what is drawn: without anything read back they are given the same sizes)
      const steps: (number | undefined)[] = []
      const got = await play(box, keys, true, steps)
      const plain = await play(box, keys, false, steps)
      expect({ seed, ...got }).toEqual({ seed, ...plain })
      all.push(JSON.stringify(got))
    }
    if (process.env.PPTX_LOOK_OUT) writeFileSync(process.env.PPTX_LOOK_OUT, all.join('\n'))
  }, 120_000)

  test('runs that come to look alike at another level stay apart', async () => {
    for (const box of [0, 1]) {
      const s = await session(box, true)
      for (const k of ['tab', 'pause', 'type', 'pause', 'shiftTab', 'pause'] as Key[]) await s.key(k, '.')
      const { xml } = await s.written()
      expect(xml.slice(xml.indexOf('name="L"')).match(/<a:t>[^<]*<\/a:t>/g)).toEqual(box ? ['<a:t>spaced</a:t>', '<a:t>plain.</a:t>'] : ['<a:t>Note: </a:t>', '<a:t>details.</a:t>'])
    }
  })

  test('at a level with no marker Tab and Shift+Tab still move the paragraph between levels', async () => {
    const s = await session(2, true)
    for (const k of ['tab', 'pause', 'shiftTab'] as Key[]) await s.key(k)
    // back at its level, its bullet is there before the next write
    expect(s.editor.text()!.paras.map((p) => p.bullet?.text)).toEqual(['•', '•'])
    for (const k of ['pause', 'tab'] as Key[]) await s.key(k)
    const { xml } = await s.written()
    expect(xml).toContain('<a:pPr lvl="1"/><a:r><a:rPr lang="en-US"/><a:t>two</a:t>')
    expect(xml).not.toContain('\t</a:t>')
  })

  test('numbering switched off and on again is indented as before', async () => {
    const s = await session(3, true)
    const where = () => s.editor.text()!.paras.map((p) => [p.marL, p.indent, p.bullet?.text])
    await s.key('pause')
    const before = where()
    await s.key('numbers')
    await s.key('pause')
    await s.key('numbers')
    expect(where()).toEqual(before)
  })

  // level 1 at 32 pt, level 2 at 18 pt
  const drawnAt = (s: Awaited<ReturnType<typeof session>>) => s.editor.text()!.paras.map((p) => p.runs.map((r) => r.sz))
  const keys = async (s: Awaited<ReturnType<typeof session>>, list: Key[]) => {
    for (const k of list) await s.key(k, 's')
  }

  test('a size read at one level is not drawn at another', async () => {
    const s = await session(6, true)
    await keys(s, ['tab', 'pause'])
    expect(drawnAt(s)).toEqual([[18]])
    await keys(s, ['shiftTab'])
    expect(drawnAt(s)).toEqual([[32]])

    const e = await session(6, true)
    await keys(e, ['enter', 'tab', 'type', 'pause'])
    expect(drawnAt(e)).toEqual([[32], [18]])
    await keys(e, ['shiftTab'])
    expect(drawnAt(e)).toEqual([[32], [32]])
    // nor when a paragraph read at level 2 is joined to one of level 1
    // (the first Backspace takes the bullet, the second joins)
    await keys(e, ['tab', 'pause', 'left', 'backspace', 'backspace'])
    expect(drawnAt(e)).toEqual([[32, 32]].map((x) => expect.arrayContaining(x)))
    expect(drawnAt(e)[0]).not.toContain(18)
  })

  test('the toolbar says the size drawn, and the size buttons and a typed size start from it', async () => {
    const sz = async (s: Awaited<ReturnType<typeof session>>) => [...(await s.written()).xml.split('name="L"')[1].split('</a:lstStyle>')[1].matchAll(/ sz="(\d+)"/g)].map((m) => +m[1])
    const select3 = ['extend', 'extend', 'extend'] as Key[]
    // Tab: 18 is drawn, and one smaller is 17
    const a = await session(6, true)
    await keys(a, ['tab', 'pause', ...select3])
    expect(a.editor.state()!.sz).toBe(18)
    await keys(a, ['smaller'])
    expect(await sz(a)).toEqual([1700])

    // and back with Shift+Tab: 32 is drawn, and one smaller is 31
    const b = await session(6, true)
    await keys(b, ['tab', 'pause', 'shiftTab', ...select3])
    expect(b.editor.state()!.sz).toBe(32)
    await keys(b, ['smaller'])
    expect(await sz(b)).toEqual([3100])

    // 32 typed on text drawn at 18, which was read at level 1 as 32
    const c = await session(6, true)
    await keys(c, ['tab', 'pause', ...select3])
    c.editor.setSize(32)
    expect(c.editor.text()!.paras[0].runs.map((r) => r.sz)).toEqual([18, 32])
    expect(c.editor.state()!.sz).toBe(32)
    expect(await sz(c)).toEqual([3200])

    // of a selection of two sizes, the one it starts in (as before)
    await keys(c, ['pause', 'extend', 'extend', 'extend'])
    expect(c.editor.state()!.sz).toBe(18)
  })

  test('in a text shrunk to fit its box the toolbar says the size of the file, the text drawn shrunk', async () => {
    const s = await session(7, true)
    await keys(s, ['pause'])
    expect(s.editor.text()!.paras[0].runs[0].sz).toBe(16)
    expect(s.editor.state()!.sz).toBe(32)
    // level 2 is 18 pt, drawn at half
    await keys(s, ['tab', 'pause'])
    expect(s.editor.text()!.paras[0].runs[0].sz).toBe(9)
    expect(s.editor.state()!.sz).toBe(18)
  })
})
