/**
 * Sessions closed and started again at any moment (#513): whoever is Live has the document of the room, and nobody is
 * refused who has the document they had, and nobody waits for good: a session that is neither Live nor refused, a text
 * not written or a save not done in 10 s is a fault. The engine takes its time, and text is on its way in the view: the
 * session has it written before it renumbers slides, and is closed in the middle of that too. One is away and comes back
 * with a batch of several edits; while that is applied, the other changes color, user or address, once or twice, and
 * types on. Each thing typed is another one, and none may be in a document twice. `FROM=1000 SEEDS=500 KIND=xlsx bun test test/collab-join-again-random.test.ts` for more.
 */
import { expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { PptxEditor } from '../src/react/pptx/PptxEditor'
import type { SlideModel } from '../src/core/pptx/types'
import { bareDocx, para, table } from './docx-builder'

const FROM = Number(process.env.FROM ?? 1)
const SEEDS = Number(process.env.SEEDS ?? 40)
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const sample = async (file: string) => new File([await Bun.file(`${import.meta.dir}/../playground/public/samples/${file}`).arrayBuffer()], file)

type Rnd = (n: number) => number
const rng = (seed: number): Rnd => {
  let x = Math.imul(seed, 0x9e3779b1) | 1
  return (n) => {
    x ^= x << 13
    x ^= x >>> 17
    x ^= x << 5
    return (x >>> 0) % n
  }
}

/** a box of text being typed in, as `PptxView` keeps it: with its slide while the slides are renumbered, written when the session asks */
function slideView(client: DocumentClient, r: Rnd) {
  const editor = new PptxEditor(client)
  const x = { editor, midway: undefined as (() => void) | undefined, begin, type, flush }
  const slides = () => client.info.pptx!.slides
  async function begin() {
    const at = r(slides().length)
    const part = slides()[at].path
    const model = await client.call('pptx.slide', at)
    const el = model.els.find((e) => e.t === 'shape' && !!e.text && e.sid !== undefined)
    if (el?.t !== 'shape' || !el.text || slides()[at]?.path !== part) return
    editor.end()
    editor.begin(at, el.sid!, el.text)
    editor.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } } as Sel
  }
  function type(text: string) {
    if (!editor.active) return
    opInsert(editor, editor.input.lastSel!, text)
    if (editor.pendingSel) editor.input.lastSel = editor.pendingSel
    editor.pendingSel = null
  }
  /** (refused: it is kept, and written later) */
  async function flush() {
    await editor.flush().catch(() => {})
  }
  client.on('collab:pptx', (res) => {
    const to = editor.active && editor.part ? slides().findIndex((s) => s.path === editor.part) : -1
    if (res.meta) {
      if (!editor.active) return
      if (to < 0) return void editor.end()
      editor.moveSlide(to)
      void client.call('pptx.slide', to).then((m: SlideModel) => slides()[to]?.path === editor.part && editor.incoming(m)).catch(() => {})
    } else if (res.model && res.slide === to && editor.active) editor.incoming(res.model)
  })
  registerHost(client, 'pptx', {
    endEditing: () => editor.end(),
    async flushText() {
      for (let i = r(3); i >= 0; i--) {
        const done = editor.flush()
        if (r(6) === 0) x.midway?.()
        await done
        if (r(3) === 0) x.midway?.()
        if (r(2)) await sleep(r(3))
        // (more is typed before the last of it is written)
        if (i) (type('f'), void editor.commit().catch(() => {}))
      }
    },
  })
  return x
}

async function person(hub: CollabHub, src: Blob, name: string, ms: number, r: Rnd) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  let ed: DocxEditor | undefined
  if (client.kind === 'docx') {
    client.on('docx:blocks', (b) => st.blocks.push(...b))
    await client.call('docx.start')
    ed = new DocxEditor(client, st, () => {})
    registerHost(client, 'docx', { editor: ed, st })
  }
  const view = client.kind === 'pptx' ? slideView(client, r) : undefined
  // (what is asked of the engine is done in the order asked, some of it later)
  const direct = client.direct.bind(client) as (...x: unknown[]) => Promise<unknown>
  let last: Promise<unknown> = Promise.resolve()
  const start = (user = name, color?: string) => startCollab(client, { transport: new MemoryTransport(hub, () => ms), room: 'r', user: { name: user, color }, keepUnsent: false, digestDelay: 5 })
  const p = { client, st, ed, view, start, collab: undefined as unknown as Collab, during: undefined as (() => void) | undefined }
  client.direct = ((...x: unknown[]) => {
    // (what applies an edit: the rest of its batch is still to come)
    if (p.during && /^(comments\.(set|list)|docx\.page|collab\.(xlsx|pptx)\.(apply|revert))$/.test(String(x[0]))) void sleep(0).then(() => p.during?.())
    const done = r(4) ? last.then(() => direct(...x)) : last.then(() => sleep(r(4))).then(() => direct(...x))
    last = done.catch(() => {})
    return done
  }) as never
  p.collab = start()
  return p
}
type Person = Awaited<ReturnType<typeof person>>
const wire = (p: Person) => (p.collab.session as unknown as { transport: MemoryTransport }).transport

/** what was put in, each one once: a letter in a text, the value of a cell, where a shape is */
let made = 0
const LETTERS = 0x4e00
/** what of that is in the document more than once */
async function twice(p: Person): Promise<string[]> {
  let all: string[]
  if (p.ed) all = p.st.blocks.flatMap((b) => (b.t === 'p' ? [...runsText(b.runs as RRun[])].filter((x) => x.charCodeAt(0) >= LETTERS && x.charCodeAt(0) < 0x9fff) : []))
  else if (p.client.kind === 'xlsx') all = (await p.client.direct('xlsx.find', 0, 'made')).map((m) => `${m.r} ${m.c}`)
  else all = (await Promise.all(p.client.info.pptx!.slides.map((_, i) => p.client.direct('pptx.slide', i)))).flatMap((m) => m.els.flatMap((e) => (e.box.w === 51 ? [String(e.box.x)] : [])))
  if (p.client.kind === 'xlsx') all = await Promise.all(all.map((x) => p.client.direct('xlsx.cell', 0, ...(x.split(' ').map(Number) as [number, number])).then((v) => String(v?.value))))
  return all.filter((x, i) => all.indexOf(x) < i)
}

/** something done to the document of `p`, or that does nothing to it */
function act(p: Person, r: Rnd, tag: string): Promise<unknown> | void {
  const c = p.client
  if (p.ed) {
    const paras = p.st.blocks.flatMap((b, i) => (b.t === 'p' ? [{ pa: String(i), n: plen(b.runs as RRun[]) }] : []))
    const q = paras[r(paras.length)]
    const at = { pa: q.pa, o: r(q.n + 1) }
    tag = String.fromCharCode(LETTERS + made++)
    switch (r(10)) {
      case 8: case 9: { const id = `000000A${r(3)}`; return c.call('comments.set', id, { id, author: { name: 'x' }, time: '2026-12-01T10:00:00Z', text: tag }) }
      case 0: case 1: return opInsert(p.ed, { a: at, f: at }, tag)
      case 2: return opEnter(p.ed, { a: at, f: at })
      case 3: return opDelete(p.ed, { a: { pa: q.pa, o: 0 }, f: at })
      case 4: return void p.ed.undo()
      case 5: return void p.ed.redo()
      case 6: return c.call('docx.page', { ml: 40 + r(3) })
      // (there, and taken back by hand)
      default:
        opInsert(p.ed, { a: at, f: at }, tag)
        return void opDelete(p.ed, { a: at, f: { pa: at.pa, o: at.o + tag.length } })
    }
  }
  if (c.kind === 'xlsx')
    switch (r(8)) {
      case 0: case 1: return c.call('xlsx.set', 0, [{ r: r(3), c: r(3), input: r(3) ? `made${made++}` : 'same' }])
      case 2: return c.call('xlsx.undo')
      case 3: return c.call('xlsx.redo')
      case 4: return c.call('xlsx.replace', 0, 'nowhere to be found', 'x')
      case 5: return c.call('xlsx.set', 99, [{ r: 0, c: 0, input: 'x' }])
      case 6: return c.call('xlsx.format', 0, { r0: 1, c0: 1, r1: 1, c1: 1 }, { b: r(2) > 0 })
      default: return c.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 1, n: 1 })
    }
  switch (r(13)) {
    case 0: case 1: return c.call('pptx.shapes', 0, [{ op: 'insert', kind: 'rect', box: { x: made++, y: 10, w: 51, h: 50 } }])
    case 2: case 3: return c.call('pptx.undo', r(3) === 0)
    case 4: return c.call('pptx.stamp')
    case 5: return c.call('pptx.forget')
    case 6: return c.call('pptx.slides', { op: 'add', after: r(3) - 1 })
    case 7: return c.info.pptx!.slides.length > 2 ? c.call('pptx.slides', { op: 'delete', index: r(3) }) : undefined
    case 8: return c.call('pptx.slides', { op: 'move', from: 0, to: 2 })
    case 9: return p.view!.begin().then(() => p.view!.type(tag))
    case 10: case 11: return p.view!.type(tag)
    default: return c.call('pptx.slides', { op: 'hide', index: 0, hidden: r(2) > 0 })
  }
}

const LIMIT = 10_000
async function until(what: () => boolean, say: () => string) {
  for (const t = Date.now(); !what(); await sleep(2)) if (Date.now() - t > LIMIT) throw new Error(say())
}
async function inTime(what: Promise<unknown>, say: () => string) {
  let timer: ReturnType<typeof setTimeout>
  await Promise.race([what, new Promise((_, no) => (timer = setTimeout(() => no(new Error(say())), LIMIT)))]).finally(() => clearTimeout(timer))
}

for (const file of ['a.docx', 'sample.xlsx', 'sample.pptx'].filter((f) => f.includes(process.env.KIND ?? '')))
  test(`${file}: closed and started again at any moment`, async () => {
    const src = file === 'a.docx' ? await bareDocx(para('one') + para('two') + table([['a', 'b']]) + para('three')) : await sample(file)
    let [live, refused, back, midway, changed] = [0, 0, 0, 0, 0]
    for (let seed = FROM; seed < FROM + SEEDS; seed++) {
      const r = rng(seed)
      const hub = new CollabHub()
      const a = await person(hub, src, 'Ann', r(4), r)
      const b = await person(hub, src, 'Bob', r(4), r)
      const acts: Promise<unknown>[] = []
      const run = (p: Person, tag: string) => void acts.push(Promise.resolve(act(p, r, tag)).catch(() => {}))
      /** (a text is typed once its slide is read: before that there is nothing to write) */
      const acted = () => inTime(Promise.all(acts.splice(0)), () => at('an edit is not done'))
      const mark = async () => `${await a.client.direct('collab.digest')} ${JSON.stringify(a.st.blocks.map((x) => (x.t === 'p' ? x.pid : x.t === 'tbl' ? x.tid : '')))}`
      const at = (what: string) => `${file}, seed ${seed}: ${what}; ${a.collab.status} ${a.collab.session.error ?? ''}, ${b.collab.status} ${b.collab.session.error ?? ''}`
      try {
        // (`open`: a session closed while it caught up says 'live' too, and is not)
        let [open, cut, who] = [true, false, 'Ann']
        const quiet = (ps: Person[]) => () => open && ps.every((p) => !p.collab.session.working && p.collab.status === 'live' && !p.collab.pending && !p.ed?.busy) && new Set(ps.map((p) => p.collab.session.rev)).size === 1
        await until(quiet([a, b]), () => at('did not begin'))
        const REFUSED = /changed while it was not connected/
        const stopped = () => a.collab.status === 'error'
        /** what the view has not written goes to the document, as for a save, and the save is done */
        const written = async (p: Person) => {
          await inTime(p.view?.flush() ?? Promise.resolve(), () => at('the text is not written'))
          await inTime(p.client.call('save'), () => at('no save'))
        }
        // (closed while the session has the text written, and started again then or later)
        if (a.view)
          a.view.midway = () => {
            if (!open) return
            midway++
            cut = true
            a.collab.close()
            if (r(2)) return void (a.collab = a.start(who))
            open = false
            setTimeout(() => ((a.collab = a.start(who)), (open = true)), r(20))
          }
        const STOPS = /changed while it was not connected|another user/
        /** closed and started again while something is applied, at once: another color, another user, another address */
        const change = () => {
          if (!open || stopped() || r(3)) return
          changed++
          cut = true
          for (let i = 1 + (r(3) === 0 ? 1 : 0); i > 0; i--) {
            a.collab.close()
            if (r(8) === 0) who = who === 'Ann' ? 'Anna' : 'Ann'
            a.collab = a.start(who, `#00000${r(9)}`)
            if (a.ed && r(3) === 0) run(a, 'w')
          }
        }
        a.during = change
        for (let round = 0; round < 3; round++) {
          const away = r(2) > 0
          if (away) wire(b).drop()
          // (text being composed: what comes is applied once that is over)
          const input = a.ed?.input as unknown as { composing: Sel | null } | undefined
          if (input && r(4) === 0) {
            input.composing = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
            setTimeout(() => ((input.composing = null), change()), 5 + r(60))
            setTimeout(change, r(50))
          }
          for (let i = r(4); i > 0; i--) {
            run(r(2) ? a : b, `${i}x`)
            if (r(2)) await sleep(r(5))
          }
          if (away) wire(b).connect()
          const calm = r(2) > 0
          if (calm) {
            await acted()
            await until(() => stopped() || quiet([a, b])(), () => at('did not settle before'))
            await Promise.all([a, b].map(written))
            await until(() => stopped() || quiet([a, b])(), () => at('did not settle before'))
          }
          await until(() => open, () => at('not started again'))
          if (stopped()) {
            if (!STOPS.test(a.collab.session.error!)) throw new Error(at('stopped'))
            await written(a)
            refused++
            break
          }
          open = false
          a.collab.close()
          const before = calm ? await mark() : ''
          for (let i = r(4); i > 0; i--) {
            run(a, `${i}y`)
            if (r(3) === 0) run(b, `${i}z`)
            if (r(2)) await sleep(r(5))
            if (r(6) === 0) a.collab.close()
          }
          if (calm) await acted()
          if (calm) await a.view?.flush()
          if (calm) await until(() => !a.ed?.busy, () => at('busy'))
          const after = calm ? await mark() : ''
          a.collab = a.start((who = r(3) ? 'Ann' : 'Anna'))
          if (r(4) === 0) {
            a.collab.close()
            a.collab = a.start(who)
          }
          open = true
          await until(() => open && (a.collab.status === 'live' || a.collab.status === 'error'), () => at('neither joined nor refused'))
          await written(a)
          if (a.collab.status === 'error') {
            // (another name with changes not sent: refused for that)
            if (/another user/.test(a.collab.session.error!)) break
            if (!REFUSED.test(a.collab.session.error!)) throw new Error(at('stopped'))
            if (calm && !cut && before === after) throw new Error(at(`refused without a change: ${before}`))
            refused++
            break
          }
          if (calm && before !== after) throw new Error(at(`joined with a change: ${before} ${after}`))
          if (before && before === after) back++
          live++
          await until(() => stopped() || quiet([a, b])(), () => at('did not settle after'))
          if (stopped()) {
            if (!cut || !STOPS.test(a.collab.session.error!)) throw new Error(at('stopped'))
            refused++
            break
          }
          const [x, y] = await Promise.all([a, b].map((p) => p.client.direct('collab.digest')))
          const double = await twice(b)
          if (double.length) throw new Error(at(`in the document twice: ${double}`))
          if (x !== y && quiet([a, b])()) throw new Error(at(`live with another document: ${x} ${y}`))
        }
      } finally {
        for (const p of [a, b]) {
          if (p.view) p.view.midway = undefined
          p.during = undefined
          p.collab.close()
          p.client.destroy()
        }
      }
    }
    if (SEEDS > 20) expect([live, refused, back].every((n) => n > SEEDS / 10)).toBe(true)
    if (process.env.SEEDS) console.log(file, { live, refused, back, midway, changed })
  }, 900_000)
