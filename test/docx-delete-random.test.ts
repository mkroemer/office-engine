/**
 * Deletions in made-up documents of paragraphs, page and column breaks, sections, tables and a table of contents: what
 * the page shows after Delete, Undo and Redo is what the saved file has, and Undo gives back what was there (#167).
 * More of them: SEEDS=2000 bun test test/docx-delete-random.test.ts
 */
import { expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { opDelete } from '../src/react/edit/input'
import { bareDocx, para, table } from './docx-builder'
import { load, textOf } from './docx-table-harness'

/** numbers in [0, n), the same ones for a seed */
const numbers = (seed: number) => (n: number) => {
  seed = (seed + 0x6d2b79f5) | 0
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) % n
}

const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const br = (type: string) => `<w:r><w:br w:type="${type}"/></w:r>`
const field = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`
const toc = `<w:p>${field('begin')}<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>${field('separate')}${run('Contents one')}</w:p><w:p>${run('Contents two')}${field('end')}</w:p>`

function body(rnd: (n: number) => number) {
  let letter = 0
  const word = () => String.fromCharCode(65 + (letter++ % 26)).repeat(1 + rnd(3))
  const text = (sect: boolean) => {
    let inner = run(word())
    // (every second paragraph has breaks in it)
    if (rnd(2)) for (let i = rnd(2) + 1; i; i--) inner += br(rnd(4) ? 'page' : 'column') + (rnd(6) ? run(word()) : '')
    return `<w:p>${sect ? '<w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>' : ''}${inner}</w:p>`
  }
  let out = ''
  for (let i = 3 + rnd(5); i; i--) {
    const kind = rnd(12)
    out += kind < 6 ? text(false) : kind < 8 ? text(true) : kind < 11 ? table([[word(), word()]]) : toc
  }
  return out + (rnd(2) ? para('End') : text(false))
}

const shown = (blocks: Block[]) => blocks.map((b) => (b.t === 'p' ? `${b.pb ? '^' : ''}${b.pid === undefined ? '=' : ''}${textOf(b)}` : b.t === 'tbl' ? `[${b.rows.flatMap((r) => r.cells.map((c) => c.blocks.map(textOf).join('/'))).join('|')}]` : '§')).join(' ')

/** true: it went over a table, beside a paragraph a break cuts, and was done */
async function check(seed: number): Promise<boolean> {
  const rnd = numbers(seed)
  const d = await load(await bareDocx(body(rnd)))
  const places = d.blocks.flatMap((b, i) => (b.t === 'p' && d.ed.para(String(i)) ? [i] : []))
  if (!places.length) return d.close(), false
  const place = (i: number) => ({ pa: String(i), o: rnd(textOf(d.blocks[i]).length + 1) })
  const [i, j] = [places[rnd(places.length)], places[rnd(places.length)]].sort((a, b) => a - b)
  const [s, e] = [place(i), place(j)]
  if (i === j && s.o > e.o) [s.o, e.o] = [e.o, s.o]
  const start = shown(d.blocks)
  const parts = (k: number) => d.blocks.filter((b) => b.t === 'p' && b.pid === (d.blocks[k] as Paragraph).pid).length > 1
  const beside = d.blocks.slice(i, j).some((b) => b.t === 'tbl') && (parts(i) || parts(j))
  const at = `seed ${seed}: ${start} from ${s.pa}:${s.o} to ${e.pa}:${e.o}`
  const steps: string[] = []
  const same = async (step: string, want?: string) => {
    await d.settle()
    const now = shown(d.blocks)
    steps.push(`${step}: ${now}`)
    const again = await d.reopen()
    const saved = shown(again.blocks)
    again.close()
    if (saved !== now || (want !== undefined && now !== want)) throw new Error(`${at}\n${steps.join('\n')}\nin the file: ${saved}${want === undefined ? '' : `\nwanted: ${want}`}`)
    return now
  }
  // suggested: nothing leaves the file, and rejecting all of it, read again, gives the document as it was
  d.ed.tracking = true
  opDelete(d.ed, { a: s, f: e })
  await same('Suggested', start)
  const read = await d.reopen()
  read.ed.review(false, true)
  await read.settle()
  const back = `${shown(read.blocks)} ${(await read.xml()).match(/<w:(del|ins) [^>]*>/)?.[0] ?? ''}`.trim()
  read.close()
  if (back !== start) throw new Error(`${at}\nrejected: ${back}`)
  if (d.ed.canUndo) d.ed.undo()
  await same('Undo', start)
  d.ed.tracking = false
  opDelete(d.ed, { a: s, f: e })
  const after = await same('Delete')
  if (d.ed.canUndo) {
    d.ed.undo()
    await same('Undo', start)
    d.ed.redo()
    await same('Redo', after)
    d.ed.undo()
    await same('Undo', start)
  } else if (after !== start) throw new Error(`${at}\nchanged with no step to undo: ${after}`)
  d.close()
  return beside && after !== start
}

test('what is shown after Delete, Undo and Redo is what the file has', async () => {
  const failed: string[] = []
  let done = 0
  const [from, n] = [Number(process.env.FROM ?? 1), Number(process.env.SEEDS ?? 80)]
  for (let seed = from; seed < from + n; seed++) await check(seed).then((x) => (done += +x), (e) => failed.push(e instanceof Error ? e.message : String(e)))
  if (failed.length) console.log(`${failed.length} of ${n}\n${failed.slice(0, 12).join('\n\n')}`)
  expect(failed.length).toBe(0)
  expect(done).toBeGreaterThan(n / 20)
}, 600_000)
