/**
 * "Restart at 1" and "Clear formatting" in made-up documents: lists on three levels with what stands beside their items
 * (tables, page breaks, notes, prompts, fields, hidden text, content controls, a table of contents, tracked changes),
 * between typing, Enter, joins, deletions, other levels, lists switched on and off, Undo and Redo. The page shows what
 * the saved file has, a restart moves no other number, and Undo gives back what was there (#346).
 * More of them: SEEDS=2000 bun test test/docx-list-random.test.ts
 */
import { expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { opBackspace, opEnter, opInsert } from '../src/react/edit/input'
import { plen, type RRun } from '../src/react/edit/rich'
import { bareDocx, listParts, para, wordPart, type DocxParts } from './docx-builder'
import { docxRoom } from './docx-room'
import { caret, load } from './docx-table-harness'

/** numbers in [0, n), the same ones for a seed */
const numbers = (seed: number) => (n: number) => {
  seed = (seed + 0x6d2b79f5) | 0
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) % n
}
type Rnd = ReturnType<typeof numbers>

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr><w:rPr><w:b/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Veiled"><w:name w:val="Veiled"/><w:rPr><w:vanish/></w:rPr></w:style>' +
  [['Mark', 'footnote reference', '<w:vertAlign w:val="superscript"/>'], ['Ask', 'Placeholder Text', '<w:color w:val="808080"/>'], ['Hidden', 'Hidden', '<w:vanish/>'], ['Link', 'Hyperlink', '<w:color w:val="0563C1"/><w:u w:val="single"/>'], ['Strong', 'Strong', '<w:b/>']]
    .map(([id, name, rPr]) => `<w:style w:type="character" w:styleId="${id}"><w:name w:val="${name}"/><w:rPr>${rPr}</w:rPr></w:style>`)
    .join('')
/** two lists of one definition; `starts`: the first sets starts of its own */
const parts = (starts: boolean): DocxParts => {
  const list = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>', '<w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/>', '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2.%3"/>')
  const over = (l: number, n: number) => `<w:lvlOverride w:ilvl="${l}"><w:startOverride w:val="${n}"/></w:lvlOverride>`
  return {
    styles: STYLES,
    files: {
      'word/numbering.xml': String(list.files!['word/numbering.xml']).replace('</w:num>', `${starts ? over(0, 3) + over(1, 4) : ''}</w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num>`),
      'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="2">${para('note')}</w:footnote>`),
    },
    rels: `${list.rels}<Relationship Id="rN" Type="${R}/footnotes" Target="footnotes.xml"/><Relationship Id="rL" Type="${R}/hyperlink" Target="https://example.org" TargetMode="External"/>`,
    types: `${list.types}<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>`,
  }
}

const LOUD = '<w:b/><w:color w:val="FF0000"/><w:sz w:val="40"/>'
const run = (t: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`
const char = (id: string, more = '') => `<w:rStyle w:val="${id}"/>${more}`
const mark = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`
const field = (code: string, result: string, rPr = LOUD) => `${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${mark('separate')}${run(result, rPr)}${mark('end')}`
const control = (inner: string) => `<w:sdt><w:sdtPr><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`
const change = 'w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"'
/** what may stand in a paragraph beside its text */
const BESIDE: Record<string, string> = {
  loud: run('L', LOUD),
  strong: run('S', char('Strong')),
  note: `<w:r><w:rPr>${char('Mark', '<w:b/>')}</w:rPr><w:footnoteReference w:id="2"/></w:r>`,
  'own mark': `<w:r><w:rPr>${char('Mark')}</w:rPr><w:footnoteReference w:id="2" w:customMarkFollows="1"/></w:r>${run('*', char('Mark'))}`,
  prompt: control(run('Click', char('Ask'))),
  link: `<w:hyperlink r:id="rL">${run('link', char('Link', '<w:b/>'))}</w:hyperlink>`,
  page: field('PAGE', '1'),
  date: field('DATE', '1 May'),
  hidden: run('H', char('Hidden')),
  'hidden here': run('H', '<w:vanish/>'),
  shown: run('V', char('Hidden', '<w:vanish w:val="0"/>')),
  symbol: '<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>',
  'symbol in text': run('\uF0FC', '<w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/>'),
  equation: `<m:oMath><m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>${LOUD}</w:rPr><m:t>x</m:t></m:r></m:oMath>`,
  'page break': `<w:r><w:br w:type="page"/></w:r>${run('P', LOUD)}`,
  'column break': '<w:r><w:br w:type="column"/></w:r>',
  inserted: `<w:ins ${change}>${run('I', LOUD)}</w:ins>`,
  deleted: `<w:del ${change}><w:r><w:rPr>${LOUD}</w:rPr><w:delText>D</w:delText></w:r></w:del>`,
}
const KINDS = Object.keys(BESIDE)

function body(rnd: Rnd, seen: Set<string>) {
  let letter = 0
  const one = (deep = true): string => {
    const kind = rnd(20)
    const list = rnd(8) ? 1 : 2
    const num = kind < 14 ? `<w:numPr><w:ilvl w:val="${rnd(3) ? 0 : 1 + rnd(2)}"/><w:numId w:val="${list}"/></w:numPr>` : ''
    let inner = run(String.fromCharCode(97 + (letter++ % 26)).repeat(2))
    if (!rnd(2)) {
      const what = KINDS[rnd(KINDS.length)]
      seen.add(what)
      inner = rnd(2) ? inner + BESIDE[what] : BESIDE[what] + inner
    }
    const p = (pPr: string) => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`
    if (!deep || kind < 12) return p(num)
    if (kind === 12) return (seen.add('control around'), control(p(num)))
    if (kind === 13) return (seen.add('section'), p(num + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>'))
    if (kind === 14) return (seen.add('heading'), p('<w:pStyle w:val="Heading1"/>'))
    if (kind === 15) return (seen.add('veiled'), `<w:p><w:pPr><w:pStyle w:val="Veiled"/></w:pPr>${run('seen', char('Hidden'))}</w:p>`)
    if (kind < 18) {
      seen.add('table')
      const nested = rnd(3) ? '' : (seen.add('nested table'), `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${one(false)}</w:tc></w:tr></w:tbl>`)
      return `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${nested}${one(false)}</w:tc><w:tc><w:tcPr/>${one(false)}${one(false)}</w:tc></w:tr></w:tbl>${para('t')}`
    }
    if (kind === 18) return (seen.add('contents'), `<w:p>${mark('begin')}<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>${mark('separate')}${run('Contents')}</w:p><w:p>${run('more')}${mark('end')}</w:p>`)
    return p('')
  }
  let out = ''
  for (let i = 5 + rnd(5); i; i--) out += one()
  return out + para('End')
}

type Numbered = { at: string; p: Paragraph }
const flat = (blocks: Block[], at = ''): Numbered[] => blocks.flatMap((b, i) => (b.t === 'p' ? [{ at: `${at}${i}`, p: b }] : b.t === 'tbl' ? b.rows.flatMap((r, ri) => r.cells.flatMap((c, ci) => flat(c.blocks, `${at}${i}.${ri}.${ci}.`))) : []))
/** the runs with what is seen of them, text of one look as one */
const looks = (p: Paragraph) => {
  const out: [string, string][] = []
  for (const r of p.runs as (RRun & { s?: Record<string, unknown>; t: string })[]) {
    if (r.t === 'shape' || (r.t === 'text' && !r.text)) continue
    const { b, i, color, sz, va, font } = (r.s ?? {}) as Record<string, unknown>
    const key = JSON.stringify([r.t === 'text' ? '' : r.t, !!b, !!i, color ?? '', sz, va ?? '', String(font ?? '').split(',')[0]])
    if (out.length && out[out.length - 1][0] === key && r.t === 'text') out[out.length - 1][1] += r.text
    else out.push([key, r.text ?? ''])
  }
  return out.map(([k, t]) => `${t}${k}`).join('')
}
const shown = (blocks: Block[], look = true) => flat(blocks).map(({ at, p }) => `${at} ${p.pb ? '^' : ''}${p.marker?.text ?? '-'} ${look ? looks(p) : (p.runs as RRun[]).map((r) => r.text ?? '').join('')}`)
const texts = (blocks: Block[]) => flat(blocks).map(({ p }) => (p.runs as RRun[]).map((r) => r.text ?? '').join('')).join('|')

/** what the numbers are after a restart at `at`: 1 there, counted on in that list, and as they were everywhere else on its way */
function restarted(before: Numbered[], at: string): Map<string, number> {
  const from = before.findIndex((x) => x.at === at)
  const { p } = before[from]
  const lvl = p.pd?.ilvl ?? p.ilvl ?? 0
  const want = new Map(before.slice(0, from).flatMap((x) => (x.p.marker?.num ? [[x.at, x.p.marker.num.n] as [string, number]] : [])))
  let n = 0
  for (const x of before.slice(from)) {
    const num = x.p.marker?.num
    if (!num) continue
    const l = x.p.pd?.ilvl ?? x.p.ilvl ?? 0
    // (items of the other list of that definition count with it: what they are then is not said here)
    if (x.p.marker!.list !== p.marker!.list) break
    if (l < lvl) break
    // (an item of a table within a table is not edited here: it stays in the list it is in)
    if (x.at.split('.').length > 4) break
    if (l === lvl) want.set(x.at, ++n)
  }
  return want
}

const count = { restarts: 0, clears: 0, seen: new Set<string>() }
type Doc = Pick<Awaited<ReturnType<typeof load>>, 'ed' | 'blocks' | 'settle'>

/** one command somewhere; what it was, null when there was nothing to do */
async function command(d: Doc, rnd: Rnd, alone = true): Promise<string | null> {
  const { ed } = d
  const at = flat(d.blocks).filter((x) => ed.para(x.at))
  if (!at.length) return null
  const { at: pa, p } = at[rnd(at.length)]
  const len = plen(p.runs as RRun[])
  const o = rnd(len + 1)
  const top = !pa.includes('.')
  const op = rnd(12)
  ed.input.lastSel = caret(pa, o)
  // (as the view does when the caret goes somewhere else)
  ed.clearPending()
  if (op < 4) {
    const place = ed.restartable()
    if (!place) return null
    const want = restarted(flat(d.blocks), place)
    ed.restartList()
    if (alone) await d.settle()
    const now = new Map(flat(d.blocks).map((x) => [x.at, x.p.marker?.num?.n]))
    for (const [k, n] of want) if (alone && now.get(k) !== n) throw new Error(`Restart at ${place}: ${k} is ${now.get(k)}, not ${n}`)
    count.restarts++
    return `Restart at ${place}`
  }
  if (op < 6) {
    const was = texts(d.blocks)
    const all = rnd(2) > 0
    const last = at[at.length - 1]
    ed.input.lastSel = all ? { a: { pa: at[0].at, o: 0 }, f: { pa: last.at, o: plen(last.p.runs as RRun[]) } } : { a: { pa, o: 0 }, f: { pa, o: len } }
    ed.clearFormat()
    if (alone) await d.settle()
    if (alone && texts(d.blocks) !== was) throw new Error(`Clear took text: ${was} -> ${texts(d.blocks)}`)
    count.clears++
    return `Clear ${all ? 'all' : pa}`
  }
  if (op === 6) opEnter(ed, caret(pa, o))
  else if (op === 7) opInsert(ed, caret(pa, o), 'z')
  else if (op === 8) opBackspace(ed, caret(pa, 0))
  else if (op === 9 && top && d.blocks.length > 3 && !p.pb) ed.input.lastSel = opBackspace(ed, { a: { pa, o: 0 }, f: { pa, o: len } }) as never ?? caret(pa)
  else if (op === 10) ed.toggleList(rnd(2) ? 'number' : 'bullet')
  else ed.indent(rnd(2) ? 1 : -1)
  if (alone) await d.settle()
  return `${['Enter', 'type', 'join', 'empty', 'list', 'level'][op - 6]} ${pa}:${o}`
}

async function check(seed: number) {
  const rnd = numbers(seed)
  const d = await load(await bareDocx(body(rnd, count.seen), parts(!rnd(3))))
  const start = shown(d.blocks).join('\n')
  const steps: string[] = []
  const same = async (want?: string) => {
    await d.settle()
    const now = shown(d.blocks).join('\n')
    const again = await d.reopen()
    const saved = shown(again.blocks).join('\n')
    again.close()
    if (now !== saved || (want !== undefined && now !== want)) throw new Error(`page:\n${now}\nfile:\n${saved}${want === undefined ? '' : `\nwanted:\n${want}`}`)
    return now
  }
  try {
    for (let i = 5; i; i--) {
      const step = await command(d, rnd)
      if (step) steps.push(step)
    }
    const end = await same()
    let n = 0
    for (; d.ed.canUndo; n++) d.ed.undo()
    await same(start)
    while (n--) d.ed.redo()
    await same(end)
  } catch (e) {
    throw new Error(`seed ${seed}: ${steps.join(', ')}\n${start}\n${e instanceof Error ? e.message : e}`)
  } finally {
    d.close()
  }
}

const [FROM, SEEDS] = [Number(process.env.FROM ?? 1), Number(process.env.SEEDS ?? 80)]

test('restarted and cleared, with what else is done in a list: the page has what the file has, Undo and Redo go all the way', async () => {
  const failed: string[] = []
  for (let seed = FROM; seed < FROM + SEEDS; seed++) await check(seed).catch((e) => failed.push(String(e.message)))
  if (failed.length) console.log(`${failed.length} of ${SEEDS}\n${failed.slice(0, Number(process.env.SHOW ?? 5)).join('\n\n')}`)
  expect(failed.length).toBe(0)
  // (what is meant to be tested was there)
  expect(count.restarts).toBeGreaterThan(SEEDS / 2)
  expect(count.clears).toBeGreaterThan(SEEDS / 3)
  if (SEEDS >= 80) expect([...KINDS, 'table', 'nested table', 'contents', 'heading', 'section', 'control around', 'veiled'].filter((k) => !count.seen.has(k))).toEqual([])
}, 600_000)

test('the same by two people at the same moment: both have one page, and it is what each file has', async () => {
  const failed: string[] = []
  for (let seed = FROM; seed < FROM + SEEDS / 8; seed++) {
    const rnd = numbers(seed)
    const { a, b, shows } = await docxRoom(body(rnd, new Set()), (x) => shown(x, false), parts(!rnd(3)))
    const steps: (string | null)[] = []
    try {
      for (let i = 3; i; i--) {
        steps.push(...(await Promise.all([command(a, rnd, false), command(b, rnd, false)])))
        await shows()
      }
    } catch (e) {
      failed.push(`seed ${seed}: ${steps.join(', ')}\n${e instanceof Error ? e.message : e}`)
    }
  }
  if (failed.length) console.log(failed.slice(0, 3).join('\n\n'))
  expect(failed.length).toBe(0)
}, 600_000)
