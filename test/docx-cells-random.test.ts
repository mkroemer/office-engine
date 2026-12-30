/**
 * Selections with an end in a table cell, in made-up documents of paragraphs, sections and tables (cells of several
 * paragraphs, merged ones, tables in cells, hidden text and rows) with fields, links, notes, pictures, breaks and the
 * like in the text: Delete, typing, Undo and Redo show what the saved file has, and what was suggested is taken back
 * whole by Reject all (#215).
 * More of them: FROM=1000 SEEDS=2000 bun test test/docx-cells-random.test.ts
 */
import { expect, test } from 'bun:test'
import { isHidden } from '../src/core/docx/table-look'
import type { Block, Paragraph } from '../src/core/docx/types'
import { opDelete, opInsert } from '../src/react/edit/input'
import { bareDocx, listParts, para, wordPart, type DocxParts } from './docx-builder'
import { docxRoom } from './docx-room'
import { load, textOf } from './docx-table-harness'

/** numbers in [0, n), the same ones for a seed */
const numbers = (seed: number) => (n: number) => {
  seed = (seed + 0x6d2b79f5) | 0
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) % n
}

const HIDE = '<w:rPr><w:vanish/></w:rPr>'
const run = (t: string) => `<w:r><w:t>${t}</w:t></w:r>`
const mark = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`
/** what stands in the text, by name */
const THINGS: Record<string, (word: () => string) => string> = {
  field: (w) => `${mark('begin')}<w:r><w:instrText xml:space="preserve"> DATE </w:instrText></w:r>${mark('separate')}${run(w())}${mark('end')}`,
  link: (w) => `<w:hyperlink r:id="rIdL">${run(w())}</w:hyperlink>`,
  note: () => '<w:r><w:footnoteReference w:id="2"/></w:r>',
  prompt: (w) => `<w:sdt><w:sdtPr><w:id w:val="7"/><w:showingPlcHdr/></w:sdtPr><w:sdtContent>${run(w())}</w:sdtContent></w:sdt>`,
  control: (w) => `<w:sdt><w:sdtPr><w:id w:val="8"/></w:sdtPr><w:sdtContent>${run(w())}</w:sdtContent></w:sdt>`,
  equation: () => '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>q</m:t></m:r></m:oMath>',
  picture: () => '<w:r><w:drawing><wp:inline><wp:extent cx="127000" cy="127000"/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdP"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>',
  box: (w) => `<w:r><w:pict><v:shape style="width:50pt;height:20pt"><v:textbox><w:txbxContent>${para(w())}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`,
  page: (w) => `<w:r><w:br w:type="page"/></w:r>${run(w())}`,
  column: (w) => `<w:r><w:br w:type="column"/></w:r>${run(w())}`,
  hidden: () => `<w:r>${HIDE}<w:t>hid</w:t></w:r>`,
  bold: (w) => `<w:r><w:rPr><w:b/></w:rPr><w:t>${w()}</w:t></w:r>`,
}
const KINDS = Object.keys(THINGS)
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const LIST = listParts('<w:start w:val="4"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')
const PARTS: DocxParts = {
  styles: '<w:style w:type="paragraph" w:styleId="Mid"><w:name w:val="Mid"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>',
  files: { ...LIST.files, 'word/media/p.png': PNG, 'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="2">${para('note')}</w:footnote>`) },
  rels: `${LIST.rels}<Relationship Id="rIdL" Type="${REL}/hyperlink" Target="https://a.example/" TargetMode="External"/><Relationship Id="rIdP" Type="${REL}/image" Target="media/p.png"/><Relationship Id="rIdF" Type="${REL}/footnotes" Target="footnotes.xml"/>`,
  types: `${LIST.types}<Default Extension="png" ContentType="image/png"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>`,
}
/** how many of the documents tried held each */
const met = new Map<string, number>()
const FINDS = { field: /DATE/, link: /w:hyperlink/, note: /footnoteReference/, prompt: /showingPlcHdr/, equation: /m:oMath/, picture: /pic:pic/, box: /txbxContent/, page: /w:type="page"/, column: /w:type="column"/, hidden: /w:vanish/, row: /<w:hidden/, merged: /gridSpan/, nested: /<w:tc>(?:(?!<\/w:tc>).)*<w:tbl>/s, toc: /TOC/, section: /<w:pPr><w:sectPr>/, list: /numPr/ }

function body(rnd: (n: number) => number) {
  let letter = 0
  const word = () => String.fromCharCode(97 + (letter++ % 24)).repeat(1 + rnd(3)).replace('x', 'y')
  const text = (sect = false) => {
    let inner = rnd(5) ? run(word()) : ''
    if (!rnd(3)) for (let i = 1 + rnd(2); i; i--) inner += THINGS[KINDS[rnd(KINDS.length)]](word) + (rnd(2) ? run(word()) : '')
    const pr = sect ? '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>' : ['', '', '', '', '<w:pStyle w:val="Mid"/>', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'][rnd(6)]
    return `<w:p>${pr && `<w:pPr>${pr}</w:pPr>`}${inner}</w:p>`
  }
  const toc = () => `<w:p>${mark('begin')}<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>${mark('separate')}${run('Contents one')}</w:p><w:p>${run('Contents two')}${mark('end')}</w:p>`
  const hidden = () => `<w:p><w:pPr>${HIDE}</w:pPr>${rnd(3) ? `<w:r>${HIDE}<w:t>${word()}</w:t></w:r>` : ''}</w:p>`
  const cell = (deep: boolean, pr = '') => {
    let inner = ''
    for (let i = rnd(3); i; i--) inner += rnd(6) ? text() : rnd(2) ? hidden() : deep ? '' : grid(true)
    return `<w:tc><w:tcPr>${pr}</w:tcPr>${inner}${rnd(12) ? text() : hidden()}</w:tc>`
  }
  const grid = (deep = false): string => {
    const cols = 1 + rnd(3)
    let rows = ''
    for (let i = 1 + rnd(3); i; i--) rows += `<w:tr>${rnd(12) ? '' : '<w:trPr><w:hidden/></w:trPr>'}${cols > 1 && !rnd(4) ? cell(deep, `<w:gridSpan w:val="${cols}"/>`) : Array.from({ length: cols }, () => cell(deep)).join('')}</w:tr>`
    return `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(cols)}</w:tblGrid>${rows}</w:tbl>`
  }
  let out = grid()
  for (let i = 1 + rnd(5); i; i--) {
    const kind = rnd(14)
    out += kind < 6 ? text() : kind < 7 ? text(true) : kind < 8 ? toc() : grid()
  }
  return (rnd(2) ? text() : '') + out + para('End')
}

/** what stands in the text and is none: hidden or a mark of a field, or an object */
const sign = (b: Paragraph) => b.runs.map((r) => (r.t === 'text' ? r.text : r.t === 'shape' && !r.w ? '~' : `{${r.t}}`)).join('')
const shown = (blocks: Block[]): string =>
  blocks.map((b) => (b.t === 'p' ? `${b.pb ? '^' : ''}${sign(b)}` : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => shown(c.blocks)).join('|')).join(' // ')}]` : '§')).join('/')

type Doc = Pick<Awaited<ReturnType<typeof load>>, 'blocks' | 'ed'>
/** the paragraphs an end of the selection can be put in: that take text, and are seen (no caret goes into a hidden row) */
const placesOf = (d: Doc) => {
  const seen = (p: Paragraph) => (p.runs.length ? !!textOf(p) : !(p.caret as { s?: { vanish?: boolean } } | undefined)?.s?.vanish)
  return d.blocks.flatMap((b, i) => (b.t === 'p' ? [String(i)] : b.t === 'tbl' ? b.rows.flatMap((r, ri) => (isHidden(r) ? [] : r.cells).flatMap((c, ci) => c.blocks.map((_, pi) => `${i}.${ri}.${ci}.${pi}`))) : [])).filter((pa) => { const p = d.ed.para(pa); return p && seen(p) })
}

async function check(seed: number): Promise<boolean> {
  const rnd = numbers(seed)
  const d = await load(await bareDocx(body(rnd), PARTS))
  const places = placesOf(d)
  const pick = () => { const k = rnd(places.length); return { k, pa: places[k], o: rnd(textOf(d.ed.para(places[k])!).length + 1) } }
  const [x, y] = [pick(), pick()]
  if (!x.pa.includes('.') && !y.pa.includes('.')) return d.close(), false
  // (one in one cell is as one outside tables: it takes nothing over a table there, and suggested it takes objects and
  // hidden text for good)
  const list = (pa: string) => pa.slice(0, pa.lastIndexOf('.'))
  if (list(x.pa) === list(y.pa)) return d.close(), false
  const sel = { a: { pa: x.pa, o: x.o }, f: { pa: y.pa, o: y.o } }
  const start = shown(d.blocks)
  const took = (await d.xml()).match(/<w:body>.*/s)![0]
  const at = `seed ${seed}: ${start} from ${x.pa}:${x.o} to ${y.pa}:${y.o}`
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
  const back = async (tries = 3) => {
    while (d.ed.canUndo && tries--) d.ed.undo()
    await same('Undo', start)
  }
  const act = (typed: string) => (typed ? opInsert(d.ed, sel, typed) : opDelete(d.ed, sel))
  for (const typed of ['', 'X']) {
    // suggested: nothing leaves the file, and rejecting all of it, read again, gives the document as it was
    d.ed.tracking = true
    act(typed)
    const marked = await same(`Suggested ${typed}`)
    if (marked.replace('X', '') !== start || marked.length !== start.length + typed.length) throw new Error(`${at}\nsuggested: ${marked}`)
    const read = await d.reopen()
    await read.ed.reviewAll(false)
    await read.settle()
    const left = `${shown(read.blocks)} ${(await read.xml()).match(/<w:(del|ins) [^>]*>/)?.[0] ?? ''}`.trim()
    read.close()
    if (left !== start) throw new Error(`${at}\n${steps.join('\n')}\nrejected: ${left}`)
    await back()
  }
  d.ed.tracking = false
  for (const typed of ['', 'X']) {
    act(typed)
    const after = await same(typed ? 'Typed' : 'Delete')
    // (seen: hidden text is not read as text)
    // (refused, and nothing changed, where a page break cuts the text outside that it would join: #167)
    const cut = [x, y].some(({ pa }) => d.blocks.some((b, i) => !pa.includes('.') && Math.abs(i - Number(pa)) < 2 && b.t === 'p' && b.pb))
    if (typed && !after.includes('X') && !(cut && after === start)) throw new Error(`${at}\ntyped, and not seen: ${after}`)
    if (after !== start && d.ed.canUndo) {
      const steps = typed && x.pa !== y.pa ? 2 : 1
      await back(steps)
      for (let i = 0; i < steps; i++) d.ed.canRedo && d.ed.redo()
      await same('Redo', after)
      await back()
    } else if (after !== start) throw new Error(`${at}\nchanged with no step to undo: ${after}`)
  }
  // cut, and pasted at the end: all the text is there once (all is copied and nothing goes, where a cell holds a table)
  const text = () => [...shown(d.blocks).replace(/\{\w+\}|[^a-zA-Z0-9]/g, '')].sort().join('')
  const all = text()
  const kept = new Map<string, string>()
  const data = { files: [], setData: (type: string, v: string) => void kept.set(type, v), getData: (type: string) => kept.get(type) ?? '' } as unknown as DataTransfer
  // (a table of contents is only read: it stays, and is copied)
  if (!/TOC/.test(took) && d.ed.copy(sel, data, true) && text() !== all) {
    await d.settle()
    const left = shown(d.blocks)
    const end = { pa: String(d.blocks.reduce((n, _, i) => (d.ed.para(String(i)) ? i : n), 0)), o: 0 }
    d.ed.pasteRich({ a: end, f: end }, data)
    const now = await same('Cut and pasted')
    if (text() !== all) throw new Error(`${at}\ncut: ${left}\npasted: ${now}\n${all}\n${text()}`)
    await back(9)
  }
  for (const [name, find] of Object.entries(FINDS)) if (find.test(took)) met.set(name, (met.get(name) ?? 0) + 1)
  d.close()
  return true
}

test('what is shown after Delete, typing, Undo and Redo is what the file has, and Reject all gives the document back', async () => {
  const failed: string[] = []
  let done = 0
  const [from, n] = [Number(process.env.FROM ?? 1), Number(process.env.SEEDS ?? 50)]
  for (let seed = from; seed < from + n; seed++) await check(seed).then((x) => (done += +x), (e) => failed.push(e instanceof Error ? e.message : String(e)))
  if (failed.length) console.log(`${failed.length} of ${n}\n${failed.slice(0, 8).join('\n\n')}`)
  expect(failed.length).toBe(0)
  expect(done).toBeGreaterThan(n / 2)
  // (each of them was met)
  expect(Object.keys(FINDS).filter((k) => (met.get(k) ?? 0) < n / 50)).toEqual([])
}, 600_000)

test('two people: one deletes, or types over, cells and text, suggesting or not, the other types meanwhile; both have the same, and so have the files', async () => {
  let [from, n, done] = [Number(process.env.FROM ?? 1), Math.ceil(Number(process.env.SEEDS ?? 50) / 3), 0]
  for (let seed = from; seed < from + n; seed++) {
    const rnd = numbers(seed * 31)
    const { a, b, shows } = await docxRoom(body(rnd), shown, PARTS)
    const places = placesOf(a)
    const pick = () => { const pa = places[rnd(places.length)]; return { pa, o: rnd(textOf(a.ed.para(pa)!).length + 1) } }
    const [x, y, z] = [pick(), pick(), pick()]
    // (both ends in one cell: as outside tables, see above)
    if (x.pa.slice(0, x.pa.lastIndexOf('.')) === y.pa.slice(0, y.pa.lastIndexOf('.'))) continue
    const start = shown(a.blocks)
    const [tracked, typed, first] = [rnd(2), rnd(2), rnd(2)]
    a.ed.tracking = !!tracked
    const act = () => (typed ? opInsert(a.ed, { a: x, f: y }, 'X') : opDelete(a.ed, { a: x, f: y }))
    const other = () => opInsert(b.ed, { a: z, f: z }, 'ZZ')
    first ? (act(), other()) : (other(), act())
    const at = `seed ${seed}: ${start} from ${x.pa}:${x.o} to ${y.pa}:${y.o}${typed ? ', typed over' : ''}${tracked ? ', suggested' : ''}, typed at ${z.pa}:${z.o}${first ? ' after' : ' before'}`
    const now = await shows().catch((e: Error) => { throw new Error(`${at}\n${e.message}`) })
    // (what the other typed is there: suggested, always; else where it is outside of the tables and the text that were taken)
    const [p, q, r] = [x, y, z].map(({ pa }) => Number(pa.split('.')[0]))
    if (!(now as string).includes('ZZ') && (tracked || r < Math.min(p, q) || r > Math.max(p, q))) throw new Error(`${at}\n${now}`)
    done++
  }
  expect(done).toBeGreaterThan(n / 2)
}, 600_000)
