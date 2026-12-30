/**
 * A link asked for in the text of a slide while others write in it (#413): it goes to the text that was selected, where
 * that is when the address is given; to nothing once that text, its box or its slide is gone.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import type { Sel } from '../src/react/edit/rich'
import { PptxEditor } from '../src/react/pptx/PptxEditor'
import { Rng } from './collab-fuzz-lib'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const URL = 'https://site.test'
const at = (a: number, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })

/** an editor in a box with these paragraphs, and what a collaborator makes of them; `link`: the address its first run has */
async function open(lines: string[], link?: string) {
  const z = { ...SAMPLE }
  const run = (t: string, i: number) => `<a:r><a:rPr lang="en-US">${link && !i ? '<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId900" tooltip="tip"/>' : ''}</a:rPr><a:t>${t}</a:t></a:r>`
  const shape = `<p:sp><p:nvSpPr><p:cNvPr id="900" name="L"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5000000" cy="4000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${lines.map((l) => `<a:p>${l.split('|').map(run).join('')}</a:p>`).join('')}</p:txBody></p:sp>`
  z['ppt/slides/slide1.xml'] = strToU8(strFromU8(z['ppt/slides/slide1.xml']).replace('</p:spTree>', shape + '</p:spTree>'))
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  if (link) z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', `<Relationship Id="rId900" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${link}" TargetMode="External"/></Relationships>`))
  const engine = new Engine(() => {})
  await engine.open(new Blob([zipSync(z) as BlobPart]), { name: 'a.pptx' })
  const calls: string[] = []
  const editor = new PptxEditor({ call: (m: string, ...a: unknown[]) => (calls.push(m), engine.call(m as 'save', a)) } as unknown as DocumentClient)
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const textIn = (m: SlideModel) => { const el = m.els.find((e) => e.t === 'shape' && e.sid === 900); return el?.t === 'shape' ? el.text! : undefined }
  editor.begin(0, 900, textIn(model)!)
  let gone = 0
  editor.onHeldGone = () => gone++
  let theirs = structuredClone(model)
  return {
    editor,
    calls,
    gone: () => gone,
    /** the box as a collaborator left it (each paragraph in the look of its first run); null: without the box */
    others: (now: string[] | null) => {
      theirs = structuredClone(theirs)
      if (!now) theirs.els = theirs.els.filter((e) => !(e.t === 'shape' && e.sid === 900))
      else {
        const body = textIn(theirs)!
        body.paras = now.map((t, i) => { const p = structuredClone(body.paras[Math.min(i, body.paras.length - 1)]); return { ...p, runs: [{ ...p.runs[0], text: t }] } })
      }
      editor.incoming(theirs)
    },
  }
}
const said = (e: PptxEditor) => e.paras.map((p) => p.runs.map((r) => { const to = e.state({ a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }) && (r as { d?: { link?: string }; link?: { href?: string } }); const h = to?.d?.link ?? to?.link?.href; return h ? `[${r.text}]` : r.text }).join('').replaceAll('][', ''))

const cases: Record<string, { lines: string[]; sel: Sel; others: string[] | null; want: string[] | null }> = {
  'words in front of it': { lines: ['TARGET'], sel: at(0, 0, 0, 6), others: ['new words TARGET'], want: ['new words [TARGET]'] },
  'words after it': { lines: ['TARGET'], sel: at(0, 0, 0, 6), others: ['TARGET more'], want: ['[TARGET] more'] },
  'words in it': { lines: ['TARGET'], sel: at(0, 0, 0, 6), others: ['TARxxGET'], want: ['[TARxxGET]'] },
  'selected backwards': { lines: ['a TARGET'], sel: { a: { pa: '0', o: 8 }, f: { pa: '0', o: 2 } }, others: ['a new TARGET'], want: ['a new [TARGET]'] },
  'a paragraph before it': { lines: ['one', 'TARGET'], sel: at(1, 0, 1, 6), others: ['zero', 'one', 'TARGET'], want: ['zero', 'one', '[TARGET]'] },
  'Enter in it': { lines: ['TARGET'], sel: at(0, 0, 0, 6), others: ['TAR', 'GET'], want: ['[TAR]', '[GET]'] },
  'a part of it deleted with the text before': { lines: ['a TARGET z'], sel: at(0, 2, 0, 8), others: ['GET z'], want: ['[GET] z'] },
  'the same letters around it': { lines: ['aaaa'], sel: at(0, 1, 0, 3), others: ['aaaaa'], want: ['aa[aa]a'] },
  'all of it deleted': { lines: ['a TARGET z'], sel: at(0, 2, 0, 8), others: ['a  z'], want: null },
  'written over': { lines: ['a TARGET z'], sel: at(0, 2, 0, 8), others: ['a other z'], want: null },
  'written over with shared letters': { lines: ['a target z'], sel: at(0, 2, 0, 8), others: ['a other z'], want: null },
  'written over with shared end letter while both sides change': { lines: ['plan officeengine engine'], sel: at(0, 5, 0, 17), others: ['Zplan endoffice engineZ'], want: null },
  'written over with shared end letter in short context while both sides change': { lines: ['engine officeice x1'], sel: at(0, 7, 0, 16), others: ['Zengine iceengine x1Z'], want: null },
  'written over with shared start letter while both sides change': { lines: ['a target z'], sel: at(0, 2, 0, 8), others: ['Za taper zZ'], want: null },
  'typed at the start and the end': { lines: ['office-engine'], sel: at(0, 3, 0, 7), others: ['Aoffice-engineB'], want: ['Aoff[ice-]engineB'] },
  'typed at both ends of a single word': { lines: ['officeengine'], sel: at(0, 3, 0, 7), others: ['AofficeengineB'], want: ['Aoff[icee]ngineB'] },
  'deleted before and typed after': { lines: ['office-engine'], sel: at(0, 3, 0, 7), others: ['ffice-engineB'], want: ['ff[ice-]engineB'] },
  'typed at start, inside, and end': { lines: ['office-engine'], sel: at(0, 3, 0, 7), others: ['AofficXe-engineB'], want: ['Aoff[icXe-]engineB'] },
  'its paragraph deleted': { lines: ['one', 'TARGET', 'end'], sel: at(1, 0, 1, 6), others: ['one', 'end'], want: null },
  'the box deleted': { lines: ['TARGET'], sel: at(0, 0, 0, 6), others: null, want: null },
}
describe('a link asked for in a slide, and meanwhile', () => {
  for (const [name, c] of Object.entries(cases))
    test(name, async () => {
      const x = await open(c.lines)
      x.editor.input.lastSel = c.sel
      expect(x.editor.holdLink()).toBe(true)
      x.others(c.others)
      expect(x.gone()).toBe(c.want ? 0 : 1)
      if (!c.want) return
      expect(x.editor.setLink(URL)).toBe(true)
      expect(said(x.editor)).toEqual(c.want)
      x.editor.end()
    })
  test('a caret in a link: the whole link, where it is; gone once the link is', async () => {
    const x = await open(['TARGET| after'], 'https://old.test')
    x.editor.input.lastSel = at(0, 3)
    x.editor.holdLink()
    x.others(['new TARGET after'])
    expect(x.gone()).toBe(0)
    const y = await open(['TARGET| after'], 'https://old.test')
    y.editor.input.lastSel = at(0, 3)
    y.editor.holdLink()
    y.others([' after'])
    expect(y.gone()).toBe(1)
  })
  test('the box left: gone, and no link later', async () => {
    const x = await open(['TARGET'])
    x.editor.input.lastSel = at(0, 0, 0, 6)
    x.editor.holdLink()
    x.editor.end()
    expect(x.gone()).toBe(1)
    expect(x.editor.setLink(URL)).toBe(false)
  })
})

describe('a link of the file given back as it is', () => {
  for (const to of ['files.old/report.xlsx', 'sub.dir/a.pdf', 'v1.2/plan.docx', '../x.docx', 'mailto:ann@site.test?subject=two%20words', 'https://site.test/' + 'a'.repeat(3000)])
    test(to.slice(0, 40), async () => {
      const x = await open(['TARGET| after'], to)
      const sel = at(0, 3)
      x.editor.input.lastSel = sel
      const had = x.editor.state()!.link
      expect(had).toBe(to)
      x.editor.holdLink()
      x.calls.length = 0
      expect(x.editor.setLink(had!)).toBe(false)
      expect(x.calls).toEqual([])
      // (another file in the folder stays a file)
      if (to === 'files.old/report.xlsx') {
        expect(x.editor.setLink('files.old/report2.xlsx')).toBe(true)
        expect(x.editor.state(at(0, 0, 0, 6))!.link).toBe('files.old/report2.xlsx')
      }
      x.editor.end()
    })
})

test('held text through random edits: the letters it is of, and none from outside', async () => {
  for (let seed = 1; seed <= Number(process.env.HELD_SEEDS ?? 150); seed++) {
    const rng = new Rng(seed * 131 + 9)
    // (each letter once: the text tells where each went)
    let next = 0x4e00
    const fresh = (n: number) => String.fromCharCode(...Array.from({ length: n }, () => next++))
    let lines = Array.from({ length: 1 + rng.int(3) }, () => fresh(2 + rng.int(6)))
    const x = await open(lines)
    const all = lines.join('\n')
    const [p, q] = [rng.int(all.length), rng.int(all.length)].sort((a, b) => a - b)
    const text = all.slice(p, q + 1)
    if (!text.replaceAll('\n', '')) continue
    const place = (o: number) => { let pa = 0; while (o > lines[pa].length) o -= lines[pa++].length + 1; return { pa: String(pa), o } }
    x.editor.input.lastSel = { a: place(p), f: place(q + 1) }
    x.editor.holdLink()
    let [a, b] = [p, q + 1]
    for (let step = 0; step < 4 && b > a && !x.gone(); step++) {
      const s = lines.join('\n')
      const from = rng.int(s.length + 1)
      const to = rng.chance(0.5) ? from : Math.min(s.length, from + rng.int(5))
      // (nothing is written over: whether that is a correction of the text or another one, no test can say)
      const put = to > from ? '' : rng.chance(0.2) ? '\n' : fresh(1 + rng.int(3))
      if (put) {
        // (a line break beside a line break: which is the new one, the text does not tell)
        if (put === '\n' && (s[from] === '\n' || s[from - 1] === '\n')) continue
        if (from <= a) a += put.length
        if (from < b) b += put.length
      } else {
        a -= Math.max(0, Math.min(to, a) - from)
        b -= Math.max(0, Math.min(to, b) - from)
      }
      lines = (s.slice(0, from) + put + s.slice(to)).split('\n')
      if (!lines.join('\n').slice(a, b).replaceAll('\n', '')) b = a
      x.others(lines)
    }
    const why = `seed ${seed}: ${JSON.stringify(text)} ${JSON.stringify(lines)}`
    expect(x.gone() > 0, why).toBe(b <= a)
    if (b <= a) continue
    x.editor.setLink(URL)
    const linked = said(x.editor).join('').match(/\[[^\]]*\]/g)?.map((t) => t.slice(1, -1)).join('') ?? ''
    expect(linked, why).toBe(lines.join('\n').slice(a, b).replaceAll('\n', ''))
    x.editor.end()
  }
}, 60_000)

test('held text overwritten with another word sharing letters while both sides change closes the dialog', async () => {
  const words = ['plan', 'office', 'engine', 'ice', 'end', 'x1', 'note', 'tree', 'edge']
  const rng = new Rng(20261230)
  const x = await open(['init'])
  let checked = 0
  for (let i = 0; i < 300; i++) {
    const before = words[rng.int(words.length)]
    const after = words[rng.int(words.length)]
    const held = words[rng.int(words.length)] + words[rng.int(words.length)]
    const repl = words[rng.int(words.length)] + words[rng.int(words.length)]
    if (repl.includes(held) || held.includes(repl)) continue
    checked++
    x.others([`${before} ${held} ${after}`])
    x.editor.input.lastSel = at(0, before.length + 1, 0, before.length + 1 + held.length)
    expect(x.editor.holdLink()).toBe(true)
    const goneBefore = x.gone()
    x.others([`Z${before} ${repl} ${after}Z`])
    expect(x.gone(), `run ${i}: ${before} [${held}] ${after} -> Z${before} ${repl} ${after}Z`).toBe(goneBefore + 1)
  }
  x.editor.end()
  expect(checked).toBeGreaterThan(200)
})

