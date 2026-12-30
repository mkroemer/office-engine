/** Text composed with an input method takes the format chosen at the caret; letters it takes back and writes anew keep theirs (#668) */
import { afterEach, describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Paragraph } from '../src/core/docx/types'
import type { SlideModel } from '../src/core/pptx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opInsert, type RichInput } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { PptxEditor } from '../src/react/pptx/PptxEditor'
import { bareDocx } from './docx-builder'
import { zipOf } from './odt-check'

const clients: DocumentClient[] = []
afterEach(() => clients.splice(0).forEach((c) => c.destroy()))

const caret = (o: number, pa = '0'): Sel => ({ a: { pa, o }, f: { pa, o } })
type Host = { input: RichInput; onSelection(s: Sel | null): void; pendingSel?: Sel | null }

/** the caret of an editor that no page shows, and an input method that writes there */
function keyboard(ed: Host) {
  let at = caret(0)
  ed.input.sel = () => at
  ed.input.readSel = () => null
  const go = (s: Sel) => {
    at = ed.input.lastSel = s
    ed.onSelection(s)
  }
  const done = () => go({ a: ed.pendingSel!.a, f: ed.pendingSel!.f })
  return {
    go,
    done,
    get at() {
      return at.f.o
    },
    /** composes `steps`, the last of which is put in; `over`: how many letters before (and `past` after) the caret are taken back first */
    compose(steps: string[], over = 0, past = 0, meanwhile?: () => void) {
      const input = ed.input as unknown as { onCompStart(): void; onCompEnd(e: { data: string }): void }
      const { pa, o } = at.f
      // (the input method selects the letters itself: the selection known is still the caret)
      if (over || past) at = { a: { pa, o: o - over }, f: { pa, o: o + past } }
      input.onCompStart()
      for (const s of steps) ed.onSelection(caret(o - over + s.length, pa))
      meanwhile?.()
      input.onCompEnd({ data: steps[steps.length - 1] })
      done()
    },
  }
}

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  const looks = () => st.blocks.map((b) => (b as Paragraph).runs.map((r) => (r.t !== 'text' ? '^' : r.text + [r.s.b && '<b>', r.s.i && '<i>', r.s.sz !== 11 && `<${r.s.sz}>`, r.href && '<link>', r.cm && '<cm>', r.tc && `<${r.tc.k}>`].filter(Boolean).join(''))).join('|'))
  const settle = async () => {
    while (ed.busy) await Bun.sleep(1)
  }
  return { client, ed, st, settle, looks, keys: keyboard(ed), saved: async (): Promise<string[]> => (await settle(), (await load(await client.call('save'))).looks()) }
}
const run = (text: string, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
const B = '<w:b/>'
const LINK = `<w:hyperlink r:id="rL">${run('vie')}</w:hyperlink>`
const RELS = '<Relationship Id="rL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/>'
const open = async (body: string) => load(await bareDocx(body, { rels: RELS }))

describe('a document', () => {
  test('what is chosen is for the text composed, once; given up, for the next', async () => {
    const d = await open(p(run('Alpha ')))
    d.keys.go(caret(6))
    d.ed.toggle('b')
    d.ed.setSize(20)
    d.keys.compose(['n', 'ni', ''])
    expect(d.ed.state()).toMatchObject({ b: true, sz: 20 })
    d.keys.compose(['n', 'ni', 'に'])
    expect(d.looks()).toEqual(['Alpha |に<b><20>'])
    expect(d.ed.pendingStyle()).toBeUndefined()
    // (goes on in the look of the text before it, chosen or not)
    d.keys.compose(['ほ'])
    d.keys.go(caret(2))
    d.keys.compose(['x'])
    expect(d.looks()).toEqual(['Alxpha |にほ<b><20>'])
    expect(await d.saved()).toEqual(['Alxpha |にほ<b><20>'])
  })

  test('chosen at a caret that then moved: not for what is composed elsewhere', async () => {
    const d = await open(p(run('Alpha ')) + p(run('Beta')))
    d.keys.go(caret(6))
    d.ed.toggle('b')
    d.keys.go(caret(4, '1'))
    d.keys.compose(['x'])
    expect(d.looks()).toEqual(['Alpha ', 'Betax'])
  })

  // [the paragraph, the caret, letters taken back before and after it, what is written, Bold chosen, the result, where the caret is then]
  const cases: [string, string, number, [number, number], string, boolean, string, number][] = [
    ['a bold word gone on with', p(run('Al '), run('vie', B)), 6, [3, 0], 'việt', false, 'Al |việt<b>', 7],
    ['with Bold off chosen, the old letters stay bold', p(run('Al '), run('vie', B)), 6, [3, 0], 'việt', true, 'Al |việ<b>|t', 7],
    ['with Bold chosen, only the new letter is bold', p(run('Al vie')), 6, [3, 0], 'việt', true, 'Al việ|t<b>', 7],
    ['a mark put on a letter before the last', p(run('viet', B), run(' x')), 4, [4, 0], 'việt', false, 'việt<b>| x', 4],
    ['the same with Bold chosen: no letter is new', p(run('viet')), 4, [4, 0], 'việt', true, 'việt', 4],
    ['a letter put into the word round the caret', p(run('Alpha')), 2, [2, 3], 'Alxpha', true, 'Al|x<b>|pha', 6],
    ['nothing changed', p(run('Al '), run('vie', B)), 6, [3, 0], 'vie', false, 'Al |vie<b>', 6],
    ['shorter', p(run('a '), run('ddd', B)), 5, [3, 0], 'đd', false, 'a |đd<b>', 4],
    ['a word of two looks', p(run('vi', B), run('et', '<w:i/>')), 4, [4, 0], 'viết', false, 'vi<b>|ết<i>', 4],
    ['the end of a link: part of it', p(run('a '), LINK), 5, [2, 0], 'iet', false, 'a |viet<link>', 6],
    ['all of a link: still one', p(run('a '), LINK), 5, [3, 0], 'viết', true, 'a |viế<link>|t<b><link>', 6],
    ['a word before a link', p(run('vie', B), LINK), 3, [3, 0], 'việt', false, 'việt<b>|vie<link>', 4],
  ]
  test.each(cases)('letters taken back: %s', async (_, body, at, [over, past], text, chosen, want, then) => {
    const d = await open(body)
    const was = d.looks()
    d.keys.go(caret(at))
    if (chosen) d.ed.toggle('b')
    d.keys.compose([text], over, past)
    expect([d.looks(), d.keys.at]).toEqual([[want], then])
    expect(await d.saved()).toEqual([want])
    if (d.ed.canUndo) d.ed.undo()
    expect(d.looks()).toEqual(was)
  })

  // what is in the paragraph beside the letters, or around them: [the paragraph, the caret, the result, "^" for what is no text]
  const mark = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
  const field = (code: string, result: string) => `${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${mark('separate')}${result}${mark('end')}`
  const control = (inner: string) => `<w:sdt><w:sdtPr><w:id w:val="7"/><w:text/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`
  const vie = run('vie', B)
  const BM = ['<w:bookmarkStart w:id="1" w:name="_Ref1"/>', '<w:bookmarkEnd w:id="1"/>']
  const MATH = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>'
  const beside: [string, string][] = [
    ['a date after it', p(vie, run(' see '), field('DATE', run('5')))],
    ['a date right after it', p(vie, field('DATE', run('5')))],
    ['a date right before it', p(field('DATE', run('5')), vie)],
    ['a page number', p(run('Page '), field('PAGE', run('1')), run(' '), vie)],
    ['a cross-reference', p(vie, run(' '), field('REF _Ref1 \\h', run('there')), BM[0], run('there'), BM[1])],
    ['a short field', p(vie, run(' '), `<w:fldSimple w:instr=" DATE ">${run('5')}</w:fldSimple>`)],
    ['the result of a field', p(run('a '), field('TITLE', vie), run(' b'))],
    ['a bookmark round it', p(run('a '), BM[0], vie, BM[1], run(' b'))],
    ['a bookmark in it', p(run('a '), run('vi', B), BM[0], run('e', B), BM[1], run(' b'))],
    ['a content control round it', p(run('a '), control(vie), run(' b'))],
    ['a content control before it', p(control(run('a ')), vie)],
    ['an equation', p(run('a '), MATH, vie, run(' b'))],
    ['a tab and a line break', p(run('a'), '<w:r><w:tab/></w:r>', vie, '<w:r><w:br/></w:r>', run('b'))],
    ['inserted text', p(run('a '), `<w:ins w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z">${vie}</w:ins>`)],
    ['deleted text before it', p(run('a '), `<w:del w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>old</w:delText></w:r></w:del>`, vie)],
    ['a footnote right after it', p(vie, '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>', run(' b'))],
    ['a footnote with a mark of its own right after it', p(vie, '<w:r><w:footnoteReference w:customMarkFollows="1" w:id="1"/></w:r>', run('*'), run(' b'))],
    ['a footnote with a mark of its own right before it', p(run('a'), '<w:r><w:footnoteReference w:customMarkFollows="1" w:id="1"/></w:r>', run('*'), vie)],
    ['a link after it', p(vie, run(' '), LINK)],
    ['right-to-left text', p(run('\u05d0\u05d1 ', '<w:rtl/>'), vie, run(' \u05d2', '<w:rtl/>'))],
  ]
  test.each(beside)('a word gone on with, and %s', async (_, body) => {
    const d = await open(body)
    const chars = () => (d.st.blocks[0] as Paragraph).runs.flatMap((r) => (r.t === 'text' ? [...r.text].map((c) => c + (r.s.b ? 'b' : '') + (r.tc?.k === 'del' ? '-' : '')) : ['^']))
    const was = chars()
    const at = was.indexOf('vb')
    const to = was.indexOf('eb') + 1
    const xml = (await (await zipOf(await d.client.call('save'))).text('word/document.xml')).replace(/<w:(ins|del) [^>]*>/g, '<$1>')
    d.keys.go(caret(to))
    d.ed.toggle('i')
    d.keys.compose(['việt'], to - at)
    const now = chars()
    // (all of the rest as it was, the new letters where the old ones are)
    expect(now.filter((c) => c !== '^').join('')).toBe(was.filter((c) => c !== '^').join('').replace('vbibeb', 'vbibệbtb'))
    expect(now.filter((c) => c === '^').length).toBe(was.filter((c) => c === '^').length)
    expect(d.ed.pendingStyle()).toBeUndefined()
    const t = (d.st.blocks[0] as Paragraph).runs.find((r) => r.t === 'text' && r.text.startsWith('t') && r.s.b)
    expect(t).toMatchObject({ text: 't', s: { b: true, i: true } })
    await d.settle()
    // in the file: in what the word is in, before and after what it was
    const saved = (await (await zipOf(await d.client.call('save'))).text('word/document.xml')).replace(/<w:(ins|del) [^>]*>/g, '<$1>')
    const order = (x: string) => {
      const out: string[] = []
      let text = false
      for (const m of x.matchAll(/<(\/?w:sdtContent|\/?ins|\/?del|w:bookmark\w+|m:oMath|w:tab|w:br|\/?w:fldSimple)\b|w:fldCharType="(\w+)"|<w:t(?: [^>]*)?>([^<]*)/g)) {
        if (text && m[3] !== undefined) out[out.length - 1] += m[3]
        else out.push(m[1] ?? m[2] ?? m[3])
        text = m[3] !== undefined
      }
      return out
    }
    expect(order(saved)).toEqual(order(xml).map((x) => (x === 'e' ? 'ệt' : x.replace('vie', 'việt'))))
    d.ed.undo()
    expect(chars()).toEqual(was)
  })

  test('a field between the letters that are replaced: they are written as any text over a selection', async () => {
    const d = await open(p(run('vi', B), field('DATE', run('5')), run('e', B)))
    const n = (d.st.blocks[0] as Paragraph).runs.reduce((k, r) => k + (r.t === 'text' ? r.text.length : 1), 0)
    d.keys.go(caret(n))
    d.keys.compose(['xyz'], n)
    expect(d.looks().join('').replace(/[|^]|<b>/g, '')).toBe('xyz')
  })

  test('a footnote taken back with the word: it is gone, as with any text written over it', async () => {
    const d = await open(p(vie, '<w:r><w:footnoteReference w:id="1"/></w:r>', run(' b')))
    d.keys.go(caret(4))
    d.keys.compose(['vix'], 4)
    expect((d.st.blocks[0] as Paragraph).runs.map((r) => ('text' in r ? r.text : r.t)).join('')).toBe('vix b')
  })

  test('chosen in the middle of a composition: with what was chosen before, for all that is composed', async () => {
    const d = await open(p(run('Al '), run('pha', '<w:u w:val="single"/>')))
    d.keys.go(caret(3))
    d.ed.toggle('b')
    const input = d.ed.input as unknown as { onCompStart(): void; onCompEnd(e: { data: string }): void }
    input.onCompStart()
    // (the browser's caret goes through what the document does not have yet)
    d.keys.go(caret(5))
    d.ed.toggle('i')
    expect(d.ed.state()).toMatchObject({ b: true, i: true, u: false })
    d.keys.go(caret(6))
    input.onCompEnd({ data: 'việ' })
    d.keys.done()
    expect(d.looks()).toEqual(['Al |việ<b><i>|pha'])
  })

  test('what was chosen and not used, as no letter is new, is for the next one', async () => {
    const d = await open(p(run('viet')))
    d.keys.go(caret(4))
    d.ed.toggle('b')
    d.keys.compose(['việt'], 4)
    expect(d.ed.state()!.b).toBe(true)
    d.keys.compose(['n'])
    expect(d.looks()).toEqual(['việt|n<b>'])
  })

  test('with Track changes on, only the letter written anew is a change', async () => {
    const d = await open(p(run('Al '), run('viet', B), run(' x')))
    d.ed.setTracking(true)
    d.keys.go(caret(7))
    d.keys.compose(['việt'], 4)
    expect(d.looks()).toEqual(['Al |vi<b>|e<b><del>|ệ<b><ins>|t<b>| x'])
    // (after the "t": the struck letter counts)
    expect(d.keys.at).toBe(8)
    d.ed.review(true, true)
    await d.settle()
    expect(d.looks()).toEqual(['Al |việt<b>| x'])
  })

  test('any letters taken back and written anew: the text is right, each letter that stays has its look, one Undo', async () => {
    let seed = 7
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    const word = (n: number) => Array.from({ length: n }, () => 'aơđi'[rnd(4)]).join('')
    for (let i = 0; i < 300; i++) {
      const parts = Array.from({ length: 1 + rnd(3) }, () => ({ t: word(1 + rnd(4)), b: !!rnd(2) }))
      // (by turns alone, before a date, in a content control)
      const letters = parts.map((x) => run(x.t, x.b ? B : ''))
      const d = await open(p(...[letters, [...letters, field('DATE', run('7'))], [control(letters.join('')), run('7')]][i % 3]))
      const was = d.looks()
      const chars = parts.flatMap((x) => [...x.t].map((c) => ({ c, b: x.b })))
      const from = rnd(chars.length)
      const to = from + 1 + rnd(chars.length - from)
      const at = from + rnd(to - from + 1)
      const text = word(1 + rnd(5))
      const chosen = !!rnd(2)
      d.keys.go(caret(at))
      const on = !d.ed.state()!.b
      if (chosen) d.ed.toggle('b')
      d.keys.compose([text], at - from, to - at)
      // what both have at the start and at the end stays; the rest stands for the old letters one by one, then come the new
      const old = chars.slice(from, to)
      let head = 0
      while (head < Math.min(old.length, text.length) && old[head].c === text[head]) head++
      let tail = 0
      while (tail < Math.min(old.length, text.length) - head && old[old.length - 1 - tail].c === text[text.length - 1 - tail]) tail++
      const gone = old.slice(head, old.length - tail)
      const before = [...chars.slice(0, from), ...old.slice(0, head)]
      const look = (gone[0] ?? old[head - 1] ?? old[0]).b
      const fresh = [...text.slice(head, text.length - tail)].map((c, k) => ({ c, b: chosen && k >= gone.length ? on : look }))
      const want = [...before, ...fresh, ...old.slice(old.length - tail), ...chars.slice(to)]
      const got = (d.st.blocks[0] as Paragraph).runs.flatMap((r) => (r.t === 'text' ? [...r.text].filter((c) => c !== '7').map((c) => ({ c, b: !!r.s.b })) : []))
      expect([i, got, d.keys.at]).toEqual([i, want, from + text.length])
      d.ed.undo()
      expect(d.looks()).toEqual(was)
      clients.pop()!.destroy()
    }
  })

  test('typed, taken back and gone on with at once: one Undo, one Redo', async () => {
    const d = await open(p(run('Al ')))
    d.keys.go(caret(3))
    d.ed.toggle('b')
    for (const c of 'viet') (opInsert(d.ed, caret(d.keys.at), c), d.keys.done())
    d.keys.compose(['việt'], 4)
    d.keys.compose(['việts'], 4)
    expect(d.looks()).toEqual(['Al |việts<b>'])
    d.ed.undo()
    expect(d.looks()).toEqual(['Al '])
    d.ed.redo()
    expect(d.looks()).toEqual(['Al |việts<b>'])
  })

  test('in a room, while somebody types in the same paragraph: the word is bold for both, their text is not', async () => {
    const hub = new CollabHub()
    const join = async (name: string) => {
      const x = await open(p(run('Alpha ')))
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } }) }
    }
    const [a, b] = [await join('A'), await join('B')]
    const same = async () => {
      for (let i = 0; i < 400; i++) {
        await Bun.sleep(3)
        await Promise.all([a, b].map((c) => c.collab.session.idle()))
        if ([a, b].every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && a.collab.session.rev === b.collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    await same()
    a.keys.go(caret(6))
    a.ed.toggle('b')
    const input = a.ed.input as unknown as { onCompStart(): void; onCompEnd(e: { data: string }): void }
    input.onCompStart()
    a.ed.onSelection(caret(8))
    b.keys.go(caret(0))
    opInsert(b.ed, caret(0), 'My ')
    for (let i = 0; i < 20; i++) await Bun.sleep(3)
    // (it waits for the end of the composition)
    expect(a.looks()).toEqual(['Alpha '])
    a.ed.onSelection(caret(10))
    input.onCompEnd({ data: 'beta' })
    await same()
    for (const c of [a, b]) {
      expect(c.looks()).toEqual(['My Alpha |beta<b>'])
      expect(await c.saved()).toEqual(['My Alpha |beta<b>'])
    }
    a.ed.undo()
    await same()
    for (const c of [a, b]) {
      expect(c.looks()).toEqual(['My Alpha '])
      c.collab.close()
    }
  })
})

describe('the text of a slide', () => {
  const box = async (runs: string) => {
    const z = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
    const shape = `<p:sp><p:nvSpPr><p:cNvPr id="900" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5000000" cy="4000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${runs}</a:p></p:txBody></p:sp>`
    z['ppt/slides/slide1.xml'] = strToU8(strFromU8(z['ppt/slides/slide1.xml']).replace('</p:spTree>', shape + '</p:spTree>'))
    const client = await DocumentClient.open(new Blob([zipSync(z) as BlobPart]), { worker: false })
    clients.push(client)
    const ed = new PptxEditor(client)
    const el = ((await client.call('pptx.slide', 0)) as SlideModel).els.find((e) => e.t === 'shape' && e.sid === 900)
    ed.begin(0, 900, (el as Extract<typeof el, { t: 'shape' }>)!.text!)
    return { ed, keys: keyboard(ed), looks: () => ed.paras.map((q) => q.runs.map((r) => r.text + ((r.s as { b?: boolean }).b ? '<b>' : '')).join('|')) }
  }
  const r = (text: string, b = '') => `<a:r><a:rPr lang="en-US"${b}/><a:t>${text}</a:t></a:r>`

  test('the same: chosen, given up, letters taken back, one Undo', async () => {
    const d = await box(r('Alpha '))
    d.keys.go(caret(6))
    d.ed.toggle('b')
    d.keys.compose(['b', ''])
    expect(d.ed.state()!.b).toBe(true)
    d.keys.compose(['v', 'vie'])
    expect(d.looks()).toEqual(['Alpha |vie<b>'])
    d.keys.compose(['việt'], 3)
    expect(d.looks()).toEqual(['Alpha |việt<b>'])
    d.ed.undo()
    expect(d.looks()).toEqual(['Alpha '])
    const e = await box(r('Al ') + r('vie', ' b="1"'))
    e.keys.go(caret(6))
    e.ed.toggle('b')
    e.keys.compose(['việt'], 3)
    expect(e.looks()).toEqual(['Al |việ<b>|t'])
  })

  test('chosen in the middle of a composition: with what was chosen before, from where it began', async () => {
    const d = await box(r('Al ') + r('pha', ' i="1"'))
    d.keys.go(caret(3))
    d.ed.toggle('b')
    const input = d.ed.input as unknown as { onCompStart(): void; onCompEnd(e: { data: string }): void }
    input.onCompStart()
    d.keys.go(caret(5))
    // (the italics of the text after it are not those of the caret)
    expect(d.ed.state()).toMatchObject({ b: true, i: false })
    d.ed.toggle('u')
    d.keys.go(caret(6))
    input.onCompEnd({ data: 'việ' })
    d.keys.done()
    const runs = d.ed.paras[0].runs.map((x) => [x.text, !!(x.s as { b?: boolean }).b, !!(x.s as { u?: boolean }).u])
    expect(runs).toEqual([['Al ', false, false], ['việ', true, true], ['pha', false, false]])
  })
})
