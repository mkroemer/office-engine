/** "Update style to match" in a shared document that does not say all of a look, its font, say (#160): the style is the same for all. */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { plen, type RRun } from '../src/react/edit/rich'
import { bareDocx, wordPart } from './docx-builder'
import { at, closeAll, load, room, settle, type Copy } from './docx-copies'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'

afterEach(closeAll)

const FONT = '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>'
const SIZE = '<w:sz w:val="28"/>'
const h = (text: string, pPr = '') => `<w:p><w:pPr><w:pStyle w:val="H"/>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
/** two paragraphs of style H; `inside`: what the style says, `defaults`: what all text has */
const doc = (first = h('One'), inside = '', defaults = '') =>
  bareDocx(first + h('Two') + '<w:p><w:r><w:t>End</w:t></w:r></w:p>', {
    files: { 'word/styles.xml': wordPart('styles', `${defaults && `<w:docDefaults><w:rPrDefault><w:rPr>${defaults}</w:rPr></w:rPrDefault></w:docDefaults>`}<w:style w:type="paragraph" w:styleId="H"><w:name w:val="H"/>${inside}</w:style>`) },
  })
type Look = { b?: boolean; i?: boolean; font?: string; sz?: number }
const looks = (c: { st: Copy['st'] }) => c.st.blocks.slice(0, 2).map((p) => {
  const { b, i, font, sz } = ((p as Paragraph).runs[0] as RRun & { s: Look }).s
  return [b ? 'bold' : '', i ? 'italic' : '', font ?? '', sz ?? ''].filter((x) => x !== '').join(' ')
})
const styles = async (c: Copy) => (await ZipArchive.open(new BlobSource((await c.client.call('save')) as Blob))).text('word/styles.xml')

/** the first paragraph gets `set`, and its style the look of it; every copy and every file then has `want` for both */
async function update(src: Blob, set: (c: Copy) => void, want: (was: string) => string) {
  const { copies, atOnce, late } = await room(src, ['a', 'b'])
  const [a, b] = copies
  const was = looks(a)[1]
  const check = async (one: string, two: string) => {
    const all = [...copies, await late()]
    for (const c of all) {
      // (the paragraphs of a style that changed are read again a little later)
      for (let i = 0; i < 200 && looks(c).join() !== [one, two].join(); i++) await Bun.sleep(10)
      expect(looks(c)).toEqual([one, two])
      expect(looks(await load((await c.client.call('save')) as Blob))).toEqual([one, two])
    }
    expect(await styles(b)).toBe(await styles(a))
  }
  a.ed.input.lastSel = at('0', 0, '0', 3)
  await atOnce([a, () => set(a)])
  expect(await a.ed.updateStyle('H')).toBe(true)
  await atOnce()
  await check(want(was), want(was))
  // (one step back: the style is as it was, the paragraph keeps what it was given)
  await atOnce([a, () => a.ed.undo()])
  await check(want(was), was)
  await atOnce([a, () => a.ed.redo()])
  await check(want(was), want(was))
}

describe('update style to match', () => {
  const bold = (c: Copy) => c.ed.toggle('b')
  test('a file that names no font: the style is bold for who asked, too', async () => update(await doc(), bold, (was) => `bold${was && ` ${was}`}`), 20_000)
  test('a font named, but no size; a size, but no font', async () => {
    for (const has of [FONT, SIZE]) for (const src of [await doc(h('One'), `<w:rPr>${has}</w:rPr>`), await doc(h('One'), '', has)]) await update(src, bold, (was) => `bold ${was}`)
  }, 20_000)
  test('both of them, as ever', async () => update(await doc(h('One'), '', FONT + SIZE), bold, (was) => `bold ${was}`), 20_000)
  test('a line height in points, which is no part of the look taken over', async () => {
    const src = await doc(h('One', '<w:spacing w:line="400" w:lineRule="exact"/>'), '', FONT + SIZE)
    await update(src, bold, (was) => `bold ${was}`)
  }, 20_000)
  test('two people at the same moment, each another style', async () => {
    const src = await doc('<w:p><w:r><w:t>Own</w:t></w:r></w:p>')
    const { copies: [a, b], atOnce } = await room(src)
    a.ed.input.lastSel = at('0', 0, '0', 3)
    b.ed.input.lastSel = at('1', 0, '1', 3)
    await atOnce([a, () => a.ed.toggle('i')], [b, () => b.ed.toggle('b')])
    // (Heading 1 is not in the file: it is made first)
    await atOnce([a, () => void a.ed.updateStyle('@h1')], [b, () => void b.ed.updateStyle('H')])
    for (const c of [a, b]) for (let i = 0; i < 200 && !(looks(c)[0].includes('italic') && looks(c)[1].includes('bold')); i++) await Bun.sleep(10)
    expect(looks(a)).toEqual(['italic 16', 'bold'])
    expect(looks(b)).toEqual(looks(a))
    expect(await styles(b)).toBe(await styles(a))
    expect(await styles(a)).toContain('w:styleId="Heading1"')
  }, 20_000)
})

describe('update style to match, made-up documents and people', () => {
  /** what a paragraph is made of here, one of each in turn after the first two */
  const LINK = '<w:hyperlink r:id="rId77"><w:r><w:t>link</w:t></w:r></w:hyperlink>'
  const FIELD = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
  const PARAS = [
    h('Fixed', '<w:spacing w:line="400" w:lineRule="exact"/>'),
    h('At least', '<w:spacing w:line="500" w:lineRule="atLeast" w:before="120"/><w:jc w:val="center"/>'),
    h('עברית', '<w:bidi/><w:jc w:val="right"/>'),
    h('Listed', '<w:ind w:left="720" w:hanging="360"/>'),
    '<w:p><w:pPr><w:pStyle w:val="H"/></w:pPr></w:p>',
    `<w:p><w:pPr><w:pStyle w:val="H"/></w:pPr><w:r><w:t xml:space="preserve">On page </w:t></w:r>${FIELD}</w:p>`,
    `<w:p><w:pPr><w:pStyle w:val="H"/></w:pPr>${LINK}<w:r><w:t> behind</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:pStyle w:val="H"/></w:pPr><w:r><w:t>one</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>two</w:t></w:r></w:p>`,
    `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${h('In a cell')}</w:tc></w:tr></w:tbl>`,
  ]
  const shown = (c: { st: Copy['st'] }) => {
    const said = (p: Paragraph) => JSON.stringify([p.sid ?? '', Object.entries(p.ps).filter(([, v]) => v !== undefined).sort(), p.runs.map((r) => (r.t === 'text' ? [r.text, Object.entries(r.s).filter(([, v]) => v !== undefined).sort()] : r.t))])
    return c.st.blocks.flatMap((b) => (b.t === 'p' ? [said(b)] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((x) => x.blocks.flatMap((y) => (y.t === 'p' ? [said(y)] : [])))) : []))
  }
  const from = Number(process.env.STYLE_FROM ?? 1)
  test('every copy and every file has the same styles', async () => {
    let updated = 0
    for (let seed = from; seed < from + Number(process.env.STYLE_SEEDS ?? 16); seed++) {
      let x = seed * 7919
      const rand = (n: number) => (x = (x * 1103515245 + 12345) % 2147483648) % 65536 % n
      const body = Array.from({ length: 4 }, () => PARAS[rand(PARAS.length)]).join('')
      const src = await bareDocx(h('First') + body + '<w:p><w:r><w:t>End</w:t></w:r></w:p>', {
        files: { 'word/styles.xml': wordPart('styles', `${rand(2) ? `<w:docDefaults><w:rPrDefault><w:rPr>${[FONT, SIZE, FONT + SIZE][rand(3)]}</w:rPr></w:rPrDefault></w:docDefaults>` : ''}<w:style w:type="paragraph" w:styleId="H"><w:name w:val="H"/></w:style>`) },
        rels: '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>',
      })
      const { copies, late, atOnce } = await room(src, ['a', 'b', 'c'].slice(0, 2 + rand(2)))
      for (let step = 0; step < 8; step++) {
        const c = copies[rand(copies.length)]
        const paras = c.st.blocks.flatMap((b, i) => (b.t === 'p' && !b.ro ? [String(i)] : b.t === 'tbl' ? [`${i}.0.0.0`] : []))
        const pa = paras[rand(paras.length)]
        c.ed.input.lastSel = at(pa, 0, pa, plen(c.ed.para(pa)!.runs as RRun[]))
        const what = rand(9)
        if (what < 3) {
          updated++
          expect(await c.ed.updateStyle(rand(4) ? 'H' : '@h2')).toBeDefined()
          await atOnce()
        } else await atOnce([c, () => [() => c.ed.toggle('b'), () => c.ed.toggle('i'), () => c.ed.setColor('#c00000'), () => c.ed.setSize(9 + rand(20)), () => c.ed.undo(), () => c.ed.redo()][what - 3]()])
      }
      const all = [...copies, await late()]
      await settle(...(all as Copy[]))
      for (let i = 0; i < 100 && new Set(all.map((c) => shown(c).join())).size > 1; i++) await Bun.sleep(10)
      const want = await styles(all[0])
      for (const c of all.slice(1)) {
        expect([seed, shown(c)]).toEqual([seed, shown(all[0])])
        expect([seed, await styles(c)]).toEqual([seed, want])
      }
      closeAll()
    }
    expect(updated).toBeGreaterThan(15)
  }, 120_000)
})
