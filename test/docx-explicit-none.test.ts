/**
 * In a document "none" is a value that wins over the style, read and written: color, highlight, shading, borders and
 * letter spacing switched off (#635, #775), an indent or space that is also given in characters or lines (#761), the
 * alignment of a right-to-left paragraph (#764), and formatting on every run of a selection (#762).
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Inline, Paragraph, Table } from '../src/core/docx/types'
import { docxBodyHtml } from '../src/react/file/text'
import { DocumentClient } from '../src/core/worker/client'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { partOf } from '../src/react/docx/HeaderFooterDialog'
import { opInsert, opInsertRuns } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, type DocxParts } from './docx-builder'
import { problems } from './docx-valid'

const clients: DocumentClient[] = []
afterEach(() => {
  for (const client of clients.splice(0)) client.destroy()
})

async function editor(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  let at: Sel | null = null
  ed.input.sel = () => at
  ed.input.readSel = () => null
  /** from `o` of the paragraph at `pa` to `to` of the one at `end` */
  const select = (pa: string, o: number, to = o, end = pa) => (at = ed.input.lastSel = { a: { pa, o }, f: { pa: end, o: to } })
  const settle = async () => {
    while (ed.busy) await Bun.sleep(1)
  }
  const p = (i = 0) => st.blocks[i] as Paragraph
  const saved = async (part = 'word/document.xml') => {
    await settle()
    const file = await client.call('save')
    return { file, xml: await (await ZipArchive.open(new BlobSource(file))).text(part) }
  }
  const reopened = async () => editor((await saved()).file)
  return { client, ed, st, select, settle, p, saved, reopened }
}
const open = async (body: string, parts: DocxParts = {}) => editor(await bareDocx(body, parts))

const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const wp = (pPr: string, ...runs: string[]) => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs.join('')}</w:p>`
const pstyle = (id: string, pPr = '', rPr = '', more = '') => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/>${more}<w:pPr>${pPr}</w:pPr><w:rPr>${rPr}</w:rPr></w:style>`
const cstyle = (id: string, rPr: string) => `<w:style w:type="character" w:styleId="${id}"><w:name w:val="${id}"/><w:rPr>${rPr}</w:rPr></w:style>`
const styled = (id: string) => `<w:pStyle w:val="${id}"/>`
const first = (p: Paragraph) => p.runs[0] as Extract<Inline, { t: 'text' }>

describe('color and highlight taken off text whose style has them (#635)', () => {
  const styles = pstyle('Heading1', '', '<w:color w:val="2F5496"/>') + cstyle('Mark', '<w:highlight w:val="yellow"/>') + cstyle('Shaded', '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>')
  const body = wp(styled('Heading1'), run('Blue heading')) + wp('', run('marked', '<w:rStyle w:val="Mark"/>')) + wp('', run('shaded', '<w:rStyle w:val="Shaded"/>'))

  test('Automatic and No highlight are written, and hold when the file is opened again', async () => {
    const e = await open(body, { styles })
    expect([first(e.p(0)).s.color, first(e.p(1)).s.hl, first(e.p(2)).s.shd]).toEqual(['#2f5496', '#ffff00', '#ffff00'])
    e.select('0', 0, 12)
    e.ed.setColor(null)
    e.select('1', 0, 6, '2')
    e.ed.setHighlight(null)
    const { xml } = await e.saved()
    expect(xml).toContain('<w:color w:val="auto"/>')
    expect(xml.match(/<w:highlight w:val="none"\/>/g)).toHaveLength(2)
    expect(xml.match(/<w:shd w:val="clear" w:color="auto" w:fill="auto"\/>/g)).toHaveLength(2)
    for (const x of [e, await e.reopened()]) expect([first(x.p(0)).s.color, first(x.p(1)).s.hl, first(x.p(2)).s.shd]).toEqual([undefined, undefined, undefined])
  })

  test('Clear formatting still leaves the styles their say', async () => {
    const e = await open(wp(styled('Heading1'), run('x', '<w:color w:val="C00000"/>')), { styles })
    e.select('0', 0, 1)
    e.ed.clearFormat()
    const { xml } = await e.saved()
    expect(xml).not.toContain('w:color ')
    expect(first((await e.reopened()).p()).s.color).toBe('#2f5496')
  })
})

describe('"none" read over a style (#775)', () => {
  const sides = (val: string) => `<w:pBdr>${['top', 'left', 'bottom', 'right'].map((s) => `<w:${s} w:val="${val}" w:sz="8" w:color="FF0000"/>`).join('')}</w:pBdr>`
  const note = pstyle('Note', `${sides('single')}<w:shd w:val="clear" w:color="auto" w:fill="FFFF99"/>`, '<w:highlight w:val="cyan"/><w:spacing w:val="40"/><w:color w:val="C00000"/>')
  const offP = `${sides('nil')}<w:shd w:val="clear" w:color="auto" w:fill="auto"/>`
  const offR = '<w:highlight w:val="none"/><w:spacing w:val="0"/>'
  const look = (p: Paragraph) => {
    const { bTop, bLeft, bBottom, bRight, shd } = p.ps
    const { hl, spacing, color } = first(p).s
    return { box: [bTop, bLeft, bBottom, bRight].filter(Boolean).length, shd, hl, spacing, color }
  }
  const none = { box: 0, shd: undefined, hl: undefined, spacing: undefined }

  test('set on a paragraph and its run', async () => {
    const e = await open(wp(styled('Note'), run('kept')) + wp(styled('Note') + offP, run('plain', offR + '<w:color w:val="auto"/>')), { styles: note })
    expect(look(e.p(0))).toEqual({ box: 4, shd: '#ffff99', hl: '#00ffff', spacing: 2, color: '#c00000' })
    expect(look(e.p(1))).toEqual({ ...none, color: undefined })
  })

  test('set by a style based on the style, and by the style of the text', async () => {
    const e = await open(wp(styled('Child'), run('plain')) + wp(styled('Note'), run('chars', '<w:rStyle w:val="Off"/>')), {
      styles: note + pstyle('Child', offP, offR + '<w:color w:val="auto"/>', '<w:basedOn w:val="Note"/>') + cstyle('Off', offR + '<w:color w:val="auto"/>'),
    })
    expect(look(e.p(0))).toEqual({ ...none, color: undefined })
    expect(look(e.p(1))).toEqual({ box: 4, shd: '#ffff99', hl: undefined, spacing: undefined, color: undefined })
  })

  test('set by a condition of a table style and by a cell, over its fill and text color', async () => {
    const shd = (fill: string) => `<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="${fill}"/></w:tcPr>`
    const styles =
      `<w:style w:type="table" w:styleId="T"><w:name w:val="T"/>` +
      `<w:tblStylePr w:type="firstCol"><w:rPr><w:color w:val="FFFFFF"/></w:rPr>${shd('1F3864')}</w:tblStylePr>` +
      `<w:tblStylePr w:type="lastRow"><w:rPr><w:color w:val="auto"/></w:rPr>${shd('FFFFFF')}</w:tblStylePr>` +
      `<w:tblStylePr w:type="lastCol">${shd('auto')}</w:tblStylePr></w:style>`
    const cell = (text: string, tcPr = '') => `<w:tc>${tcPr}${wp('', run(text))}</w:tc>`
    const tbl =
      `<w:tbl><w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstRow="0" w:lastRow="1" w:firstColumn="1" w:lastColumn="1" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>` +
      `<w:tr>${cell('a', shd('auto'))}${cell('b')}</w:tr><w:tr>${cell('c')}${cell('d')}</w:tr><w:tr>${cell('Total')}${cell('e')}</w:tr></w:tbl>`
    const e = await open(tbl, { styles })
    const t = e.st.blocks[0] as Table
    const got = t.rows.map((r) => r.cells.map((c) => [c.shd, first(c.blocks[0] as Paragraph).s.color]))
    expect(got[0][0]).toEqual([undefined, '#ffffff'])
    expect(got[1][0]).toEqual(['#1f3864', '#ffffff'])
    expect(got[2][0]).toEqual(['#ffffff', undefined])
    // (the last column says no fill, the last row, which counts after it, white)
    expect(got[1][1][0]).toBeUndefined()
    expect(got[2][1][0]).toBe('#ffffff')
  })
})

describe('an indent or space given in characters or lines too (#761)', () => {
  const both = '<w:spacing w:before="312" w:beforeLines="100" w:after="312" w:afterLines="100"/><w:ind w:left="660" w:leftChars="300"/>'

  test('Increase indent leaves the one form, the other lengths as they were', async () => {
    const e = await open(wp(both, run('Indented')))
    e.select('0', 0)
    e.ed.indent(1)
    await e.settle()
    e.ed.indent(1)
    const { xml } = await e.saved()
    expect(xml).toContain('<w:ind w:left="2100"/>')
    expect(xml).toContain('w:beforeLines="100"')
  })

  test('a second form of the style or of the document defaults is switched off', async () => {
    const e = await open(wp(styled('Child'), run('x')) + wp('<w:ind w:startChars="200" w:start="440"/>', run('y')), {
      pPrDefault: '<w:ind w:startChars="100"/>',
      styles:
        pstyle('Base', '<w:ind w:leftChars="300" w:left="660"/>') + pstyle('Child', '', '', '<w:basedOn w:val="Base"/>'),
    })
    e.select('0', 0, 1, '1')
    e.ed.indent(1)
    const { xml } = await e.saved()
    expect(xml).toContain('<w:ind w:leftChars="0" w:startChars="0" w:left="1380"/>')
    expect(xml).toContain('<w:ind w:startChars="0" w:left="1160"/>')
  })

  test('the space a style is given takes the place of the lines and the automatic space it and its base have', async () => {
    const e = await open(wp(styled('Child'), run('x')), {
      styles:
        pstyle('Base', '<w:spacing w:beforeAutospacing="1" w:afterLines="100"/>') +
        pstyle('Child', '<w:spacing w:before="200" w:beforeLines="50"/>', '', '<w:basedOn w:val="Base"/>'),
    })
    await e.ed['setStyle']('Child', { before: 6, after: 8 })
    const { xml } = await e.saved('word/styles.xml')
    expect(xml).toContain('<w:spacing w:before="120" w:beforeAutospacing="0" w:after="160" w:afterLines="0"/>')
    expect([(await e.reopened()).p().ps.before, (await e.reopened()).p().ps.after]).toEqual([6, 8])
    // back to what the base gives: the style says nothing of its own
    await e.ed['setStyle']('Child', { before: null, after: null })
    expect((await e.saved('word/styles.xml')).xml).not.toContain('beforeAutospacing="0"')
  })
})

describe('alignment in a right-to-left paragraph (#764)', () => {
  const rtl = run('שלום עולם', '<w:rtl/>')
  const jc = (xml: string) => [...xml.matchAll(/<w:jc w:val="(\w+)"\/>/g)].map((m) => m[1])

  test('left and right of the file are start and end of the line: the model has the sides', async () => {
    const styles = pstyle('Rtl', '<w:bidi/><w:jc w:val="left"/>') + pstyle('Jc', '<w:jc w:val="left"/>')
    const e = await open(
      wp('<w:bidi/><w:jc w:val="right"/>', rtl) + wp('<w:bidi/><w:jc w:val="start"/>', rtl) + wp(styled('Rtl'), rtl) + wp(styled('Jc') + '<w:bidi/>', rtl) + wp(styled('Rtl') + '<w:bidi w:val="0"/>', rtl) + wp('<w:bidi/>', rtl),
      { styles },
    )
    expect(e.st.blocks.map((b) => (b as Paragraph).ps.align)).toEqual(['left', 'right', 'right', 'right', 'left', undefined])
  })

  test('Align right and Align left save the value that is that side', async () => {
    const styles = pstyle('Rtl', '<w:bidi/>')
    for (const [pPr, side, file] of [['<w:bidi/>', 'right', 'left'], ['<w:bidi/>', 'left', 'right'], [styled('Rtl'), 'right', 'left'], ['<w:bidi w:val="0"/>', 'right', 'right'], ['<w:bidi/>', 'center', 'center']] as const) {
      const e = await open(wp(pPr, rtl), { styles })
      e.select('0', 0)
      e.ed.setPara({ align: side }, { align: side })
      expect(jc((await e.saved()).xml)).toEqual([file])
      expect((await e.reopened()).p().ps.align).toBe(side)
    }
  })

  test('"update style to match" gives the style the start or end the paragraph has', async () => {
    const e = await open(wp(styled('Rtl') + '<w:jc w:val="right"/>', rtl) + wp(styled('Rtl'), rtl), { styles: pstyle('Rtl', '<w:bidi/>') })
    expect([e.p(0).ps.align, e.p(1).ps.align]).toEqual(['left', undefined])
    e.select('0', 1)
    await e.ed.updateStyle('Rtl')
    const { xml } = await e.saved('word/styles.xml')
    expect(jc(xml)).toEqual(['right'])
    const back = await e.reopened()
    expect([back.p(0).ps.align, back.p(1).ps.align]).toEqual(['left', 'left'])
  })

  test('the header dialog shows and writes the sides of the page', async () => {
    const e = await open(para('x'), { styles: pstyle('Header', '<w:bidi/>') })
    // one of no alignment of its own begins at the right
    const bare = await e.ed.setHeaderFooter({ parts: { header: [{ text: 'h' }] } })
    expect(partOf(bare!.headers.header).align).toBe('right')
    for (const align of ['left', 'right', 'center'] as const) {
      const res = await e.ed.setHeaderFooter({ parts: { header: [{ text: 'h', align }] } })
      expect(partOf(res!.headers.header).align).toBe(align)
    }
  })
})

describe('a format goes on every run of the selection (#762, #170)', () => {
  const mr = (t: string, m = '') => `<m:r>${m}<m:t>${t}</m:t></m:r>`
  const fldChar = (t: string) => `<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`
  const body = wp(
    '',
    run('Yes '),
    '<w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>',
    '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>',
    `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">${mr('a', '<m:rPr><m:sty m:val="p"/></m:rPr>')}<m:f><m:fPr><m:ctrlPr><w:rPr><w:i/></w:rPr></m:ctrlPr></m:fPr><m:num>${mr('1')}</m:num><m:den>${mr('2')}</m:den></m:f></m:oMath>`,
    '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>',
    fldChar('begin') + '<w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>' + fldChar('separate') + run('1') + fldChar('end'),
    '<w:fldSimple w:instr=" MERGEFIELD name "><w:r><w:t>Name</w:t></w:r></w:fldSimple>',
  )
  const objects = (p: Paragraph) => p.runs.filter((r) => r.t === 'ref' || r.t === 'field') as Extract<Inline, { t: 'ref' | 'field' }>[]
  const format = async () => {
    const e = await open(body)
    expect(objects(e.p()).length).toBe(6)
    e.select('0', 0, 100)
    e.ed.setSize(20)
    e.ed.setColor('#ff0000')
    e.ed.setFont('Arial')
    e.ed.toggle('b')
    return e
  }

  test('size, color and bold reach symbols, note marks, equations and fields, on the page and in the file', async () => {
    const e = await format()
    expect(e.ed.state()).toMatchObject({ b: true })
    const look = (p: Paragraph) => objects(p).map((r) => [r.s.sz, r.s.color, r.s.b])
    const want = Array(6).fill([20, '#ff0000', true])
    expect(look(e.p())).toEqual(want)
    const { xml } = await e.saved()
    const runs = xml.match(/<(w|m):r[ >].*?<\/\1:r>/g)!.filter((r) => !/fldChar|instrText/.test(r))
    for (const r of runs) expect(r).toMatch(/<w:b\/>.*<w:color w:val="FF0000"\/><w:sz w:val="40"\/>/)
    // math runs: w:rPr after m:rPr, and the control character of the fraction
    expect(xml).toContain('<m:rPr><m:sty m:val="p"/></m:rPr><w:rPr>')
    expect(xml.match(/<m:ctrlPr><w:rPr>.*?<\/w:rPr><\/m:ctrlPr>/)![0]).toContain('w:sz w:val="40"')
    // the symbol's character depends on its font, an equation has its own; the note's mark stays raised
    const holding = (tag: string) => runs.find((r) => r.includes(tag))!
    expect(holding('w:sym')).not.toContain('rFonts')
    expect(holding('<m:t>a</m:t>')).not.toContain('rFonts')
    expect(holding('footnoteReference')).toContain('<w:vertAlign w:val="superscript"/>')
    expect(holding('footnoteReference')).toContain('rFonts')
    expect(problems(xml)).toEqual([])
    expect(look((await e.reopened()).p())).toEqual(want)
  })

  test('the button says what all of them have: a symbol that is not bold gets it with the text', async () => {
    const e = await open(wp('', run('bold', '<w:b/>'), '<w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>'))
    e.select('0', 0, 5)
    expect(e.ed.state()).toMatchObject({ b: false })
    e.ed.toggle('b')
    expect((await e.saved()).xml).toContain('<w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:sym ')
  })

  test('pasted symbols and formulas keep the format given to them', async () => {
    const e = await open(para(''))
    const runs = [
      { t: 'ref', text: '☑', s: {}, d: { sz: 30 }, sym: { font: 'Wingdings', char: 'F0FE' } },
      { t: 'ref', text: 'x^2', s: {}, d: { color: '00ff00' }, math: { tex: 'x^2', delim: '$' } },
    ]
    opInsertRuns(e.ed, e.select('0', 0), [runs as never])
    const { xml } = await e.saved()
    expect(xml).toContain('<w:rPr><w:sz w:val="60"/><w:szCs w:val="60"/></w:rPr><w:sym ')
    expect(xml.match(/<w:color w:val="00FF00"\/>/g)).toHaveLength(2)
    expect(problems(xml)).toEqual([])
  })

  test('undo takes it all back, redo brings it again', async () => {
    const e = await format()
    await e.settle()
    while (e.ed.canUndo) e.ed.undo()
    const plain = (await e.saved()).xml
    expect(plain).not.toContain('FF0000')
    while (e.ed.canRedo) e.ed.redo()
    expect((await e.saved()).xml.match(/FF0000/g)!.length).toBeGreaterThan(8)
  })

  test('a second edit of the paragraph keeps the format', async () => {
    const e = await format()
    await e.settle()
    e.select('0', 0, 2)
    e.ed.toggle('u')
    const { xml } = await e.saved()
    expect(xml.match(/<w:sym/g)).toHaveLength(1)
    expect(objects((await e.reopened()).p()).map((r) => r.s.sz)).toEqual(Array(6).fill(20))
  })

  test('while suggesting, a format doubles no object', async () => {
    const e = await open(body)
    e.ed.setTracking(true)
    e.select('0', 0, 100)
    e.ed.setColor('#ff0000')
    const { xml } = await e.saved()
    expect([xml.match(/<w:sym/g)!.length, xml.match(/<m:oMath[ >]/g)!.length, xml.match(/<w:fldSimple /g)!.length]).toEqual([1, 1, 2])
    expect(problems(xml)).toEqual([])
  })

  test('Clear formatting leaves a note mark raised', async () => {
    const e = await format()
    await e.settle()
    e.select('0', 0, 100)
    e.ed.clearFormat()
    expect((await e.saved()).xml).toContain('<w:vertAlign w:val="superscript"/>')
  })
})

describe('in a room', () => {
  test('both copies write the same file: objects formatted by one, a right-aligned paragraph of the other', async () => {
    const src = await bareDocx(wp('', run('Yes '), '<w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>') + wp('<w:bidi/>', run('שלום')) + para('tail'))
    const hub = new CollabHub()
    const copies: (Awaited<ReturnType<typeof editor>> & { collab: ReturnType<typeof startCollab> })[] = []
    for (const name of ['a', 'b']) {
      const e = await editor(src)
      registerHost(e.client, 'docx', { editor: e.ed, st: e.st })
      copies.push({ ...e, collab: startCollab(e.client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name } }) })
    }
    const settle = async () => {
      for (let i = 0; i < 800; i++) {
        await Bun.sleep(2)
        await Promise.all(copies.map((c) => c.collab.session.idle()))
        if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    await settle()
    const [a, b] = copies
    a.select('0', 0, 5)
    a.ed.setSize(20)
    b.select('1', 0)
    b.ed.setPara({ align: 'left' }, { align: 'left' })
    await settle()
    const xml = (await a.saved()).xml
    expect((await b.saved()).xml).toBe(xml)
    expect(xml).toContain('<w:jc w:val="right"/>')
    expect(xml).toMatch(/<w:sz w:val="40"\/><w:szCs w:val="40"\/><\/w:rPr><w:sym /)
    for (const c of copies) expect([(c.p(0).runs[1] as Extract<Inline, { t: 'ref' }>).s.sz, c.p(1).ps.align]).toEqual([20, 'left'])
  })
})

test('superscript turned off, and paint format of plain text, hold where a style sets color, highlight and superscript', async () => {
  const styles = pstyle('Mark', '', '<w:color w:val="FF0000"/><w:highlight w:val="yellow"/><w:vertAlign w:val="superscript"/>')
  const e = await open(wp('', run('plain')) + wp(styled('Mark'), run('marked')) + wp(styled('Mark'), run('marked')), { styles })
  const look = (i: number) => {
    const { va, color, hl } = first(e.p(i)).s
    return { va, color, hl }
  }
  const styled2 = look(2)
  expect(styled2).toEqual({ va: 'sup', color: '#ff0000', hl: expect.any(String) })

  e.select('1', 0, 6)
  e.ed.toggleScript('sup')
  expect(look(1).va).toBeUndefined()
  let file = await e.saved()
  expect(file.xml).toContain('<w:vertAlign w:val="baseline"/>')
  expect(problems(file.xml)).toEqual([])
  expect(first((await e.reopened()).p(1)).s.va).toBeUndefined()

  e.select('0', 0, 5)
  e.ed.copyFormat()
  const at = e.select('2', 0, 6)
  e.ed.input.readSel = () => at
  expect(e.ed.applyPainter()).toBe(true)
  await e.settle()
  expect(look(2)).toEqual({ va: undefined, color: undefined, hl: undefined })
  file = await e.saved()
  expect(problems(file.xml)).toEqual([])
  const again = first((await e.reopened()).p(2)).s
  expect([again.va, again.color, again.hl, again.shd]).toEqual([undefined, undefined, undefined, undefined])
})

test('a character style with bold off, one with bold, and the run itself over a bold paragraph style: read and saved agree', async () => {
  const styles = pstyle('Bold', '', '<w:b/>') + cstyle('Off', '<w:b w:val="0"/>') + cstyle('On', '<w:b/>')
  // [style of the run, its own w:b, what shows] in a plain paragraph and in a bold one (over which bold in a
  // character style turns it off, and a style that says off leaves it off)
  const cases: [string, string, boolean, boolean][] = [
    ['', '', false, true],
    ['Off', '', false, false],
    ['On', '', true, false],
    ['Off', '<w:b/>', true, true],
    ['Off', '<w:b w:val="0"/>', false, false],
    ['On', '<w:b/>', true, true],
    ['On', '<w:b w:val="0"/>', false, false],
  ]
  const rPr = (c: string, own: string) => (c ? `<w:rStyle w:val="${c}"/>` : '') + own
  const body = ['', styled('Bold')].map((pPr) => cases.map(([c, own]) => wp(pPr, run('text', rPr(c, own)))).join('')).join('')
  const e = await open(body, { styles })
  const want = [...cases.map((c) => c[2]), ...cases.map((c) => c[3])]
  const bold = (d: typeof e) => want.map((_, i) => !!first(d.p(i)).s.b)
  expect(bold(e)).toEqual(want)
  // (each paragraph written anew)
  for (const i of want.keys()) {
    opInsert(e.ed, e.select(String(i), 2), 'x')
    await e.settle()
  }
  expect(bold(await e.reopened())).toEqual(want)
})

const math = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>'

test('a run does not say whether a mark is on when it does not take that mark, or shows no glyph', async () => {
  const e = await open(wp('', run('1st', '<w:vertAlign w:val="superscript"/><w:i/>'), math) + wp('', run('bold', '<w:b/>'), '<w:r><w:br w:type="textWrapping" w:clear="all"/></w:r>', run('bold', '<w:b/>')) + wp('', math) + wp('', '<w:r><w:br w:type="textWrapping" w:clear="all"/></w:r>'))
  e.select('0', 0, 100)
  expect(e.ed.state()).toMatchObject({ va: 'sup', i: true })
  e.ed.toggleScript('sup')
  await e.settle()
  expect(first(e.p()).s.va).toBeUndefined()
  e.ed.toggle('i')
  await e.settle()
  expect(first(e.p()).s.i).toBe(false)
  e.select('1', 0, 100)
  expect(e.ed.state()!.b).toBe(true)
  // (only what takes no italic or height, or shows nothing: not pressed)
  e.select('2', 0, 1)
  expect([e.ed.state()!.i, e.ed.state()!.va]).toEqual([false, undefined])
  e.select('3', 0, 1)
  expect([e.ed.state()!.b, e.ed.state()!.i]).toEqual([false, false])
  // the line break is formatted with the text around it all the same
  e.select('1', 0, 100)
  e.ed.toggle('i')
  await e.settle()
  expect((await e.saved()).xml).toContain('<w:rPr><w:i/><w:iCs/></w:rPr><w:br w:type="textWrapping" w:clear="all"/>')
})

test('paint format of plain text onto a link writes no automatic color on the link', async () => {
  const styles = cstyle('Hyperlink', '<w:color w:val="0563C1"/>')
  const e = await open(wp('', run('plain')) + wp('', `<w:hyperlink w:anchor="a">${run('link', '<w:rStyle w:val="Hyperlink"/><w:color w:val="FF0000"/>')}</w:hyperlink>`, run(' after', '<w:color w:val="00FF00"/>')), { styles })
  e.select('0', 0, 5)
  e.ed.copyFormat()
  const at = e.select('1', 0, 100)
  e.ed.input.readSel = () => at
  e.ed.applyPainter()
  const { xml } = await e.saved()
  const link = /<w:hyperlink [^>]*>.*?<\/w:hyperlink>/.exec(xml)![0]
  expect(link).toContain('<w:rStyle w:val="Hyperlink"/>')
  expect(link).not.toContain('w:color')
  expect(link).not.toContain('highlight')
  expect(xml.slice(xml.indexOf('</w:hyperlink>'))).toContain('<w:color w:val="auto"/>')
})

test('HTML of a right-to-left paragraph aligned left says so', async () => {
  const e = await open(wp('<w:bidi/><w:jc w:val="right"/>', run('שלום')) + wp('<w:bidi/>', run('עולם')) + wp('', run('left')))
  const html = docxBodyHtml(e.st.blocks as Block[], undefined, 'clipboard')
  expect(html).toContain('<p dir="rtl" style="text-align:left">שלום</p>')
  expect(html).toContain('<p dir="rtl">עולם</p>')
  expect(html).toContain('<p>left</p>')
})
