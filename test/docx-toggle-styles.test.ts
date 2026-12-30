/** A toggle property (bold, italic…) of a character style over a paragraph that has it from its styles (#870) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Paragraph, RunStyle } from '../src/core/docx/types'
import { rtfToDocx } from '../src/core/legacy/rtf'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { C, DocBuilder, STYLES as DOC } from './doc-builder'
import { bareDocx, type DocxParts } from './docx-builder'
import { odtFile, STYLES as ODT_STYLES } from './odt-builder'
import { zipOf } from './odt-check'

const clients: DocumentClient[] = []
afterEach(() => {
  for (const client of clients.splice(0)) client.destroy()
})

const style = (type: 'paragraph' | 'character' | 'table', id: string, rPr: string, more = '') => `<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${id}"/>${more}<w:rPr>${rPr}</w:rPr></w:style>`
const STYLES =
  style('paragraph', 'Quote', '<w:i/>') +
  style('paragraph', 'Heading2', '<w:b/>', '<w:link w:val="Heading2Char"/>') +
  style('character', 'Heading2Char', '<w:b/>') +
  style('character', 'Emphasis', '<w:i/>') +
  style('character', 'Strong', '<w:b/>')
const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const cs = (id: string) => `<w:rStyle w:val="${id}"/>`
const p = (sid: string, ...runs: string[]) => `<w:p>${sid ? `<w:pPr><w:pStyle w:val="${sid}"/></w:pPr>` : ''}${runs.join('')}</w:p>`

async function open(src: Blob, name?: string) {
  const client = await DocumentClient.open(src, { worker: false, ...(name ? { name, nativeOdf: true } : {}) })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  const settle = async () => {
    for (let i = 0; ed.busy && i < 3000; i++) await Bun.sleep(1)
    expect(ed.busy).toBe(false)
  }
  /** the paragraphs, what has property `k` in brackets */
  const shown = (k: keyof RunStyle) => {
    const of = (b: Block): string[] =>
      b.t === 'p' ? [b.runs.map((r) => (r.t !== 'text' ? '*' : r.s[k] ? `[${r.text}]` : r.text)).join('').replaceAll('][', '')] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap(of))) : []
    return st.blocks.flatMap(of)
  }
  const select = (pa: string, a: number, b: number) => ed.state((ed.input.lastSel = { a: { pa, o: a }, f: { pa, o: b } }))
  return { client, st, ed, settle, shown, select }
}
const docx = async (body: string, parts: DocxParts = {}) => open(await bareDocx(body, { styles: STYLES, ...parts }))
const xmlOf = async (b: Blob, part = 'word/document.xml') => (await zipOf(b)).text(part)

describe('what is shown (#870)', () => {
  test('Emphasis in a quotation is upright, Strong in a heading regular; direct formatting sets the value itself', async () => {
    const d = await docx(
      p('Quote', run('Quoted '), run('emphasis', cs('Emphasis')), run(' and '), run('direct', '<w:i/>'), run(' both', cs('Emphasis') + '<w:i/>'), run(' off', cs('Emphasis') + '<w:i w:val="0"/>')) +
        p('Heading2', run('Head '), run('strong', cs('Strong')), run(' own', cs('Heading2Char'))) +
        p('', run('Plain '), run('emphasis', cs('Emphasis')), run('strong', cs('Strong'))),
    )
    expect(d.shown('i')).toEqual(['[Quoted ]emphasis[ and direct both] off', 'Head strong own', 'Plain [emphasis]strong'])
    expect(d.shown('b')).toEqual(['Quoted emphasis and direct both off', '[Head ]strong own', 'Plain emphasis[strong]'])
  })

  test('caps, small caps, strikethrough and hidden text are toggled too, double strikethrough and the rest are not', async () => {
    for (const [k, tag, on] of [['caps', 'caps', false], ['smallCaps', 'smallCaps', false], ['strike', 'strike', false], ['dstrike', 'dstrike', true]] as const) {
      const d = await docx(p('P', run('a'), run('b', cs('C'))), { styles: style('paragraph', 'P', `<w:${tag}/>`) + style('character', 'C', `<w:${tag}/>`) })
      expect([k, d.shown(k)]).toEqual([k, [on ? '[ab]' : '[a]b']])
    }
    // (hidden text is not shown: only what a hidden character style brings back is)
    const hidden = await docx(p('P', run('a'), run('b', cs('C'))), { styles: style('paragraph', 'P', '<w:vanish/>') + style('character', 'C', '<w:vanish/>') })
    expect(hidden.st.blocks.flatMap((b) => (b as Paragraph).runs).flatMap((r) => (r.t === 'text' ? [r.text] : []))).toEqual(['b'])
    const rest = await docx(p('P', run('b', cs('C'))), { styles: style('paragraph', 'P', '<w:u w:val="single"/><w:color w:val="FF0000"/><w:b/>') + style('character', 'C', '<w:u w:val="single"/><w:color w:val="0000FF"/><w:b/>') })
    expect((rest.st.blocks[0] as Paragraph).runs[0]).toMatchObject({ s: { u: 'single', color: '#0000ff', b: false } })
  })

  test('styles based on others count once: a child says it instead of its parent', async () => {
    const based = (id: string) => `<w:basedOn w:val="${id}"/>`
    const d = await docx(p('Quote2', run('a'), run('b', cs('Emphasis2')), run('c', cs('Upright'))) + p('Roman', run('a'), run('b', cs('Emphasis2')), run('c', cs('Upright'))), {
      styles: STYLES + style('paragraph', 'Quote2', '<w:i/>', based('Quote')) + style('paragraph', 'Roman', '<w:i w:val="0"/>', based('Quote')) + style('character', 'Emphasis2', '<w:i/>', based('Emphasis')) + style('character', 'Upright', '<w:i w:val="0"/>', based('Emphasis')),
    })
    expect(d.shown('i')).toEqual(['[a]bc', 'a[b]c'])
  })

  test('what the document defaults turn on stays on', async () => {
    const d = await docx(p('Quote', run('a'), run('b', cs('Emphasis'))) + p('', run('a'), run('b', cs('Emphasis'))), { rPrDefault: '<w:i/>' })
    expect(d.shown('i')).toEqual(['[ab]', '[ab]'])
  })

  test('a table style is one more level: Strong in a bold header row; and in links, text boxes and lists', async () => {
    const tbl = `<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/><w:tblW w:w="0" w:type="auto"/><w:tblLook w:firstRow="1" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${[0, 1].map(() => `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p('', run('a'), run('b', cs('Strong')))}</w:tc></w:tr>`).join('')}</w:tbl>`
    const d = await docx(tbl + p('Heading2', run('a'), `<w:hyperlink w:anchor="x">${run('b', cs('Strong'))}${run('c')}</w:hyperlink>`, `<w:ins w:id="1" w:author="A">${run('d', cs('Strong'))}</w:ins>`), {
      styles: STYLES + `<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>`,
    })
    expect(d.shown('b')).toEqual(['[a]b', 'a[b]', '[a]b[c]d'])
  })

  test('table, paragraph and character style: bold in all three is bold, in two of them regular (17.7.3)', async () => {
    const strong = (sid: string, more = '') => p(sid, run('a'), run('b', cs('Strong')), run('c', '<w:b/>'), more)
    const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
    const table = (rows: string[], id = 'Grid') => `<w:tbl><w:tblPr><w:tblStyle w:val="${id}"/><w:tblW w:w="0" w:type="auto"/><w:tblLook w:firstRow="1" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${rows.map((r) => `<w:tr>${cell(r)}</w:tr>`).join('')}</w:tbl>`
    const styles = STYLES + style('paragraph', 'Regular', '<w:b w:val="0"/>') + style('paragraph', 'Child', '<w:u w:val="single"/>', '<w:basedOn w:val="Heading2"/>') +
      '<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>' +
      '<w:style w:type="table" w:styleId="All"><w:name w:val="All"/><w:rPr><w:b/></w:rPr><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>'
    const body = table([['Heading2', 'Child', '', 'Regular'].map((s) => strong(s)).join(''), strong('Heading2')])
    const d = await docx(body, { styles })
    expect(d.shown('b')).toEqual(['a[bc]', 'a[bc]', '[a]b[c]', 'a[bc]', '[a]b[c]'])
    // the table's own style and its first row's are one level; a table in a cell has its own style alone
    expect((await docx(table([strong('Heading2') + table([strong('Heading2'), strong('Heading2')]) + p(''), strong('')], 'All'), { styles })).shown('b')).toEqual(['a[bc]', 'a[bc]', '[a]b[c]', '', '[a]b[c]'])
    // bold by the document defaults: on, whatever the styles say of it
    expect((await docx(body, { styles, rPrDefault: '<w:b/>' })).shown('b').slice(0, 3)).toEqual(['[abc]', '[abc]', '[abc]'])
  })
})

describe('editing', () => {
  test('Bold on such a word is written on the run, and taken away again; the style stays', async () => {
    const body = p('Heading2', run('Head '), run('strong', cs('Strong')))
    const d = await docx(body)
    expect(d.select('0', 5, 11)).toMatchObject({ b: false })
    d.ed.toggle('b')
    await d.settle()
    expect(d.shown('b')).toEqual(['[Head strong]'])
    const saved = await d.client.call('save')
    expect(await xmlOf(saved)).toMatch(/<w:rStyle w:val="Strong"\/><w:b\/>/)
    expect((await open(saved)).shown('b')).toEqual(['[Head strong]'])
    d.select('0', 5, 11)
    d.ed.toggle('b')
    await d.settle()
    expect(d.shown('b')).toEqual(['[Head ]strong'])
    expect((await open(await d.client.call('save'))).shown('b')).toEqual(['[Head ]strong'])
    d.ed.undo()
    d.ed.undo()
    await d.settle()
    expect(await xmlOf(await d.client.call('save'))).toContain(body)
  })

  test('the word follows the style its paragraph is given', async () => {
    const d = await docx(p('', run('Some '), run('strong', cs('Strong'))), { styles: STYLES.replaceAll('Heading2"', 'heading 2"') })
    expect(d.shown('b')).toEqual(['Some [strong]'])
    d.select('0', 0, 0)
    await d.ed.applyCanon('h2')
    await d.settle()
    expect(d.shown('b')).toEqual(['[Some ]strong'])
    expect((await open(await d.client.call('save'))).shown('b')).toEqual(['[Some ]strong'])
    d.ed.undo()
    await d.settle()
    expect(d.shown('b')).toEqual(['Some [strong]'])
  })
})

describe('files that become a DOCX: their character styles set the value, the run says so', () => {
  const rtf = (body: string) =>
    Uint8Array.from(String.raw`{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}{\stylesheet{\s0 Normal;}{\s2\b heading 2;}{\s3\i\caps Quote;}{\*\cs10\additive Default Paragraph Font;}{\*\cs15\additive\b\sbasedon10 Strong;}{\*\cs16\additive\b\i\caps\sbasedon15 Loud;}}` + body + '}', (c) => c.charCodeAt(0))

  test('DOC: Strong in a heading stays bold, and what turns it off is kept', async () => {
    const b = new DocBuilder()
    b.p([{ text: 'Head ' }, { text: 'strong', c: C.style(DOC.strong) }, { text: ' off', c: [...C.style(DOC.strong), ...C.bold(false)] }], DOC.heading2)
    b.p([{ text: 'Some ' }, { text: 'strong', c: C.style(DOC.strong) }])
    const d = await open(new Blob([b.build() as Uint8Array<ArrayBuffer>]), 'a.doc')
    expect(d.shown('b')).toEqual(['[Head strong] off', 'Some [strong]'])
  })

  test('RTF: a run says all it has, so what the two styles make of it is written where it differs', async () => {
    const src = rtf(String.raw`\pard\plain\s2\b Head {\cs15 strong}{\cs15\b0  off}\par\pard\plain\s3\i\caps Quote {\cs16\b loud}{\cs16\b\i0\caps0  plain}\par\pard\plain Some {\cs15\b strong}\par`)
    const d = await open(new Blob([src]), 'a.rtf')
    expect(d.shown('b')).toEqual(['[Head strong] off', 'Quote [loud plain]', 'Some [strong]'])
    expect(d.shown('i')).toEqual(['Head strong off', '[Quote loud] plain', 'Some strong'])
    expect(d.shown('caps')).toEqual(['Head strong off', '[Quote loud] plain', 'Some strong'])
    const out = await xmlOf(await rtfToDocx(src))
    expect(out).toContain('<w:rPr><w:rStyle w:val="Strong"/><w:b/><w:bCs/></w:rPr><w:t xml:space="preserve">strong</w:t>')
    expect(out).toContain('<w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t xml:space="preserve">strong</w:t>')
    // off already by the two styles: nothing more
    expect(out).toContain('<w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t xml:space="preserve"> off</w:t>')
  })

  test('RTF of LibreOffice, which leaves out what the styles say: bold in both is bold there', async () => {
    const src = Uint8Array.from(String.raw`{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}{\stylesheet{\s0\snext0 Normal;}{\s2\sbasedon0\snext0\b heading 2;}{\*\cs15\snext15\b Strong;}{\*\cs16\sbasedon15\snext16\i Loud;}}{\*\generator LibreOffice/24.2.7.2$Linux_X86_64 LibreOffice_project/420$Build-2;}\pard\plain\s2 Head {\cs15 strong}{\cs16  loud}{\cs15\b0  off}\par\pard\plain\s0 Some {\cs15 strong}\par}`, (c) => c.charCodeAt(0))
    const d = await open(new Blob([src]), 'a.rtf')
    expect(d.shown('b')).toEqual(['[Head strong loud] off', 'Some [strong]'])
    expect(d.shown('i')).toEqual(['Head strong[ loud] off', 'Some strong'])
    expect(await xmlOf(await rtfToDocx(src))).toContain('<w:rPr><w:rStyle w:val="Strong"/><w:b/><w:bCs/></w:rPr><w:t xml:space="preserve">strong</w:t>')
  })

  const S = ODT_STYLES.replace('</office:styles>', '<style:style style:name="Strong_20_Emphasis" style:display-name="Strong Emphasis" style:family="text"><style:text-properties fo:font-weight="bold" style:font-weight-asian="bold" style:font-weight-complex="bold"/></style:style></office:styles>')
  const AUTO = '<style:style style:name="T8" style:family="text" style:parent-style-name="Strong_20_Emphasis"><style:text-properties fo:font-weight="normal"/></style:style><style:style style:name="T9" style:family="text" style:parent-style-name="Strong_20_Emphasis"><style:text-properties fo:color="#ff0000"/></style:style>'
  const strong = (text: string, name = 'Strong_20_Emphasis') => `<text:span text:style-name="${name}">${text}</text:span>`
  const h = (text: string) => `<text:h text:style-name="Heading_20_2" text:outline-level="2">${text}</text:h>`
  const t = (text: string) => `<text:p text:style-name="Standard">${text}</text:p>`
  const BODY = h(`Head ${strong('strong')} ${strong('red', 'T9')} ${strong('off', 'T8')}`) + t(`Some ${strong('strong')}`)

  test('ODT: the look stays, also in Word; the file saved untouched is what it was', async () => {
    const file = await odtFile({ body: BODY, auto: AUTO, styles: S })
    const d = await open(file, 'a.odt')
    expect(d.shown('b')).toEqual(['[Head strong red ]off', 'Some [strong]'])
    d.select('1', 0, 4)
    d.ed.toggle('i')
    await d.settle()
    const saved = await d.client.call('save')
    expect(await xmlOf(saved, 'content.xml')).toContain(BODY.slice(0, BODY.indexOf('<text:p')))
    expect((await open(saved, 'a.odt')).shown('b')).toEqual(d.shown('b'))
  })

  test('ODT: a paragraph given another style is saved as it is shown', async () => {
    for (const to of ['h2', 'normal'] as const) {
      const d = await open(await odtFile({ body: BODY, auto: AUTO, styles: S }), 'a.odt')
      const at = to === 'h2' ? '1' : '0'
      d.select(at, 0, 0)
      await d.ed.applyCanon(to)
      await d.settle()
      const now = d.shown('b')
      expect(now[Number(at)]).toBe(to === 'h2' ? '[Some ]strong' : 'Head [strong] [red] off')
      expect((await open(await d.client.call('save'), 'a.odt')).shown('b')).toEqual(now)
    }
  })

  test('ODT: Bold taken off such a word, and typed into it', async () => {
    const d = await open(await odtFile({ body: BODY, auto: AUTO, styles: S }), 'a.odt')
    d.select('0', 5, 11)
    d.ed.toggle('b')
    await d.settle()
    expect(d.shown('b')).toEqual(['[Head ]strong[ red ]off', 'Some [strong]'])
    expect((await open(await d.client.call('save'), 'a.odt')).shown('b')).toEqual(d.shown('b'))
  })
})
