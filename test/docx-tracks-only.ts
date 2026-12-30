/**
 * Made-up documents that take tracked changes only, out of everything that can stand in a paragraph and between two, and
 * what one of them is once all its changes are rejected: for the random tests of what the editor does to them, without a
 * page (docx-tracks-only-random.test.ts) and with one (e2e/docx-tracks-only.spec.ts).
 */
import type { Block, Inline } from '../src/core/docx/types'
import { gridOf } from '../src/react/docx/tables'
import { bareDocx, para, table, wordPart } from './docx-builder'
import { field, p, run, sdt } from './docx-holds'
import { load } from './docx-table-harness'
import type { Rng } from './collab-fuzz-lib'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))

const WP = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const picture = `<w:r><w:drawing><wp:inline ${WP}><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
const textBox = `<w:r><w:drawing><wp:inline ${WP}><wp:extent cx="1270000" cy="635000"/><wp:docPr id="2" name="B"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${para('in the box')}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
const equation = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x+1</m:t></m:r></m:oMath>'
const ann = 'w:author="Ann" w:date="2026-11-01T10:00:00Z"'

const bound = (inner: string) => sdt(`<w:dataBinding w:prefixMappings="xmlns:c='http://schemas.openxmlformats.org/package/2006/metadata/core-properties' xmlns:d='http://purl.org/dc/elements/1.1/'" w:xpath="/c:coreProperties[1]/d:title[1]" w:storeItemID="{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"/><w:text/>`, inner)

/** what can stand in a paragraph beside its text */
const PIECES: Record<string, (word: string, id: number) => string> = {
  picture: () => picture,
  textBox: () => textBox,
  equation: () => equation,
  field: (w) => field('DATE', run(w)),
  pageNumber: () => field('PAGE', run('1')),
  reference: (w) => field('REF x', run(w)),
  link: (w) => `<w:hyperlink r:id="rIdL">${run(w, '<w:color w:val="0563C1"/><w:u w:val="single"/>')}</w:hyperlink>`,
  fieldLink: (w) => field('HYPERLINK "https://example.org"', run(w)),
  note: () => '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r>',
  markedNote: () => '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:customMarkFollows="1" w:id="3"/><w:t>*</w:t></w:r>',
  prompt: () => sdt('<w:id w:val="77"/><w:showingPlcHdr/><w:text/>', run('Click here', '<w:color w:val="808080"/>')),
  control: (w) => sdt('<w:id w:val="78"/><w:text/>', run(w)),
  // (two of one value: what is typed in one is shown by the other)
  title: (w) => bound(run(w)) + run(' ') + bound(run(w, '<w:b/>')),
  address: () => run('www.site.example'),
  half: () => run('1/'),
  checkBox: () => `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="C"/><w:enabled/><w:checkBox><w:sizeAuto/><w:default w:val="1"/></w:checkBox></w:ffData></w:fldChar></w:r><w:r><w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`,
  symbol: () => '<w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>',
  pageBreak: () => '<w:r><w:br w:type="page"/></w:r>',
  columnBreak: () => '<w:r><w:br w:type="column"/></w:r>',
  lineBreak: () => '<w:r><w:br/></w:r>',
  tab: () => '<w:r><w:tab/></w:r>',
  hiddenText: (w) => run(w, '<w:vanish/>'),
  bold: (w) => run(w, '<w:b/><w:sz w:val="40"/>'),
  bookmark: (w, id) => `<w:bookmarkStart w:id="${id}" w:name="b${id}"/>${run(w)}<w:bookmarkEnd w:id="${id}"/>`,
  comment: (w) => `<w:commentRangeStart w:id="1"/>${run(w)}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>`,
  inserted: (w, id) => `<w:ins w:id="${id}" ${ann}>${run(w)}</w:ins>`,
  deleted: (w, id) => `<w:del w:id="${id}" ${ann}><w:r><w:delText>${w}</w:delText></w:r></w:del>`,
  deletedPicture: (_, id) => `<w:del w:id="${id}" ${ann}>${picture}</w:del>`,
}
/** the looks of a paragraph */
const LOOKS: Record<string, (id: number) => string> = {
  plain: () => '',
  item: () => '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>',
  deepItem: () => '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>',
  heading: () => '<w:pStyle w:val="Heading1"/>',
  centered: () => '<w:jc w:val="center"/>',
  indented: () => '<w:ind w:left="1440"/>',
  ownPage: () => '<w:pageBreakBefore/>',
  section: () => '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>',
  bigMark: () => '<w:rPr><w:b/><w:sz w:val="48"/></w:rPr>',
  hiddenMark: () => '<w:rPr><w:vanish/></w:rPr>',
  autoSpace: () => '<w:spacing w:before="100" w:beforeAutospacing="1"/>',
  insertedMark: (id) => `<w:rPr><w:ins w:id="${id}" ${ann}/></w:rPr>`,
  deletedMark: (id) => `<w:rPr><w:del w:id="${id}" ${ann}/></w:rPr>`,
}
const merged = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>'
  + `<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:shd w:val="clear" w:color="auto" w:fill="FFCC00"/></w:tcPr>${para('wide')}</w:tc><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>${para('high')}${para('second')}</w:tc></w:tr>`
  + `<w:tr><w:tc><w:tcPr/>${para('l')}</w:tc><w:tc><w:tcPr/>${para('m')}</w:tc><w:tc><w:tcPr><w:vMerge/></w:tcPr>${para('')}</w:tc></w:tr>`
  + `<w:tr><w:trPr><w:hidden/></w:trPr>${['n', 'o', 'p'].map((t) => `<w:tc><w:tcPr/>${para(t)}</w:tc>`).join('')}</w:tr></w:tbl>`
const contents = `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('Contents one')}</w:p><w:p>${run('Contents two')}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`

/** what stands in the made-up documents, by the names above: that a test meets all of it can be counted */
export type Seen = Map<string, number>

export function madeUp(rng: Rng, seen: Seen = new Map()): Promise<Blob> {
  let id = 100
  let letter = 0
  const saw = (k: string) => seen.set(k, (seen.get(k) ?? 0) + 1)
  const word = () => String.fromCharCode(97 + (letter++ % 26)).repeat(rng.range(1, 4))
  const once = new Set<string>()
  const text = () => {
    const look = rng.chance(0.45) ? 'plain' : rng.pick(Object.keys(LOOKS))
    saw(look)
    let inner = rng.chance(0.15) ? '' : run(`${word()} ${word()}`)
    for (let i = rng.int(4); i; i--) {
      const kind = rng.pick(Object.keys(PIECES))
      // (a note, a control and a comment are one thing of the document)
      if (['note', 'markedNote', 'prompt', 'control', 'title', 'comment'].includes(kind) && once.has(kind)) continue
      once.add(kind)
      saw(kind)
      inner += PIECES[kind](word(), id++) + (rng.chance(0.6) ? run(` ${word()} `) : '')
    }
    return `<w:p>${look === 'plain' ? '' : `<w:pPr>${LOOKS[look](id++)}</w:pPr>`}${inner}</w:p>`
  }
  let body = ''
  for (let i = rng.range(3, 7); i; i--) {
    const kind = rng.pick(['text', 'text', 'text', 'text', 'text', 'table', 'merged', 'nested', 'cellText', 'contents'] as const)
    saw(kind)
    body +=
      kind === 'table' ? table([[word(), word()], [word(), '']])
      : kind === 'merged' ? merged
      : kind === 'nested' ? table([[word(), 'IN']]).replace(para('IN'), table([['deep']]) + para('below'))
      : kind === 'cellText' ? table([[word(), 'IN'], ['IN', word()]]).replace(para('IN'), text().replace(/<w:sectPr>.*?<\/w:sectPr>/, '')).replace(para('IN'), text().replace(/<w:sectPr>.*?<\/w:sectPr>/, ''))
      : kind === 'contents' ? contents
      : text()
  }
  const part = (name: string) => `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${name}+xml"/>`
  const rel = (rid: string, type: string, to: string, more = '') => `<Relationship Id="${rid}" Type="${REL}/${type}" Target="${to}"${more}/>`
  const level = (i: number, text: string, start = 1) => `<w:lvl w:ilvl="${i}"><w:start w:val="${start}"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${text}"/></w:lvl>`
  return bareDocx(body + (rng.chance(0.5) ? para('End') : text().replace(/<w:sectPr>.*?<\/w:sectPr>/, '')), {
    settings: '<w:documentProtection w:edit="trackedChanges" w:enforcement="1"/>',
    styles: '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>',
    files: {
      '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId1', 'officeDocument', 'word/document.xml')}<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`,
      'docProps/core.xml': '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Plan</dc:title></cp:coreProperties>',
      'word/media/p.png': PNG,
      'word/footnotes.xml': wordPart('footnotes', [2, 3].map((i) => `<w:footnote w:id="${i}">${p(run(`note ${i}`))}</w:footnote>`).join('')),
      'word/comments.xml': wordPart('comments', `<w:comment w:id="1" ${ann}>${para('remark')}</w:comment>`),
      'word/numbering.xml': wordPart('numbering', `<w:abstractNum w:abstractNumId="0">${level(0, '%1.', 4)}${level(1, '%1.%2.')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`),
    },
    rels: rel('rIdP', 'image', 'media/p.png') + rel('rIdL', 'hyperlink', 'https://example.org/', ' TargetMode="External"') + rel('rIdF', 'footnotes', 'footnotes.xml') + rel('rIdC', 'comments', 'comments.xml') + rel('rIdN', 'numbering', 'numbering.xml'),
    types: `<Default Extension="png" ContentType="image/png"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>${part('footnotes')}${part('comments')}${part('numbering')}`,
  })
}

/** a document as its blocks say it: every text and object, how each looks, and the paragraphs and cells they are in. `notes`: the text of its notes */
export function said(blocks: Block[], notes: Record<string, unknown> = {}): unknown[] {
  const runs = (list: Inline[]) => {
    const out: unknown[][] = []
    for (const r of list) {
      if (r.t !== 'text') {
        const { src: _src, d: _d, cm: _cm, ...rest } = r as unknown as Record<string, unknown>
        // (a note's own mark is the text after it; a paragraph written again has the two in a run each, `own` empty)
        // (and one referred to twice is two notes of the same text: which of them keeps the number is not said)
        if (r.t === 'box') rest.blocks = said(r.blocks, notes)
        if (r.t === 'ref' && r.own) rest.own = ''
        if (r.t === 'ref' && r.note) rest.note = notes[r.note.join()] ?? r.note[0]
        out.push([r.t, rest])
        continue
      }
      if (!r.text) continue
      const look = JSON.stringify([r.s, r.href, r.fld, r.tc?.k])
      const last = out[out.length - 1]
      if (last?.[0] === look) last[1] = `${last[1]}${r.text}`
      else out.push([look, r.text])
    }
    return out
  }
  // (the bookmarks of a paragraph, with those of its parts after a page break: where in it one stands, before the break or
  // after it, is not said, nor the order of those in one place)
  const marks = (i: number) => {
    const b = blocks[i]
    if (b.t !== 'p' || b.br) return undefined
    const all = [...(b.bm ?? [])]
    for (let k = i + 1; k < blocks.length; k++) {
      const part = blocks[k]
      if (part.t !== 'p' || !part.br) break
      all.push(...(part.bm ?? []))
    }
    return all.sort()
  }
  return blocks.map((b, i) => {
    if (b.t === 'p') return { ps: b.ps, sid: b.sid, lst: b.lst, ilvl: b.ilvl, marker: b.marker?.text, pb: b.pb, br: !!b.br, end: b.end?.k, sz: b.runs.length ? undefined : b.markSz, ro: b.ro, bm: marks(i), runs: runs(b.runs) }
    if (b.t !== 'tbl') return b.t
    // (a width that is the one of its columns is none: a column put in and rejected leaves those written)
    const wide = (r: number, c: number) => {
      const { cell, g } = gridOf(b).cells.find((x) => x.ri === r && x.ci === c)!
      const sum = b.cols.slice(g, g + cell.colSpan).reduce((n, w) => n + w, 0)
      return cell.w === undefined || Math.abs(cell.w - sum) < 0.1 ? undefined : cell.w
    }
    return { cols: b.cols, rows: b.rows.map((r, ri) => r.cells.map((c, ci) => ({ tc: c.tc?.k ?? r.tc?.k, colSpan: c.colSpan, rowSpan: c.rowSpan, shd: c.shd, vAlign: c.vAlign, borders: c.borders, w: wide(ri, ci), blocks: said(c.blocks, notes) }))) }
  })
}

/** what `file` says when every change in it is rejected, by an editor that is asked for nothing else, and saved */
export async function rejected(file: Blob): Promise<unknown[]> {
  const d = await load(file)
  d.client.unlocked = true
  await d.ed.reviewAll(false)
  const next = await d.reopen()
  const { foot } = await next.client.call('docx.notes')
  const out = JSON.parse(JSON.stringify(said(next.blocks, Object.fromEntries([...foot].map(([id, note]) => [`foot,${id}`, said(note)]))))) as unknown[]
  for (const x of [d, next]) x.close()
  return out
}
