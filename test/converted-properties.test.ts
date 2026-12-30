/**
 * The title, author and other properties of a file in a converted format are those of the Office file it opens as,
 * and of the file that saving writes.
 */
import { describe, expect, test } from 'bun:test'
import { convertCfb, convertFlatOdf, convertRtf } from '../src/core/legacy'
import { Cfb } from '../src/core/legacy/cfb'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { Engine } from '../src/core/worker/engine'
import { writeCfb } from './cfb-writer'

const parts = async (file: Blob) => {
  const zip = await ZipArchive.open(new BlobSource(file))
  const read = async (p: string) => (zip.has(p) ? await zip.text(p) : '')
  return {
    core: await read('docProps/core.xml'),
    app: await read('docProps/app.xml'),
    custom: await read('docProps/custom.xml'),
    rels: await read('_rels/.rels'),
    types: await read('[Content_Types].xml'),
  }
}
const tag = (xml: string, name: string) => new RegExp(`<${name}[^>]*>([^<]*)</${name}>`).exec(xml)?.[1]
const custom = (xml: string) =>
  Object.fromEntries([...xml.matchAll(/<property [^>]*name="([^"]*)"><vt:(\w+)>([^<]*)</g)].map((m) => [m[1], `${m[2]}:${m[3]}`]))

const rtf = (info: string) => new TextEncoder().encode(`{\\rtf1\\ansi\\ansicpg1252\\uc1${info}\\pard Body\\par}`)

// ---------------------------------------------------------------- property sets ([MS-OLEPS])

type Value = string | number | boolean | Date
const u16 = (n: number) => [n & 0xff, (n >> 8) & 0xff]
const u32 = (n: number) => [...u16(n & 0xffff), ...u16(n >>> 16)]
const pad = (a: number[]) => [...a, ...Array((4 - (a.length % 4)) % 4).fill(0)]
/** 8-bit characters (code page 1251 for Cyrillic), or UTF-16 */
const bytes = (s: string, cp: number) =>
  cp === 1200
    ? [...s].flatMap((c) => u16(c.charCodeAt(0)))
    : cp === 65001
      ? [...new TextEncoder().encode(s)]
      : [...s].map((c) => (c.charCodeAt(0) >= 0x410 ? c.charCodeAt(0) - 0x410 + 0xc0 : c.charCodeAt(0)))

function typed(v: Value, cp: number): number[] {
  if (v instanceof Date) {
    const t = BigInt(v.getTime() + 11644473600000) * 10000n
    return [...u32(0x40), ...u32(Number(t & 0xffffffffn)), ...u32(Number(t >> 32n))]
  }
  if (typeof v === 'boolean') return [...u32(0x0b), ...u16(v ? 0xffff : 0), 0, 0]
  if (typeof v === 'number') return [...u32(3), ...u32(v >>> 0)]
  const b = [...bytes(v, cp), ...(cp === 1200 ? [0, 0] : [0])]
  return [...u32(0x1e), ...u32(b.length), ...pad(b)]
}

function section(values: [number, Value][], cp: number, names?: [number, string][]): number[] {
  const items: [number, number[]][] = [[1, [...u32(2), ...u16(cp), 0, 0]]]
  if (names) {
    const dict = names.flatMap(([id, n]) => {
      const b = [...bytes(n, cp), ...(cp === 1200 ? [0, 0] : [0])]
      return [...u32(id), ...u32(cp === 1200 ? b.length / 2 : b.length), ...(cp === 1200 ? pad(b) : b)]
    })
    items.push([0, pad([...u32(names.length), ...dict])])
  }
  for (const [id, v] of values) items.push([id, typed(v, cp)])
  let at = 8 + items.length * 8
  const table: number[] = []
  const data: number[] = []
  for (const [id, b] of items) {
    table.push(...u32(id), ...u32(at))
    data.push(...b)
    at += b.length
  }
  return [...u32(at), ...u32(items.length), ...table, ...data]
}

function stream(...sections: number[][]): Uint8Array {
  let at = 28 + sections.length * 20
  const head = [...u16(0xfffe), ...u16(0), ...u32(0), ...Array(16).fill(0), ...u32(sections.length)]
  for (const s of sections) {
    head.push(...Array(16).fill(1), ...u32(at))
    at += s.length
  }
  return new Uint8Array([...head, ...sections.flat()])
}

/** a compound file of the fixtures with these summary streams */
async function fixture(name: string, streams: Record<string, Uint8Array>): Promise<Uint8Array<ArrayBuffer>> {
  const cfb = Cfb.open(new Uint8Array(await Bun.file(`${import.meta.dir}/fixtures/legacy/${name}`).arrayBuffer()))
  const own = Object.fromEntries(cfb.list().filter((e) => e.type === 'stream' && !e.name.endsWith('SummaryInformation')).map((e) => [e.path, cfb.stream(e.path)!]))
  return writeCfb({ ...own, ...streams })
}

const SUMMARY = '\u0005SummaryInformation'
const DOC_SUMMARY = '\u0005DocumentSummaryInformation'
const summaries = (cp: number) => ({
  [SUMMARY]: stream(
    section(
      [
        [2, cp === 1251 ? 'Отчет <1> & 2' : 'Alpha <1> & 2'],
        [3, 'Gamma'],
        [4, 'Ann Example'],
        [5, 'k1, k2'],
        [6, 'A note'],
        [8, 'Bea'],
        [12, new Date('2026-01-15T10:30:00Z')],
        [13, new Date('2026-02-01T08:00:00Z')],
      ],
      cp,
    ),
  ),
  [DOC_SUMMARY]: stream(
    section([[2, 'Reports'], [14, 'Max'], [15, 'Example Ltd']], cp),
    section(
      [[2, 'blue'], [3, 7], [4, true], [5, 'x']],
      cp,
      [[2, 'Colour'], [3, 'Count'], [4, 'Done'], [5, '_PID_HLINKS']],
    ),
  ),
})

describe('document properties of converted files', () => {
  for (const file of ['sample.doc', 'sample.xls', 'sample.ppt'])
    for (const cp of [1252, 1251, 65001, 1200])
      test(`${file}, code page ${cp}`, async () => {
        const p = await parts((await convertCfb(await fixture(file, summaries(cp)))).file)
        expect(tag(p.core, 'dc:title')).toBe(cp === 1251 ? 'Отчет &lt;1&gt; &amp; 2' : 'Alpha &lt;1&gt; &amp; 2')
        expect(tag(p.core, 'dc:subject')).toBe('Gamma')
        expect(tag(p.core, 'dc:creator')).toBe('Ann Example')
        expect(tag(p.core, 'cp:keywords')).toBe('k1, k2')
        expect(tag(p.core, 'dc:description')).toBe('A note')
        expect(tag(p.core, 'cp:lastModifiedBy')).toBe('Bea')
        expect(tag(p.core, 'cp:category')).toBe('Reports')
        expect(tag(p.core, 'dcterms:created')).toBe('2026-01-15T10:30:00Z')
        expect(tag(p.core, 'dcterms:modified')).toBe('2026-02-01T08:00:00Z')
        expect(tag(p.app, 'Company')).toBe('Example Ltd')
        expect(tag(p.app, 'Manager')).toBe('Max')
        expect(custom(p.custom)).toEqual({ Colour: 'lpwstr:blue', Count: 'i4:7', Done: 'bool:true' })
        for (const part of ['core', 'app', 'custom']) {
          expect(p.rels).toContain(`Target="docProps/${part}.xml"`)
          expect(p.types).toContain(`PartName="/docProps/${part}.xml"`)
        }
        expect(new Set([...p.rels.matchAll(/Id="(\w+)"/g)].map((m) => m[1])).size).toBe(4)
      })

  test('damaged property streams say nothing, and the file opens', async () => {
    const whole = summaries(1252)[SUMMARY]
    const huge = whole.slice()
    new DataView(huge.buffer).setUint32(52, 0xffffffff, true)
    const far = whole.slice()
    new DataView(far.buffer).setUint32(44, 0xfffffff0, true)
    const dictionary = summaries(1200)[DOC_SUMMARY].slice()
    for (let i = 28; i < dictionary.length - 4; i += 4) if (new DataView(dictionary.buffer).getUint32(i, true) === 4) new DataView(dictionary.buffer).setUint32(i, 0x7fffffff, true)
    const damaged: Record<string, Uint8Array>[] = [{ [SUMMARY]: huge }, { [SUMMARY]: far }, { [SUMMARY]: whole.slice(0, 60) }, { [SUMMARY]: new Uint8Array(0) }, { [DOC_SUMMARY]: dictionary }]
    for (const streams of damaged) {
      const out = await convertCfb(await fixture('sample.doc', streams))
      expect((await parts(out.file)).types).toContain('word/document.xml')
    }
  })

  test('RTF: \\info and \\userprops', async () => {
    const p = await parts(
      (
        await convertRtf(
          rtf(
            "{\\info{\\title Alpha \\{1\\} <&> caf\\'e9}{\\author Beta}{\\subject {\\upr{?}{\\*\\ud{\\u1054?\\u1082?}}}}{\\keywords k1}{\\doccomm Two\\line lines}{\\operator Bea}" +
              '{\\category Reports}{\\company Example Ltd}{\\manager Max}{\\creatim\\yr2026\\mo1\\dy15\\hr10\\min30}{\\revtim\\yr2026\\mo2\\dy1\\hr8}}' +
              '{\\*\\userprops{\\propname Colour}\\proptype30{\\staticval blue}{\\propname Count}\\proptype3{\\staticval 7}{\\propname Done}\\proptype11{\\staticval 1}}',
          ),
        )
      ).file,
    )
    expect(tag(p.core, 'dc:title')).toBe('Alpha {1} &lt;&amp;&gt; café')
    expect(tag(p.core, 'dc:subject')).toBe('Ок')
    expect(tag(p.core, 'dc:creator')).toBe('Beta')
    expect(tag(p.core, 'cp:keywords')).toBe('k1')
    expect(tag(p.core, 'dc:description')).toBe('Two\nlines')
    expect(tag(p.core, 'cp:lastModifiedBy')).toBe('Bea')
    expect(tag(p.core, 'cp:category')).toBe('Reports')
    expect(tag(p.core, 'dcterms:created')).toBe('2026-01-15T10:30:00Z')
    expect(tag(p.core, 'dcterms:modified')).toBe('2026-02-01T08:00:00Z')
    expect(tag(p.app, 'Company')).toBe('Example Ltd')
    expect(custom(p.custom)).toEqual({ Colour: 'lpwstr:blue', Count: 'i4:7', Done: 'bool:true' })
  })

  test('RTF: \\upr around a property or its name, at any depth', async () => {
    const both = (ansi: string, unicode: string) => `{\\upr{${ansi}}{\\*\\ud{${unicode}}}}`
    const p = await parts(
      (
        await convertRtf(
          rtf(
            `{\\info${both('\\title ???', '\\title \\u26085?\\u26412?')}${both('\\author ?', '\\author \\u26085?')}{\\subject ${both('?', '\\u1054?')}!}}` +
              `{\\*\\userprops${both('\\propname ?', '\\propname \\u1055?')}\\proptype30{\\staticval v}}`,
          ),
        )
      ).file,
    )
    expect([tag(p.core, 'dc:title'), tag(p.core, 'dc:creator'), tag(p.core, 'dc:subject')]).toEqual(['日本', '日', 'О!'])
    expect(custom(p.custom)).toEqual({ П: 'lpwstr:v' })
  })

  test('a date that is none is left out', async () => {
    const p = await parts((await convertRtf(rtf('{\\info{\\title T}{\\creatim\\yr2026\\mo2\\dy31}{\\revtim\\yr2024\\mo2\\dy29}}'))).file)
    expect([tag(p.core, 'dcterms:created'), tag(p.core, 'dcterms:modified')]).toEqual([undefined, '2024-02-29T00:00:00Z'])
    const meta =
      '<office:meta><dc:title>T</dc:title><meta:creation-date>2026-99-99T10:00:00</meta:creation-date><dc:date>2026-01-01T25:00:00</dc:date></office:meta>'
    const odf = `<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" office:mimetype="application/vnd.oasis.opendocument.text">${meta}<office:body><office:text/></office:body></office:document>`
    const q = await parts((await convertFlatOdf(new TextEncoder().encode(odf))).file)
    expect(q.core).toContain('<dc:title>T</dc:title>')
    expect(q.core).not.toContain('dcterms:')
  })

  test('a file that says nothing gets no property parts', async () => {
    const p = await parts((await convertRtf(rtf('{\\info{\\title }{\\author \\tab }}'))).file)
    expect([p.core, p.app, p.custom]).toEqual(['', '', ''])
  })

  const META =
    '<office:meta><dc:title>Alpha</dc:title><dc:subject>Gamma</dc:subject><dc:description>A note</dc:description><meta:keyword>k1</meta:keyword><meta:keyword>k2</meta:keyword>' +
    '<meta:initial-creator>Ann</meta:initial-creator><dc:creator>Bea</dc:creator><meta:creation-date>2026-01-15T10:30:00.5</meta:creation-date><dc:date>2026-02-01T08:00:00</dc:date>' +
    '<meta:user-defined meta:name="Colour">blue</meta:user-defined><meta:user-defined meta:name="Count" meta:value-type="float">2.5</meta:user-defined>' +
    '<meta:user-defined meta:name="Due" meta:value-type="date">2026-03-01</meta:user-defined></office:meta>'
  const flat = (kind: string, body: string) =>
    new TextEncoder().encode(
      '<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" ' +
        `office:mimetype="application/vnd.oasis.opendocument.${kind}">${META}<office:body><office:${kind}>${body}</office:${kind}></office:body></office:document>`,
    )

  for (const [kind, format] of [['text', 'odt'], ['spreadsheet', 'ods'], ['presentation', 'odp']] as const)
    test(`${format}: meta.xml, kept by the file that saving writes`, async () => {
      const { file } = await convertFlatOdf(flat(kind, ''))
      const engine = new Engine(() => {})
      await engine.open(file, { name: `a.${{ odt: 'docx', ods: 'xlsx', odp: 'pptx' }[format]}` })
      if (format === 'odt') await engine.call('docx.start', [])
      for (const p of [await parts(file), await parts((await engine.call('save', [])) as Blob)]) {
        expect(tag(p.core, 'dc:title')).toBe('Alpha')
        expect(tag(p.core, 'dc:creator')).toBe('Ann')
        expect(tag(p.core, 'cp:lastModifiedBy')).toBe('Bea')
        expect(tag(p.core, 'cp:keywords')).toBe('k1, k2')
        expect(tag(p.core, 'dcterms:created')).toBe('2026-01-15T10:30:00Z')
        expect(custom(p.custom)).toEqual({ Colour: 'lpwstr:blue', Count: 'r8:2.5', Due: 'filetime:2026-03-01T00:00:00Z' })
        expect(p.rels).toContain('Target="docProps/core.xml"')
      }
    })
})
