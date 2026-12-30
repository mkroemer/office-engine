/**
 * #411: a saved file that was edited says when and by whom (`docProps/core.xml`); one that was not keeps its parts.
 * The time and the name are the caller's: without them a save writes neither.
 */
import { describe, expect, setSystemTime, test } from 'bun:test'
import { newFile } from '../src/core/blank'
import type { SaveMark } from '../src/core/coreprops'
import { docxDigest } from '../src/core/docx/writer'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { givenName, unnamedUser } from '../src/react/unnamed'

type Kind = 'docx' | 'xlsx' | 'pptx'
const KINDS: Kind[] = ['docx', 'xlsx', 'pptx']
const MADE = new Date('2026-01-02T03:04:05Z')
const AT = new Date('2026-12-29T10:11:12.789Z')
const SAID = '2026-12-29T10:11:12Z'
const MARK = { time: AT, by: 'Ben' }

const zipOf = (b: Blob) => ZipArchive.open(new BlobSource(b))
const part = async (b: Blob, p: string) => {
  const zip = await zipOf(b)
  return zip.has(p) ? zip.text(p) : ''
}
const bytes = async (b: Blob) => Buffer.from(await b.arrayBuffer())
const tag = (xml: string, name: string) => new RegExp(`<${name}(?: [^>]*)?>([^<]*)</${name}>`).exec(xml)?.[1]

const OLD_CORE =
  '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
  '<dc:title>Plan</dc:title><dc:creator>Ann</dc:creator><cp:lastModifiedBy>Ann</cp:lastModifiedBy><cp:revision>7</cp:revision>' +
  '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:modified></cp:coreProperties>'
const APP =
  '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Writer</Application><Pages>3</Pages><Words>40</Words><Characters>200</Characters>' +
  '<CharactersWithSpaces>240</CharactersWithSpaces><Lines>9</Lines><Paragraphs>5</Paragraphs><Slides>1</Slides><Notes>0</Notes><HiddenSlides>0</HiddenSlides><Company>Example</Company></Properties>'

/** a blank file of `kind` with the given core and app properties (null: without the part and its relationship) */
async function file(kind: Kind, core: string | null = OLD_CORE, app: string | null = APP): Promise<Blob> {
  const made = await newFile(kind, { author: 'Ann' }, [], MADE)
  const pkg = new OpcPackage(await zipOf(made))
  const set = async (path: string, xml: string | null, rel: string, type: string) => {
    if (xml === null) {
      pkg.setPart(path, null)
      await pkg.removeRelsTo('', path)
      await pkg.setContentType(path, null)
    } else {
      pkg.setPart(path, xml)
      await pkg.addRel('', rel, path)
      await pkg.setContentType(path, type)
    }
  }
  await set('docProps/core.xml', core, 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'application/vnd.openxmlformats-package.core-properties+xml')
  await set('docProps/app.xml', app, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties', 'application/vnd.openxmlformats-officedocument.extended-properties+xml')
  return pkg.save(made.type)
}

async function open(src: Blob, name: string): Promise<Engine> {
  const engine = new Engine(() => {})
  const info = (await engine.call('open', [src, { name }])) as { kind: Kind }
  if (info.kind === 'docx') await engine.call('docx.start', [])
  return engine
}
const save = (e: Engine, mark?: SaveMark) => e.call('save', [undefined, mark]) as Promise<Blob>
const comment = (e: Engine, kind: Kind, id = '{11111111-2222-3333-4444-555555555555}') =>
  e.call('comments.set', [
    id,
    { id, author: { name: 'Ben' }, time: '2026-12-29T09:00:00Z', text: 'Look here', ...(kind === 'xlsx' ? { at: { sheet: 'Sheet1', r: 0, c: 0 } } : kind === 'pptx' ? { at: { slide: 'ppt/slides/slide1.xml', x: 0, y: 0 } } : {}) },
  ])
/** an edit of the content itself */
async function edit(e: Engine, kind: Kind) {
  if (kind === 'xlsx') {
    await e.call('xlsx.load', [0])
    await e.call('xlsx.set', [0, [{ r: 1, c: 1, input: '42' }]])
  } else await comment(e, kind)
}

describe('#411 a save that changes a file says so', () => {
  for (const kind of KINDS) {
    test(`${kind}: modified, lastModifiedBy, revision, and no stale counts`, async () => {
      const e = await open(await file(kind), `a.${kind}`)
      await edit(e, kind)
      const out = await save(e, MARK)
      const core = await part(out, 'docProps/core.xml')
      expect(tag(core, 'dcterms:modified')).toBe(SAID)
      expect(tag(core, 'cp:lastModifiedBy')).toBe('Ben')
      expect(tag(core, 'cp:revision')).toBe('8')
      expect([tag(core, 'dc:title'), tag(core, 'dc:creator'), tag(core, 'dcterms:created')]).toEqual(['Plan', 'Ann', '2026-01-02T03:04:05Z'])
      expect(await part(out, 'docProps/app.xml')).toMatch(/<Properties [^>]*><Application>Writer<\/Application><Company>Example<\/Company><\/Properties>/)
      // (read back)
      const again = await open(out, `b.${kind}`)
      expect(((await again.call('props', [])) as { author?: string }).author).toBe('Ann')
      // (saved again: one opening is one revision, and the same mark gives the same file)
      expect(await bytes(await save(e, MARK))).toEqual(await bytes(out))
      // (the entries of what the save wrote are dated with the mark, not with the clock)
      const zip = await zipOf(out)
      const d = new Date(AT)
      for (const p of ['docProps/core.xml', 'docProps/app.xml']) expect(zip.get(p)!.date).toBe(((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate())
    })

    test(`${kind}: a save without a change writes no date; of a file the library wrote, the same bytes`, async () => {
      const src = await file(kind)
      const e = await open(src, `a.${kind}`)
      const plain = await bytes(await save(e))
      expect(await bytes(await save(e, MARK))).toEqual(plain)
      expect(plain).toEqual(await bytes(src))
    })

    test(`${kind}: without a mark no date and no name is written`, async () => {
      const e = await open(await file(kind), `a.${kind}`)
      await edit(e, kind)
      const out = await save(e)
      expect(await part(out, 'docProps/core.xml')).toBe(await part(await file(kind), 'docProps/core.xml'))
      expect(await part(out, 'docProps/app.xml')).toContain('<Slides>1</Slides>')
    })

    test(`${kind}: with no name the old one is taken away, the author stays`, async () => {
      const e = await open(await file(kind), `a.${kind}`)
      await edit(e, kind)
      const core = await part(await save(e, { time: AT }), 'docProps/core.xml')
      expect([tag(core, 'dcterms:modified'), tag(core, 'cp:revision'), tag(core, 'dc:creator')]).toEqual([SAID, '8', 'Ann'])
      expect(core).not.toContain('lastModifiedBy')
    })

    test(`${kind}: a file without core.xml gets one`, async () => {
      const e = await open(await file(kind, null, null), `a.${kind}`)
      await edit(e, kind)
      const out = await save(e, { time: AT, by: 'Ben <& Co>' })
      const core = await part(out, 'docProps/core.xml')
      expect(tag(core, 'dcterms:modified')).toBe(SAID)
      expect(core).toContain('xsi:type="dcterms:W3CDTF"')
      expect(tag(core, 'cp:lastModifiedBy')).toBe('Ben &lt;&amp; Co&gt;')
      expect(core).not.toContain('created')
      expect(core).not.toContain('revision')
      expect(await part(out, '_rels/.rels')).toContain('metadata/core-properties" Target="docProps/core.xml"')
      expect(await part(out, '[Content_Types].xml')).toContain('PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"')
      expect(await part(out, 'docProps/app.xml')).toBe('')
      await open(out, `b.${kind}`)
    })
  }

  test('other prefixes, a default namespace and what is missing in core.xml', async () => {
    const core =
      '<coreProperties xmlns="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:t="http://purl.org/dc/terms/"><revision>x</revision><t:modified/></coreProperties>'
    const e = await open(await file('docx', core), 'a.docx')
    await comment(e, 'docx')
    const out = await part(await save(e, MARK), 'docProps/core.xml')
    expect(out).toContain(`<t:modified>${SAID}</t:modified>`)
    expect(out).toContain('<cp:lastModifiedBy xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties">Ben</cp:lastModifiedBy>')
    expect(out).toContain('<revision>x</revision>')
  })

  test('a damaged core.xml stays and the save goes through', async () => {
    const e = await open(await file('docx', 'not xml <'), 'a.docx')
    await comment(e, 'docx')
    expect(await part(await save(e, MARK), 'docProps/core.xml')).toContain('not xml <')
  })

  test('a time that is no date is refused', async () => {
    const e = await open(await file('docx'), 'a.docx')
    await expect(save(e, { time: new Date('x') })).rejects.toThrow('not a date')
  })

  test('an edit that is taken back is no change', async () => {
    const src = await file('pptx')
    const e = await open(src, 'a.pptx')
    await e.call('pptx.slides', [{ op: 'add', after: 0 }])
    expect(tag(await part(await save(e, MARK), 'docProps/core.xml'), 'dcterms:modified')).toBe(SAID)
    await e.call('pptx.undo', [])
    expect(await bytes(await save(e, MARK))).toEqual(await bytes(src))
  })

  // (a writer may write a part again as it was: its entry's date must not come from the clock)
  test('saves of one state with one mark are the same bytes, whenever they are made', async () => {
    try {
      for (const kind of KINDS) {
        setSystemTime(new Date('2026-05-01T00:00:00Z'))
        const src = await file(kind)
        const e = await open(src, `a.${kind}`)
        await edit(e, kind)
        const out = await bytes(await save(e, MARK))
        setSystemTime(new Date('2026-05-02T00:00:10Z'))
        expect(await bytes(await save(e, MARK))).toEqual(out)
      }
      setSystemTime(new Date('2026-05-01T00:00:00Z'))
      const src = await file('pptx')
      const e = await open(src, 'a.pptx')
      await e.call('pptx.slides', [{ op: 'add', after: 0 }])
      await e.call('pptx.undo', [])
      setSystemTime(new Date('2026-05-02T00:00:10Z'))
      expect(await bytes(await save(e, MARK))).toEqual(await bytes(src))
    } finally {
      setSystemTime()
    }
  })

  // (the central directory as another program writes it: other versions, attributes and order of fields)
  test('a save without a change of an archive another tool made has its parts and their dates', async () => {
    for (const kind of KINDS) {
      const src = Buffer.from(await bytes(await file(kind)))
      const end = src.length - 22
      for (let p = src.readUInt32LE(end + 16); p < end; p += 46 + src.readUInt16LE(p + 28) + src.readUInt16LE(p + 30) + src.readUInt16LE(p + 32)) {
        src.writeUInt16LE(0x031e, p + 4)
        src.writeUInt32LE(0o100644 * 0x10000, p + 38)
        const local = src.readUInt32LE(p + 42)
        for (const at of [p + 12, local + 10]) src.writeUInt32LE(0x58210000, at)
      }
      const e = await open(new Blob([src]), `a.${kind}`)
      const out = await save(e, MARK)
      expect(await bytes(out)).not.toEqual(src)
      const listed = async (b: Blob) => Promise.all((await zipOf(b)).list().map(async (x) => [x.name, x.time, x.date, await part(b, x.name)]))
      expect(await listed(out)).toEqual(await listed(new Blob([src])))
    }
  })

  test('a core.xml that nothing relates to gets its relationship and its content type', async () => {
    const pkg = new OpcPackage(await zipOf(await file('docx', null)))
    pkg.setPart('docProps/core.xml', OLD_CORE)
    const e = await open(await pkg.save('application/zip'), 'a.docx')
    await comment(e, 'docx')
    const out = await save(e, MARK)
    expect(await part(out, '_rels/.rels')).toContain('Target="docProps/core.xml"')
    expect(await part(out, '[Content_Types].xml')).toContain('PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"')
  })

  test('a long name is cut at 255, between characters', async () => {
    const e = await open(await file('docx'), 'a.docx')
    await comment(e, 'docx')
    const core = await part(await save(e, { time: AT, by: `${'a'.repeat(254)}\u{1F600}b` }), 'docProps/core.xml')
    expect(tag(core, 'cp:lastModifiedBy')).toBe('a'.repeat(254))
  })

  test('what is built from an edited source is a change, though its parts are those it was opened with', async () => {
    const e = await open(new Blob(['flowchart LR\n  A --> B\n']), 'a.mmd')
    expect(await part(await save(e, MARK), 'docProps/core.xml')).toBe('')
    expect(tag(await part(await save(e, { ...MARK, edited: true }), 'docProps/core.xml'), 'dcterms:modified')).toBe(SAID)
  })

  test('the fingerprint of a room does not see a save', async () => {
    const e = await open(await file('docx'), 'a.docx')
    await comment(e, 'docx')
    const doc = (e as unknown as { docx: Parameters<typeof docxDigest>[0] }).docx
    const before = await docxDigest(doc)
    await save(e, MARK)
    expect(await docxDigest(doc)).toBe(before)
  })

  test('a converted file keeps its date until it is edited', async () => {
    const rtf = new TextEncoder().encode('{\\rtf1\\ansi{\\info{\\author Ann}{\\revtim\\yr2026\\mo1\\dy2\\hr3\\min4}}\\pard Body\\par}')
    const e = await open(new Blob([rtf]), 'a.rtf')
    const was = tag(await part(await save(e), 'docProps/core.xml'), 'dcterms:modified')
    expect(was).toStartWith('2026-01-02')
    expect(tag(await part(await save(e, MARK), 'docProps/core.xml'), 'dcterms:modified')).toBe(was)
    await comment(e, 'docx')
    expect(tag(await part(await save(e, MARK), 'docProps/core.xml'), 'dcterms:modified')).toBe(SAID)
  })

  // (not a .csv: its rows are written into the workbook by every save, which is a change of it)
  for (const [name, text] of [['a.md', '# Title\n\nSome **text**.\n'], ['a.txt', 'Text\n']]) {
    test(`an imported ${name.slice(2)} file that was not edited gets no date`, async () => {
      const e = await open(new Blob([text]), name)
      expect(await part(await save(e, MARK), 'docProps/core.xml')).toBe('')
    })
  }

  test('an imported Markdown file that was edited gets one', async () => {
    const e = await open(new Blob(['# Title\n']), 'a.md')
    await comment(e, 'docx')
    expect(tag(await part(await save(e, MARK), 'docProps/core.xml'), 'dcterms:modified')).toBe(SAID)
  })

  test('the user a viewer made up is not a name to write', () => {
    expect(givenName(unnamedUser('Guest'))).toBeUndefined()
    expect(givenName({ name: 'Guest' })).toBe('Guest')
    expect(givenName(undefined)).toBeUndefined()
  })
})
