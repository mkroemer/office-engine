import { afterEach, describe, expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { docxHost, docxWritten } from '../src/collab/docx-host'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, wordPart, type DocxParts } from './docx-builder'
import { OpcPackage } from '../src/core/opc'

const clients: DocumentClient[] = []
const collabs: Collab[] = []
afterEach(() => {
  for (const c of collabs.splice(0)) c.close()
  for (const client of clients.splice(0)) client.destroy()
})

async function client(src: Blob) {
  const c = await DocumentClient.open(src, { worker: false })
  clients.push(c)
  return c
}
async function open(src: Blob) {
  const c = await client(src)
  const { editor: ed, st } = await docxHost(c)
  return { client: c, ed, st }
}
type Doc = Awaited<ReturnType<typeof open>>
const settle = (d: Doc) => docxWritten({ editor: d.ed, st: d.st })
/** until every copy has all the others sent */
async function all(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    await Bun.sleep(5)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const PNG2 = new Uint8Array([...PNG, 2])
const SVG = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100"><rect width="200" height="100" fill="#c00"/></svg>')
const rel = (id: string, type: string, target: string, mode = '') => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"${mode}/>`
const SVG_EXT = (rid: string) => `<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="${rid}"/></a:ext></a:extLst>`
const picture = (rid: string, inside = '') =>
  `<w:r><w:drawing><wp:inline><wp:extent cx="127000" cy="127000"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="${rid}">${inside}</a:blip></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="127000" cy="127000"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
const noteRef = (kind: string, id: number) => `<w:r><w:${kind}Reference w:id="${id}"/></w:r>`
const notes = (kind: string, ...texts: [number, string, string?][]) =>
  wordPart(`${kind}s`, `<w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>` + texts.map(([id, t, more]) => `<w:${kind} w:id="${id}"><w:p><w:r><w:t>${t}</w:t></w:r>${more ?? ''}</w:p></w:${kind}>`).join(''))
const override = (part: string, type: string) => `<Override PartName="/${part}" ContentType="${WML}.${type}+xml"/>`

/**
 * The issue's document: a footnote (with a link of its own) and an endnote, a picture, a picture with an SVG, a link.
 * The file also has a footnote, a picture and a link that nothing uses.
 */
function secret(more: DocxParts = {}, body = '') {
  return bareDocx(
    `<w:p><w:r><w:t>Salary</w:t></w:r>${noteRef('footnote', 1)}${noteRef('endnote', 1)}</w:p>` +
      `<w:p>${picture('rIdPic')}</w:p><w:p>${picture('rIdFall', SVG_EXT('rIdSvg'))}</w:p>` +
      `<w:p><w:hyperlink r:id="rIdLink"><w:r><w:t>files</w:t></w:r></w:hyperlink></w:p>` +
      para('End') + body,
    {
      ...more,
      files: {
        'word/footnotes.xml': notes('footnote', [1, 'SECRET NOTE', `<w:hyperlink r:id="rIdN"><w:r><w:t>in note</w:t></w:r></w:hyperlink>`], [2, 'left over']),
        'word/_rels/footnotes.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rIdN', 'hyperlink', 'https://note.example/private', ' TargetMode="External"')}</Relationships>`,
        'word/endnotes.xml': notes('endnote', [1, 'SECRET END']),
        'word/media/image1.png': PNG,
        'word/media/image2.png': PNG2,
        'word/media/image3.svg': SVG,
        'word/media/unused.png': new Uint8Array([...PNG, 9]),
        ...more.files,
      },
      rels:
        rel('rIdFn', 'footnotes', 'footnotes.xml') +
        rel('rIdEn', 'endnotes', 'endnotes.xml') +
        rel('rIdPic', 'image', 'media/image1.png') +
        rel('rIdFall', 'image', 'media/image2.png') +
        rel('rIdSvg', 'image', 'media/image3.svg') +
        rel('rIdLink', 'hyperlink', 'https://files.example/private', ' TargetMode="External"') +
        rel('rIdOld', 'image', 'media/unused.png') +
        rel('rIdOldLink', 'hyperlink', 'https://old.example/', ' TargetMode="External"') +
        (more.rels ?? ''),
      types: override('word/footnotes.xml', 'footnotes') + override('word/endnotes.xml', 'endnotes') + '<Default Extension="png" ContentType="image/png"/><Default Extension="svg" ContentType="image/svg+xml"/>' + (more.types ?? ''),
    },
  )
}

/** every part of a package and, of those in `word`, their text */
async function unzip(saved: Blob) {
  const zip = await ZipArchive.open(new BlobSource(saved))
  const names = zip.list().map((e) => e.name).sort()
  const text = (await Promise.all(names.filter((n) => /\.(xml|rels)$/.test(n)).map((n) => zip.text(n)))).join('\n')
  return { zip, names, text, media: names.filter((n) => n.includes('/media/')) }
}
const saved = async (d: { client: DocumentClient }) => unzip(await d.client.call('save'))
const ALL_MEDIA = ['word/media/image1.png', 'word/media/image2.png', 'word/media/image3.svg', 'word/media/unused.png']
const SECRETS = ['SECRET NOTE', 'SECRET END', 'files.example', 'note.example']

/** selects from the start of body block `a` to the end of block `b` and types `text` over it */
function type(d: Doc, a: number, b: number, text: string, from = 0, to = Infinity) {
  const len = (i: number) => {
    const p = d.st.blocks[i]
    return p.t === 'p' ? p.runs.reduce((n, r) => n + (r.t === 'text' ? r.text.length : 1), 0) : 0
  }
  const sel: Sel = { a: { pa: String(a), o: from }, f: { pa: String(b), o: Math.min(to, len(b)) } }
  d.ed.input.lastSel = sel
  opInsert(d.ed, sel, text)
}

/** what was deleted is gone, what the file had unused before stays */
function expectCleared(f: Awaited<ReturnType<typeof unzip>>) {
  expect(f.media).toEqual(['word/media/unused.png'])
  for (const s of SECRETS) expect(f.text).not.toContain(s)
  expect(f.text).toContain('left over')
  expect(f.text).toContain('https://old.example/')
  // the separators stay, and the parts
  expect(f.text).toContain('continuationSeparator')
  expect(f.names).toContain('word/endnotes.xml')
}
function expectKept(f: Awaited<ReturnType<typeof unzip>>) {
  expect(f.media).toEqual(ALL_MEDIA)
  for (const s of SECRETS) expect(f.text).toContain(s)
}

describe('a save drops what was deleted (#749)', () => {
  test('all selected and typed over: notes, pictures and links are not in the file; undo and redo', async () => {
    const d = await open(await secret())
    expectKept(await saved(d))
    type(d, 0, 4, 'Public text')
    await settle(d)
    const f = await saved(d)
    expectCleared(f)
    // the same once more: a save changes nothing of the document
    expect((await saved(d)).text).toBe(f.text)
    // what is written opens
    const again = await open(await d.client.call('save'))
    expect(again.st.blocks.length).toBe(1)
    d.ed.undo()
    await settle(d)
    expectKept(await saved(d))
    d.ed.redo()
    await settle(d)
    expectCleared(await saved(d))
  })

  test('only the footnote deleted', async () => {
    const d = await open(await secret())
    type(d, 0, 0, '', 6, 7)
    await settle(d)
    const f = await saved(d)
    expect(f.text).not.toContain('SECRET NOTE')
    expect(f.text).not.toContain('note.example')
    expect(f.text).toContain('SECRET END')
    expect(f.media).toEqual(ALL_MEDIA)
  })

  test('only a picture deleted', async () => {
    const d = await open(await secret())
    type(d, 1, 1, '')
    await settle(d)
    const f = await saved(d)
    expect(f.media).toEqual(ALL_MEDIA.slice(1))
    expect(f.text).not.toContain('rIdPic')
    expect(f.text).toContain('SECRET NOTE')
  })

  test('a picture a header shows too stays', async () => {
    const header = { 'word/header1.xml': wordPart('hdr', `<w:p>${picture('rId1')}</w:p>`), 'word/_rels/header1.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId1', 'image', 'media/image1.png')}</Relationships>` }
    const d = await open(await secret({ files: header, rels: rel('rIdH', 'header', 'header1.xml'), types: override('word/header1.xml', 'header'), sectPr: `<w:headerReference w:type="default" r:id="rIdH"/>` }))
    type(d, 0, 4, 'x')
    await settle(d)
    expect((await saved(d)).media).toEqual(['word/media/image1.png', 'word/media/unused.png'])
  })

  test('a picture put in and taken out again leaves nothing', async () => {
    const d = await open(await bareDocx(para('text')))
    const before = await saved(d)
    const { rid, path } = await d.client.call('docx.image', PNG.slice().buffer, 'png')
    d.ed.input.lastSel = { a: { pa: '0', o: 4 }, f: { pa: '0', o: 4 } }
    const p = d.st.blocks[0]
    if (p.t !== 'p') throw new Error('no paragraph')
    d.ed.replace(['0'], [{ ...p, runs: [...p.runs, { t: 'img', target: path, rid, w: 10, h: 10 }], edited: true }], d.ed.input.lastSel, { label: 'image' })
    await settle(d)
    expect((await saved(d)).media).toEqual([path])
    d.ed.undo()
    await settle(d)
    const after = await saved(d)
    expect(after.names).toEqual(before.names)
    expect(after.text).not.toContain(path.slice(5))
  })

  test('a chart deleted goes with its workbook; macros and styles stay', async () => {
    const chart = `<w:r><w:drawing><wp:inline><wp:extent cx="127000" cy="127000"/><wp:docPr id="2" name="C"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdC"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    const d = await open(
      await bareDocx(para('text') + `<w:p>${chart}</w:p>`, {
        files: {
          'word/charts/chart1.xml': '<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>',
          'word/charts/_rels/chart1.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId1', 'package', '../embeddings/data.xlsx')}</Relationships>`,
          'word/embeddings/data.xlsx': new Uint8Array([1, 2, 3]),
          'word/vbaProject.bin': new Uint8Array([4, 5]),
        },
        rels: rel('rIdC', 'chart', 'charts/chart1.xml') + '<Relationship Id="rIdV" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>',
        types: '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>',
      }),
    )
    type(d, 1, 1, '')
    await settle(d)
    const f = await saved(d)
    expect(f.names.filter((n) => /chart|embeddings/.test(n))).toEqual([])
    expect(f.names).toContain('word/vbaProject.bin')
    expect(f.names).toContain('word/styles.xml')
  })

  test('in a room: both copies save without it, and have it again after undo', async () => {
    const hub = new CollabHub()
    const file = await secret()
    const join = async (name: string) => {
      const d = await open(file)
      const collab = startCollab(d.client, { transport: new MemoryTransport(hub), room: 'r', user: { name } })
      collabs.push(collab)
      return { ...d, collab }
    }
    const a = await join('A')
    const b = await join('B')
    const sync = async () => {
      await settle(a)
      await all([a.collab, b.collab])
      await settle(b)
      await settle(a)
    }
    await sync()
    type(a, 0, 4, 'Public')
    await sync()
    for (const d of [a, b]) expectCleared(await saved(d))
    expect(await b.client.call('collab.digest')).toBe(await a.client.call('collab.digest'))
    a.ed.undo()
    await sync()
    for (const d of [a, b]) expectKept(await saved(d))
  })
})

describe('an SVG is written beside its raster (#757, #634)', () => {
  const blips = (xml: string) => [...xml.matchAll(/<a:blip r:embed="([^"]+)"\s*(?:\/>|>(.*?)<\/a:blip>)/g)].map((m) => [m[1], /svgBlip[^>]*r:embed="([^"]+)"/.exec(m[2] ?? '')?.[1]])
  const targets = async (f: Awaited<ReturnType<typeof unzip>>, rels: string) => new Map([...(await f.zip.text(rels)).matchAll(/Id="([^"]+)"[^>]*Target="([^"]+)"/g)].map((m) => [m[1], m[2]]))
  const bytes = (): [ArrayBuffer, string, ArrayBuffer] => [PNG2.slice().buffer, 'png', SVG.slice().buffer]

  async function withImage(d: Doc, args: readonly [ArrayBuffer, string, ArrayBuffer?]) {
    const { rid, path } = await d.client.call('docx.image', ...args)
    const sel: Sel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
    d.ed.input.lastSel = sel
    const p = d.st.blocks[0]
    if (p.t !== 'p') throw new Error('no paragraph')
    d.ed.replace(['0'], [{ ...p, runs: [{ t: 'img', target: path, rid, w: 10, h: 10 }, ...p.runs], edited: true }], sel, { label: 'image' })
    await settle(d)
    return { rid, path }
  }

  test('inserted: the raster in a:blip, the SVG in asvg:svgBlip; deleted: both gone', async () => {
    const d = await open(await bareDocx(para('text')))
    const { path } = await withImage(d, bytes())
    expect(path).toEndWith('.png')
    const f = await saved(d)
    const to = await targets(f, 'word/_rels/document.xml.rels')
    const [[raster, svg]] = blips(await f.zip.text('word/document.xml'))
    expect('word/' + to.get(raster!)).toBe(path)
    expect(to.get(svg!)).toEndWith('.svg')
    expect(await f.zip.text('[Content_Types].xml')).toContain('image/svg+xml')
    expect((await open(await d.client.call('save'))).st.blocks[0]).toMatchObject({ runs: [{ t: 'img', target: path }, { t: 'text' }] })
    type(d, 0, 0, '', 0, 1)
    await settle(d)
    expect((await saved(d)).media).toEqual([])
  })

  for (const [name, args, svgs] of [
    ['a PNG', (): [ArrayBuffer, string, ArrayBuffer?] => [new Uint8Array([...PNG, 5]).buffer, 'png'], 0],
    ['an SVG', bytes, 1],
  ] as const) {
    test(`a picture with an SVG replaced by ${name}: the old SVG is gone`, async () => {
      const d = await open(await secret())
      const { rid, path } = await d.client.call('docx.image', ...args())
      const p = d.st.blocks[2]
      if (p.t !== 'p') throw new Error('no paragraph')
      const sel: Sel = { a: { pa: '2', o: 0 }, f: { pa: '2', o: 1 } }
      d.ed.replace(['2'], [{ ...p, runs: p.runs.map((r) => (r.t === 'img' ? { ...r, target: path, rid, repl: true, resized: true } : r)), edited: true }], sel, { label: 'image' })
      await settle(d)
      const f = await saved(d)
      const xml = await f.zip.text('word/document.xml')
      const of = blips(xml).find(([r]) => r === rid)!
      expect(of).toBeDefined()
      expect(!!of[1]).toBe(svgs === 1)
      expect(xml).not.toContain('rIdSvg')
      expect(f.media).not.toContain('word/media/image3.svg')
      expect(f.media).not.toContain('word/media/image2.png')
      d.ed.undo()
      await settle(d)
      expectKept(await saved(d))
    })
  }

  test('in a room both copies write the two', async () => {
    const hub = new CollabHub()
    const file = await bareDocx(para('text'))
    const join = async (name: string) => {
      const d = await open(file)
      const collab = startCollab(d.client, { transport: new MemoryTransport(hub), room: 'r', user: { name } })
      collabs.push(collab)
      return { ...d, collab }
    }
    const a = await join('A')
    const b = await join('B')
    await all([a.collab, b.collab])
    await withImage(a, bytes())
    await all([a.collab, b.collab])
    await settle(b)
    const [fa, fb] = [await saved(a), await saved(b)]
    expect(fb.media.length).toBe(2)
    expect(fb.media).toEqual(fa.media)
    expect(blips(await fb.zip.text('word/document.xml'))[0][1]).toBeDefined()
    expect(await b.client.call('collab.digest')).toBe(await a.client.call('collab.digest'))
  })

  test('on a slide: inserted with both, deleted with neither; in a room too', async () => {
    const hub = new CollabHub()
    const file = Bun.file(`${import.meta.dir}/../playground/public/samples/sample.pptx`) as unknown as Blob
    const at = 'ppt/slides/slide1.xml'
    const join = async (name: string) => {
      const c = await client(file)
      const collab = startCollab(c, { transport: new MemoryTransport(hub), room: 'p', user: { name } })
      collabs.push(collab)
      return { client: c, collab }
    }
    const a = await join('A')
    const b = await join('B')
    const sync = () => all([a.collab, b.collab])
    await sync()
    const had = (await saved(a)).media
    const rid = await a.client.call('pptx.image', 0, ...bytes())
    const model = await a.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'image', rid, box: { x: 0, y: 0, w: 10, h: 10 } }])
    await sync()
    for (const d of [a, b]) {
      const f = await saved(d)
      expect(f.media.length).toBe(had.length + 2)
      const to = await targets(f, 'ppt/slides/_rels/slide1.xml.rels')
      const [raster, svg] = blips(await f.zip.text(at)).find((b) => b[1])!
      expect(to.get(raster!)).toEndWith('.png')
      expect(to.get(svg!)).toEndWith('.svg')
    }
    await a.client.call('pptx.shapes', 0, [{ op: 'delete', top: model.els.at(-1)!.top! }])
    await sync()
    for (const d of [a, b]) expect((await saved(d)).media).toEqual(had)
  })
})

describe('the thumbnail, and what counts as naming a part', () => {
  const thumbed = async (body: string, more: DocxParts = {}) => {
    const file = await bareDocx(body, { ...more, files: { 'docProps/thumbnail.png': PNG, ...more.files }, types: '<Default Extension="png" ContentType="image/png"/>' })
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(file)))
    await pkg.addRel('', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail', 'docProps/thumbnail.png')
    return pkg.save(file.type)
  }

  test('dropped once the pages changed, kept by a save without a change and after undo', async () => {
    const d = await open(await thumbed(para('SECRET') + para('End')))
    expect((await saved(d)).names).toContain('docProps/thumbnail.png')
    type(d, 0, 0, '')
    await settle(d)
    const f = await saved(d)
    expect(f.names).not.toContain('docProps/thumbnail.png')
    expect(f.text).not.toContain('thumbnail')
    d.ed.undo()
    await settle(d)
    expect((await saved(d)).names).toContain('docProps/thumbnail.png')
  })

  for (const [name, attr, kept] of [
    ['an attribute of another namespace with the id as its value does not keep a picture', 'w:val="rIdPic"', false],
    ['VML’s o:relid does', 'o:relid="rIdPic"', true],
  ] as const) {
    test(name, async () => {
      const d = await open(
        await bareDocx(`<w:p>${picture('rIdPic')}</w:p><w:p><w:r><w:pict><v:shape id="s"><v:textdata xmlns:o="urn:schemas-microsoft-com:office:office" ${attr}/></v:shape></w:pict></w:r></w:p>`, {
          files: { 'word/media/image1.png': PNG },
          rels: rel('rIdPic', 'image', 'media/image1.png'),
          types: '<Default Extension="png" ContentType="image/png"/>',
        }),
      )
      type(d, 0, 0, '')
      await settle(d)
      expect((await saved(d)).media.length).toBe(kept ? 1 : 0)
    })
  }
})

describe('an SVG’s raster is its own', () => {
  test('two SVGs that draw the same pixels keep each their own, and the PNG put in by itself gets none', async () => {
    const d = await open(await bareDocx(para('text')))
    const other = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100"><!-- another --></svg>')
    const a = await d.client.call('docx.image', PNG.slice().buffer, 'png', SVG.slice().buffer)
    const b = await d.client.call('docx.image', PNG.slice().buffer, 'png', other.slice().buffer)
    const c = await d.client.call('docx.image', PNG.slice().buffer, 'png')
    expect(new Set([a.rid, b.rid, c.rid]).size).toBe(3)
    const p = d.st.blocks[0]
    if (p.t !== 'p') throw new Error('no paragraph')
    const at: Sel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
    d.ed.replace(['0'], [{ ...p, runs: [a, b, c].map(({ rid, path }) => ({ t: 'img' as const, target: path, rid, w: 10, h: 10 })), edited: true }], at, { label: 'image' })
    await settle(d)
    const f = await saved(d)
    const rels = await f.zip.text('word/_rels/document.xml.rels')
    const to = new Map([...rels.matchAll(/Id="([^"]+)"[^>]*Target="([^"]+)"/g)].map((m) => [m[1], m[2]]))
    const xml = await f.zip.text('word/document.xml')
    const svgs = [...xml.matchAll(/<a:blip r:embed="[^"]+"\s*(?:\/>|>(.*?)<\/a:blip>)/g)].map((m) => /r:embed="([^"]+)"/.exec(m[1] ?? '')?.[1])
    expect(svgs.length).toBe(3)
    expect(svgs[2]).toBeUndefined()
    const text = async (rid: string) => f.zip.text(`word/${to.get(rid)}`)
    expect(await text(svgs[0]!)).not.toContain('another')
    expect(await text(svgs[1]!)).toContain('another')
  })
})

describe('a picture put on a slide and undone is not in the file (#749)', () => {
  test('alone and in a room, and back with redo', async () => {
    const file = Bun.file(`${import.meta.dir}/../playground/public/samples/sample.pptx`) as unknown as Blob
    const c = await client(file)
    const had = (await saved({ client: c })).media
    const rid = await c.call('pptx.image', 0, PNG2.slice().buffer, 'png', SVG.slice().buffer)
    await c.call('pptx.shapes', 0, [{ op: 'insert', kind: 'image', rid, box: { x: 0, y: 0, w: 10, h: 10 } }])
    expect((await saved({ client: c })).media.length).toBe(had.length + 2)
    await c.call('pptx.undo')
    expect((await saved({ client: c })).media).toEqual(had)
    await c.call('pptx.undo', true)
    expect((await saved({ client: c })).media.length).toBe(had.length + 2)

    const hub = new CollabHub()
    const join = async (name: string) => {
      const d = await client(file)
      const collab = startCollab(d, { transport: new MemoryTransport(hub), room: 'u', user: { name } })
      collabs.push(collab)
      return { client: d, collab }
    }
    const a = await join('A')
    const b = await join('B')
    await all([a.collab, b.collab])
    const shared = await a.client.call('pptx.image', 0, PNG2.slice().buffer, 'png')
    await a.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'image', rid: shared, box: { x: 0, y: 0, w: 10, h: 10 } }])
    await all([a.collab, b.collab])
    await a.client.call('pptx.undo')
    await all([a.collab, b.collab])
    for (const d of [a, b]) expect((await saved(d)).media).toEqual(had)
    expect(await b.client.call('collab.digest')).toBe(await a.client.call('collab.digest'))
  })
})

describe('a slide that does not declare the relationships’ namespace itself', () => {
  test('keeps the picture just put on it, and loses it with the insert undone', async () => {
    const sample = Bun.file(`${import.meta.dir}/../playground/public/samples/sample.pptx`) as unknown as Blob
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(sample)))
    const slide = 'ppt/slides/slide1.xml'
    const xml = (await pkg.text(slide)).replace(/\sxmlns:r="[^"]*"/, '')
    expect(xml).not.toMatch(/\sr:\w+=|xmlns:r=/)
    pkg.setPart(slide, xml)
    const c = await client(await pkg.save(sample.type))
    const had = (await saved({ client: c })).media
    const rid = await c.call('pptx.image', 0, PNG2.slice().buffer, 'png')
    await c.call('pptx.shapes', 0, [{ op: 'insert', kind: 'image', rid, box: { x: 0, y: 0, w: 10, h: 10 } }])
    const whole = async () => {
      const f = await saved({ client: c })
      expect(f.media.length).toBe(had.length + 1)
      expect(await f.zip.text('ppt/slides/_rels/slide1.xml.rels')).toContain(`Id="${rid}"`)
      expect(await f.zip.text(slide)).toContain(`r:embed="${rid}"`)
    }
    await whole()
    await c.call('pptx.undo')
    expect((await saved({ client: c })).media).toEqual(had)
    await c.call('pptx.undo', true)
    await whole()
  })
})

describe('a picture or an embedded object put in twice', () => {
  const OLE = 'application/vnd.openxmlformats-officedocument.oleObject'
  const object =
    `<w:r><w:object><v:shape id="_x0000_i1026" o:spid="_x0000_s1026" style="width:36pt;height:36pt" o:ole=""><v:imagedata r:id="rIdPic" o:title=""/></v:shape>` +
    `<o:OLEObject Type="Embed" ProgID="Excel.Sheet.8" ShapeID="_x0000_i1026" DrawAspect="Content" ObjectID="_7" r:id="rIdOle"/></w:object></w:r>`

  test('each has ids of its own, and the object a part of its own', async () => {
    const ns = 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
    const d = await open(
      await bareDocx(`<w:p ${ns}>${picture('rIdPic').replace('docPr id="1"', 'docPr id="4294967290"')}${object}</w:p>`, {
        files: { 'word/media/image1.png': PNG, 'word/embeddings/oleObject1.bin': new Uint8Array([1, 2, 3]) },
        rels: rel('rIdPic', 'image', 'media/image1.png') + rel('rIdOle', 'oleObject', 'embeddings/oleObject1.bin'),
        types: `<Default Extension="png" ContentType="image/png"/><Default Extension="bin" ContentType="${OLE}"/>`,
      }),
    )
    const p = d.st.blocks[0]
    if (p.t !== 'p') throw new Error('no paragraph')
    const at: Sel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
    d.ed.replace(['0'], [{ ...p, runs: [...p.runs, ...p.runs.map((r) => structuredClone(r))], edited: true }], at, { label: 'paste' })
    await settle(d)
    const f = await saved(d)
    const xml = await f.zip.text('word/document.xml')
    const all = (re: RegExp) => [...xml.matchAll(re)].map((m) => m[1])
    for (const re of [/docPr id="([^"]+)"/g, /<v:shape id="([^"]+)"/g, /o:spid="([^"]+)"/g, /ObjectID="([^"]+)"/g, /<o:OLEObject [^>]*r:id="([^"]+)"/g]) {
      expect(all(re).length).toBe(2)
      expect(new Set(all(re)).size).toBe(2)
    }
    expect(all(/ShapeID="([^"]+)"/g)).toEqual(all(/<v:shape id="([^"]+)"/g))
    expect(all(/docPr id="([^"]+)"/g).every((id) => Number(id) <= 0xffffffff)).toBe(true)
    expect(f.names.filter((n) => n.startsWith('word/embeddings/')).length).toBe(2)
  })
})
