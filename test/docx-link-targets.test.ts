/** What a link typed in the editor's dialog points to (#407) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { typedHref } from '../src/core/url'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { bareDocx, para } from './docx-builder'
import { odtFile } from './odt-builder'

const clients: DocumentClient[] = []
afterEach(() => {
  for (const client of clients.splice(0)) client.destroy()
})

async function editor(src: Blob, name = 'case.docx') {
  const client = await DocumentClient.open(src, { worker: false, name, nativeOdf: true })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  const link = async (pa: number, url: string, a = 0, f = 4) => {
    await ed.setLink(url, { a: { pa: String(pa), o: a }, f: { pa: String(pa), o: f } })
    for (let i = 0; ed.busy && i < 1000; i++) await Bun.sleep(1)
  }
  const part = async (path: string) => (await ZipArchive.open(new BlobSource(await client.call('save')))).text(path)
  const hrefs = () => st.blocks.map((b) => (b as Paragraph).runs.map((r) => (r.t === 'text' ? r.href : undefined)).find(Boolean))
  return { client, ed, st, link, part, hrefs }
}

describe('typedHref', () => {
  test('a mail address, a host with a port or a path, a file, a place; what has a scheme stays', () => {
    const to: Record<string, string> = {
      'name@example.org': 'mailto:name@example.org',
      ' name@example.org?subject=Hi ': 'mailto:name@example.org?subject=Hi',
      'example.org': 'https://example.org',
      'www.example.org:8080/a': 'https://www.example.org:8080/a',
      'localhost:3000': 'https://localhost:3000',
      '192.168.0.1:8080/x?y#z': 'https://192.168.0.1:8080/x?y#z',
      '[::1]:3000': 'https://[::1]:3000',
      'me@example.org:8080/a': 'https://me@example.org:8080/a',
      'www.example.org/plan.pdf': 'https://www.example.org/plan.pdf',
      'bücher.example/ü': 'https://bücher.example/ü',
      'docs/plan.docx': 'docs/plan.docx',
      'my plan.docx': 'my%20plan.docx',
      'plan.docx#part': 'plan.docx#part',
      '..\\other\\plan.docx': '../other/plan.docx',
      '#top': '#top',
      'tel:+84123': 'tel:+84123',
      'HTTPS://example.org': 'HTTPS://example.org',
      'mailto:a@b.c': 'mailto:a@b.c',
    }
    for (const [typed, href] of Object.entries(to)) expect(typedHref(typed)).toBe(href)
  })

  test('a host in any script: combining marks, the full stops and joiners of its names', () => {
    for (const host of ['www.हिन्दी.com', 'हिन्दी.भारत', 'कंपनी.example.com', 'bu\u0308cher.example/x', 'example\u3002com', 'نامه\u200cای.com', 'l·l.cat']) expect(typedHref(host)).toBe('https://' + host)
    expect(typedHref('ह@हिन्दी.भारत')).toBe('mailto:ह@हिन्दी.भारत')
  })

  test('a file name with the extension of an office file, a text or a picture; those that end web addresses too are one', () => {
    for (const name of ['data.json', 'deck.pptm', 'book.xlsb', 'photo.webp', 'logo@2x.png', 'plan.ott', 'a.b.pdf', 'plan.docx#p']) expect(typedHref(name)).toBe(name)
    for (const name of ['README.md', 'archive.zip', 'example.org#a.pdf', 'example.org/a.pdf', 'example.org?a.pdf']) expect(typedHref(name)).toBe('https://' + name)
    expect(typedHref('me@example.org?subject=a.pdf')).toBe('mailto:me@example.org?subject=a.pdf')
  })

  test('a long text is read once', () => {
    const from = performance.now()
    for (const s of ['a.', 'a-', 'a@', 'a ', 'a\u3002', '\u0308.']) typedHref(s.repeat(100_000) + '!')
    expect(performance.now() - from).toBeLessThan(1000)
  })

  test('a folder whose name ends in a number is no host; four numbers are one', () => {
    for (const name of ['v1.2/plan.docx', 'v1.2', '1.2/plan.docx', 'plan-2.0/a b.pdf', '1.2.3/x', '1.2.3.4.5/x', 'v1.2\\plan.docx']) expect(typedHref(name)).toBe(name.replace('\\', '/').replace(' ', '%20'))
    for (const host of ['1.2.3.4', '10.0.0.1/a', '10.0.0.1:80/a', 'a2.example/x', 'v1.2.example']) expect(typedHref(host)).toBe('https://' + host)
    for (const s of ['1.', '.1', 'a.1', '1']) typedHref(s.repeat(100_000) + '!')
  })

  test('edited from the target of a file it stays in its folder, though that reads as a host', () => {
    expect(typedHref('files.old/report2.xlsx', 'files.old/report.xlsx')).toBe('files.old/report2.xlsx')
    expect(typedHref('files.old/sub/my report.xlsx', 'files.old/report.xlsx')).toBe('files.old/sub/my%20report.xlsx')
    // (another folder, an address that is one, a link that was none of a file: as typed)
    expect(typedHref('site.test/report.xlsx', 'files.old/report.xlsx')).toBe('https://site.test/report.xlsx')
    expect(typedHref('https://files.old/x', 'files.old/report.xlsx')).toBe('https://files.old/x')
    for (const was of ['https://files.old/x', '#files.old/x', 'mailto:a@files.old', '']) expect(typedHref('files.old/x', was)).toBe('https://files.old/x')
  })

  test('an address has no spaces; a phone number keeps them', () => {
    expect(typedHref('https://site.test/my page')).toBe('https://site.test/my%20page')
    expect(typedHref('site.test/my page')).toBe('https://site.test/my%20page')
    expect(typedHref('ann@site.test?subject=two words')).toBe('mailto:ann@site.test?subject=two%20words')
    expect(typedHref('mailto:ann@site.test?subject=two words')).toBe('mailto:ann@site.test?subject=two%20words')
    expect(typedHref('tel:+1 555 01')).toBe('tel:+1 555 01')
  })
})

describe('a link put in a document', () => {
  test('the file has a mail link, a web address with its port, a relative file, and w:anchor for a place', async () => {
    const { client, link, part, hrefs } = await editor(await bareDocx(['mail', 'port', 'file', 'goto'].map((t) => para(t)).join('')))
    await link(0, 'name@example.org')
    await link(1, 'localhost:3000')
    await link(2, 'docs/plan.docx')
    await link(3, '#top')
    expect(hrefs()).toEqual(['mailto:name@example.org', 'https://localhost:3000', 'docs/plan.docx', '#top'])
    const rels = await part('word/_rels/document.xml.rels')
    for (const t of ['mailto:name@example.org', 'https://localhost:3000', 'docs/plan.docx']) expect(rels).toContain(`Target="${t}" TargetMode="External"`)
    expect(rels).not.toContain('#top')
    expect(await part('word/document.xml')).toMatch(/<w:hyperlink w:anchor="top"><w:r>.*goto<\/w:t><\/w:r><\/w:hyperlink>/)
    const again = await editor(await client.call('save'))
    expect(again.hrefs()).toEqual(hrefs())
  })

  test('a web link made one to a place, back again, and undone', async () => {
    const { ed, link, part, hrefs } = await editor(await bareDocx(para('text')))
    await link(0, 'example.org')
    await link(0, '#top')
    expect(await part('word/document.xml')).toMatch(/<w:hyperlink w:anchor="top">/)
    await link(0, 'example.org/b')
    expect(await part('word/document.xml')).not.toContain('w:anchor')
    ed.undo()
    expect(hrefs()).toEqual(['#top'])
    ed.undo()
    ed.undo()
    expect(hrefs()).toEqual([undefined])
    expect(await part('word/document.xml')).not.toContain('w:hyperlink')
  })

  test('a script, an absolute path and an unknown scheme are refused; nothing changes', async () => {
    const { ed, link, hrefs } = await editor(await bareDocx(para('text')))
    for (const url of ['javascript:alert(1)', 'javascript&colon;alert(1)', 'C:\\docs\\plan.docx', '\\\\server\\plan.docx', '//server/plan.docx', '\\folder\\plan.docx', '/folder/plan.docx', 'file:///x', 'foo:bar']) await expect(link(0, url)).rejects.toThrow(/cannot be used/)
    expect(hrefs()).toEqual([undefined])
    expect(ed.canUndo).toBe(false)
  })

  test('an .odt saved as itself: the file counted from inside the package, as LibreOffice writes and reads it', async () => {
    const { client, link, part, hrefs } = await editor(await odtFile({ body: '<text:p>text</text:p><text:p>old <text:a xlink:type="simple" xlink:href="../a/old.odt">file</text:a></text:p>' }), 'case.odt')
    expect(client.info?.ext).toBe('odt')
    expect(hrefs()[1]).toBe('a/old.odt')
    await link(0, 'docs/plan.docx')
    const xml = await part('content.xml')
    expect(xml).toContain('xlink:href="../docs/plan.docx"')
    expect(xml).toContain('xlink:href="../a/old.odt"')
    await link(0, '#top')
    expect(await part('content.xml')).toContain('xlink:href="#top"')
  })

  test('a flat .fodt: its links count from the file itself', async () => {
    const body = '<text:p>a <text:a xlink:type="simple" xlink:href="../plan.odt">one</text:a></text:p><text:p>b <text:a xlink:type="simple" xlink:href="../../up.odt">two</text:a></text:p><text:p>c <text:a xlink:type="simple" xlink:href="near.odt">three</text:a></text:p>'
    const zipped = await editor(await odtFile({ body }), 'case.odt')
    expect(zipped.hrefs()).toEqual(['plan.odt', '../up.odt', 'near.odt'])
    const xml = await (await ZipArchive.open(new BlobSource(await odtFile({ body })))).text('content.xml')
    const flat = await editor(new Blob([xml.replaceAll('office:document-content', 'office:document').replace('<office:document ', '<office:document office:mimetype="application/vnd.oasis.opendocument.text" ')]), 'case.fodt')
    expect(flat.client.info?.converted).toBe('odt')
    expect(flat.hrefs()).toEqual(['../plan.odt', '../../up.odt', 'near.odt'])
    const rels = await flat.part('word/_rels/document.xml.rels')
    for (const t of ['../plan.odt', '../../up.odt', 'near.odt']) expect(rels).toContain(`Target="${t}"`)
  })
})
