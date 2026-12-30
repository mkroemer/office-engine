import { describe, expect, test } from 'bun:test'
import { newFile, type NewFileOptions } from '../src/core/blank'
import { blankPptx, parasToDocx, rowsToXlsx } from '../src/core/convert'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { parseXml } from '../src/core/xml'
import { ZipArchive } from '../src/core/zip'

const NOW = new Date('2026-12-29T04:05:06.789Z')
const parts = async (b: Blob) => {
  const zip = await ZipArchive.open(new BlobSource(b))
  const all = new Map<string, string>()
  for (const e of zip.list()) if (/\.(?:xml|rels)$/.test(e.name)) all.set(e.name, await zip.text(e.name))
  return all
}
const make = async (kind: 'docx' | 'xlsx' | 'pptx', o?: NewFileOptions, ...locales: (string | undefined)[]) => parts(await newFile(kind, o, locales, NOW))
/** the paper and the w:lang of a new document */
const look = async (o?: NewFileOptions, ...locales: (string | undefined)[]) => {
  const p = await make('docx', o, ...locales)
  const page = /<w:pgSz w:w="(\d+)" w:h="(\d+)"\/>/.exec(p.get('word/document.xml')!)!
  return [page[1] === '11906' && page[2] === '16838' ? 'A4' : page[1] === '12240' && page[2] === '15840' ? 'Letter' : page[0], /<w:lang ([^>]*)\/>/.exec(p.get('word/styles.xml')!)![1]]
}

describe('#410 a new document is on the paper and in the language of who makes it', () => {
  for (const [locale, paper, lang] of [
    ['de-DE', 'A4', 'w:val="de-DE"'],
    ['de', 'A4', 'w:val="de-DE"'],
    ['vi', 'A4', 'w:val="vi-VN"'],
    ['en-GB', 'A4', 'w:val="en-GB"'],
    ['en-US', 'Letter', 'w:val="en-US"'],
    ['en', 'Letter', 'w:val="en-US"'],
    ['fr-CA', 'Letter', 'w:val="fr-CA"'],
    ['es-MX', 'Letter', 'w:val="es-MX"'],
    ['es', 'A4', 'w:val="es-ES"'],
    ['de-DE-u-nu-latn', 'A4', 'w:val="de-DE"'],
    ['sr-Latn-RS', 'A4', 'w:val="sr-Latn-RS"'],
    // (Office keeps these beside the language of Latin text)
    ['zh-Hans', 'A4', 'w:val="en-US" w:eastAsia="zh-CN"'],
    ['zh-Hant', 'A4', 'w:val="en-US" w:eastAsia="zh-TW"'],
    ['ja', 'A4', 'w:val="en-US" w:eastAsia="ja-JP"'],
    ['ar-EG', 'A4', 'w:val="en-US" w:bidi="ar-EG"'],
  ])
    test(`${locale}: ${paper}, ${lang}`, async () => expect(await look(undefined, locale)).toEqual([paper, lang]))

  test('the first of the locales that is one counts; with none, Letter and American English', async () => {
    expect(await look(undefined, undefined, 'fr-FR')).toEqual(['A4', 'w:val="fr-FR"'])
    expect(await look(undefined, 'de_DE', '"><x', 'xx', 'it')).toEqual(['A4', 'w:val="it-IT"'])
    expect(await look()).toEqual(['Letter', 'w:val="en-US"'])
  })

  test('the host says otherwise', async () => {
    expect(await look({ paper: 'letter' }, 'de-DE')).toEqual(['Letter', 'w:val="de-DE"'])
    expect(await look({ language: 'en-GB' }, 'de-DE')).toEqual(['A4', 'w:val="en-GB"'])
    expect(await look({ language: 'en-US', paper: 'a4' }, 'de-DE')).toEqual(['A4', 'w:val="en-US"'])
    expect(await look({ paper: 'tabloid' as 'a4', language: '' }, 'de-DE')).toEqual(['A4', 'w:val="de-DE"'])
  })

  test('settings of a document of today, and who made it when', async () => {
    const p = await make('docx', { author: 'Ann & Co' }, 'de-DE')
    expect(p.get('word/settings.xml')).toContain('<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>')
    expect(p.get('word/_rels/document.xml.rels')).toContain('/relationships/settings" Target="settings.xml"')
    expect(p.get('[Content_Types].xml')).toContain('<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>')
    for (const xml of p.values()) parseXml(xml)
  })

  for (const kind of ['docx', 'xlsx', 'pptx'] as const)
    test(`${kind}: the properties, still there in the saved file`, async () => {
      const src = await newFile(kind, { author: 'Ann & Co' }, ['de-DE'], NOW)
      const core = (await parts(src)).get('docProps/core.xml')!
      expect(core).toContain('<dc:creator>Ann &amp; Co</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">2026-12-29T04:05:06Z</dcterms:created>')
      expect((await parts(src)).get('_rels/.rels')).toContain('Target="docProps/core.xml"')
      const engine = new Engine(() => {})
      expect((await engine.open(src, {})).kind).toBe(kind)
      if (kind === 'docx') await engine.call('docx.start', [])
      expect((await parts((await engine.call('save', [])) as Blob)).get('docProps/core.xml')).toBe(core)
      // nobody known: only when
      expect((await make(kind)).get('docProps/core.xml')).not.toContain('creator')
    })

  test('the texts of a new deck are in the language too', async () => {
    const p = await make('pptx', {}, 'de-DE')
    const langs = new Set([...p.values()].flatMap((x) => [...x.matchAll(/ lang="([^"]*)"/g)].map((m) => m[1])))
    expect([...langs]).toEqual(['de-DE'])
  })

  test('what is made of a file does not depend on who opens it: no paper, language or date of theirs', async () => {
    for (const b of [await parasToDocx([]), await rowsToXlsx([]), await blankPptx()]) expect([...(await parts(b)).keys()].filter((k) => /docProps|settings/.test(k))).toEqual([])
    const p = await parts(await parasToDocx([]))
    expect(p.get('word/document.xml')).toContain('<w:pgSz w:w="12240" w:h="15840"/>')
    expect(p.get('word/styles.xml')).toContain('<w:lang w:val="en-US"/>')
  })
})
