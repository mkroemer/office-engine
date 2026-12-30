import { describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer, type Params } from './harness'

useBrowser()

/** File → New → `what`, typed in and saved: the parts of the file */
async function made(what: string, params: Params, locale: string) {
  const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true, me: 'Ann', ...params }, { locale })
  await v.menu(what)
  await v.waitEvent('load', 2)
  await v.page.locator('.de-page-inner').waitFor()
  await v.page.locator('.de-page .de-p').first().click()
  await v.page.keyboard.type('Hallo')
  const { bytes } = await v.save()
  const zip = await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(bytes)])))
  expect(v.errors).toEqual([])
  return { v, text: (p: string) => zip.text(p) }
}

describe('#410 File → New', () => {
  test('a document made by a German is on A4, in German, with who made it', async () => {
    const { v, text } = await made('Document', {}, 'de-DE')
    expect(await text('word/document.xml')).toContain('<w:pgSz w:w="11906" w:h="16838"/>')
    expect(await text('word/styles.xml')).toContain('<w:lang w:val="de-DE"/>')
    expect(await text('word/settings.xml')).toContain('compatibilityMode')
    expect(await text('docProps/core.xml')).toMatch(/<dc:creator>Ann<\/dc:creator><dcterms:created [^>]*>\d{4}-\d\d-\d\dT/)
    // (what is seen: the page is as high as A4 is)
    const page = (await v.page.locator('.de-page').first().boundingBox())!
    expect(page.height / page.width).toBeCloseTo(297 / 210, 2)
  })

  test('the locale of the viewer goes before that of the browser, the word of the host before both', async () => {
    const { text } = await made('Document', { locale: 'en-US', newFile: JSON.stringify({ paper: 'a4', author: 'Bob' }) }, 'de-DE')
    expect(await text('word/document.xml')).toContain('<w:pgSz w:w="11906" w:h="16838"/>')
    expect(await text('word/styles.xml')).toContain('<w:lang w:val="en-US"/>')
    expect(await text('docProps/core.xml')).toContain('<dc:creator>Bob</dc:creator>')
  })
})
