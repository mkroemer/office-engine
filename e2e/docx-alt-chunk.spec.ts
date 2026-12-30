/** A page of HTML embedded in a document (`w:altChunk`) is the document's text: shown, edited and saved (#328) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer } from './harness'

useBrowser()

const src = async (html: string, name = 'afchunk.html', type = 'text/html') => {
  const docx = await bareDocx('<w:altChunk r:id="rIdC"/>', {
    files: { [`word/${name}`]: html },
    rels: `<Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk" Target="${name}"/>`,
    types: `<Override PartName="/word/${name}" ContentType="${type}"/>`,
  })
  return `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await docx.arrayBuffer()).toString('base64')}`
}

test('the page is shown, typed into and saved as text of the document; nothing in it runs or loads (#328)', async () => {
  const asked: string[] = []
  const v = await viewer(
    { src: await src('<h1>Report</h1><p>All is <b>well</b>.</p><script>window.ran = 1</script><img src="https://a.example/x.png" onerror="window.ran = 1"><table border="1"><tr><td>a</td><td>b</td></tr></table>'), name: 'case.docx', editable: true, onSave: true },
    { setup: async (x) => void x.page.on('request', (r) => asked.push(r.url())) },
  )
  await v.page.locator('.de-page .de-tbl').waitFor()
  expect((await v.page.locator('.de-page .de-p').allInnerTexts()).slice(0, 2)).toEqual(['Report', 'All is well.'])
  expect(await v.page.evaluate(() => (window as unknown as { ran?: number }).ran)).toBeUndefined()
  expect(asked.filter((u) => u.includes('a.example'))).toEqual([])
  await v.selectText('All is', 'end')
  await v.page.keyboard.type(' very')
  await v.page.waitForFunction(() => document.querySelector('.de-page')?.textContent?.includes('All is very well.'))
  const zip = await ZipArchive.open(new BlobSource(new Blob([new Uint8Array((await v.save()).bytes)])))
  const xml = await zip.text('word/document.xml')
  expect(xml).not.toContain('altChunk')
  expect(xml).toContain('All is very')
  expect(zip.has('word/afchunk.html')).toBe(false)
  expect(v.errors).toEqual([])
})

test('one that cannot be read is said (#328)', async () => {
  const v = await viewer({ src: await src('\u0001\u0002', 'afchunk.bin', 'application/octet-stream'), name: 'case.docx' })
  await v.page.getByText('embedded file that cannot be shown').waitFor()
})
