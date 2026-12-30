/** Bold and italic of a character style over a paragraph style that has them (#870) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

test('Emphasis stands out in a quotation and Strong in a heading; Bold on it is kept in the file (#870)', async () => {
  const style = (type: string, id: string, rPr: string) => `<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${id}"/><w:rPr>${rPr}</w:rPr></w:style>`
  const styles = style('paragraph', 'Quote', '<w:i/>') + style('character', 'Emphasis', '<w:i/>') + style('paragraph', 'Heading2', '<w:b/>') + style('character', 'Strong', '<w:b/>')
  const run = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
  const p = (sid: string, ...runs: string[]) => `<w:p><w:pPr><w:pStyle w:val="${sid}"/></w:pPr>${runs.join('')}</w:p>`
  const body = p('Quote', run('Quoted text with '), run('emphasis', '<w:rStyle w:val="Emphasis"/>'), run(' and '), run('direct italic', '<w:i/>')) + p('Heading2', run('A heading, '), run('strong', '<w:rStyle w:val="Strong"/>'))
  const b64 = Buffer.from(await (await bareDocx(body, { styles })).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  /** the slant and weight a text is drawn with */
  const look = (text: string) =>
    v.page.evaluate((t) => {
      const walk = document.createTreeWalker(document.querySelector('.de-page')!, NodeFilter.SHOW_TEXT)
      while (walk.nextNode()) if (walk.currentNode.textContent!.trim() === t) break
      const s = getComputedStyle(walk.currentNode.parentElement!)
      return [s.fontStyle, Number(s.fontWeight)]
    }, text)
  expect(await look('Quoted text with')).toEqual(['italic', 400])
  expect(await look('emphasis')).toEqual(['normal', 400])
  expect(await look('direct italic')).toEqual(['italic', 400])
  expect(await look('A heading,')).toEqual(['normal', 700])
  expect(await look('strong')).toEqual(['normal', 400])

  await v.selectText('strong')
  expect(await v.btn('Bold').getAttribute('aria-pressed')).toBe('false')
  await v.btn('Bold').click()
  await v.page.waitForFunction((b) => b!.getAttribute('aria-pressed') === 'true', await v.btn('Bold').elementHandle())
  expect(await look('strong')).toEqual(['normal', 700])
  const { ZipArchive } = await import('../src/core/zip')
  const { BlobSource } = await import('../src/core/source')
  const xml = await (await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes])))).text('word/document.xml')
  expect(xml).toContain('<w:rStyle w:val="Strong"/><w:b/>')
  expect(xml).toContain('<w:rStyle w:val="Emphasis"/></w:rPr>')
  expect(v.errors).toEqual([])
})
