/** A content control bound to custom XML: the value there is shown, and what is typed goes there (#602) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer } from './harness'

useBrowser()

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const ID = '{11111111-2222-3333-4444-555555555555}'
const url = async (b: Blob) => `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await b.arrayBuffer()).toString('base64')}`

test('the client of the custom XML is shown, typed over, saved there and shown again (#602)', async () => {
  const control = `<w:sdt><w:sdtPr><w:id w:val="42"/><w:dataBinding w:xpath="/data[1]/client[1]" w:storeItemID="${ID}"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>North Ltd</w:t></w:r></w:sdtContent></w:sdt>`
  const file = await bareDocx(`<w:p>${control}</w:p>${para('end')}`, {
    files: {
      'customXml/item1.xml': '<data><client>South Ltd</client></data>',
      'customXml/itemProps1.xml': `<ds:datastoreItem ds:itemID="${ID}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`,
      'customXml/_rels/item1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/customXmlProps" Target="itemProps1.xml"/></Relationships>`,
    },
    rels: `<Relationship Id="rIdX" Type="${R}/customXml" Target="../customXml/item1.xml"/>`,
  })
  const first = (v: Awaited<ReturnType<typeof viewer>>) => v.page.locator('.de-page .de-p').first().innerText()
  const v = await viewer({ src: await url(file), name: 'case.docx', editable: true, onSave: true })
  await v.page.locator('.de-page .de-p').first().waitFor()
  expect((await first(v)).trim()).toBe('South Ltd')
  await v.selectText('South')
  await v.page.keyboard.type('Eastern')
  await v.page.waitForFunction(() => document.querySelector('.de-page')?.textContent?.includes('Eastern Ltd'))
  const blob = new Blob([new Uint8Array((await v.save()).bytes)])
  const zip = await ZipArchive.open(new BlobSource(blob))
  expect(await zip.text('customXml/item1.xml')).toBe('<data><client>Eastern Ltd</client></data>')
  const again = await viewer({ src: await url(blob), name: 'case.docx', editable: true })
  await again.page.locator('.de-page .de-p').first().waitFor()
  expect((await first(again)).trim()).toBe('Eastern Ltd')
  expect([...v.errors, ...again.errors]).toEqual([])
})
