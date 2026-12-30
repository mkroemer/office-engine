/** The header and footer of a page on which a continuous section starts (#860) */
import { expect, test } from 'bun:test'
import { bareDocx, para, wordPart } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const setup = (left: number, right: number) => `<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="${right}" w:bottom="1440" w:left="${left}" w:header="720" w:footer="720" w:gutter="0"/>`

test('a page keeps the header and footer margins of the section it begins in (#860)', async () => {
  const line = (text: string) => `<w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
  const blob = await bareDocx(
    `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rH"/><w:footerReference w:type="default" r:id="rF"/>${setup(1440, 1440)}</w:sectPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p>${para('Second')}${para('Third', '<w:pageBreakBefore/>')}`,
    {
      files: { 'word/header1.xml': wordPart('hdr', line('Head')), 'word/footer1.xml': wordPart('ftr', line('Foot')) },
      rels: `<Relationship Id="rH" Type="${R}/header" Target="header1.xml"/><Relationship Id="rF" Type="${R}/footer" Target="footer1.xml"/>`,
      sectPr: `<w:type w:val="continuous"/>${setup(2880, 720)}`,
    },
  )
  const src = `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`
  const v = await viewer({ src, name: 'case.docx' }, { viewport: { width: 1000, height: 2400 } })
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page .de-hf').length === 4)
  // the left and right edge of the header's and footer's paragraph, pt from the page's
  const edges = await v.page.evaluate(() =>
    [...document.querySelectorAll('.de-page')].map((page) => {
      const p = page.getBoundingClientRect()
      return [...page.querySelectorAll('.de-hf > *')].map((e) => {
        const b = e.getBoundingClientRect()
        return [b.left - p.left, p.right - b.right].map((x) => Math.round((x / p.width) * 612))
      })
    }),
  )
  expect(edges).toEqual([[[72, 72], [72, 72]], [[144, 36], [144, 36]]])
  expect(v.errors).toEqual([])
})
