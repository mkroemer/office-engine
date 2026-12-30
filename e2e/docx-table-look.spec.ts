import { describe, expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { PNG, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const pic = `<w:r><w:drawing><wp:inline><wp:extent cx="${255 * 12700}" cy="${40 * 12700}"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rImg"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
const wide = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p>${pic}</w:p></w:tc><w:tc><w:tcPr/>${para('1,250')}</w:tc></w:tr></w:tbl>`

async function open(body: string) {
  const blob = await bareDocx(body + para('z'), { files: { 'word/media/a.png': new Uint8Array(PNG) }, rels: `<Relationship Id="rImg" Type="${R}/image" Target="media/a.png"/>`, types: '<Default Extension="png" ContentType="image/png"/>' })
  const v: Viewer = await viewer({ editable: true, onSave: true }, { wait: false })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 't.docx' }), b64)
  await v.ready('docx')
  await v.page.locator('.de-pages td img').waitFor()
  return v
}

describe('pictures in table cells', () => {
  test('one wider than its cell ends at the cell’s edge, the text beside it is not under it (#777)', async () => {
    const v = await open(wide)
    const got = await v.page.locator('.de-pages table.de-tbl').first().evaluate((t) => {
      const [a, b] = Array.from(t.querySelectorAll('td')).map((td) => td.getBoundingClientRect())
      const img = t.querySelector('img')!
      const r = img.getBoundingClientRect()
      const at = document.elementFromPoint(b.left + 4, b.top + 4)
      const shown = t.querySelector('.de-pic')!.getBoundingClientRect()
      return { image: r.width, cell: a.width, shown: shown.width, right: a.right - shown.right, over: at === img }
    })
    expect(got.image).toBeGreaterThan(got.cell * 2)
    expect(got.shown).toBeLessThan(got.cell)
    expect(got.right).toBeGreaterThan(0)
    expect(got.over).toBe(false)
  })
})
