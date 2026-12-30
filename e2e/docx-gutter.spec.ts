/** The gutter and mirrored margins on the page, in the page setup and in the saved file (#752) */
import { expect, test } from 'bun:test'
import { bareDocx, para, wordPart, type DocxParts } from '../test/docx-builder'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const setup = (more = '', mar: Record<string, number> = {}) => {
  const m = { top: 1440, right: 720, bottom: 1440, left: 1440, header: 720, footer: 720, gutter: 1000, ...mar }
  return `<w:pgSz w:w="12240" w:h="15840"/><w:pgMar ${Object.entries(m).map(([k, v]) => `w:${k}="${v}"`).join(' ')}/>${more}`
}
const three = para('one') + para('two', '<w:pageBreakBefore/>') + para('three', '<w:pageBreakBefore/>')
const open = async (body: string, parts: DocxParts, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  const v = await viewer({ onSave: true, ...params }, { wait: false, viewport: { width: 1200, height: 1100 } })
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'case.docx', zoom: 0.25 }), b64)
  await v.ready('docx')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page .de-p').length >= 3)
  return v
}
const partText = async (bytes: Uint8Array | number[], name: string) => (await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(bytes)])))).text(name)
/** (three pages are in view) left, right and top of each element from its page's edges, pt */
const sides = (v: Viewer, sel = '.de-p') =>
  v.page.evaluate((sel) => {
    return [...document.querySelectorAll<HTMLElement>('.de-page')].map((page) => {
      const p = page.getBoundingClientRect()
      const k = 612 / p.width
      const r = page.querySelector(sel)!.getBoundingClientRect()
      return [Math.round((r.left - p.left) * k), Math.round((p.right - r.right) * k), Math.round((r.top - p.top) * k)]
    })
  }, sel)

test('the gutter at the left, the right and the top, and facing pages (#752)', async () => {
  for (const [parts, want] of [
    [{ sectPr: setup() }, [[122, 36, 72], [122, 36, 72], [122, 36, 72]]],
    [{ sectPr: setup('<w:rtlGutter/>') }, [[72, 86, 72], [72, 86, 72], [72, 86, 72]]],
    [{ sectPr: setup(), settings: '<w:gutterAtTop/>' }, [[72, 36, 122], [72, 36, 122], [72, 36, 122]]],
    [{ sectPr: setup(), settings: '<w:mirrorMargins/>' }, [[122, 36, 72], [36, 122, 72], [122, 36, 72]]],
  ] as [DocxParts, number[][]][]) {
    const v = await open(three, parts)
    expect(await sides(v)).toEqual(want)
    expect(v.errors).toEqual([])
    await v.ctx.close()
  }
})

test('the header stands over the text on facing pages (#752)', async () => {
  const v = await open(three, {
    settings: '<w:mirrorMargins/>',
    files: { 'word/header1.xml': wordPart('hdr', para('head')) },
    types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
    rels: '<Relationship Id="rH1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
    sectPr: `<w:headerReference w:type="default" r:id="rH1"/>${setup()}`,
  })
  expect((await sides(v, '.de-hf .de-p')).map((s) => s.slice(0, 2))).toEqual([[122, 36], [36, 122], [122, 36]])
})

test('a header keeps the gutter and side of its page when a continuous section starts there (#752, #860)', async () => {
  const v = await open(
    para('one') + para('two', `<w:pageBreakBefore/><w:sectPr><w:headerReference w:type="default" r:id="rH1"/>${setup()}</w:sectPr>`) + para('three') + para('four', '<w:pageBreakBefore/>'),
    {
      settings: '<w:mirrorMargins/>',
      files: { 'word/header1.xml': wordPart('hdr', para('head')) },
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      rels: '<Relationship Id="rH1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
      sectPr: `<w:type w:val="continuous"/>${setup('', { left: 2880, gutter: 0 })}`,
    },
  )
  expect((await sides(v, '.de-hf .de-p')).map((s) => s.slice(0, 2))).toEqual([[122, 36], [36, 122], [144, 36]])
})

test('page setup shows and changes the margins without the gutter; saved, undone (#752)', async () => {
  const v = await open(three, { sectPr: setup(), settings: '<w:mirrorMargins/>' }, { editable: true })
  await v.btn('Page setup').click()
  const dlg = v.page.locator('form[aria-label="Page setup"]')
  const inside = dlg.locator('input[aria-label="Inside margin (cm)"]')
  expect(await inside.inputValue()).toBe('2.54')
  expect(await dlg.locator('input[aria-label="Outside margin (cm)"]').inputValue()).toBe('1.27')
  // (no room for text beside these and the gutter)
  await inside.fill('15')
  await dlg.locator('input[aria-label="Outside margin (cm)"]').fill('3')
  expect(await dlg.getByRole('button', { name: 'Apply' }).isDisabled()).toBe(true)
  await dlg.locator('input[aria-label="Outside margin (cm)"]').fill('1.27')
  await inside.fill('5.08')
  await dlg.getByRole('button', { name: 'Apply' }).click()
  await v.page.waitForTimeout(400)
  expect(await sides(v)).toEqual([[194, 36, 72], [36, 194, 72], [194, 36, 72]])
  const saved = (await v.save()).bytes
  expect(await partText(saved, 'word/document.xml')).toMatch(/<w:pgMar [^>]*w:left="2880"[^>]*w:gutter="1000"/)
  expect(await partText(saved, 'word/settings.xml')).toContain('<w:mirrorMargins/>')
  await v.btn('Undo').click()
  await v.page.waitForTimeout(400)
  expect(await sides(v)).toEqual([[122, 36, 72], [36, 122, 72], [122, 36, 72]])
  expect(v.errors).toEqual([])
})
