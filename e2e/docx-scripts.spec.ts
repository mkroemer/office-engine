/** The fonts and sizes of East Asian text and complex scripts on the page, and set by hand (#327) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const FONTS = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="SimSun" w:cs="Times New Roman"/>'
const p = (text: string, rPr: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`

const serve = async (body: string, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  const v = await viewer({ onSave: true, ...params }, { wait: false, viewport: { width: 1400, height: 1000 } })
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'case.docx', zoom: 1 }), b64)
  await v.ready('docx')
  await v.page.locator('.de-page .de-p').first().waitFor()
  await v.page.waitForTimeout(300)
  return v
}
/** the text of paragraph `n` as it is drawn: each stretch, its first font, its size (pt) and whether it is bold */
const read = (v: Viewer, n = 0) =>
  v.page.evaluate((n) => {
    const el = document.querySelectorAll<HTMLElement>('.de-page .de-p')[n]
    const out: [string, string, number, boolean][] = []
    const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
    while (walk.nextNode()) {
      const s = getComputedStyle(walk.currentNode.parentElement!)
      out.push([(walk.currentNode as Text).data, s.fontFamily.split(',')[0].replace(/"/g, ''), Math.round(parseFloat(s.fontSize) * 0.75), Number(s.fontWeight) > 500])
    }
    return out
  }, n)
const documentXml = async (v: Viewer) => new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([new Uint8Array((await v.save()).bytes)])))).text('word/document.xml')

test('each script in its font, complex scripts in their size and weight; lines of an exact height keep it (#327)', async () => {
  const exact = '<w:spacing w:line="400" w:lineRule="exact"/>'
  const v = await serve(
    p('ab中文cd', `${FONTS}<w:sz w:val="24"/>`) + p('שלום', `${FONTS}<w:b/><w:sz w:val="20"/><w:szCs w:val="56"/><w:rtl/>`) + p('x שלום', `${FONTS}<w:sz w:val="20"/><w:szCs w:val="40"/>`, exact) + p('plain', '<w:sz w:val="24"/>'),
  )
  expect(await read(v)).toEqual([['ab', 'Arial', 12, false], ['中文', 'SimSun', 12, false], ['cd', 'Arial', 12, false]])
  expect(await read(v, 1)).toEqual([['שלום', 'Times New Roman', 28, false]])
  expect((await read(v, 2)).map((x) => [x[0], x[2]])).toEqual([['x ', 10], ['שלום', 20]])
  const high = await v.page.evaluate(() => document.querySelectorAll('.de-page .de-p')[2].getBoundingClientRect().height / (document.querySelector('.de-page')!.getBoundingClientRect().width / 612))
  expect(Math.abs(high - 20)).toBeLessThan(0.6)
  // (plain text has no element of its own in its run)
  expect(await v.page.locator('.de-page .de-p').nth(3).locator('span span').count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('typed between the characters, undone, and saved; a size and a font set by hand are those of all of them (#327)', async () => {
  const v = await serve(p('ab中文שלום', `${FONTS}<w:sz w:val="24"/><w:szCs w:val="36"/>`), { editable: true })
  await v.selectText('中', 'end')
  await v.page.keyboard.type('xy')
  await v.page.waitForTimeout(200)
  const typed = await read(v)
  expect(typed.map((x) => x[0])).toEqual(['ab', '中', 'xy', '文', 'שלום'])
  expect(typed.map((x) => x[1])).toEqual(['Arial', 'SimSun', 'Arial', 'SimSun', 'Times New Roman'])
  expect(typed[4][2]).toBe(18)
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(200)
  expect((await read(v)).map((x) => x[0])).toEqual(['ab', '中文', 'שלום'])
  // the file keeps what it says of each script
  expect(await documentXml(v)).toContain('w:eastAsia="SimSun"')
  // bold and a size: every script
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.press('ControlOrMeta+b')
  await v.page.waitForTimeout(300)
  expect((await read(v)).map((x) => x[3])).toEqual([true, true, true])
  await v.page.keyboard.press('ControlOrMeta+b')
  await v.page.waitForTimeout(300)
  expect((await read(v)).map((x) => x[3])).toEqual([false, false, false])
  expect(await documentXml(v)).toContain('w:szCs w:val="36"')
  expect(v.errors).toEqual([])
})

test('a point larger with the keyboard, from the size the text is drawn in, and the same in the file (#327, #444)', async () => {
  const v = await serve(p('שלום', `${FONTS}<w:sz w:val="20"/><w:szCs w:val="56"/><w:rtl/>`) + p('abc', `${FONTS}<w:sz w:val="20"/><w:szCs w:val="56"/>`), { editable: true })
  for (const [i, text, size] of [[0, 'שלום', 29], [1, 'abc', 11]] as const) {
    await v.selectText(text)
    await v.page.keyboard.press('ControlOrMeta+]')
    await v.page.waitForTimeout(250)
    expect(await v.page.evaluate((i) => {
      const e = document.querySelectorAll('.de-page .de-p')[i].querySelector('span')!
      return Math.round((parseFloat(getComputedStyle(e).fontSize) * 612) / document.querySelector('.de-page')!.getBoundingClientRect().width)
    }, i)).toBe(size)
  }
  expect((await documentXml(v)).match(/w:szC?s? w:val="\d+"/g)).toEqual(['w:sz w:val="58"', 'w:szCs w:val="58"', 'w:sz w:val="22"', 'w:szCs w:val="22"'])
  expect(v.errors).toEqual([])
})
