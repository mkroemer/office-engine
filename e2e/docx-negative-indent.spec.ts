/** An indent below zero: the paragraph goes out past the margin, on that side (#784) */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const words = 'word '.repeat(60)
const ind = (a: string) => `<w:ind ${a}/>`

const serve = async (body: string, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', zoom: 1, ...params })
}

/** of each paragraph: where its first line starts, and how far its lines reach, pt from the two text margins (a letter page's, 72 pt) */
const sides = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].map((p) => {
      const page = p.closest('.de-page')!.getBoundingClientRect()
      const r = document.createRange()
      r.selectNodeContents(p)
      const rects = [...r.getClientRects()].filter((x) => x.width > 0)
      const box = p.getBoundingClientRect()
      const k = 612 / page.width
      return { start: Math.round((rects[0].left - page.left) * k - 72), end: Math.max(...rects.map((x) => (x.right - page.left) * k)) - 540, boxL: Math.round((box.left - page.left) * k - 72), boxR: Math.round((box.right - page.left) * k - 540) }
    }),
  )

test('the paragraph starts before the left margin, and its lines go past the right one (#784)', async () => {
  const v = await serve(para(words, ind('w:left="-840"')) + para(words, ind('w:right="-840"')) + para(words, ind('w:left="-840" w:right="-840" w:hanging="400"')) + para(words, ind('w:left="840" w:right="840"')) + para(words))
  const s = await sides(v)
  expect(s.map((x) => [x.start, x.boxL, x.boxR])).toEqual([[-42, -42, 0], [0, 0, 42], [-62, -42, 42], [42, 0, 0], [0, 0, 0]])
  // (a word is less than 30 pt wide: a full line ends that near to its side)
  expect(s[1].end).toBeGreaterThan(12)
  expect(s[2].end).toBeGreaterThan(12)
  for (const x of [s[0], s[4]]) expect(x.end).toBeLessThan(12)
  expect(v.errors).toEqual([])
})

test('tab stops of such a paragraph count from the text margin, its center and right tabs from the text margins (#784)', async () => {
  const tabs = '<w:tabs><w:tab w:val="left" w:pos="2880"/><w:tab w:val="right" w:pos="9360"/></w:tabs>'
  const line = (a: string) => `<w:p><w:pPr>${tabs}${ind(a)}</w:pPr><w:r><w:t>one</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>two</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>three</w:t></w:r></w:p>`
  const ptab = (rel: string) => `<w:p><w:pPr>${ind('w:left="-840" w:right="-840"')}</w:pPr><w:r><w:t>one</w:t></w:r><w:r><w:ptab w:relativeTo="${rel}" w:alignment="right" w:leader="none"/></w:r><w:r><w:t>three</w:t></w:r></w:p>`
  const v = await serve(line('w:left="0"') + line('w:left="-840" w:right="-840"') + ptab('margin') + ptab('indent'))
  const at = await v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].map((p) => {
      const page = p.closest('.de-page')!.getBoundingClientRect()
      const find = (text: string) => {
        const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        for (let n = w.nextNode(); n; n = w.nextNode())
          if (n.nodeValue === text) {
            const r = document.createRange()
            r.selectNodeContents(n)
            return r.getBoundingClientRect()
          }
      }
      const pt = (x: number | undefined) => (x === undefined ? undefined : Math.round(((x - page.left) * 612) / page.width - 72))
      return [pt(find('two')?.left), pt(find('three')?.right)]
    }),
  )
  expect(at).toEqual([[144, 468], [144, 468], [undefined, 468], [undefined, 510]])
})

test('typed in, undone and saved, it stays where it is; a cell\'s text takes the room of its padding (#784)', async () => {
  const pad = ind('w:left="-108" w:right="-108"')
  const cell = table([['x']], { widths: [4680] }).replace('<w:tblBorders>', '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar><w:tblBorders>').replace(para('x'), para('cell', pad))
  const v = await serve(para('Letterhead', ind('w:left="-840"')) + cell + para('end'), { editable: true, onSave: true })
  const left = async () => (await sides(v)).map((x) => x.start)
  const before = await left()
  expect(before[0]).toBe(-42)
  const inCell = await v.page.evaluate(() => {
    const p = document.querySelector('.de-page td .de-p')!.getBoundingClientRect()
    const td = p && document.querySelector('.de-page td')!.getBoundingClientRect()
    return [p.left - td.left, td.right - p.right].map((x) => Math.abs(x) < 1.5)
  })
  expect(inCell).toEqual([true, true])
  await v.selectText('Letterhead', 'end')
  await v.page.keyboard.type(' of us')
  await v.page.waitForTimeout(200)
  expect(await left()).toEqual(before)
  const saved = await docxParas((await v.save()).bytes)
  expect([paraText(saved[0]), saved[0].ps.indL]).toEqual(['Letterhead of us', -42])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(200)
  expect(await v.page.locator('.de-page .de-p').first().innerText()).toBe('Letterhead')
  expect(await left()).toEqual(before)
  expect(v.errors).toEqual([])
})
