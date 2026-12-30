/** The words of text boxes, notes and the selection in the status line, and the numbers of headings in the outline (#411) */
import { describe, expect, test } from 'bun:test'
import { bareDocx, listParts, para, table, wordPart } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const note = (id: number, text: string) => `<w:footnote w:id="${id}"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> ${text}</w:t></w:r></w:p></w:footnote>`
const NOTES = {
  files: { 'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>${note(1, 'three more words')}${note(2, 'called nowhere')}`) },
  rels: `<Relationship Id="rF" Type="${REL}/footnotes" Target="footnotes.xml"/>`,
}
const BOX = '<w:p><w:r><w:pict><v:shape style="width:120pt;height:40pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>in a box</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>'
const CALL = '<w:p><w:r><w:t>noted</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'

async function open(blob: Blob, params: Record<string, unknown> = {}, width = 1300) {
  const body = Buffer.from(await blob.arrayBuffer())
  return viewer({ src: 'gen/count.docx', ...params }, { viewport: { width, height: 900 }, setup: async (v) => void (await v.page.route('**/gen/count.docx', (r) => r.fulfill({ body }))) })
}
type V = Awaited<ReturnType<typeof open>>
/** waits until the status line ends with `text` */
const says = (v: V, text: string) => v.page.waitForFunction((t) => (document.querySelector('.de-bar .de-status')?.textContent ?? '').endsWith(` · ${t}`), text)
/** selects from the start of the text `a` to the end of the text `b` of the page, as a drag does */
const drag = (v: V, a: string, b: string) =>
  v.page.evaluate(([a, b]) => {
    const find = (s: string) => {
      const w = document.createTreeWalker(document.querySelector('.de-page-body')!, NodeFilter.SHOW_TEXT)
      for (let n = w.nextNode(); n; n = w.nextNode()) if (n.textContent!.includes(s)) return [n, n.textContent!.indexOf(s)] as const
      throw new Error(`no ${s}`)
    }
    const [n, o] = find(a)
    const [m, p] = find(b)
    getSelection()!.setBaseAndExtent(n, o, m, p + b.length)
  }, [a, b])

describe('docx: the count of the words', () => {
  test('text boxes and the notes the text calls are in it, a dash alone too', async () => {
    const v = await open(await bareDocx(para('one — two') + BOX + CALL, NOTES))
    await says(v, '10 words')
    expect(v.errors).toEqual([])
  })

  test('with a selection, its words of all: while reading and while editing', async () => {
    const body = para('one two three') + para('four five') + table([['six seven', 'eight'], ['nine', 'ten']]) + CALL
    for (const editable of [false, true]) {
      const v = await open(await bareDocx(body, NOTES), editable ? { editable: true } : {})
      await says(v, '14 words')
      await drag(v, 'two', 'four')
      await says(v, '3 of 14 words')
      // (from the text into a table)
      await drag(v, 'five', 'eight')
      await says(v, '4 of 14 words')
      // (over all of the last paragraph: the words of the note it calls are with it)
      await drag(v, 'ten', 'noted')
      await says(v, '2 of 14 words')
      await v.page.evaluate(() => getSelection()!.extend([...document.querySelectorAll('.de-page-body [data-pa]')].at(-1)!, [...document.querySelectorAll('.de-page-body [data-pa]')].at(-1)!.childNodes.length))
      await says(v, '5 of 14 words')
      if (editable) {
        await v.page.keyboard.press('ControlOrMeta+a')
        await says(v, '14 of 14 words')
        await v.page.keyboard.press('ArrowLeft')
        await says(v, '14 words')
        await v.selectText('four', 'end')
        await v.page.keyboard.type(' and more')
        await says(v, '16 words')
      } else {
        await v.page.evaluate(() => getSelection()!.removeAllRanges())
        await says(v, '14 words')
      }
      expect(v.errors).toEqual([])
    }
  })
})

test('docx: the outline has the numbers of numbered headings, and follows them', async () => {
  const head = (t: string, num: number, lvl: number) => para(t, `<w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="${num}"/></w:numPr><w:outlineLvl w:val="${lvl}"/>`)
  const v = await open(await bareDocx(head('First', 1, 0) + head('Part', 1, 1) + head('Second', 1, 0) + head('Bullet', 1, 2) + para('Plain', '<w:outlineLvl w:val="0"/>'), listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>', '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2."/>', '<w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>')), { editable: true }, 1700)
  const items = () => v.page.locator('.de-outline-item').allInnerTexts()
  await v.btn('Document outline').click()
  await v.page.locator('.de-outline-item').first().waitFor()
  expect(await items()).toEqual(['1. First', '1.1. Part', '2. Second', 'Bullet', 'Plain'])
  // (one more before the others: they count on from it, as on the page)
  await v.selectText('First', 'end')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('New')
  await v.page.waitForFunction(() => [...document.querySelectorAll('.de-outline-item')].map((x) => x.textContent).join('|') === '1. First|2. New|2.1. Part|3. Second|Bullet|Plain')
  expect(v.errors).toEqual([])
})
