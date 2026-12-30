/** Formatted text pasted into a heading is drawn at once as the heading (#751) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const styles = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="32"/></w:rPr></w:style>'
const open = (bytes: Uint8Array | ArrayBuffer) => viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(bytes as Uint8Array).toString('base64')}`, name: 'case.docx', editable: true, onSave: true })
/** text, size, weight and colour of each run of the first paragraph as it is drawn */
const drawn = (v: Viewer) =>
  v.page.locator('.de-page-inner [data-pa="0"] [data-o]').evaluateAll((els) => els.filter((e) => e.textContent).map((e) => { const s = getComputedStyle(e); return [e.textContent, s.fontSize, s.fontWeight, s.color, s.fontFamily].join(' | ') }))

test('pasted at the end of a heading: its size and colour, as in the saved file', async () => {
  const v = await open(await (await bareDocx(para('Chapter ', '<w:pStyle w:val="Heading1"/>') + para('Below'), { styles })).arrayBuffer())
  const size = (await drawn(v))[0].split(' | ')[1]
  await v.selectText('Chapter ', 'end')
  await v.page.evaluate(() => {
    const dt = new DataTransfer()
    dt.setData('text/html', '<p>one <b>two</b> <span style="color:#c00000">three</span></p>')
    document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: dt, bubbles: true, cancelable: true, composed: true }))
  })
  await v.page.waitForTimeout(400)
  const now = await drawn(v)
  expect(now.map((x) => x.split(' | ')[0]).join('')).toBe('Chapter one two three')
  expect([...new Set(now.map((x) => x.split(' | ').slice(1, 3).join(' ')))]).toEqual([`${size} 700`])
  expect([...new Set(now.map((x) => x.split(' | ')[3]))]).toEqual(['rgb(47, 84, 150)', 'rgb(192, 0, 0)'])
  expect(await drawn(await open((await v.save()).bytes))).toEqual(now)
  expect(v.errors).toEqual([])
})
