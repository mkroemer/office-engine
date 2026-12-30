/** A Markdown file with `<sup>` and `<sub>`: shown raised and lowered, saved with them; a document downloaded with them (#629) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const url = (type: string, bytes: string | Uint8Array) => `data:${type};base64,${Buffer.from(bytes as Uint8Array).toString('base64')}`

test('shown, a digit raised by the button, saved', async () => {
  const text = 'Area: 120 m<sup>2</sup>, water: H<sub>2</sub>O and x7.\n\nlast\n'
  const v = await viewer({ src: url('text/markdown', text), name: 'units.md', editable: true, onSave: true })
  await v.page.locator('.de-page-inner', { hasText: 'Area: 120 m2, water: H2O and x7.' }).first().waitFor()
  await v.selectText('7')
  await v.btn('Superscript').click()
  await v.page.waitForTimeout(200)
  // the raised characters stand higher than the text, the lowered one lower
  const middle = (n: number, char: string) =>
    v.page.evaluate(
      ([nth, c]) => {
        const walk = document.createTreeWalker(document.querySelector('.de-page-inner')!, NodeFilter.SHOW_TEXT)
        let left = nth as number
        for (let node = walk.nextNode(); node; node = walk.nextNode()) {
          for (let k = 0; k < node.textContent!.length; k++)
            if (node.textContent![k] === c && !left--) {
              const r = document.createRange()
              r.setStart(node, k)
              r.setEnd(node, k + 1)
              const b = r.getBoundingClientRect()
              return (b.top + b.bottom) / 2
            }
        }
        return NaN
      },
      [n, char] as const,
    )
  const line = await middle(0, 'A')
  // (the first "2" is of 120)
  expect((await middle(1, '2')) < line && (await middle(2, '2')) > line && (await middle(0, '7')) < line).toBe(true)
  expect(new TextDecoder().decode((await v.save()).bytes)).toBe(text.replace('x7', 'x<sup>7</sup>'))
  expect(v.errors).toEqual([])
})

test('a document downloaded as Markdown has the tags', async () => {
  const r = (t: string, va = '') => `<w:r>${va ? `<w:rPr><w:vertAlign w:val="${va}"/></w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`
  const bytes = new Uint8Array(await (await bareDocx(`<w:p>${r('speed: 3×10')}${r('8', 'superscript')}${r(' m/s, H')}${r('2', 'subscript')}${r('O')}</w:p>`)).arrayBuffer())
  const v = await viewer({ src: url('application/vnd.openxmlformats-officedocument.wordprocessingml.document', bytes), name: 'units.docx', editable: true })
  const { text } = await v.downloadAs('Markdown')
  expect(text).toBe('speed: 3×10<sup>8</sup> m/s, H<sub>2</sub>O\n')
  expect(v.errors).toEqual([])
})
