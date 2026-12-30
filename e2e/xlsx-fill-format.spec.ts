/** A number format that fills the width of its cell (`*`) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const serve = async (blob: Blob, name: string, editable: boolean) => {
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name, editable })
}

test('Accounting: the currency sign at the left edge, the number at the right; ### when it does not fit (#182)', async () => {
  const code = '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)'.replace(/"/g, '&quot;')
  const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="3"><numFmt numFmtId="170" formatCode="${code}"/><numFmt numFmtId="171" formatCode="0*."/><numFmt numFmtId="172" formatCode="**"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="4"><xf/><xf numFmtId="170"/><xf numFmtId="171"/><xf numFmtId="172"/></cellXfs></styleSheet>`
  const v = await serve(
    await book({ sheets: [{ name: 'S', head: '<cols><col min="1" max="1" width="16" customWidth="1"/><col min="2" max="2" width="5" customWidth="1"/></cols>', rows: rows([[{ s: 1, v: 1234.5 }, { s: 1, v: 1234.5 }], [{ s: 1, v: -5 }], [{ s: 1, v: 0 }], [{ s: 2, v: 5 }], [{ s: 3, v: 5 }]]) }], styles }),
    'accounting.xlsx',
    false,
  )
  const cells = await v.page.evaluate(() =>
    [...document.querySelectorAll('.de-cell .de-spread')].map((s) => {
      const cell = s.closest('.de-cell')!.getBoundingClientRect()
      const [a, gap, b] = [...s.children].map((x) => x.getBoundingClientRect())
      return { text: s.textContent, left: Math.round(a.left - cell.left), right: Math.round(cell.right - b.right), gap: gap.width > 10, tall: gap.height > cell.height, with: getComputedStyle(s.children[1], '::before').content.slice(0, 4) }
    }),
  )
  const edge = { left: 3, right: 3, gap: true, tall: false, with: 'none' }
  expect(cells).toEqual([{ text: ' $1,234.50 ', ...edge }, { text: ' $(5.00)', ...edge }, { text: ' $-   ', ...edge }, { text: '5', ...edge, with: '"...' }, { text: '', ...edge, with: '"***' }])
  expect(await v.shown('B1')).toMatch(/^#+$/)
  // the same on paper and in a web page of the sheet
  const page = await v.downloadAs('Web page (current sheet)')
  await v.page.setContent(page.text)
  const paper = await v.page.evaluate(() =>
    [...document.querySelectorAll('td .de-spread')].map((s) => {
      const cell = s.closest('td')!.getBoundingClientRect()
      const [a, b] = [s.firstElementChild!, s.lastElementChild!].map((x) => x.getBoundingClientRect())
      return [s.textContent!.replace(/([.*])\1{4,}/, '$1$1$1'), Math.round(a.left - cell.left) <= 4, Math.round(cell.right - b.right) <= 4, a.right <= b.left + 0.5]
    }),
  )
  expect(paper).toEqual([' $1,234.50 ', ' $(5.00)', ' $-   ', '5...', '***'].map((x) => [x, true, true, true]))
  expect(page.text).toMatch(/<td[^>]*>#+<\/td>/)
  expect(v.errors).toEqual([])
})

test('on paper and in a web page the character is repeated inside the indent and the borders of the cell (#182)', async () => {
  const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="170" formatCode="*.0"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="2"><border/><border><left style="thick"><color rgb="FF000000"/></left><right style="thick"><color rgb="FF000000"/></right></border></borders><cellXfs count="4"><xf/><xf numFmtId="170" applyAlignment="1"><alignment horizontal="right" indent="2"/></xf><xf numFmtId="170" borderId="1"/><xf numFmtId="170" applyAlignment="1"><alignment horizontal="left" indent="3"/></xf></cellXfs></styleSheet>`
  const v = await serve(
    await book({ sheets: [{ name: 'S', head: '<cols><col min="1" max="1" width="16" customWidth="1"/></cols>', rows: rows([[{ s: 1, v: 5 }], [{ s: 2, v: 5 }], [{ s: 3, v: 5 }]]) }], styles }),
    'dots.xlsx',
    false,
  )
  const page = await v.downloadAs('Web page (current sheet)')
  await v.page.setContent(page.text)
  const paper = await v.page.evaluate(() =>
    [...document.querySelectorAll('td .de-spread')].map((s) => {
      const box = s.getBoundingClientRect()
      const [a, b] = [s.firstElementChild!, s.lastElementChild!].map((x) => x.getBoundingClientRect())
      const dot = a.width / Math.max(1, s.firstElementChild!.textContent!.length)
      // the parts fill the room there is, but for less than one more dot
      return [s.textContent!.replace(/\.{9,}/, '…'), a.left >= box.left - 0.5, b.right <= box.right + 0.5, Math.round(b.left - a.right) >= 0, b.left - a.right < dot + 0.5]
    }),
  )
  expect(paper).toEqual(Array.from({ length: 3 }, () => ['…5', true, true, true, true]))
  expect(v.errors).toEqual([])
})
