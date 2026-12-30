/** what a paste from another spreadsheet keeps, and what Copy gives it (#620, #362) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { openFile, useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

useBrowser()

/** a saved file, as the engine reads it again */
async function reread(saved: { bytes: Buffer }) {
  const { engine, merges } = await xlsxSheet(saved.bytes)
  const { info } = await openFile(saved.bytes)
  const clip: any = await engine.call('xlsx.copy', [0, { r0: 0, c0: 0, r1: 9, c1: 5 }])
  const at = (ref: string) => {
    const [, col, row] = /^([A-Z])(\d+)$/.exec(ref)!
    return clip.cells[Number(row) - 1]?.[col.charCodeAt(0) - 65]
  }
  const ref = (r: number, c: number) => `${String.fromCharCode(65 + c)}${r + 1}`
  return {
    v: (r: string) => at(r)?.[1],
    type: (r: string) => at(r)?.[0],
    css: (r: string) => info.xlsx!.styles[at(r)?.[2] ?? 0],
    format: (r: string) => info.xlsx!.formats[at(r)?.[2] ?? 0],
    link: (r: string) => at(r)?.[5]?.link,
    merges: merges.map((m) => `${ref(m.r0, m.c0)}:${ref(m.r1, m.c1)}`).sort(),
  }
}

const open = async (locale?: string) => {
  const blob = await book({ sheets: [{ name: 'S', rows: rows([['a']]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true, onSave: true, ...(locale ? { locale } : {}) })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
const paste = (v: Viewer, html: string, text: string) =>
  v.page.evaluate(
    ([html, text]) => {
      const dt = new DataTransfer()
      dt.setData('text/html', html)
      dt.setData('text/plain', text)
      document.activeElement!.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }))
    },
    [html, text],
  )
/** Ctrl+C answered by the event, as the clipboard gets it */
const copied = (v: Viewer) =>
  v.page.evaluate(() => {
    const dt = new DataTransfer()
    document.activeElement!.dispatchEvent(new ClipboardEvent('copy', { clipboardData: dt, bubbles: true, cancelable: true }))
    return { html: dt.getData('text/html'), text: dt.getData('text/plain') }
  })

// as Google Sheets writes its clipboard: the value and the number format in attributes, the look in style=
const json = (o: object) => JSON.stringify(o).replace(/"/g, '&quot;')
const value = (n: 2 | 3, v: unknown) => `data-sheets-value="${json({ 1: n, [n]: v })}"`
const GOOGLE = `<meta charset="utf-8"><google-sheets-html-origin><style type="text/css">td {border: 1px solid #cccccc;}</style><table xmlns="http://www.w3.org/1999/xhtml" cellspacing="0" cellpadding="0" dir="ltr" border="1"><tbody>
<tr><td style="font-weight:bold;background-color:#ffff00;text-align:center;" colspan="2" ${value(2, 'Head')}>Head</td><td rowspan="2" style="border-bottom:1px solid #000000;" ${value(2, 'tall')}><a href="https://example.com/">tall</a></td></tr>
<tr><td ${value(2, '00123')}>00123</td><td ${value(2, '0912345678')}>0912345678</td></tr>
<tr><td ${value(3, 1500000)}>1.500.000</td><td ${value(3, 0.125)} data-sheets-numberformat="${json({ 1: 3, 2: '0.0%', 3: 1 })}">12,5%</td><td ${value(3, 7)}>7</td></tr>
</tbody></table>`
const GOOGLE_TEXT = 'Head\t\ttall\n00123\t0912345678\t\n1.500.000\t12,5%\t7'

// as Excel writes it: its rules in a <style>, the number format as mso-number-format, the value in x:num
const EXCEL = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style>
td {mso-number-format:General; border:none;}
.xl65 {mso-number-format:"\\@";}
.xl66 {mso-number-format:"\\#\\,\\#\\#0\\.00"; font-style:italic; color:red; background:#FFF2CC; border:.5pt solid windowtext;}
</style></head><body><table border=0><tr><td class=xl65>00123</td><td class=xl66 x:num="1234.5">1.234,50</td><td x:bool="TRUE">WAHR</td></tr></table></body></html>`

for (const locale of [undefined, 'vi-VN', 'de-DE']) {
  test(`a paste from Google Sheets keeps text as text and numbers as their values (${locale ?? 'the locale of the browser'})`, async () => {
    const v = await open(locale)
    await v.clickCell('A3')
    await paste(v, GOOGLE, GOOGLE_TEXT)
    await v.waitShown('A4', '00123')
    const saved = await v.save()
    const sheet = await reread(saved)
    expect(['A4', 'B4', 'A5', 'B5', 'C5'].map(sheet.v)).toEqual(['00123', '0912345678', 1500000, 0.125, 7])
    expect(v.errors).toEqual([])
  })
}

test('a pasted table keeps its look, its merged cells and its links, as one step', async () => {
  const v = await open()
  await v.clickCell('A3')
  await paste(v, GOOGLE, GOOGLE_TEXT)
  await v.waitShown('A4', '00123')
  const sheet = await reread(await v.save())
  expect(sheet.merges).toEqual(['A3:B3', 'C3:C4'])
  expect(sheet.css('A3')).toMatchObject({ fontWeight: 700, textAlign: 'center', background: '#ffff00' })
  expect(sheet.css('C3').borderBottom).toContain('#000000')
  // (the grid lines of the other program's table are no borders)
  expect(sheet.css('A4').borderTop).toBeUndefined()
  expect(JSON.stringify(sheet.link('C3'))).toContain('https://example.com/')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.waitShown('A4', '')
  expect(v.errors).toEqual([])
})

test('a paste from Excel reads its number formats, its values and its rules', async () => {
  const v = await open('de-DE')
  await v.clickCell('A3')
  await paste(v, EXCEL, '00123\t1.234,50\tWAHR')
  await v.waitShown('A3', '00123')
  await v.waitShown('B3', '1.234,50')
  const sheet = await reread(await v.save())
  expect(['A3', 'B3', 'C3'].map(sheet.v)).toEqual(['00123', 1234.5, 1])
  // (a boolean, not the word the German program shows)
  expect(sheet.type('C3')).toBe(3)
  expect([sheet.format('A3'), sheet.format('B3')]).toEqual(['@', '#,##0.00'])
  expect(sheet.css('B3')).toMatchObject({ fontStyle: 'italic', color: '#ff0000', background: '#fff2cc' })
  expect(sheet.css('B3').borderLeft).toContain('solid')
  expect(v.errors).toEqual([])
})

test('Copy gives a table with the formats, and a paste of it in another viewer has them', async () => {
  const v = await open()
  await v.clickCell('A3')
  await paste(v, GOOGLE, GOOGLE_TEXT)
  await v.waitShown('A4', '00123')
  await v.selectRange('A3', 'C5')
  const clip = await copied(v)
  expect(clip.html).toContain('<table')
  expect(clip.html).toContain('colspan="2"')
  expect(clip.html).toContain('rowspan="2"')
  expect(clip.html).toContain('font-weight:700')
  expect(clip.html).toContain('background:#ffff00')
  expect(clip.html).toContain('x:str')

  const w = await open()
  await w.clickCell('B2')
  await paste(w, clip.html, clip.text)
  await w.waitShown('B3', '00123')
  const sheet = await reread(await w.save())
  expect(['B3', 'C3'].map(sheet.v)).toEqual(['00123', '0912345678'])
  expect(sheet.merges).toEqual(['B2:C2', 'D2:D3'])
  expect(sheet.css('B2')).toMatchObject({ fontWeight: 700, background: '#ffff00' })
  expect(w.errors).toEqual([])
})

test('cells that are read for the copy, past those at hand, go to the clipboard with their formats too', async () => {
  const blob = await book({ sheets: [{ name: 'S', rows: rows(Array.from({ length: 2100 }, (_, i) => (i === 0 ? ['head'] : i === 2099 ? ['last'] : []))) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true })
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  await v.page.locator('.de-ebar').waitFor()
  await v.clickCell('A1')
  await v.page.keyboard.press('ControlOrMeta+b')
  await v.page.locator('.de-head-c', { hasText: /^A$/ }).click()
  await v.page.keyboard.press('ControlOrMeta+c')
  // (the clipboard is written meanwhile: a read of it can be cut off)
  const html = () =>
    v.page.evaluate(async () => {
      try {
        const [item] = await navigator.clipboard.read()
        return item.types.includes('text/html') ? await (await item.getType('text/html')).text() : ''
      } catch {
        return ''
      }
    })
  let got = ''
  for (const until = Date.now() + 15_000; !got.includes('<table') && Date.now() < until; await Bun.sleep(100)) got = await html()
  expect(got).toContain('<table')
  expect(got).toContain('x:str')
  expect(got).toMatch(/font-weight:\s*(700|bold)/)
  expect(v.errors).toEqual([])
})

test('one Excel cell fills a selection that holds merged cells', async () => {
  const sheet = await book({ sheets: [{ name: 'S', rows: rows([['a']]), tail: '<mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells>' }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await sheet.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  await v.selectRange('A2', 'B3')
  await paste(v, '<table xmlns:x="urn:schemas-microsoft-com:office:excel"><tr><td x:num>7</td></tr></table>', '7')
  await v.waitShown('B3', '7')
  const saved = await v.save()
  const got = await reread(saved)
  expect([got.v('A2'), got.v('A3'), got.v('B3')]).toEqual([7, 7, 7])
  expect(got.merges).toEqual(['A2:B2'])
})

test('a table with more merged cells than one step takes says so', async () => {
  const v = await open()
  await v.clickCell('A3')
  await paste(v, `<table>${'<tr><td colspan="2">m</td></tr>'.repeat(120)}</table>`, '')
  await v.page.getByText('Only the first 99 merged cells').waitFor()
})

test('a paste from LibreOffice takes its values and the formats it writes in en-US', async () => {
  const v = await open('de-DE')
  await v.clickCell('A3')
  await paste(v, '<table><tr><td sdval="1500.5" sdnum="1031;1033;#,##0.00">1.500,50</td><td sdval="1" sdnum="1033;0;BOOLEAN">WAHR</td><td sdval="12.5" sdnum="1031;0;#.##0,00">12,50</td><td sdnum="1033;0;@">007</td></tr></table>', '')
  await v.waitShown('D3', '007')
  const got = await reread(await v.save())
  expect([got.v('A3'), got.v('B3'), got.v('C3'), got.v('D3')]).toEqual([1500.5, 1, 12.5, '007'])
  expect([got.format('A3'), got.type('B3'), got.type('D3')]).toEqual(['#,##0.00', 3, 2])
})
