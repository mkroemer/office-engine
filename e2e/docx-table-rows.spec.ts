/** Exact rows, turned text, hidden rows, lines across and cells apart in the document view (#325) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const cell = (text: string, pr = '') => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${pr}</w:tcPr>${para(text)}</w:tc>`
const row = (cells: string, pr = '') => `<w:tr><w:trPr>${pr}</w:trPr>${cells}</w:tr>`
const tbl = (rows: string, pr = '') => `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/>${pr}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`
const src = async (body: string) => `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')}`
const LONG = 'many words '.repeat(40)
const line = (s: string) => `<w:${s} w:val="single" w:sz="8" w:color="FF0000"/>`

const BODY =
  tbl(
    row(cell(LONG) + cell('cut'), '<w:trHeight w:val="600" w:hRule="exact"/>') +
      row(cell('Going up', '<w:textDirection w:val="btLr"/>') + cell('Going down', '<w:textDirection w:val="tbRl"/>')) +
      row(cell('secret') + cell('row'), '<w:hidden/>') +
      row(cell('last', `<w:tcBorders>${line('tl2br')}</w:tcBorders>`) + cell('cell')),
  ) + para('after')

test('rows are as high as the file says, turned text stands, a hidden row is not there (#325)', async () => {
  const v = await viewer({ src: await src(BODY), name: 'case.docx', editable: true })
  await v.page.locator('.de-page .de-turn-rl').waitFor()
  const rows = await v.page.evaluate(() => [...document.querySelectorAll('.de-page tr')].map((r) => (r.getBoundingClientRect().height * 266.67) / r.closest('table')!.getBoundingClientRect().width))
  expect(Math.abs(rows[0] - 40)).toBeLessThan(2)
  expect(rows[1]).toBeGreaterThan(30)
  expect(rows[2]).toBe(0)
  const turned = await v.page.evaluate(() => ['up', 'down'].map((w) => {
    const r = [...document.querySelectorAll('.de-page .de-turn')].find((e) => e.textContent!.includes(w))!.firstElementChild!.getBoundingClientRect()
    return r.height > r.width
  }))
  expect(turned).toEqual([true, true])
  expect(await v.page.locator('.de-page td').filter({ hasText: 'last' }).evaluate((e) => getComputedStyle(e).backgroundImage)).toContain('linear-gradient')
  // (Tab from the cell before the hidden row, then what is typed)
  await v.selectText('Going down', 'end')
  await v.page.keyboard.type(' far')
  await v.page.waitForFunction(() => document.querySelector('.de-page .de-turn-rl')?.textContent?.includes('Going down far'))
  await v.page.keyboard.press('Tab')
  await v.page.keyboard.type('typed')
  await v.page.waitForFunction(() => [...document.querySelectorAll('.de-page tr')].pop()?.textContent?.startsWith('typed'))
  // (Find does not go to what is not shown)
  await v.page.keyboard.press('ControlOrMeta+f')
  await v.page.locator('.de-find input').first().fill('secret')
  await v.page.waitForFunction(() => document.querySelector('.de-find-count')?.textContent === '0 / 0')
  expect(v.errors).toEqual([])
})

test('cells that stand apart have room between them, and the table its lines (#325)', async () => {
  const lines = `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(line).join('')}</w:tblBorders>`
  const v = await viewer({ src: await src(tbl(row(cell('a') + cell('b')) + row(cell('c') + cell('d')), `<w:tblCellSpacing w:w="75" w:type="dxa"/>${lines}`) + para('after')), name: 'case.docx' })
  await v.page.locator('.de-page .de-tbl').waitFor()
  const g = await v.page.evaluate(() => {
    const t = document.querySelector('.de-page .de-tbl') as HTMLElement
    // (the page is as wide as the window lets it: measured in the width of the table's two columns)
    const zoom = t.getBoundingClientRect().width / 266.67
    const [a, b, c] = [...t.querySelectorAll('td')].map((e) => e.getBoundingClientRect())
    return { across: (b.left - a.right) / zoom, down: (c.top - a.bottom) / zoom, line: getComputedStyle(t).borderTopColor }
  })
  expect(Math.abs(g.across - 10)).toBeLessThan(1)
  expect(Math.abs(g.down - 10)).toBeLessThan(1)
  expect(g.line).toBe('rgb(255, 0, 0)')
})

test('in a right-to-left table too, its lines and columns the other way round (#325)', async () => {
  const lines = `<w:tblBorders>${line('left')}<w:right w:val="single" w:sz="8" w:color="0000FF"/></w:tblBorders>`
  const v = await viewer({ src: await src(tbl(row(cell('a', '<w:textDirection w:val="btLr"/>') + cell('b')) + row(cell('h') + cell('i'), '<w:hidden/>') + row(cell('c') + cell('d')), `<w:bidiVisual/><w:tblCellSpacing w:w="75" w:type="dxa"/>${lines}`) + para('after')), name: 'case.docx' })
  await v.page.locator('.de-page .de-tbl').waitFor()
  const g = await v.page.evaluate(() => {
    const t = document.querySelector('.de-page .de-tbl') as HTMLElement
    const box = t.getBoundingClientRect()
    const zoom = box.width / 266.67
    const [a, b, h] = [...t.querySelectorAll('td')].map((e) => e.getBoundingClientRect())
    const s = getComputedStyle(t)
    return { across: (a.left - b.right) / zoom, edge: (box.right - a.right) / zoom, hidden: h.height, right: s.borderRightColor, left: s.borderLeftColor }
  })
  expect(Math.abs(g.across - 10)).toBeLessThan(1)
  expect(Math.abs(g.edge - 10)).toBeLessThan(3)
  expect([g.hidden, g.right, g.left]).toEqual([0, 'rgb(255, 0, 0)', 'rgb(0, 0, 255)'])
})

const THREE = tbl(row(cell('aa') + cell('bb')) + row(cell('hid1') + cell('hid2'), '<w:hidden/>') + row(cell('cc') + cell('dd')) + row(cell('low1') + cell('low2'), '<w:hidden/>')) + para('after')
const edited = async (body = THREE) => {
  const v = await viewer({ src: await src(body), name: 'case.docx', editable: true })
  await v.page.locator('.de-page td').first().waitFor({ state: 'attached' })
  /** what each row holds, '#' before one that is not on the page; waited for */
  const rows = (now: string[]) =>
    v.page.waitForFunction((want) => [...document.querySelectorAll<HTMLTableRowElement>('.de-page tr')].map((r) => (r.getClientRects().length ? '' : '#') + [...r.cells].map((c) => c.innerText.replace(/\u200b/g, '').trim()).join(' ')).join(';') === want, now.join(';'))
  return { v, rows }
}

test('Delete row beside a hidden row: what is typed next is seen; undone, all is back (#325)', async () => {
  const { v, rows } = await edited()
  await v.selectText('aa', 'end')
  await v.pick('Table', 'Delete row')
  await rows(['#hid1 hid2', 'cc dd', '#low1 low2'])
  await v.page.keyboard.type('new ')
  await rows(['#hid1 hid2', 'new cc dd', '#low1 low2'])
  await v.pick('Table', 'Delete row')
  await rows(['#hid1 hid2', '#low1 low2'])
  await v.page.keyboard.type('out ')
  await v.page.waitForFunction(() => document.querySelector('.de-page')?.textContent?.includes('out after'))
  for (let i = 0; i < 4; i++) await v.page.keyboard.press('ControlOrMeta+z')
  await rows(['aa bb', '#hid1 hid2', 'cc dd', '#low1 low2'])
  expect(v.errors).toEqual([])
})

test('cells pasted beside a hidden row are all seen, and → leaves the table after the last row shown (#325)', async () => {
  const { v, rows } = await edited()
  await v.selectText('aa', 'start')
  await v.page.evaluate(() => {
    const data = new DataTransfer()
    data.setData('text/html', '<table><tr><td>1</td><td>2</td></tr><tr><td>3</td><td>4</td></tr><tr><td>5</td><td>6</td></tr></table>')
    document.querySelector('.de-page td [data-pa]')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: data, bubbles: true, cancelable: true }))
  })
  await rows(['1 2', '#hid1 hid2', '3 4', '5 6', '#low1 low2'])
  await v.selectText('6', 'end')
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.type('out ')
  await v.page.waitForFunction(() => document.querySelector('.de-page')?.textContent?.includes('out after'))
  expect(v.errors).toEqual([])
})

test('a drag over a hidden row: merged, the cell has what was selected; the keys go past it (#325)', async () => {
  const { v, rows } = await edited()
  const box = async (t: string) => (await v.page.locator('.de-page td', { hasText: t }).boundingBox())!
  const [a, c] = [await box('aa'), await box('cc')]
  await v.page.mouse.move(a.x + 8, a.y + a.height / 2)
  await v.page.mouse.down()
  await v.page.mouse.move(c.x + c.width / 2, c.y + c.height / 2, { steps: 8 })
  await v.page.mouse.up()
  await v.page.waitForFunction(() => document.querySelectorAll('.de-cell-sel').length === 2)
  await v.btn('Merge cells').click()
  await v.page.waitForFunction(() => document.querySelector<HTMLTableCellElement>('.de-page td')?.rowSpan === 2)
  await rows(['aa\ncc bb', '#hid2', 'dd', '#low1 low2'])
  await v.page.keyboard.press('ControlOrMeta+z')
  await rows(['aa bb', '#hid1 hid2', 'cc dd', '#low1 low2'])
  await v.selectText('bb', 'end')
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.type('x')
  await rows(['aa bb', '#hid1 hid2', 'xcc dd', '#low1 low2'])
  await v.page.keyboard.press('Shift+Tab')
  await v.page.keyboard.type('y')
  await rows(['aa y', '#hid1 hid2', 'xcc dd', '#low1 low2'])
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForFunction(() => !document.querySelector('.de-page tr'))
  expect(v.errors).toEqual([])
})

test('a picture dropped where there is no text goes to text that is seen (#325)', async () => {
  const v = await viewer({ src: await src(para('top') + THREE + '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'), name: 'case.docx', editable: true })
  await v.page.locator('.de-page td').first().waitFor()
  await v.page.evaluate(async () => {
    const pages = [...document.querySelectorAll('.de-page')]
    // (the empty lower half of the first page, its text far above the window)
    let sc = pages[0].parentElement!
    while (!/auto|scroll/.test(getComputedStyle(sc).overflowY)) sc = sc.parentElement!
    sc.scrollTop += pages[0].getBoundingClientRect().bottom - sc.getBoundingClientRect().top - 260
    await new Promise((r) => setTimeout(r, 100))
    const c = document.createElement('canvas')
    c.width = c.height = 8
    const data = new DataTransfer()
    data.items.add(new File([await new Promise<Blob>((r) => c.toBlob((b) => r(b!)))], 'a.png', { type: 'image/png' }))
    const r = pages[0].getBoundingClientRect()
    pages[0].dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, composed: true, clientX: r.left + r.width / 2, clientY: sc.getBoundingClientRect().top + 60, dataTransfer: data }))
  })
  await v.page.locator('.de-page [data-pa] img').first().waitFor()
  expect(await v.page.locator('.de-page td img').count()).toBe(0)
  expect(v.errors).toEqual([])
})
