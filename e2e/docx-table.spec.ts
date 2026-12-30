import { describe, expect, test } from 'bun:test'
import type { Paragraph, Table } from '../src/core/docx/types'
import { gridOf } from '../src/react/docx/tables'
import { wordDocx } from '../test/comments-builder'
import { docxBlocks, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async () => {
  const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  return v
}

/** a mouse drag from the middle of one table cell's text to another's */
async function dragCells(v: Viewer, from: string, to: string) {
  const td = (t: string) => v.page.locator('.de-pages td', { hasText: new RegExp(`^${t}$`) }).first()
  await td(from).scrollIntoViewIfNeeded()
  const a = (await td(from).boundingBox())!
  const b = (await td(to).boundingBox())!
  await v.page.mouse.move(a.x + 8, a.y + a.height / 2)
  await v.page.mouse.down()
  await v.page.mouse.move(b.x + b.width / 2, b.y + b.height / 2, { steps: 8 })
  await v.page.mouse.up()
  await v.page.waitForTimeout(150)
}

const savedTable = async (v: Viewer) => (await docxBlocks((await v.save()).bytes)).find((b): b is Table => b.t === 'tbl')!

describe('docx table formatting', () => {
  test('select cells by dragging, merge them, undo, unmerge', async () => {
    const v = await open()
    await dragCells(v, 'North', '140')
    expect(await v.page.locator('.de-pages td.de-cell-sel').count()).toBe(3)
    expect(await v.btn('Merge cells').isEnabled()).toBe(true)
    await v.btn('Merge cells').click()
    await v.page.waitForTimeout(200)
    expect(await v.page.locator('.de-pages td[colspan="3"]').count()).toBe(2) // + the file's merged footer
    let t = await savedTable(v)
    expect(t.rows[1].cells[0].colSpan).toBe(3)
    expect(t.rows[1].cells[0].blocks.map((p) => (p.t === 'p' ? p.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') : ''))).toEqual(['North', '120', '140'])

    // caret in the merged cell: the same button splits it
    await v.selectText('North', 'end')
    expect(await v.btn('Unmerge cells').isEnabled()).toBe(true)
    await v.btn('Unmerge cells').click()
    await v.page.waitForTimeout(200)
    t = await savedTable(v)
    expect(t.rows[1].cells.length).toBe(4)

    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(250)
    t = await savedTable(v)
    expect(t.rows[1].cells.map((c) => c.colSpan)).toEqual([1, 1, 1, 1])
    expect(v.errors).toEqual([])
  })

  test('vertical merge down a column', async () => {
    const v = await open()
    await dragCells(v, '120', '132')
    await v.btn('Merge cells').click()
    await v.page.waitForTimeout(200)
    const t = await savedTable(v)
    const g = gridOf(t).at(3, 1)!
    expect(g.ri).toBe(1)
    expect(g.cell.rowSpan).toBe(3)
    expect(v.errors).toEqual([])
  })

  test('cell color, borders and vertical alignment are saved', async () => {
    const v = await open()
    await dragCells(v, 'South', '110')
    await v.btn('Cell color').click()
    const sw = v.page.locator('.de-tb-color .de-tb-grid button[data-color]').nth(3)
    const color = (await sw.getAttribute('data-color'))!.toLowerCase()
    await sw.click()
    await v.page.waitForTimeout(150)

    await dragCells(v, 'South', '110')
    await v.btn('Cell borders').click()
    await v.page.locator('button[aria-label="Outer borders"]').click()
    await v.page.waitForTimeout(150)

    await v.selectText('South', 'end')
    await v.pick('Vertical align', 'Middle')
    await v.page.waitForTimeout(150)

    const t = await savedTable(v)
    const row = t.rows[2]
    expect(row.cells.slice(0, 3).map((c) => c.shd)).toEqual([color, color, color])
    expect(row.cells[3].shd).not.toBe(color)
    expect(row.cells[0].borders.l).toBe('0.5pt solid #000000')
    expect(row.cells[2].borders.r).toBe('0.5pt solid #000000')
    expect(row.cells[0].vAlign).toBe('middle')
    expect(v.errors).toEqual([])
  })

  test('dragging a column edge resizes the columns', async () => {
    const v = await open()
    await v.selectText('Region', 'end')
    const before = (await savedTable(v)).cols
    const h = v.page.locator('.de-col-resize').first()
    await h.scrollIntoViewIfNeeded()
    const box = (await h.boundingBox())!
    await v.page.mouse.move(box.x + box.width / 2, box.y + 20)
    await v.page.mouse.down()
    await v.page.mouse.move(box.x + box.width / 2 + 60, box.y + 20, { steps: 6 })
    await v.page.mouse.up()
    await v.page.waitForTimeout(200)
    const after = (await savedTable(v)).cols
    expect(after[0]).toBeGreaterThan(before[0] + 20)
    expect(after[1]).toBeLessThan(before[1] - 20)
    expect(after.reduce((a, b) => a + b, 0)).toBeCloseTo(before.reduce((a, b) => a + b, 0), 0)
    expect(v.errors).toEqual([])
  })

  test('a list in a table inserted this session is shown and can be taken away again (#27)', async () => {
    const v = await open()
    await v.selectText('Quarterly Report', 'end')
    await v.btn('Insert table').click()
    // 2 × 2: 8 cells per picker row
    await v.page.locator('.de-gridpick button').nth(8 + 1).click()
    await v.page.waitForTimeout(300)
    await v.page.keyboard.insertText('Item')
    await v.page.waitForTimeout(200)
    const bullets = v.btn('Bulleted list')
    const pressed = v.page.locator('button[aria-label^="Bulleted list"][aria-pressed="true"]')
    const marker = v.page.locator('.de-pages td', { hasText: 'Item' }).locator('.de-marker')
    const itemPara = async () => {
      const t = (await docxBlocks((await v.save()).bytes)).find((b): b is Table => b.t === 'tbl' && b.rows[0].cells[0].blocks.some((p) => p.t === 'p' && paraText(p) === 'Item'))!
      return t.rows[0].cells[0].blocks[0] as Paragraph
    }

    await bullets.click()
    await pressed.waitFor()
    await marker.waitFor()
    expect((await marker.textContent())?.trim()).toBe('•')
    let p = await itemPara()
    expect(p.lst).toBe('bullet')
    expect(p.marker?.text).toBe('•')

    // saving moved the focus to the Save button: caret back in the cell, then the same button takes the list away
    await v.selectText('Item', 'end')
    await pressed.waitFor()
    await bullets.click()
    await pressed.waitFor({ state: 'hidden' })
    await marker.waitFor({ state: 'detached' })
    p = await itemPara()
    expect(p.lst).toBeUndefined()
    expect(p.marker).toBeUndefined()
    expect(v.errors).toEqual([])
  })
})

describe('typing in a long table (#458)', () => {
  const ROWS = 200
  const p = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`
  const cell = (t: string, merge = '') => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${merge}</w:tcPr>${p(t)}</w:tc>`
  const rows = Array.from({ length: ROWS }, (_, i) => {
    // a header row, and a cell merged over rows 20 to 22
    const merge = i === 20 ? '<w:vMerge w:val="restart"/>' : i === 21 || i === 22 ? '<w:vMerge/>' : ''
    return `<w:tr>${i ? '' : '<w:trPr><w:tblHeader/></w:trPr>'}${cell(i === 21 || i === 22 ? '' : `a${i}.`, merge)}${cell(`b${i}.`)}</w:tr>`
  }).join('')
  const table = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblBorders><w:insideH w:val="single" w:sz="8"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`

  const load = async (v: Viewer, bytes: Buffer) => {
    const n = (await v.events('load')).length
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'long.docx' }), bytes.toString('base64'))
    await v.waitEvent('load', n + 1)
    await v.page.waitForFunction(() => document.querySelector('.de-pages')!.textContent!.includes('a0.') && !document.querySelector('.de-page-skeleton'))
    await v.page.waitForTimeout(300)
  }
  /** the height of each page in view, and the rows on it */
  const pages = (v: Viewer) =>
    v.page.evaluate(() =>
      [...document.querySelectorAll<HTMLElement>('.de-pages .de-page')].map((pg) => [pg.dataset.page, Math.round(parseFloat(pg.style.height)), [...pg.querySelectorAll('tr')].map((tr) => tr.textContent)]),
    )

  test('a key measures the rows it changes, and the pages are cut as on opening the saved file', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await load(v, Buffer.from(await (await wordDocx({ body: () => p('before') + table })).arrayBuffer()))
    await v.page.evaluate(() => {
      const w = window as unknown as { __rows: number }
      w.__rows = 0
      new MutationObserver((list) => {
        for (const m of list)
          for (const n of m.addedNodes) {
            if (!(n instanceof HTMLElement) || !(n.closest('.de-measure') || n.matches('.de-measure'))) continue
            w.__rows += n.querySelectorAll('tr').length + (n.matches('tr') ? 1 : 0)
          }
      }).observe(document.querySelector('.de-pages')!.parentElement!, { childList: true, subtree: true })
    })
    const measured = () => v.page.evaluate(() => (window as unknown as { __rows: number }).__rows)
    const shows = (text: string) => v.page.waitForFunction((t) => document.querySelector('.de-pages')!.textContent!.includes(t), text)

    // a letter in a cell: its row and one on each side
    await v.selectText('b5.', 'end')
    await v.page.keyboard.type('x')
    await shows('b5.x')
    expect(await measured()).toBeGreaterThan(0)
    expect(await measured()).toBeLessThanOrEqual(3)

    // a letter beside the table: no row
    await v.page.evaluate(() => ((window as unknown as { __rows: number }).__rows = 0))
    await v.selectText('before', 'end')
    await v.page.keyboard.type('y')
    await shows('beforey')
    await v.page.waitForTimeout(200)
    expect(await measured()).toBe(0)

    // rows that grow, one of them joined by a merged cell: the pages move as they would
    await v.selectText('b3.', 'end')
    for (let i = 0; i < 3; i++) await v.page.keyboard.press('Enter')
    await v.page.keyboard.type('more')
    await v.selectText('a20.', 'end')
    for (let i = 0; i < 9; i++) await v.page.keyboard.press('Enter')
    await v.page.keyboard.type('tall')
    await shows('tall')
    await v.page.waitForTimeout(500)
    expect(await measured()).toBeLessThan(ROWS)
    const edited = await pages(v)
    await load(v, (await v.save()).bytes)
    expect(edited).toEqual(await pages(v))
    expect(v.errors).toEqual([])
  })
})
