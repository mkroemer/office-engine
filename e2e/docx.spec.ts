import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { parasToDocx } from '../src/core/convert'
import { BlobSource } from '../src/core/source'
import type { Paragraph } from '../src/core/docx/types'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para, table } from '../test/docx-builder'
import { problems } from '../test/docx-valid'
import { docxBlocks, docxParas, paraText, PNG, runsOf, SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const open = async () => {
  const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
const INTRO = 'This document shows '
const mainXml = async (bytes: Uint8Array) => (await ZipArchive.open(new BlobSource(new Blob([bytes as BlobPart])))).text('word/document.xml')

describe('docx editing', () => {
  test('typing, dirty state and save', async () => {
    const v = await open()
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.type(' 2026')
    await v.page.waitForTimeout(200)
    expect(await v.pagesText()).toContain('Quarterly Report 2026')
    expect((await v.events('dirty')).at(-1)?.dirty).toBe(true)
    expect(await v.barButton('Save').getAttribute('class')).toContain('de-save-dirty')

    const saved = await v.save()
    expect(saved.name).toBe('sample.docx')
    const paras = await docxParas(saved.bytes)
    expect(paras.some((p) => paraText(p) === 'Quarterly Report 2026')).toBe(true)
    expect((await v.events('dirty')).at(-1)?.dirty).toBe(false)
    expect(v.errors).toEqual([])
  })

  test('Enter splits a paragraph, Backspace joins it back', async () => {
    const v = await open()
    await v.selectText('Quarterly', 'end')
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(200)
    let paras = await docxParas((await v.save()).bytes)
    expect(paras.some((p) => paraText(p) === 'Quarterly')).toBe(true)
    // saving moved the focus to the Save button: caret back to the start of the second half
    await v.selectText(' Report', 'start')
    await v.page.keyboard.press('Backspace')
    await v.page.waitForTimeout(200)
    paras = await docxParas((await v.save()).bytes)
    expect(paras.some((p) => paraText(p) === 'Quarterly Report')).toBe(true)
  })

  test('bold, italic, underline, strike from the toolbar and shortcuts', async () => {
    const v = await open()
    await v.selectText('document')
    await v.btn('Bold').click()
    await v.selectText('shows')
    await v.page.keyboard.press('ControlOrMeta+i')
    await v.selectText('Visit')
    await v.btn('Underline').click()
    await v.selectText('This')
    await v.btn('Strikethrough').click()
    await v.page.waitForTimeout(200)
    const p = (await docxParas((await v.save()).bytes)).find((x) => paraText(x).startsWith('This document'))!
    const look = (t: string) => runsOf(p).find((r) => r.text.includes(t))!.s
    expect(look('document').b).toBe(true)
    expect(look('shows').i).toBe(true)
    expect(look('Visit').u).toBe('single')
    expect(look('This').strike).toBe(true)
  })

  test('undo / redo', async () => {
    const v = await open()
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.type('!!')
    await v.page.waitForTimeout(150)
    expect(await v.pagesText()).toContain('Quarterly Report!!')
    await v.btn('Undo').click()
    await v.page.waitForTimeout(150)
    expect(await v.pagesText()).not.toContain('Quarterly Report!!')
    await v.btn('Redo').click()
    await v.page.waitForTimeout(150)
    expect(await v.pagesText()).toContain('Quarterly Report!!')
  })

  test('paragraph style, lists, alignment', async () => {
    const v = await open()
    await v.selectText(INTRO, 'start')
    await v.pick('Paragraph style', 'Heading 2')
    await v.page.waitForTimeout(200)
    let p = (await docxParas((await v.save()).bytes)).find((x) => paraText(x).startsWith('This document'))!
    expect(p.ps.outline).toBe(1)

    await v.selectText(INTRO, 'start')
    await v.btn('Bulleted list').click()
    await v.btn('Center').click()
    await v.page.waitForTimeout(200)
    p = (await docxParas((await v.save()).bytes)).find((x) => paraText(x).startsWith('This document'))!
    expect(p.marker?.text).toBe('•')
    expect(p.ps.align).toBe('center')

    await v.btn('Numbered list').click()
    await v.page.waitForTimeout(200)
    p = (await docxParas((await v.save()).bytes)).find((x) => paraText(x).startsWith('This document'))!
    expect(p.marker?.text).toMatch(/^1[.)]$/)
  })

  test('removing bullets refreshes the toolbar without reselection (#19)', async () => {
    const v = await open()
    await v.selectText('document')
    const bullets = v.btn('Bulleted list')
    const active = v.page.locator('button[aria-label^="Bulleted list"][aria-pressed="true"]')
    await bullets.click()
    await active.waitFor()
    await bullets.click()
    await active.waitFor({ state: 'hidden' })
    expect(await bullets.getAttribute('aria-pressed')).toBe('false')
    const p = (await docxParas((await v.save()).bytes)).find((x) => paraText(x).startsWith('This document'))!
    expect(p.lst).toBeUndefined()
    expect(p.marker).toBeUndefined()
    expect(v.errors).toEqual([])
  })

  test('text and highlight colors', async () => {
    const v = await open()
    await v.selectText('document')
    await v.btn('Text color').click()
    await v.page.locator('.de-tb-pop .de-tb-grid button[data-color="#ff0000"]').click()
    await v.selectText('shows')
    await v.btn('Highlight color').click()
    await v.page.locator('.de-tb-pop .de-tb-grid button[data-color="#ffff00"]').click()
    await v.page.waitForTimeout(200)
    const p = (await docxParas((await v.save()).bytes)).find((x) => paraText(x).startsWith('This document'))!
    expect(runsOf(p).find((r) => r.text.includes('document'))!.s.color).toBe('#ff0000')
    expect(runsOf(p).find((r) => r.text.includes('shows'))!.s.hl).toBe('#ffff00')
  })

  test('font and size', async () => {
    const v = await open()
    const orig = runsOf((await docxParas(readFileSync(`${SAMPLES}/sample.docx`))).find((x) => paraText(x).startsWith('This document'))!).find((x) => x.text.includes('document'))!.s.sz ?? 11
    await v.selectText('document')
    await v.pick('Font', 'Georgia')
    await v.selectText('document')
    await v.btn('Increase font size').click()
    await v.page.waitForTimeout(200)
    const p = (await docxParas((await v.save()).bytes)).find((x) => paraText(x).startsWith('This document'))!
    const r = runsOf(p).find((x) => x.text.includes('document'))!
    expect(r.s.font).toContain('Georgia')
    expect(r.s.sz).toBe(Math.floor(orig) + 1)
  })

  test('insert link (dialog)', async () => {
    const v = await open()
    await v.selectText('document')
    await v.page.keyboard.press('ControlOrMeta+k')
    await v.page.locator('.de-dialog input').fill('https://example.org/docs')
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(200)
    const p = (await docxParas((await v.save()).bytes)).find((x) => paraText(x).startsWith('This document'))!
    expect(runsOf(p).find((r) => r.text.includes('document'))!.href).toBe('https://example.org/docs')
  })

  test('insert table', async () => {
    const v = await open()
    const before = (await docxBlocks((await v.save()).bytes)).filter((b) => b.t === 'tbl').length
    await v.selectText('Quarterly Report', 'end')
    await v.btn('Insert table').click()
    // 3 columns × 2 rows: 8 cells per picker row
    await v.page.locator('.de-gridpick button').nth(8 + 2).click()
    await v.page.waitForTimeout(300)
    const tables = (await docxBlocks((await v.save()).bytes)).filter((b) => b.t === 'tbl')
    expect(tables.length).toBe(before + 1)
    const added = tables.find((t) => t.t === 'tbl' && t.rows.length === 2 && t.rows[0].cells.length === 3)
    expect(added).toBeTruthy()
  })

  test('insert image from a file', async () => {
    const v = await open()
    const imgs = await v.page.locator('.de-pages img').count()
    await v.selectText('Quarterly Report', 'end')
    await v.chooseFile(() => v.btn('Insert image').click(), { name: 'dot.png', mimeType: 'image/png', buffer: PNG })
    await v.page.waitForFunction((n) => document.querySelectorAll('.de-pages img').length > n, imgs)
    const p = (await docxParas((await v.save()).bytes)).find((x) => paraText(x).startsWith('Quarterly Report'))!
    expect(p.runs.some((r) => r.t === 'img')).toBe(true)
  })

  test('find & replace', async () => {
    const v = await open()
    await v.btn('Find & replace').click()
    await v.page.locator('.de-find input[aria-label="Find"]').fill('region')
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-find-count').innerText()).toMatch(/^1 \/ \d+$/)
    await v.btn('Replace').click()
    await v.page.locator('.de-find input[aria-label="Replace with"]').fill('area')
    await v.page.locator('.de-find button', { hasText: 'All' }).click()
    await v.page.waitForTimeout(300)
    const text = (await docxParas((await v.save()).bytes)).map(paraText).join('\n')
    expect(text).not.toMatch(/\bregion\b/)
    expect(text).toContain('area')
  })

  test('replace all goes past the matches shown', async () => {
    const paras = Array.from({ length: 5200 }, (_, i) => ({ runs: [{ text: `Alpha item ${i + 1}` }] }))
    const bytes = Buffer.from(await (await parasToDocx(paras)).arrayBuffer())
    const v = await viewer({ src: 'gen/long.docx', editable: true, onSave: true }, {
      setup: (x) => x.page.route('**/gen/long.docx', (r) => r.fulfill({ body: bytes })),
    })
    await v.page.locator('.de-ebar').waitFor()
    await v.btn('Find & replace').click()
    const count = v.page.locator('.de-find-count')
    await v.page.locator('.de-find input[aria-label="Find"]').fill('Alpha')
    await v.page.locator('.de-find-count', { hasText: '1 / 5000+' }).waitFor()
    await v.btn('Replace').click()
    await v.page.locator('.de-find input[aria-label="Replace with"]').fill('Omega')
    await v.page.locator('.de-find button', { hasText: 'All' }).click()
    await v.page.locator('.de-find-count', { hasText: '0 / 0' }).waitFor()
    expect(await count.innerText()).toBe('0 / 0')
    const text = (await docxParas((await v.save()).bytes)).map(paraText)
    expect(text.filter((t) => t.startsWith('Omega item ')).length).toBe(5200)
    expect(v.errors).toEqual([])
  })

  test('context menu offers clipboard and insert actions', async () => {
    const v = await open()
    await v.selectText('document')
    const box = (await v.page.getByText('Quarterly Report').first().boundingBox())!
    await v.page.mouse.click(box.x + 10, box.y + box.height / 2, { button: 'right' })
    const labels = await v.page.locator('.de-ctx .de-ctx-label').allInnerTexts()
    expect(labels).toEqual(expect.arrayContaining(['Cut', 'Copy', 'Paste']))
    await v.page.keyboard.press('Escape')
  })

  test('two viewers on one page highlight their own matches', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    await v.page.evaluate(() => window.__overlap(1))
    const [first, second] = [0, 1].map((i) => v.page.locator('.de-root').nth(i))
    await second.locator('.de-page-inner').first().waitFor()
    /** the ranges highlighted in each viewer */
    const shown = () =>
      v.page.evaluate(() => {
        const reg = (CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights
        const ranges = ['de-find', 'de-find-cur'].flatMap((name) => [...(reg.get(name) ?? [])])
        return [...document.querySelectorAll('.de-root')].map((root) => ranges.filter((r) => root.contains(r.startContainer)).length)
      })
    const find = async (root: typeof first) => {
      await root.locator('.de-page-inner').first().click()
      await v.page.keyboard.press('ControlOrMeta+f')
      await root.locator('.de-find input').first().fill('document')
      await root.locator('.de-find-count', { hasText: '1 / ' }).waitFor()
    }
    await find(first)
    const [n] = await shown()
    expect(n).toBeGreaterThan(0)
    await find(second)
    expect(await shown()).toEqual([n, n])
    await v.page.keyboard.press('Escape')
    await second.locator('.de-find').waitFor({ state: 'detached' })
    expect(await shown()).toEqual([n, 0])
    // a viewer that goes takes its own away
    await find(second)
    await v.page.evaluate(() => window.__overlap(2))
    await v.page.waitForFunction(() => document.querySelectorAll('.de-root').length === 1)
    expect(await shown()).toEqual([n])
    const total = await v.page.evaluate(() => {
      const reg = (CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights
      return ['de-find', 'de-find-cur'].reduce((sum, name) => sum + (reg.get(name)?.size ?? 0), 0)
    })
    expect(total).toBe(n)
    expect(v.errors).toEqual([])
  })

  test('update style to match: the style takes the look of the selection, its other paragraphs follow, undo takes it back', async () => {
    const v = await open()
    const look = (text: string) =>
      v.page.evaluate((x) => {
        const el = [...document.querySelectorAll('.de-pages *')].find((e) => e.childElementCount === 0 && (e.textContent ?? '').includes(x))
        return el ? `${getComputedStyle(el).fontStyle} ${getComputedStyle(el).textDecorationLine}` : 'not found'
      }, text)
    const rightClickSelection = async () => {
      const r = await v.page.evaluate(() => {
        const b = getSelection()!.getRangeAt(0).getBoundingClientRect()
        return { x: b.x + b.width / 2, y: b.y + b.height / 2 }
      })
      await v.page.mouse.click(r.x, r.y, { button: 'right' })
      await v.page.locator('.de-ctx').first().waitFor()
    }
    expect(await look('2. Next steps')).toBe('normal none')
    await v.selectText('1. Highlights')
    await v.btn('Italic').click()
    await v.btn('Underline').click()
    await v.page.waitForTimeout(200)
    // formatting the text alone leaves the other headings as they are
    expect(await look('2. Next steps')).toBe('normal none')

    // keyboard: up from the top wraps to the end of the menu; → opens the styles, Esc closes them, then the menu
    await rightClickSelection()
    for (let i = 0; i < 3; i++) await v.page.keyboard.press('ArrowUp')
    expect(await v.page.locator('.de-ctx > .de-ctx-row > .de-ctx-hi .de-ctx-label').innerText()).toBe('Update style to match')
    await v.page.keyboard.press('ArrowRight')
    expect(await v.page.locator('.de-ctx-sub .de-ctx-hi .de-ctx-label').innerText()).toBe('Normal text')
    expect(await v.page.locator('.de-ctx-sub .de-ctx-row', { hasText: 'current' }).locator('.de-ctx-label').innerText()).toBe('Heading 1')
    await v.page.keyboard.press('Escape')
    expect(await v.page.locator('.de-ctx-sub').count()).toBe(0)
    expect(await v.page.locator('.de-ctx').count()).toBe(1)
    await v.page.keyboard.press('Escape')
    expect(await v.page.locator('.de-ctx').count()).toBe(0)

    // mouse: Update style to match → Heading 1
    await rightClickSelection()
    await v.page.locator('.de-ctx .de-ctx-label', { hasText: 'Update style to match' }).hover()
    await v.page.locator('.de-ctx-sub .de-ctx-label', { hasText: /^Heading 1$/ }).click()
    expect(await v.toast()).toBe('“Heading 1” updated to match the selection')
    await v.page.waitForFunction(() => [...document.querySelectorAll('.de-pages span')].some((e) => e.textContent === '2. Next steps' && getComputedStyle(e).fontStyle === 'italic'))
    expect(await look('2. Next steps')).toBe('italic underline')
    expect(await look('1. Highlights')).toBe('italic underline')
    // other styles keep their look
    expect(await look('Figures')).toBe('normal none')
    expect(await look(INTRO)).toBe('normal none')

    const saved = (await v.save()).bytes
    const paras = await docxParas(saved)
    const heads = paras.filter((p) => p.sid === 'Heading1')
    expect(heads.length).toBeGreaterThan(2)
    for (const p of heads) expect(runsOf(p).every((r) => r.s.i === true && r.s.u === 'single')).toBe(true)
    expect(runsOf(paras.find((p) => paraText(p) === 'Figures')!).some((r) => r.s.i)).toBe(false)
    // the look lives in the style of this file; the paragraph picked no longer carries it itself
    const zip = await ZipArchive.open(new BlobSource(new Blob([saved as Uint8Array<ArrayBuffer>])))
    expect(/<w:style [^>]*w:styleId="Heading1">.*?<\/w:style>/.exec(await zip.text('word/styles.xml'))![0]).toContain('<w:i/><w:iCs/>')
    expect(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*?1\. Highlights[\s\S]*?<\/w:p>/.exec(await zip.text('word/document.xml'))![0]).not.toContain('<w:i/>')

    // again: nothing to update
    await v.selectText('1. Highlights')
    await rightClickSelection()
    await v.page.locator('.de-ctx .de-ctx-label', { hasText: 'Update style to match' }).hover()
    await v.page.locator('.de-ctx-sub .de-ctx-label', { hasText: /^Heading 1$/ }).click()
    await v.page.locator('.de-toast', { hasText: 'already matches' }).waitFor()

    // undo: the style as it was, the text with the formatting it had been given
    await v.btn('Undo').click()
    await v.page.waitForFunction(() => [...document.querySelectorAll('.de-pages span')].some((e) => e.textContent === '2. Next steps' && getComputedStyle(e).fontStyle === 'normal'))
    expect(await look('2. Next steps')).toBe('normal none')
    expect(await look('1. Highlights')).toBe('italic underline')
    expect(v.errors).toEqual([])
  })

  test('typing right after a style change: the caret stays, old and new text get the look of the style', async () => {
    const v = await open()
    const look = (text: string) =>
      v.page.evaluate((x) => {
        const el = [...document.querySelectorAll('.de-pages *')].find((e) => e.childElementCount === 0 && (e.textContent ?? '').includes(x))
        return el ? `${getComputedStyle(el).color} ${getComputedStyle(el).fontWeight}` : 'not found'
      }, text)
    const before = await look(INTRO)
    await v.selectText(INTRO, 'start')
    await v.pick('Paragraph style', 'Heading 2')
    // no pause: this edit reaches the worker before its answer to the style change is back
    await v.page.keyboard.type('XY')
    await v.page.waitForTimeout(600)
    await v.page.keyboard.type('Z ')
    await v.page.waitForTimeout(300)
    expect(await v.pagesText()).toContain(`XYZ ${INTRO}`)
    const heading = await look(INTRO)
    expect(heading).not.toBe(before)
    expect(await look('XYZ')).toBe(heading)
    const p = (await docxParas((await v.save()).bytes)).find((x) => paraText(x).startsWith('XYZ This document'))!
    expect(p.ps.outline).toBe(1)
    expect(v.errors).toEqual([])
  })

  test('outline panel follows new headings', async () => {
    const v = await open()
    await v.btn('Document outline').click()
    const before = await v.page.locator('.de-outline-item').count()
    await v.selectText(INTRO, 'start')
    await v.pick('Paragraph style', 'Heading 1')
    await v.page.waitForTimeout(800)
    expect(await v.page.locator('.de-outline-item').count()).toBe(before + 1)
  })
})

describe('docx select all', () => {
  test('editing: the whole document, replaced by typing across the table, undone in two steps', async () => {
    const v = await open()
    await v.selectText(INTRO, 'end')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForTimeout(150)
    // the rendered pages are highlighted, the viewer around them is not
    const shown = await v.page.evaluate(() => getSelection()!.toString())
    expect(shown).toContain(INTRO)
    expect(shown).not.toContain('Page 1 of')
    await v.page.keyboard.type('Only this')
    await v.page.waitForTimeout(300)
    const text = await v.pagesText()
    expect(text).toContain('Only this')
    expect(text).not.toContain(INTRO)
    const saved = await v.save()
    const blocks = await docxBlocks(saved.bytes)
    expect(blocks.some((b) => b.t === 'tbl')).toBe(false)
    expect((await docxParas(saved.bytes)).map(paraText).filter(Boolean)).toEqual(['Only this'])

    await v.selectText('Only this', 'end')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect(await v.pagesText()).toContain(INTRO)
    expect(await v.page.locator('.de-pages table').count()).toBeGreaterThan(0)
    const undone = await docxBlocks((await v.save()).bytes)
    expect(undone.some((b) => b.t === 'tbl')).toBe(true)
    expect(undone.filter((b): b is Paragraph => b.t === 'p').map(paraText).join('\n')).toContain(INTRO)
    expect(v.errors).toEqual([])
  })

  test('viewing: the document, not the viewer around it', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    await v.page.locator('.de-page-inner').first().click({ position: { x: 200, y: 200 } })
    await v.page.keyboard.press('ControlOrMeta+a')
    const text = await v.page.evaluate(() => getSelection()!.toString())
    expect(text).toContain(INTRO)
    expect(text).not.toContain('Page 1 of')
    expect(v.errors).toEqual([])
  })
})

describe('docx keyboard focus', () => {
  test('viewing: the document has the focus on load; Ctrl/⌘+A from the toolbar or the page selects it', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    expect(await v.page.evaluate(() => document.activeElement?.className)).toBe('de-scroll')
    await v.page.locator('button[aria-label="Zoom in"]').focus()
    await v.page.keyboard.press('ControlOrMeta+a')
    let text = await v.page.evaluate(() => getSelection()!.toString())
    expect(text).toContain(INTRO)
    expect(text).not.toContain('Page 1 of')
    // from outside the viewer (captureSelectAll, the default)
    await v.page.evaluate(() => {
      getSelection()!.removeAllRanges()
      ;(document.activeElement as HTMLElement).blur()
    })
    await v.page.keyboard.press('ControlOrMeta+a')
    text = await v.page.evaluate(() => getSelection()!.toString())
    expect(text).toContain(INTRO)
    expect(text).not.toContain('Page 1 of')
    expect(v.errors).toEqual([])
  })

  test('captureSelectAll={false}: outside the viewer the page keeps Ctrl/⌘+A, the viewer chrome still selects the document', async () => {
    const v = await viewer({ src: 'samples/sample.docx', captureSelectAll: false })
    await v.page.evaluate(() => (document.activeElement as HTMLElement).blur())
    await v.page.keyboard.press('ControlOrMeta+a')
    expect(await v.page.evaluate(() => getSelection()!.toString())).toContain('Page 1 of')
    await v.page.locator('button[aria-label="Zoom in"]').focus()
    await v.page.keyboard.press('ControlOrMeta+a')
    const text = await v.page.evaluate(() => getSelection()!.toString())
    expect(text).toContain(INTRO)
    expect(text).not.toContain('Page 1 of')
    expect(v.errors).toEqual([])
  })

  test('editing: the caret starts in the document, typing needs no click', async () => {
    const v = await open()
    await v.page.waitForFunction(() => document.activeElement?.classList.contains('de-pages'))
    await v.page.keyboard.type('Hi ')
    await v.page.waitForTimeout(200)
    expect(await v.pagesText()).toContain('Hi ')
    expect((await v.events('dirty')).at(-1)?.dirty).toBe(true)
    expect(v.errors).toEqual([])
  })
})

describe('docx selection across pages', () => {
  // pages are virtualized: the page a selection starts on stays mounted while the view scrolls away from it
  for (const editable of [false, true]) {
    test(`a selection made upwards over three pages keeps its start (${editable ? 'editing' : 'viewing'})`, async () => {
      const v = await viewer({ src: 'samples/sample.docx', editable }, { viewport: { width: 1200, height: 700 } })
      // a document of several pages: a text file of many paragraphs
      const text = Array.from({ length: 400 }, (_, i) => `Paragraph ${i + 1} of a document long enough to fill a few pages.`).join('\n')
      await v.chooseFile(() => v.menu('Open…'), { name: 'long.txt', mimeType: 'text/plain', buffer: Buffer.from(text) })
      await v.page.locator('.de-pages', { hasText: 'Paragraph 1 of' }).waitFor()
      await v.page.waitForFunction(() => /Page 1 of (?:[5-9]|\d\d) ·/.test(document.querySelector('.de-bar .de-status')?.textContent ?? ''))
      if (editable) await v.page.locator('.de-ebar').waitFor()
      const sc = v.page.locator('.de-pages').locator('xpath=..')
      const scrollTo = async (n: number) => {
        await sc.evaluate((el, n) => {
          const pages = el.querySelector<HTMLElement>('.de-pages')!
          const h = pages.querySelector<HTMLElement>('.de-page')!.offsetHeight + 16
          el.scrollTop = (n - 1) * h
        }, n)
        await v.page.waitForTimeout(250)
      }
      await scrollTo(5)
      // anchor at the end of page 5, the focus is taken upwards page by page (a drag, or Shift+click after scrolling)
      const extend = (n: number, start: boolean) =>
        v.page.evaluate(
          ([n, start]) => {
            const texts = (el: Element) => {
              const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
              const out: Text[] = []
              for (let t = w.nextNode(); t; t = w.nextNode()) if (t.textContent && !t.parentElement!.closest('.de-hf')) out.push(t as Text)
              return out
            }
            const all = texts(document.querySelector(`.de-page[data-page="${n}"]`)!)
            const s = getSelection()!
            if (start) {
              const last = all[all.length - 1]
              s.setBaseAndExtent(last, last.length, all[0], 0)
            } else s.extend(all[0], 0)
          },
          [n, start] as const,
        )
      await extend(5, true)
      await v.page.waitForTimeout(150)
      for (const n of [4, 3]) {
        await scrollTo(n)
        await extend(n, false)
        await v.page.waitForTimeout(150)
      }
      const state = () =>
        v.page.evaluate(() => {
          const s = getSelection()!
          const page = (n: Node | null) => (n instanceof Element ? n : n?.parentElement)?.closest<HTMLElement>('.de-page')?.dataset.page
          return { anchor: page(s.anchorNode), focus: page(s.focusNode), mounted: [...document.querySelectorAll<HTMLElement>('.de-page')].map((p) => p.dataset.page) }
        })
      expect(await state()).toMatchObject({ anchor: '5', focus: '3' })
      // back down: page 4 is mounted again inside the range, page 5 is still its end
      await scrollTo(5)
      const back = await state()
      expect(back).toMatchObject({ anchor: '5', focus: '3' })
      expect(back.mounted).toContain('4')
      const picked = await v.page.evaluate(() => {
        const r = getSelection()!.getRangeAt(0)
        return [4, 5].map((n) => r.intersectsNode(document.querySelector(`.de-page[data-page="${n}"] .de-page-inner > div:not(.de-hf):not(.de-hf-zone)`)!))
      })
      expect(picked).toEqual([true, true])
      expect(v.errors).toEqual([])
    })
  }
})

describe('what stands around the runs of an edited paragraph', () => {
  test('a tracked page number, a linked picture, a contents line and a control with a page break: typed, split, undone, saved', async () => {
    const fc = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
    const t = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`
    const number = `<w:ins w:id="5" w:author="Bob">${fc('begin')}<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>${fc('separate')}${t('4')}${fc('end')}</w:ins>`
    const picture = `<w:hyperlink w:anchor="top"><w:r><w:drawing><wp:inline><wp:extent cx="127000" cy="127000"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:hyperlink>`
    const contents = `<w:hyperlink w:anchor="top"><w:r><w:t>Chapter</w:t><w:tab/></w:r>${fc('begin')}<w:r><w:instrText xml:space="preserve"> PAGEREF top \\h </w:instrText></w:r>${fc('separate')}${t('3')}${fc('end')}</w:hyperlink>`
    const control = `<w:sdt><w:sdtPr><w:id w:val="77"/></w:sdtPr><w:sdtContent>${t('upper')}<w:r><w:br w:type="page"/></w:r>${t('lower')}</w:sdtContent></w:sdt>`
    const doc = await bareDocx(`<w:p>${t('Lead ')}${number}${picture}</w:p><w:p>${contents}</w:p><w:p>${control}</w:p>`, {
      files: { 'word/media/a.png': PNG },
      types: '<Default Extension="png" ContentType="image/png"/>',
      rels: '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/a.png"/>',
    })
    const v = await viewer({ editable: true, onSave: true }, { wait: false })
    const b64 = Buffer.from(await doc.arrayBuffer()).toString('base64')
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'around.docx' }), b64)
    await v.ready('docx')
    await v.page.locator('.de-ebar').first().waitFor()
    const pages = (text: string) => v.page.waitForFunction((s) => document.querySelector('.de-pages')?.textContent?.includes(s), text)

    await v.selectText('Lead', 'end')
    await v.page.keyboard.type('X')
    await pages('LeadX')
    await v.selectText('Chapter', 'end')
    await v.page.keyboard.type('Y')
    await pages('ChapterY')
    await v.selectText('upper', 'end')
    await v.page.keyboard.type('Z')
    await pages('upperZ')
    const paragraphs = () => v.page.evaluate(() => document.querySelectorAll('.de-pages [data-pa]').length)
    const before = await paragraphs()
    await v.page.keyboard.press('Enter')
    await v.page.waitForFunction((n) => document.querySelectorAll('.de-pages [data-pa]').length > n, before)
    const split = await mainXml((await v.save()).bytes)
    expect(problems(split)).toEqual([])
    await v.btn('Undo').click()
    await v.page.waitForFunction((n) => document.querySelectorAll('.de-pages [data-pa]').length === n, before)
    const xml = await mainXml((await v.save()).bytes)
    expect(problems(xml)).toEqual([])
    expect(xml).toContain(`${number}<w:hyperlink w:anchor="top"><w:r><w:drawing>`)
    expect(xml.match(/<w:hyperlink /g)?.length).toBe(2)
    expect(xml).toContain('<w:instrText xml:space="preserve"> PAGEREF top \\h </w:instrText>')
    expect(xml.match(/<w:sdt>/g)?.length).toBe(1)
    expect(v.errors).toEqual([])
  })

  test('Review buttons: a deleted page number rejected, undone and redone; next change reaches a tracked page break and accepts it', async () => {
    const fc = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
    const t = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`
    const number = `<w:del w:id="3" w:author="Bob">${fc('begin')}<w:r><w:delInstrText xml:space="preserve"> PAGE </w:delInstrText></w:r>${fc('separate')}<w:r><w:delText xml:space="preserve">7</w:delText></w:r>${fc('end')}</w:del>`
    const doc = await bareDocx(`<w:p>${t('Page ')}${number}${t(' of')}</w:p><w:p>${t('upper')}<w:del w:id="4" w:author="Bob"><w:r><w:br w:type="page"/></w:r></w:del>${t('lower')}</w:p>`)
    const v = await viewer({ editable: true, onSave: true }, { wait: false })
    const b64 = Buffer.from(await doc.arrayBuffer()).toString('base64')
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'review.docx' }), b64)
    await v.ready('docx')
    await v.page.locator('.de-ebar').first().waitFor()
    const struck = (n: number) => v.page.waitForFunction((n) => document.querySelectorAll('.de-pages [data-obj][data-tc="del"]').length === n, n)
    const saved = async () => mainXml((await v.save()).bytes)

    await struck(1)
    const before = await saved()
    await v.selectText('Page', 'start')
    await v.pick('Review changes', 'Next change')
    await v.pick('Review changes', 'Reject change')
    await struck(0)
    const rejected = await saved()
    expect(problems(rejected)).toEqual([])
    expect(rejected).toContain('<w:instrText xml:space="preserve"> PAGE </w:instrText>')
    expect(rejected).not.toContain('<w:del w:id="3"')
    await v.btn('Undo').click()
    await struck(1)
    expect(await saved()).toBe(before)
    await v.btn('Redo').click()
    await struck(0)
    expect(await saved()).toBe(rejected)

    await v.selectText('Page', 'start')
    await v.pick('Review changes', 'Next change')
    await v.pick('Review changes', 'Accept change')
    await v.page.waitForFunction(() => [...document.querySelectorAll('.de-pages [data-pa]')].some((e) => e.textContent === 'upperlower'))
    const xml = await saved()
    expect(problems(xml)).toEqual([])
    expect(xml).not.toContain('w:type="page"')
    expect(xml).not.toContain('<w:del ')
    expect(v.errors).toEqual([])
  })
})

test('text of the automatic color is white on a dark fill, and stays automatic in the file (#319)', async () => {
  const shd = (f: string) => `<w:shd w:val="clear" w:color="auto" w:fill="${f}"/>`
  const run = (t: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t>${t}</w:t></w:r>`
  const doc = await bareDocx(
    para('plain') +
      para('on black', shd('000000')) +
      `<w:p><w:pPr>${shd('000000')}</w:pPr>${run('light on black', shd('FFF2CC'))}${run('red', '<w:color w:val="FF0000"/>')}</w:p>` +
      `<w:p>${run('dark run', shd('1F3864'))}${run('blacked out', '<w:highlight w:val="black"/>')}</w:p>` +
      table([['head', 'cell']], { tcPr: (_r: number, c: number) => (c === 0 ? shd('1F3864') : shd('DEEAF6')) }) +
      para('end'),
  )
  const body = Buffer.from(await doc.arrayBuffer())
  const v = await viewer({ src: 'gen/dark.docx', name: 'dark.docx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
  const ink = (t: string) => v.page.locator('[data-o]', { hasText: new RegExp(`^${t}`) }).first().evaluate((e) => getComputedStyle(e).color)
  const [black, white] = ['rgb(0, 0, 0)', 'rgb(255, 255, 255)']
  expect(await ink('on black')).toBe(white)
  expect(await ink('dark run')).toBe(white)
  expect(await ink('head')).toBe(white)
  expect(await ink('light on black')).toBe(black)
  expect(await ink('cell')).toBe(black)
  // (text blacked out with a highlight is not to be read)
  expect(await ink('blacked out')).toBe(black)
  expect(await ink('red')).toBe('rgb(255, 0, 0)')
  // typed into the dark cell: white too, and no color is written
  await v.selectText('head', 'end')
  await v.page.keyboard.type('er')
  expect(await ink('header')).toBe(white)
  const xml = (await mainXml((await v.save()).bytes))!
  expect(xml).toContain('er</w:t>')
  expect(xml).not.toMatch(/<w:color w:val="(?!FF0000)/)
  expect(v.errors).toEqual([])
})
