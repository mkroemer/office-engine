/**
 * A sheet's page drawn by the SVG backend (#47) next to the grid's own rendering: the same font (declared for both),
 * the cells' text at the same places from each other. And the File menu's Print and PDF, which put those pages on
 * paper (#336, #337, #284).
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { Engine } from '../src/core/worker/engine'
import { testFont } from '../test/font-builder'
import { buildFont, kernTable } from '../test/font-tables'
import { printBook, row, S, type PrintBook } from '../test/xlsx-print-builder'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

/** a font named as the sample's text asks: its glyphs boxes, 0.6 em wide, the space 0.3 */
const FONT = testFont({ family: 'Calibri', advance: 600, space: 300 })
/** digits 600 of 1000 units wide, "11" set 120 closer */
const KERNED = buildFont({
  family: 'Calibri',
  advances: [500, ...Array.from({ length: 95 }, (_, i) => (i ? 600 : 300))],
  chars: Array.from({ length: 95 }, (_, i) => [0x20 + i, i + 1] as [number, number]),
  kern: kernTable([[0x31 - 0x20 + 1, 0x31 - 0x20 + 1, -120]]),
})

interface Box {
  text: string
  left: number
  right: number
  top: number
  bottom: number
}

describe('a sheet as a PDF page', () => {
  test("the SVG page places the cells' text as the grid does", async () => {
    const engine = new Engine(() => {})
    await engine.open(new Blob([readFileSync(`${SAMPLES}/sample.xlsx`)]), { name: 'sample.xlsx' })
    await engine.call('fonts.set', [[{ family: 'Calibri', src: FONT }]])
    const svg = (await engine.call('xlsx.svg', [0, 0])) as string

    const v = await viewer({ src: '' })
    await v.page.evaluate(([bytes]) => window.__setProps({ src: 'samples/sample.xlsx', fonts: [{ family: 'Calibri', src: new Uint8Array(bytes as number[]).buffer }] }), [[...FONT]] as const)
    await v.ready('xlsx')
    await v.page.waitForFunction(() => [...document.fonts].some((f) => f.family === 'Calibri' && f.status === 'loaded'))
    await v.waitShown('E3', '4,134.00')
    await v.page.evaluate((s) => document.body.insertAdjacentHTML('beforeend', `<div id="cmp" style="position:absolute;left:0;top:0;z-index:99">${s}</div>`), svg)
    await v.page.evaluate(() => document.fonts.ready)

    // (this font is wider than the one the columns were made for: the dates are drawn narrower in both, a longer one is
    // ###, and a General number gives up its decimals)
    const words = ['Region', 'Revenue', 'North', '2026-01-16', '######', '195', '4,134.00', '8.4%', '1234568', 'TRUE', 'Margin']
    const boxes = await v.page.evaluate((words) => {
      const box = (el: Element, text: string) => {
        const r = el.getBoundingClientRect()
        return { text, left: r.left, right: r.right, top: r.top, bottom: r.bottom }
      }
      /** each word's first (topmost) place: the grid's text spans, the SVG's text elements */
      const first = (els: Element[]) =>
        Object.fromEntries(
          words.map((w) => {
            const all = els.filter((e) => e.textContent === w).map((e) => box(e, w))
            all.sort((a, b) => a.top - b.top || a.left - b.left)
            return [w, all[0]]
          }),
        )
      return {
        dom: first([...document.querySelectorAll('.de-grid .de-cell > span')]),
        svg: first([...document.querySelectorAll('#cmp text')]),
      }
    }, words)
    const dom = boxes.dom as Record<string, Box>
    const pdf = boxes.svg as Record<string, Box>
    for (const w of words) {
      expect(dom[w], `${w} in the grid`).toBeDefined()
      expect(pdf[w], `${w} on the page`).toBeDefined()
    }
    // distances from the first data cell's text: across (left and right edges, so alignment shows) and down
    const from = (b: Record<string, Box>, w: string) => ({ left: b[w].left - b.North.left, right: b[w].right - b.North.left, top: b[w].bottom - b.North.bottom })
    for (const w of words) {
      const a = from(dom, w)
      const b = from(pdf, w)
      expect(Math.abs(a.left - b.left), `${w}: left ${a.left} / ${b.left}`).toBeLessThan(2)
      expect(Math.abs(a.right - b.right), `${w}: right ${a.right} / ${b.right}`).toBeLessThan(2)
      expect(Math.abs(a.top - b.top), `${w}: bottom ${a.top} / ${b.top}`).toBeLessThan(2.5)
    }
    // the same size of text (as close as the places above: Chromium on Linux puts each glyph of the grid's text on a
    // whole pixel, 9 px for this font's 8.8, where the page keeps the font's own widths)
    expect(Math.abs(dom.Revenue.right - dom.Revenue.left - (pdf.Revenue.right - pdf.Revenue.left))).toBeLessThan(2)
    expect(v.errors).toEqual([])
  })
})

/** what reaches the print frame (headless print is a no-op), and the frame's page as HTML */
interface Printed {
  /** `.de-print-page` elements, and of them those that hold an SVG picture */
  pages: number
  svgs: number
  tables: number
  /** the words of each page */
  words: string[][]
  /** where each text element ends, as the frame draws it */
  right: number[]
  families: string[]
  /** font faces of the frame as family:status */
  faces: string[]
  images: number
  paths: number
  grid: number
  page: string
  html: string
}

async function stubPrint(v: Viewer) {
  await v.page.evaluate(() => {
    ;(window as any).__printed = []
    new MutationObserver((ms) => {
      for (const m of ms)
        for (const n of m.addedNodes) {
          if ((n as HTMLElement).tagName !== 'IFRAME') continue
          const w = (n as HTMLIFrameElement).contentWindow!
          w.print = () => {
            const d = w.document
            const pages = [...d.querySelectorAll('.de-print-page')]
            ;(window as any).__printed.push({
              pages: pages.length,
              svgs: d.querySelectorAll('.de-print-page > svg').length,
              tables: d.querySelectorAll('table').length,
              words: pages.map((p) => [...p.querySelectorAll('svg text, svg tspan')].filter((t) => !t.firstElementChild).map((t) => t.textContent)),
              right: [...d.querySelectorAll('svg text')].map((t) => t.getBoundingClientRect().right),
              families: [...new Set([...d.querySelectorAll('svg text')].map((t) => t.closest('[font-family]')!.getAttribute('font-family')!))],
              faces: [...d.fonts].map((f) => `${f.family.replace(/"/g, '')}:${f.status}`),
              images: d.querySelectorAll('svg image').length,
              paths: d.querySelectorAll('svg path').length,
              grid: d.querySelectorAll('svg path[stroke="rgb(166,166,166)"]').length,
              page: /@page \{[^}]*\}/.exec([...d.querySelectorAll('style')].map((s) => s.textContent).join(''))![0],
              html: d.documentElement.outerHTML,
            })
          }
          w.document.execCommand = () => false
        }
    }).observe(document.body, { childList: true })
  })
}

const printed = async (v: Viewer) => {
  await v.page.waitForFunction(() => (window as any).__printed?.length > 0, null, { timeout: 30_000 })
  return (await v.page.evaluate(() => (window as any).__printed.at(-1))) as Printed
}

/** the viewer showing a workbook made here, with the host's fonts when given */
async function showBook(spec: PrintBook, font?: Uint8Array, params: Record<string, boolean> = {}) {
  const bytes = [...new Uint8Array(await (await printBook(spec)).arrayBuffer())]
  const v = await viewer({ src: '', ...params })
  await v.page.evaluate(
    ([bytes, font]) =>
      window.__setProps({
        src: new Uint8Array(bytes as number[]).buffer,
        name: 'book.xlsx',
        ...(font ? { fonts: [{ family: 'Calibri', src: new Uint8Array(font as number[]).buffer }] } : {}),
      }),
    [bytes, font ? [...font] : null] as const,
  )
  await v.ready('xlsx')
  await stubPrint(v)
  return v
}

/** the sheets of paper Chromium makes of the print frame's page */
async function sheetsOfPaper(v: Viewer, p: Printed): Promise<number> {
  const page = await v.ctx.newPage()
  await page.setContent(`<!doctype html>${p.html}`)
  const pdf = await page.pdf({ preferCSSPageSize: true, printBackground: true })
  await page.close()
  return (pdf.toString('latin1').match(/\/Type\s*\/Page\b/g) ?? []).length
}

const A4_ACROSS = '<pageMargins left="1" right="1" top="1" bottom="1" header="0.5" footer="0.5"/><pageSetup paperSize="9" orientation="landscape"/>'

describe('File menu: a sheet on paper', () => {
  test('#336: the print area, paper, header and breaks of the page set-up; no gridlines', async () => {
    const rows = [1, 2, 3, 4, 5, 6].map((r) => row(r, [`a${r}`, `b${r}`, `SECRET${r}`])).join('')
    const v = await showBook({
      sheets: [{ name: 'Data', rows, tail: `${A4_ACROSS}<headerFooter><oddHeader>&amp;CConfidential</oddHeader></headerFooter><rowBreaks count="1" manualBreakCount="1"><brk id="3" man="1"/></rowBreaks>` }],
      names: '<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$B$6</definedName>',
    })
    await v.menu('Print')
    const p = await printed(v)
    expect([p.pages, p.svgs, p.tables]).toEqual([2, 2, 0])
    expect(p.words).toEqual([
      ['a1', 'b1', 'a2', 'b2', 'a3', 'b3', 'Confidential'],
      ['a4', 'b4', 'a5', 'b5', 'a6', 'b6', 'Confidential'],
    ])
    expect(p.grid).toBe(0)
    // A4 across, in px, the margins inside the pages
    const [, w, h] = /size: ([\d.]+)px ([\d.]+)px; margin: 0;/.exec(p.page)!
    expect([Math.round(Number(w)), Math.round(Number(h))]).toEqual([1123, 794])
    expect(await sheetsOfPaper(v, p)).toBe(2)
    expect(v.errors).toEqual([])
  })

  test('#337: the columns that do not fit the paper are on further pages', async () => {
    const v = await showBook({ sheets: [{ name: 'Wide', rows: row(1, Array.from({ length: 80 }, (_, i) => `K${i + 1}`)) }] })
    await v.menu('Print')
    const p = await printed(v)
    expect(p.tables).toBe(0)
    expect(p.pages).toBeGreaterThan(1)
    expect(p.words.flat()).toEqual(Array.from({ length: 80 }, (_, i) => `K${i + 1}`))
    expect(await sheetsOfPaper(v, p)).toBe(p.pages)
  })

  test("#284: the sheet's picture and chart are on the page", async () => {
    const rows = row(3, ['Region', 'Units']) + ['North', 'South', 'East', 'West'].map((r, i) => row(4 + i, [r, 10 * (i + 1)])).join('')
    const v = await showBook({ sheets: [{ name: 'Report', rows, chart: { from: [3, 0], to: [8, 14] }, picture: { from: [0, 8], to: [2, 12] } }] })
    await v.menu('Print')
    const p = await printed(v)
    expect(p.tables).toBe(0)
    expect(p.images).toBe(1)
    // the chart: its title, and its bars among the shapes
    expect(p.words.flat()).toContain('Units')
    expect(p.paths).toBeGreaterThan(8)
    expect(v.errors).toEqual([])
  })

  test("text no font is declared for is printed as it is, in the cell's family", async () => {
    const v = await showBook({ sheets: [{ name: 'Viet', rows: row(1, ['Tiếng Việt: ấ ờ đ']) }] })
    await v.menu('Print')
    const p = await printed(v)
    expect(p.words).toEqual([['Tiếng Việt: ấ ờ đ']])
    expect(p.families).toEqual(['"Calibri", Carlito, sans-serif'])
  })

  test('a sheet of more than 1,000 pages: the first 1,000 are printed, and each print says what is left out', async () => {
    const breaks = Array.from({ length: 1000 }, (_, i) => `<brk id="${i + 1}" man="1"/>`).join('')
    const rows = Array.from({ length: 1001 }, (_, i) => row(i + 1, ['x'])).join('')
    const v = await showBook({ sheets: [{ name: 'Long', rows, tail: `<rowBreaks count="1000" manualBreakCount="1000">${breaks}</rowBreaks>` }] })
    for (const n of [0, 1]) {
      await v.menu('Print')
      const notice = v.page.locator('.de-toast', { hasText: 'Only the first 1,000 of 1,001 pages are printed' })
      await notice.waitFor({ timeout: 60_000 })
      expect(await notice.textContent()).toContain('set a print area')
      await v.page.waitForFunction((n) => (window as any).__printed.length > n, n, { timeout: 60_000 })
      expect(await v.page.evaluate(() => (window as any).__printed.at(-1).pages)).toBe(1000)
      await notice.waitFor({ state: 'detached', timeout: 15_000 })
    }
    expect(v.errors).toEqual([])
  })

  test('pages that take long can be given up: nothing is printed, no frame is left, and Print works again', async () => {
    const rows = Array.from({ length: 30_000 }, (_, i) => row(i + 1, ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h'])).join('')
    const v = await showBook({ sheets: [{ name: 'Long', rows }] })
    const bar = v.page.locator('.de-preparing')
    await v.page.keyboard.press('ControlOrMeta+p')
    await bar.getByRole('button', { name: 'Cancel' }).click({ timeout: 30_000 })
    await bar.waitFor({ state: 'detached' })
    // (the engine gave the pages up: it answers what is asked next at once)
    await v.page.waitForTimeout(1000)
    expect(await v.page.evaluate(() => [(window as any).__printed.length, document.querySelectorAll('iframe').length])).toEqual([0, 0])
    await v.menu('Print')
    expect((await printed(v)).pages).toBeGreaterThan(500)
    expect(v.errors).toEqual([])
  })

  test('right-to-left text is on the pages, each word where the grid order puts it', async () => {
    const v = await showBook({ sheets: [{ name: 'One', rows: row(1, ['שלום עולם', 'Total']) }] })
    for (const [n, label] of ['Print', 'PDF document'].entries()) {
      await v.menu(label)
      await v.page.waitForFunction((n) => (window as any).__printed.length > n, n, { timeout: 30_000 })
      const p = await printed(v)
      expect([p.svgs, p.tables]).toEqual([1, 0])
      expect([...p.words[0]].sort()).toEqual(['Total', 'עולם', 'שלום'].sort())
    }
    // the first word of the phrase at the right of the second, as a browser sets the phrase itself
    const page = await v.ctx.newPage()
    await page.setContent(`<!doctype html>${(await printed(v)).html}`)
    const at = await page.evaluate(() => Object.fromEntries([...document.querySelectorAll('svg text')].map((t) => [t.textContent, t.getBoundingClientRect()]).map(([w, r]) => [w as string, [(r as DOMRect).left, (r as DOMRect).right]])))
    await page.close()
    expect(at['שלום'][0]).toBeGreaterThan(at['עולם'][1])
    expect(v.errors).toEqual([])
  })

  test('a link of a cell is a link on the page, also in the PDF the browser makes of it', async () => {
    const v = await showBook({ sheets: [{ name: 'One', rows: row(1, ['Site']), links: ['https://example.org/page'], tail: '<hyperlinks><hyperlink xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ref="A1" r:id="rL1"/></hyperlinks>' }] })
    await v.menu('Print')
    const p = await printed(v)
    expect(p.html).toContain('<a href="https://example.org/page">')
    const page = await v.ctx.newPage()
    await page.setContent(`<!doctype html>${p.html}`)
    const pdf = (await page.pdf({ preferCSSPageSize: true })).toString('latin1')
    await page.close()
    expect(pdf).toContain('/URI (https://example.org/page)')
  })

  test("the viewer's locale: print and the PDF file write numbers as the grid does", async () => {
    const rows = row(1, [{ s: S.money, v: 1234567.5 }])
    const v = await showBook({ sheets: [{ name: 'One', rows, head: '<cols><col min="1" max="1" width="20" customWidth="1"/></cols>' }] })
    await v.page.evaluate(() => window.__setProps({ locale: 'de-DE' }))
    await v.waitShown('A1', '1.234.567,50')
    await v.menu('Print')
    expect((await printed(v)).words).toEqual([['1.234.567,50']])
  })

  // (no font declared: a browser's own sets the numbers, unkerned as they were measured; a declared one that kerns
  // its digits is kerned by the library and the browser alike)
  for (const [of, font] of [["a browser's font", undefined], ['a declared font that kerns "11"', KERNED]] as const)
    test(`numbers of one column end at one place in ${of}`, async () => {
      const v = await showBook({ sheets: [{ name: 'One', rows: [111111, 888888, 1111111, 4444444].map((n, i) => row(i + 1, [n])).join(''), head: '<cols><col min="1" max="1" width="20" customWidth="1"/></cols>' }] }, font)
      await v.menu('Print')
      // (measured in the print frame, which has the declared font)
      const right = (await printed(v)).right
      expect(right.length).toBe(4)
      // (a pair of digits is 1.8 px closer where it is kerned: six of them on one side alone would be far apart)
      expect(Math.max(...right) - Math.min(...right)).toBeLessThan(1.7)
    })

  test('a CSV file is printed, and hidden rows of a sheet are left out; dark mode prints the same', async () => {
    const v = await viewer({ src: '', theme: 'dark' })
    await v.page.evaluate(() => window.__setProps({ src: new TextEncoder().encode('alpha,1\nbeta,2\n').buffer, name: 'list.csv' }))
    await v.ready('xlsx')
    await stubPrint(v)
    await v.menu('Print')
    expect((await printed(v)).words).toEqual([['alpha', '1', 'beta', '2']])
    const h = await showBook({ sheets: [{ name: 'One', rows: row(1, ['shown']) + row(2, ['hidden'], ' hidden="1"') + row(3, ['last']) }] })
    await h.menu('Print')
    expect((await printed(h)).words).toEqual([['shown', 'last']])
  })

  test("a CSV column is widened on paper as on screen, those of rows never shown too", async () => {
    const v = await viewer({ src: '' })
    const csv = 'id,code,name,short\n' + 'a,b,c,d\n'.repeat(120) + '123456789,1234567890123456,MMMMMMMM WWWWWWWW,87654321\n'
    await v.page.evaluate((csv) => window.__setProps({ src: new TextEncoder().encode(csv).buffer, name: 'list.csv' }), csv)
    await v.ready('xlsx')
    await stubPrint(v)
    await v.menu('Print')
    const words = (await printed(v)).words.flat()
    expect(words.slice(-4)).toEqual(['123456789', '1234567890123456', 'MMMMMMMM WWWWWWWW', '87654321'])
  })

  test('PDF: the engine writes the file when declared fonts serve all the text', async () => {
    const v = await showBook({ sheets: [{ name: 'One', rows: row(1, ['Total', 'due']) }] }, FONT)
    const pdf = await v.downloadAs('PDF document')
    expect(pdf.name).toBe('book.pdf')
    expect(pdf.text.slice(0, 4)).toBe('%PDF')
    expect(await v.page.evaluate(() => (window as any).__printed.length)).toBe(0)
    // Print draws the same pages, in the declared file, which the frame is given under the pictures' name for it
    await v.menu('Print')
    const p = await printed(v)
    expect(p.families).toEqual(["'de-pf0', sans-serif"])
    expect(p.faces).toContain('de-pf0:loaded')
    expect(v.errors).toEqual([])
  })

  test('PDF: without the fonts, the print dialog with the same pages', async () => {
    const v = await showBook({ sheets: [{ name: 'One', rows: row(1, ['Total', 'due']) }] })
    await v.menu('PDF document')
    const p = await printed(v)
    expect([p.pages, p.svgs, p.tables]).toEqual([1, 1, 0])
    expect(p.words).toEqual([['Total', 'due']])
  })

  test('a cell edited just before Print is printed with its new value', async () => {
    const v = await showBook({ sheets: [{ name: 'One', rows: row(1, ['before']) }] }, undefined, { editable: true })
    await v.edit()
    // (the cell still being typed in: Print writes it first)
    await v.clickCell('A1')
    await v.page.keyboard.type('after')
    await v.menu('Print')
    expect((await printed(v)).words).toEqual([['after']])
  })
})
