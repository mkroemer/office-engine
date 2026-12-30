/** "Web page" of a sheet: runs of a rich text, fills of columns and rows, long text that ends where a filled cell begins (#654), and what stands over the cells (#284) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { chartBook } from '../test/xlsx-chartsheet'
import { PNG, useBrowser, viewer } from './harness'

useBrowser()

const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const LONG = 'Alpha Beta Gamma Delta Epsilon Zeta Eta Theta Iota'
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFE699"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFCCFFCC"/></patternFill></fill></fills><borders count="1"><border/></borders>' +
  '<cellXfs count="3"><xf/><xf fillId="2" applyFill="1"/><xf fillId="3" applyFill="1"/></cellXfs></styleSheet>'
const SST = [
  '<si><r><t>10</t></r><r><rPr><vertAlign val="superscript"/><sz val="11"/><rFont val="Calibri"/></rPr><t>6</t></r></si>',
  '<si><r><t xml:space="preserve">Status: </t></r><r><rPr><b/><color rgb="FFFF0000"/><sz val="11"/><rFont val="Calibri"/></rPr><t>overdue since a very long time</t></r></si>',
]

test('superscript, colors, fills and the end of a long text are those of the grid', async () => {
  const cells =
    '<row r="1"><c r="A1" t="s"><v>0</v></c></row><row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2"><v>7</v></c></row>' +
    rows([[LONG, null, 1250, 300], [LONG], [null], ['z', null, null, 'y']]).replace(/r="([A-D]?)(\d)"/g, (_, c, r) => `r="${c}${Number(r) + 2}"`).replace('<row r="6"', '<row r="5" s="2" customFormat="1"/><row r="6"')
  const file = await book({
    styles: STYLES,
    sheets: [{ name: 'S', rows: cells, head: '<cols><col min="1" max="1" width="16" customWidth="1"/><col min="2" max="2" width="9" style="1"/></cols>' }],
    types: `<Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.sharedStrings+xml"/>`,
    rels: '<Relationship Id="rIdSst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>',
    parts: { 'xl/sharedStrings.xml': `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">${SST.join('')}</sst>` },
  })
  const v = await viewer({ src: `data:${CT}.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'page.xlsx' })
  const { text } = await v.downloadAs('Web page (current sheet)')
  expect(text).not.toContain('data-de-')
  const page = await v.page.context().newPage()
  await page.setContent(text)
  const got = await page.evaluate(() => {
    const td = (r: number, c: number) => document.querySelectorAll('tr')[r].querySelectorAll('td')[c]
    const css = (el: Element) => getComputedStyle(el)
    // where the text of column A is cut off (it is whole in the file): at the edge of its cell, or past it
    const cut = (r: number) => {
      const s = css(td(r, 0))
      return s.overflow === 'hidden' ? 0 : Number(/^inset\(0px -([\d.]+)px 0px 0px\)$/.exec(s.clipPath)?.[1] ?? NaN)
    }
    return {
      super: css(td(0, 0).querySelectorAll('span')[1]).verticalAlign,
      ten: td(0, 0).textContent,
      red: css(td(1, 0).querySelectorAll('span')[1]).color,
      status: [td(1, 0).textContent, cut(1)],
      long: [td(2, 0).textContent, cut(2) - td(2, 1).getBoundingClientRect().width],
      free: [td(3, 0).textContent, cut(3)],
      fills: [css(td(0, 1)).backgroundColor, css(td(4, 0)).backgroundColor, css(td(4, 3)).backgroundColor, css(td(0, 2)).backgroundColor],
    }
  })
  await page.close()
  expect(got.super).toBe('super')
  expect(got.ten).toBe('106')
  expect(got.red).toBe('rgb(255, 0, 0)')
  expect(got.status).toEqual(['Status: overdue since a very long time', 0])
  // over the empty B3, and no further than C3 begins
  expect(got.long[0]).toBe(LONG)
  expect(Math.abs(got.long[1] as number)).toBeLessThanOrEqual(1)
  expect(got.free).toEqual([LONG, NaN])
  expect(got.fills).toEqual(['rgb(255, 230, 153)', 'rgb(204, 255, 204)', 'rgb(204, 255, 204)', 'rgba(0, 0, 0, 0)'])
  expect(v.errors).toEqual([])
})

test('a right-to-left text ends where the filled cell before it begins', async () => {
  const RTL = 'שלום עולם '.repeat(6).trim()
  const file = await book({ sheets: [{ name: 'S', rows: rows([[5, null, RTL], [null, null, RTL], ['a', 'b', 'c']]) }] })
  const v = await viewer({ src: `data:${CT}.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'rtl.xlsx' })
  const { text } = await v.downloadAs('Web page (current sheet)')
  expect(text).not.toContain('data-de-')
  const page = await v.page.context().newPage()
  await page.setContent(text)
  const got = await page.evaluate(() =>
    [0, 1].map((r) => {
      const tds = document.querySelectorAll('tr')[r].querySelectorAll('td')
      const cut = /^inset\(0px 0px 0px -([\d.]+)px\)$/.exec(getComputedStyle(tds[2]).clipPath)
      return [tds[2].textContent, cut && Math.round(Number(cut[1]) - tds[1].getBoundingClientRect().width)]
    }),
  )
  await page.close()
  // over the empty B1, and no further than A1 ends; with nothing before it, it runs on
  expect(got[0][0]).toBe(RTL)
  expect(Math.abs(got[0][1] as number)).toBeLessThanOrEqual(1)
  expect(got[1]).toEqual([RTL, null])
  expect(v.errors).toEqual([])
})

test('a line break of its own among the runs, and a text that only just fits, end where the number begins too', async () => {
  const run = (t: string, b = false) => `<r><rPr>${b ? '<b/>' : ''}<sz val="11"/><rFont val="Calibri"/></rPr><t xml:space="preserve">${t}</t></r>`
  // ROOM 324010 fills about four fifths of the cell with both Carlito and Liberation Sans.
  const file = await book({
    styles: STYLES,
    sheets: [{
      name: 'S',
      head: '<cols><col min="1" max="1" width="16" customWidth="1"/></cols>',
      rows: rows([[null, null, 1250], ['ROOM 324010', 7], ['Short', 7], [null, 7]]).replace('<row r="1">', '<row r="1"><c r="A1" t="s"><v>0</v></c>').replace('<row r="4">', '<row r="4"><c r="A4" t="s"><v>0</v></c>'),
    }],
    types: `<Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.sharedStrings+xml"/>`,
    rels: '<Relationship Id="rIdSst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>',
    parts: { 'xl/sharedStrings.xml': `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="1"><si>${run(LONG)}${run('\n', true)}${run('end')}</si></sst>` },
  })
  const v = await viewer({ src: `data:${CT}.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'runs.xlsx' })
  const { text } = await v.downloadAs('Web page (current sheet)')
  const page = await v.page.context().newPage()
  await page.setContent(text)
  const got = await page.evaluate(() =>
    [...document.querySelectorAll('tr')].map((tr) => {
      const [a, b] = tr.querySelectorAll('td')
      const s = getComputedStyle(a)
      const past = Number(/^inset\(0px -([\d.]+)px 0px 0px\)$/.exec(s.clipPath)?.[1] ?? NaN)
      return [a.textContent, s.overflow === 'hidden' ? 'its cell' : Number.isNaN(past) ? 'none' : Math.abs(past - b.getBoundingClientRect().width) <= 1 ? 'one more' : past]
    }),
  )
  await page.close()
  expect(got).toEqual([[`${LONG}end`, 'one more'], ['ROOM 324010', 'its cell'], ['Short', 'none'], [`${LONG}end`, 'its cell']])
  expect(v.errors).toEqual([])
})

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const PX = 9525
const rels = (list: [string, string, string, boolean?][]) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, to, out]) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${to}"${out ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`
const corner = (tag: string, c: number, r: number, dx: number, dy: number) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>${dx * PX}</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>${dy * PX}</xdr:rowOff></xdr:${tag}>`
/** from cell (c, r) and (dx, dy) into it, to the same place `cols` and `rows` further */
const anchor = (body: string, c: number, r: number, cols: number, high: number, dx = 0, dy = 0, client = '') =>
  `<xdr:twoCellAnchor>${corner('from', c, r, dx, dy)}${corner('to', c + cols, r + high, dx, dy)}${body}<xdr:clientData${client}/></xdr:twoCellAnchor>`
const pic = (descr: string, blip = 'r:embed="rIdP"') =>
  `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="4" name="p" descr="${descr}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip ${blip}/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`
const sp = (text: string, descr = '') =>
  `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="5" name="s" descr="${descr}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill></xdr:spPr><xdr:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></xdr:txBody></xdr:sp>`
const chart = `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="6" name="c" descr="Sales by month"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" r:id="rIdC"/></a:graphicData></a:graphic></xdr:graphicFrame>`
const CHART = `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>`

test('drawings stand over their cells, comments are marked and turned text is turned (#284)', async () => {
  const styles =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
    '<cellXfs count="5"><xf/><xf applyAlignment="1"><alignment wrapText="1"/></xf><xf applyAlignment="1"><alignment textRotation="90"/></xf><xf applyAlignment="1"><alignment textRotation="45"/></xf><xf applyAlignment="1"><alignment textRotation="255"/></xf></cellXfs></styleSheet>'
  const cell = (ref: string, text: string, s = 0) => `<c r="${ref}" t="str" s="${s}"><v>${text}</v></c>`
  const sheet =
    `<row r="1">${cell('A1', 'Month')}${cell('B1', 'commented')}</row>` +
    // (rows that have no height of their own grow in the browser: what is below moves)
    `<row r="2">${cell('A2', 'a long text that wraps over several lines of its narrow column', 1)}</row>` +
    `<row r="3">${cell('A3', 'turned', 2)}${cell('B3', 'tilted', 3)}${cell('C3', 'stacked', 4)}</row>` +
    `<row r="6">${cell('B6', 'under the picture, a text far too long for its cell')}${cell('C6', 'next')}</row>` +
    '<row r="9" hidden="1"><c r="A9"><v>1</v></c></row>'
  const anchors =
    anchor(pic('Logo'), 1, 5, 1, 2, 7, 3) +
    anchor(pic('Logo again'), 3, 5, 1, 2) +
    anchor(pic('', 'r:link="rIdL"'), 5, 5, 2, 3) +
    anchor(chart, 0, 10, 5, 8, 10, 5) +
    anchor(sp('a note in a box', 'Box of notes'), 2, 8, 2, 3) +
    anchor(sp('not printed'), 5, 10, 2, 2, 0, 0, ' fPrintsWithSheet="0"') +
    anchor(sp('far below'), 1, 3000, 2, 3, 4, 2)
  const file = await book({
    styles,
    sheets: [{ name: 'S', rows: sheet, head: '<cols><col min="1" max="1" width="12" customWidth="1"/></cols>', tail: '<drawing r:id="rId1"/>' }],
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rels([['rId1', 'drawing', '../drawings/drawing1.xml'], ['rId2', 'comments', '../comments1.xml']]),
      'xl/comments1.xml': '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Ann</author></authors><commentList><comment ref="B1" authorId="0"><text><t>check this</t></text></comment></commentList></comments>',
      'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${A}" xmlns:r="${R}">${anchors}</xdr:wsDr>`,
      'xl/drawings/_rels/drawing1.xml.rels': rels([['rIdP', 'image', '../media/p.png'], ['rIdC', 'chart', '../charts/chart1.xml'], ['rIdL', 'image', 'https://remote.invalid/linked.png', true]]),
      'xl/charts/chart1.xml': CHART,
      'xl/media/p.png': new Uint8Array(PNG),
    },
  })
  const v = await viewer({ src: `data:${CT}.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'drawn.xlsx' })
  await v.page.locator('.de-xl-shapes').first().waitFor()
  const { text } = await v.downloadAs('Web page (current sheet)')
  expect(text).not.toContain('blob:')
  expect(text).not.toContain('<script')
  expect(text).not.toMatch(/(?:src|href)="https?:|url\(["']?https?:/)
  // one data: URL for the picture shown twice
  expect(text.split('data:image/png').length - 1).toBe(1)
  const page = await v.page.context().newPage()
  const asked: string[] = []
  page.on('request', (r) => asked.push(r.url()))
  await page.setContent(`<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src data:">${text}`)
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT, fullPage: false })
  const got = await page.evaluate(() => {
    const rows = [...document.querySelectorAll('tr')]
    // (in the order they are drawn in: `z-index`; a cell's offsets are from inside its line)
    const all = [...document.querySelectorAll<HTMLElement>('.de-print-drawing')].sort((a, b) => Number(a.style.zIndex) - Number(b.style.zIndex))
    const drawings = all.map((d) => {
      const td = d.closest('td')!
      const [a, b] = [d.getBoundingClientRect(), td.getBoundingClientRect()]
      const img = d.querySelector('[role="img"]') ?? d.querySelector('img')
      return {
        at: [td.cellIndex, rows.indexOf(td.parentElement as HTMLTableRowElement)],
        off: [Math.round(a.left - b.left) - 1, Math.round(a.top - b.top) - 1],
        size: [Math.round(a.width), Math.round(a.height)],
        says: d.getAttribute('aria-label') ?? img?.getAttribute('aria-label') ?? img?.getAttribute('alt') ?? d.textContent,
      }
    })
    const td = (r: number, c: number) => rows[r].querySelectorAll('td')[c]
    const high = (r: number) => Math.round(rows[r].getBoundingClientRect().height)
    const span = (c: number) => getComputedStyle(td(2, c).querySelector('span')!)
    const shared = [...document.querySelectorAll('[class*="de-shared-"]')].map((e) => [e.getBoundingClientRect().width > 0, getComputedStyle(e).backgroundImage.slice(0, 20)])
    const last = all.at(-1)!.getBoundingClientRect()
    const paper = document.querySelector('.de-print-sheet')!.getBoundingClientRect()
    return {
      drawings,
      shared,
      wrapped: high(1),
      mark: [td(0, 1).querySelector('.de-print-mark')?.getAttribute('aria-label'), Math.round(td(0, 1).getBoundingClientRect().right - (td(0, 1).querySelector('.de-print-mark')?.getBoundingClientRect().right ?? 0))],
      turned: [span(0).writingMode, span(0).transform, span(1).transform.slice(0, 6), span(2).textOrientation],
      turnedRow: high(2),
      onPaper: last.bottom <= paper.bottom && last.right <= paper.right,
      rows: rows.length,
    }
  })
  await page.close()
  // the wrapped text made its row higher than the sheet has it, and the drawings below went along
  expect(got.wrapped).toBeGreaterThan(40)
  // (columns are 64 px and rows 20; each drawing from the corner of its cell, `off` into it)
  expect(got.drawings.map((d) => [d.at, d.off, d.size])).toEqual([
    [[1, 5], [7, 3], [64, 40]],
    [[3, 5], [0, 0], [64, 40]],
    [[5, 5], [0, 0], [128, 60]],
    // (the chart's rows are below the hidden one, which has no `<tr>`)
    [[0, 9], [10, 5], [expect.any(Number), 160]],
    // (from the hidden row: at the top of the next, as on screen)
    [[2, 8], [0, 0], [128, 40]],
    [[5, 9], [0, 0], [128, 40]],
    // far below the last cell: from the last row of the table
    [expect.any(Array), expect.any(Array), [128, 60]],
  ])
  expect(got.drawings.map((d) => d.says)).toEqual(['Logo', 'Logo again', expect.stringContaining('https://remote.invalid/linked.png'), 'Sales by month', 'Box of notes', 'not printed', 'far below'])
  expect(got.shared).toEqual([[true, 'url("data:image/png;'], [true, 'url("data:image/png;']])
  expect(got.mark).toEqual(['has comment', expect.any(Number)])
  expect(Math.abs(got.mark[1] as number)).toBeLessThanOrEqual(2)
  expect(got.turned).toEqual(['vertical-rl', 'matrix(-1, 0, 0, -1, 0, 0)', 'matrix', 'upright'])
  expect(got.turnedRow).toBeGreaterThan(40)
  expect(got.onPaper).toBe(true)
  expect(got.rows).toBeLessThan(1100)
  expect(asked.filter((u) => !u.startsWith('data:') && u !== 'about:blank')).toEqual([])
  expect(v.errors).toEqual([])
})

test('the web page of a chart sheet has its chart', async () => {
  const bytes = Buffer.from(await (await chartBook('activeTab="1"')).arrayBuffer())
  const v = await viewer({ src: `data:${CT}.sheet;base64,${bytes.toString('base64')}`, name: 'chart.xlsx' })
  await v.page.locator('.de-xl-chartsheet img.de-xl-chart').waitFor()
  const { text } = await v.downloadAs('Web page (current sheet)')
  expect(text).toMatch(/<img[^>]* src="data:image\/svg\+xml/)
  expect(text).not.toContain('src="blob:')
  expect(v.errors).toEqual([])
})

test('a shared SVG picture is in the file once, chart pictures are let go, and a marked cell is cut as any other (#284)', async () => {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="8" height="8"><!--${'shared '.repeat(200)}--><rect width="8" height="8" fill="red"/></svg>`
  const LONG_TEXT = 'a text far too long for its cell, and then some more of it'
  const cell = (ref: string, text: string) => `<c r="${ref}" t="str"><v>${text}</v></c>`
  const file = await book({
    sheets: [{ name: 'S', rows: `<row r="1">${cell('A1', LONG_TEXT)}${cell('B1', 'next')}</row><row r="2">${cell('A2', LONG_TEXT)}${cell('B2', 'next')}</row>`, tail: '<drawing r:id="rId1"/>' }],
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rels([['rId1', 'drawing', '../drawings/drawing1.xml'], ['rId2', 'comments', '../comments1.xml']]),
      'xl/comments1.xml': '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Ann</author></authors><commentList><comment ref="A1" authorId="0"><text><t>check</t></text></comment></commentList></comments>',
      'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${A}" xmlns:r="${R}">${[3, 6, 9].map((r) => anchor(pic('Mark'), 0, r, 1, 2)).join('')}${anchor(chart, 2, 3, 4, 8)}</xdr:wsDr>`,
      'xl/drawings/_rels/drawing1.xml.rels': rels([['rIdP', 'image', '../media/p.svg'], ['rIdC', 'chart', '../charts/chart1.xml']]),
      'xl/charts/chart1.xml': CHART,
      'xl/media/p.svg': svg,
    },
  })
  const v = await viewer({ src: `data:${CT}.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'shared.xlsx' })
  await v.page.locator('img.de-xl-chart').waitFor()
  await v.page.evaluate(() => {
    const w = window as unknown as { made: string[]; gone: string[] }
    w.made = []
    w.gone = []
    const [make, revoke] = [URL.createObjectURL, URL.revokeObjectURL]
    URL.createObjectURL = (b: Blob) => {
      const url = make(b)
      if (b.type === 'image/svg+xml') w.made.push(url)
      return url
    }
    URL.revokeObjectURL = (url: string) => (w.gone.push(url), revoke(url))
  })
  const { text } = await v.downloadAs('Web page (current sheet)')
  expect(text.split(Buffer.from(svg).toString('base64')).length - 1).toBe(1)
  await v.page.waitForFunction(() => {
    const w = window as unknown as { made: string[]; gone: string[] }
    return w.made.length > 0 && w.made.every((u) => w.gone.includes(u))
  }, undefined, { timeout: 10_000 })
  const page = await v.page.context().newPage()
  await page.setContent(text)
  const [marked, plain] = await page.evaluate(() =>
    [0, 1].map((r) => {
      const td = document.querySelectorAll('tr')[r].querySelector('td')!
      const el = td.querySelector<HTMLElement>('.de-print-text') ?? td
      // where the text is cut off
      const past = Number(/^inset\(0px -([\d.]+)px 0px 0px\)$/.exec(getComputedStyle(el).clipPath)?.[1] ?? 0)
      return el.getBoundingClientRect().left + el.clientLeft + el.clientWidth + past - td.getBoundingClientRect().left
    }),
  )
  await page.close()
  expect(Math.abs(marked - plain)).toBeLessThanOrEqual(1)
  expect(v.errors).toEqual([])
})
