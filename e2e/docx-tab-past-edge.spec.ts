/** Text at a right, centre or decimal tab stop past the edge of its paragraph stays on its line (#768) */
import { expect, test } from 'bun:test'
import { bareDocx, para, table, type DocxParts } from '../test/docx-builder'
import { docxParas, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (body: string, parts: DocxParts = {}, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', onSave: true, ...params }, { viewport: { width: 1400, height: 1000 } })
}
const stops = (...t: [string, number][]) => `<w:tabs>${t.map(([a, pos]) => `<w:tab w:val="${a}" w:pos="${pos * 20}" w:leader="dot"/>`).join('')}</w:tabs>`
const tabbed = (pPr: string, ...parts: string[]) => `<w:p><w:pPr>${pPr}</w:pPr><w:r>${parts.map((t, i) => `${i ? '<w:tab/>' : ''}<w:t xml:space="preserve">${t}</w:t>`).join('')}</w:r></w:p>`
const indR = (pt: number) => `<w:ind w:right="${pt * 20}"/>`

/** each paragraph (`sel`): how many lines it has, and where each piece between its tabs ends (pt from its left edge) */
const read = (v: Viewer, sel = '.de-page .de-p') =>
  v.page.evaluate((sel) =>
    [...document.querySelectorAll<HTMLElement>(sel)].map((p) => {
      const pr = p.getBoundingClientRect()
      const k = (pr.width / p.offsetWidth) * (96 / 72)
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      const r = document.createRange()
      const tops = new Set<number>()
      const ends: number[] = []
      for (let n = walker.nextNode(); n; n = walker.nextNode()) {
        if (n.textContent === '\t' || !n.textContent!.trim()) continue
        r.selectNodeContents(n)
        const rects = [...r.getClientRects()].filter((x) => x.width)
        for (const x of rects) tops.add(Math.round(x.top))
        ends.push(Math.round((rects[rects.length - 1].right - pr.left) / k))
      }
      return { lines: tops.size, high: Math.round(p.offsetHeight / parseFloat(getComputedStyle(p).lineHeight)), ends }
    }), sel)

test('the page number stays on its line and ends at the stop, past the indent and in the margin (#768)', async () => {
  const right = (pos: number, pt = 0, ...parts: string[]) => tabbed(stops(['right', pos]) + indR(pt), ...(parts.length ? parts : ['Chapter 1', '15']))
  const long = 'Words of a title that is longer than one line '.repeat(3).trim()
  const v = await open([right(468), right(468, 36), right(470), right(500), right(468, 36, 'Chapter', 'page 15'), right(468, 72, long, '15')].join(''))
  const got = await read(v)
  expect(got.slice(0, 5).map((x) => [x.lines, x.high, x.ends.at(-1)])).toEqual([[1, 1, 468], [1, 1, 468], [1, 1, 470], [1, 1, 500], [1, 1, 468]])
  // (the title of several lines still ends at the indent; the number stands beside its last line)
  expect(got[5].lines).toBe(got[5].high)
  expect(got[5].ends.at(-1)).toBe(468)
  const widest = await v.page.evaluate(() => {
    const p = [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].at(-1)!
    const r = document.createRange()
    r.selectNodeContents(p.querySelector('[data-o]')!.firstChild!)
    const pr = p.getBoundingClientRect()
    return Math.max(...[...r.getClientRects()].map((x) => ((x.right - pr.left) / pr.width) * 468))
  })
  expect(widest).toBeLessThanOrEqual(396.5)
  expect(v.errors).toEqual([])
})

test('centre and decimal stops, several stops, a line break after them; in runs of their own (#768)', async () => {
  const two = `<w:p><w:pPr>${stops(['right', 440], ['right', 490])}${indR(36)}</w:pPr><w:r><w:t>a</w:t><w:tab/><w:t>one</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t><w:tab/><w:t>two</w:t></w:r></w:p>`
  const v = await open(
    tabbed(stops(['center', 440]) + indR(36), 'a', 'wwwwww') +
      tabbed(stops(['decimal', 440]) + indR(36), 'a', '1.25') +
      two +
      tabbed(stops(['right', 468]) + indR(36), 'a', '15').replace('</w:r></w:p>', '<w:br/><w:t>next line</w:t></w:r></w:p>') +
      para('end'),
  )
  const got = await read(v)
  expect(got.map((x) => x.lines)).toEqual([1, 1, 1, 2, 1])
  expect(got[0].ends[1]).toBeGreaterThan(445)
  expect(got[1].ends[1]).toBeGreaterThan(445)
  expect(got[2].ends.slice(-3)).toEqual([expect.any(Number), 440, 490])
  expect(got[3].ends[1]).toBe(468)
  expect(got[3].ends[2]).toBeLessThan(100)
  expect(v.errors).toEqual([])
})

test('as before in a table cell, beside a text column, off the page, and where the text has no room (#768)', async () => {
  const at = (pos: number, pt = 0) => tabbed(stops(['right', pos]) + indR(pt), 'a', '15')
  const cell = (p: string) => table([['x']], { widths: [4000] }).replace(para('x'), p)
  const cols = { sectPr: '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="2" w:space="720"/>' }
  let v = await open(cell(at(230)) + at(600) + cell(at(180, 36)))
  expect((await read(v)).map((x) => x.lines)).toEqual([2, 2, 1])
  v = await open(at(230) + at(200, 36), cols)
  expect((await read(v)).map((x) => x.lines)).toEqual([2, 1])
  expect(v.errors).toEqual([])
})

test('editing: typing before and after the tab, the indent taken away, undo; the file keeps its text (#768)', async () => {
  const v = await open(tabbed(stops(['right', 468]) + indR(36), 'Chapter', '15') + para('after'), {}, { editable: true })
  await v.selectText('Chapter', 'end')
  await v.page.keyboard.type(' one')
  await v.selectText('15', 'end')
  await v.page.keyboard.type('6')
  await v.page.waitForTimeout(300)
  let [first] = await read(v)
  expect([first.lines, first.ends.at(-1)]).toEqual([1, 468])
  expect(await v.page.evaluate(() => document.querySelector('.de-page .de-p')!.textContent)).toBe('Chapter one\t156')
  // the caret stands behind the number, where it is seen
  const caret = await v.page.evaluate(() => {
    const s = getSelection()!
    return { text: s.anchorNode!.textContent, at: s.anchorOffset }
  })
  expect(caret).toEqual({ text: '156', at: 3 })
  // the tab taken out: nothing stays moved
  await v.selectText('156', 'start')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForTimeout(300)
  ;[first] = await read(v)
  expect(first.ends.at(-1)).toBeLessThan(120)
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(300)
  ;[first] = await read(v)
  expect([first.lines, first.ends.at(-1)]).toEqual([1, 468])
  const blocks = await docxParas((await v.save()).bytes)
  expect(blocks.map((p) => p.runs.map((x) => ('text' in x ? x.text : '')).join(''))).toEqual(['Chapter one\t156', 'after'])
  expect(v.errors).toEqual([])
})

const inRuns = (pPr: string, text: string) =>
  `<w:p><w:pPr>${pPr}</w:pPr><w:r>${text.split(/([\t\n])/).filter(Boolean).map((t) => (t === '\t' ? '<w:tab/>' : t === '\n' ? '<w:br/>' : `<w:t xml:space="preserve">${t}</w:t>`)).join('')}</w:r></w:p>`
/** the lines of each paragraph: its texts and tabs ('~') with where they start and end, pt from the paragraph's left edge */
const lines = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].map((p) => {
      const pr = p.getBoundingClientRect()
      const k = (pr.width / p.offsetWidth) * (96 / 72)
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      const r = document.createRange()
      const out: { y: number; at: [string, number, number][] }[] = []
      for (let n = walker.nextNode(); n; n = walker.nextNode()) {
        const tab = n.textContent === '\t'
        const text = n.textContent!.trim()
        if (!tab && !text) continue
        r.selectNodeContents(n)
        const rects = tab ? [n.parentElement!.getBoundingClientRect()] : [...r.getClientRects()].filter((x) => x.width)
        for (const x of rects) {
          const y = (x.top + x.bottom) / 2
          let line = out.find((l) => Math.abs(l.y - y) < x.height / 2)
          if (!line) out.push((line = { y, at: [] }))
          line.at.push([tab ? '~' : text, (x.left - pr.left) / k, (x.right - pr.left) / k])
        }
      }
      return out.map((l) => l.at)
    }),
  )
type At = [string, number, number]
const near = (a: number, b: number, by = 1) => Math.abs(a - b) <= by || a

test('a tab on the line after such text goes by its own line: after a line break, and where the text wraps (#768)', async () => {
  const v = await open(
    inRuns(stops(['right', 500]), 'Chapter one\t15\nTwo\t16') +
      inRuns(stops(['left', 100], ['right', 500]), `${'a'.repeat(30)}\t15\nbb\tcd`) +
      inRuns(stops(['right', 500]), `One\t15\t${'words of a title that goes on '.repeat(4)}\tx`),
  )
  const [two, left, wrap] = await lines(v)
  // the dots begin where the text before them ends
  const [text, tab, num] = two[1] as At[]
  expect([text[0], near(tab[1], text[2]), near(num[2], 500)]).toEqual(['Two', true, true])
  expect(near(left[0].at(-1)![2], 500)).toBe(true)
  expect(left[1].map((x) => x[0])).toEqual(['bb', '~', 'cd'])
  expect(near(left[1][2][1], 100)).toBe(true)
  // (the title goes on over the lines after the first, each from the margin)
  expect(wrap[0].filter((x) => x[0] !== '~').map((x) => x[0])).toEqual(['One', '15'])
  expect(near(wrap[1][0][1], 0)).toBe(true)
  expect(near(wrap.at(-1)!.at(-1)![2], 500)).toBe(true)
  expect(v.errors).toEqual([])
})

test('centred, right-aligned and justified paragraphs: the number stands at the stop, the text at the margin (#768)', async () => {
  const jc = (a: string) => stops(['right', 468]) + indR(36) + `<w:jc w:val="${a}"/>`
  const title = 'words of a long title that goes on '.repeat(3).trim()
  const v = await open(['center', 'right', 'both'].map((a) => inRuns(jc(a), 'Chapter\t15') + inRuns(jc(a), `${title}\t15`)).join('') + inRuns(stops(['right', 300]) + '<w:jc w:val="center"/>', 'Chapter\t15'))
  const got = await lines(v)
  for (let k = 0; k < 3; k++) {
    const [one, two] = [got[2 * k], got[2 * k + 1]]
    expect([k, one.length, near(one[0][0][1], 0), near(one[0].at(-1)![2], 468)]).toEqual([k, 1, true, true])
    expect([k, near(two.at(-1)![0][1], 0), near(two.at(-1)!.at(-1)![2], 468)]).toEqual([k, true, true])
  }
  // (a line inside the edge is as wide as its stop, and centred as a whole, as in the PDF)
  const [line] = got[6]
  expect([near(line[0][1], 84), near(line.at(-1)![2], 384)]).toEqual([true, true])
  expect(v.errors).toEqual([])
})

test('a tab after such text that has no room ends the line; what follows it starts the next one (#768)', async () => {
  const v = await open(inRuns(stops(['center', 490], ['right', 500]) + indR(36), 'a\tbb\tc') + inRuns(stops(['right', 468]) + indR(36), 'a\tbb\tc'))
  for (const got of await lines(v)) {
    expect(got.map((l) => l.filter((x) => x[0] !== '~').map((x) => x[0]))).toEqual([['a', 'bb'], ['c']])
    expect(near(got[1].at(-1)![1], 0)).toBe(true)
  }
  expect(v.errors).toEqual([])
})

test('a link over the text, the tab and the number is one link (#768)', async () => {
  const link = (attr: string) => `<w:p><w:pPr>${stops(['right', 468])}${indR(36)}</w:pPr><w:hyperlink ${attr}><w:r><w:t>Chapter 1</w:t><w:tab/><w:t>15</w:t></w:r></w:hyperlink></w:p>`
  const v = await open(link('w:anchor="there"') + `<w:p><w:bookmarkStart w:id="1" w:name="there"/><w:r><w:t>there</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`)
  expect(await v.page.evaluate(() => [...document.querySelectorAll('.de-page a[data-anchor]')].map((a) => a.textContent))).toEqual(['Chapter 1\t15'])
  expect((await read(v))[0]).toMatchObject({ lines: 1 })
  expect((await read(v))[0].ends.at(-1)).toBe(468)
  expect(v.errors).toEqual([])
})

test('the lines of long contents are laid out together, not each by itself (#768)', async () => {
  const v = await viewer({ onSave: true }, { wait: false, viewport: { width: 1400, height: 1000 } })
  const b64 = Buffer.from(await (await bareDocx(Array.from({ length: 300 }, (_, i) => inRuns(stops(['right', 468]) + indR(36), `Chapter ${i + 1}\t${i + 1}`)).join(''))).arrayBuffer()).toString('base64')
  const cdp = await v.page.context().newCDPSession(v.page)
  await cdp.send('Performance.enable')
  const count = async () => (await cdp.send('Performance.getMetrics')).metrics.find((m) => m.name === 'LayoutCount')!.value
  const was = await count()
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'case.docx' }), b64)
  await v.ready('docx')
  // (one by one it is three for each of the 300)
  expect((await count()) - was).toBeLessThan(300)
  expect(v.errors).toEqual([])
})

test('text that ends at the edge stays on its line on any paper, at any zoom: a paragraph is not a whole number of pixels wide (#184)', async () => {
  const abs = (a: string, to = 'margin') => `<w:r><w:ptab w:relativeTo="${to}" w:alignment="${a}" w:leader="none"/></w:r>`
  const t = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`
  const three = (pPr = '', to?: string, words = ['Left', 'Center', 'Page 1']) => `<w:p><w:pPr>${pPr}</w:pPr>${t(words[0])}${abs('center', to)}${t(words[1])}${abs('right', to)}${t(words[2])}</w:p>`
  const cell = (w: number, p: string) => table([['x']], { widths: [w] }).replace(para('x'), p)
  const border = `<w:pBdr>${['left', 'right'].map((s) => `<w:${s} w:val="single" w:sz="6" w:space="4"/>`).join('')}</w:pBdr>`
  const v = await viewer({ onSave: true }, { wait: false, viewport: { width: 1600, height: 1000 } })
  for (const [wide, high, l, r, zoom, cols] of [[11906, 16838, 1440, 1440, 1], [11906, 16838, 1417, 1134, 1.1], [8391, 11906, 1000, 1001, 1.25], [16838, 11906, 1440, 1440, 0.9], [12240, 15840, 1440, 1440, 1.5], [11906, 16838, 1440, 1440, 1, 2]]) {
    const w = (wide - l - r - (cols ? 720 : 0)) / (cols ?? 1)
    const at = (pPr: string, past = 0, words = ['Left', 'Center', 'Right']) => tabbed(`<w:tabs><w:tab w:val="center" w:pos="${Math.round(w / 2)}"/><w:tab w:val="right" w:pos="${Math.round(w) + past}"/></w:tabs>${pPr}`, ...words)
    const hebrew = ['שלום', 'דוח', 'עמוד']
    const cases: Record<string, string> = {
      plain: three(), indented: three('<w:ind w:left="300" w:right="333"/>'), 'between the indents': three('<w:ind w:left="300" w:right="133"/>', 'indent'), 'indents below zero': three('<w:ind w:left="-333" w:right="-411"/>', 'indent'),
      bordered: three(border), 'bordered, between the indents': three(`${border}<w:ind w:left="100" w:right="101"/>`, 'indent'), stops: at(''), 'stops past the indent': at('<w:ind w:right="333"/>'), 'stops, justified': at('<w:jc w:val="both"/>'),
      'right to left': three('<w:bidi/>', 'margin', hebrew), 'right to left, Latin': three('<w:bidi/>'), 'right to left, stops': at('<w:bidi/>', 0, hebrew), 'right to left, a stop a hair past the edge': at('<w:bidi/>', 2, hebrew), 'left to right, Hebrew': three('', 'margin', hebrew),
      'in a cell': cell(3503, three()), 'in a cell, right to left': cell(3503, three('<w:bidi/>')),
    }
    const doc = await bareDocx(Object.values(cases).join(para('')), { sectPr: `<w:pgSz w:w="${wide}" w:h="${high}"/><w:pgMar w:top="720" w:right="${r}" w:bottom="720" w:left="${l}" w:header="720" w:footer="720" w:gutter="0"/>${cols ? `<w:cols w:num="${cols}" w:space="720"/>` : ''}` })
    await v.page.evaluate(([b, zoom]) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b as string), (c) => c.charCodeAt(0))]), name: 'case.docx', zoom: zoom as number }), [Buffer.from(await doc.arrayBuffer()).toString('base64'), zoom] as const)
    await v.ready('docx')
    await v.page.waitForTimeout(300)
    const got = await v.page.evaluate(() =>
      [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].filter((p) => p.querySelector('.de-tabchar')).map((p) => {
        const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        const r = document.createRange()
        const boxes: DOMRect[] = []
        for (let n = walker.nextNode(); n; n = walker.nextNode()) if (n.textContent!.trim()) r.selectNodeContents(n), boxes.push(r.getBoundingClientRect())
        const [a, b, c] = boxes.map((x) => (x.left + x.right) / 2)
        return `${new Set(boxes.map((x) => Math.round(x.top))).size} ${a < b && b < c ? 'to the right' : a > b && b > c ? 'to the left' : 'mixed'}`
      }))
    expect([wide, zoom, cols, Object.fromEntries(Object.keys(cases).map((k, i) => [k, got[i]]))]).toEqual([wide, zoom, cols, Object.fromEntries(Object.keys(cases).map((k) => [k, `1 to the ${/right to left/.test(k) ? 'left' : 'right'}`]))])
  }
  expect(v.errors).toEqual([])
}, 60_000)
