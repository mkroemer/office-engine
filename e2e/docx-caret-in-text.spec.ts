/** The caret and both ends of a selection stay in the text of a document: keys at its edges, presses and drags beside it */
import { describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para, table, type DocxParts } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const four = para('First paragraph here.') + para('Short two.') + para('Third one, a bit longer than two.') + para('Fourth.')
const SMALL = '<w:pgSz w:w="8000" w:h="4000"/><w:pgMar w:top="1000" w:bottom="1000" w:left="1000" w:right="1000" w:header="400" w:footer="400"/>'
const pages = para('One') + para('Page one last') + para('Page two first', '<w:pageBreakBefore/>') + para('Page two last')

const open = async (body: string, parts: DocxParts = {}, params = {}, mac = false) => {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  return viewer(
    { src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true, ...params },
    { viewport: { width: 1400, height: 900 }, setup: async (v) => void (mac && (await v.page.addInitScript(() => Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel' })))) },
  )
}
/** the selection on screen: the paragraph and the letters before each end, `out` for an end in no paragraph */
const shown = (v: Viewer) =>
  v.page.evaluate(() => {
    const s = getSelection()!
    const at = (n: Node | null, o: number) => {
      const p = n && (n instanceof Element ? n : n.parentElement)?.closest<HTMLElement>('.de-pages [data-pa]')
      if (!p) return 'out'
      const r = document.createRange()
      r.setStart(p, 0)
      r.setEnd(n!, o)
      return `${p.dataset.pa}:${r.toString().replace(/\u200b/g, '').length}`
    }
    const [a, f] = [at(s.anchorNode, s.anchorOffset), at(s.focusNode, s.focusOffset)]
    return a === f ? a : `${a} ${f}`
  })
const shows = async (v: Viewer, want: string) => {
  for (const until = Date.now() + 15_000; Date.now() < until && (await shown(v)) !== want; ) await v.page.waitForTimeout(30)
  expect(await shown(v)).toBe(want)
}
const texts = async (v: Viewer) => (await docxParas((await v.save()).bytes)).map(paraText)
const press = async (v: Viewer, keys: string, want: string) => {
  await v.page.keyboard.press(keys)
  await shows(v, want)
}
/** a point beside (`L`, `R`: in the margins) or after `n` letters of the paragraph with this text, moved down by `dy` */
const point = (v: Viewer, text: string, x: 'L' | 'R' | number, dy = 0) =>
  v.page.evaluate(
    ([text, x, dy]) => {
      const el = [...document.querySelectorAll<HTMLElement>('.de-page-inner [data-pa]')].find((e) => e.textContent!.includes(text))!
      const n = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!
      const r = document.createRange()
      r.setStart(n, typeof x === 'number' ? x : 0)
      r.setEnd(n, typeof x === 'number' ? x : 1)
      const b = r.getClientRects()[0]
      const page = el.closest('.de-page')!.getBoundingClientRect()
      return [x === 'L' ? page.left + 30 : x === 'R' ? page.right - 30 : b.left, (b.top + b.bottom) / 2 + dy] as [number, number]
    },
    [text, x, dy] as const,
  )
const click = async (v: Viewer, at: Parameters<typeof point> extends [any, ...infer A] ? A : never, want: string) => {
  await v.page.mouse.click(...(await point(v, ...at)))
  await shows(v, want)
}

describe('keys (#187)', () => {
  test('↑ on the first line goes to its start, again and again, and typing goes on', async () => {
    const v = await open(four)
    await v.selectText('Short two.', 'end')
    await v.page.keyboard.press('ArrowUp')
    await press(v, 'ArrowUp', '0:0')
    await press(v, 'ArrowUp', '0:0')
    // (none waited for: each is pressed before the browser has told of the one before)
    for (let i = 0; i < 5; i++) await v.page.keyboard.press('ArrowUp')
    await v.page.keyboard.type('A')
    await press(v, 'ArrowLeft', '0:0')
    await press(v, 'ArrowLeft', '0:0')
    await press(v, 'PageUp', '0:0')
    await v.page.keyboard.type('B')
    expect((await texts(v))[0]).toBe('BAFirst paragraph here.')
    // Shift: the selection grows as far
    await v.selectText('Short two.', 'end')
    for (let i = 0; i < 4; i++) await v.page.keyboard.press('Shift+ArrowUp')
    await shows(v, '1:10 0:0')
    await v.page.keyboard.type('C')
    expect(await texts(v)).toEqual(['C', 'Third one, a bit longer than two.', 'Fourth.'])
    expect(v.errors).toEqual([])
  })

  test('Ctrl+Home and Ctrl+End go to the start and the end of a long document', async () => {
    const v = await open(Array.from({ length: 200 }, (_, i) => para(`Line ${i + 1} of the text`)).join(''))
    const inView = () => v.page.waitForFunction(() => {
      const s = getSelection()!
      const r = document.createRange()
      r.setStart(s.focusNode!, s.focusOffset)
      const [b, box] = [r.getBoundingClientRect(), document.querySelector('.de-scroll')!.getBoundingClientRect()]
      return b.height > 0 && b.top >= box.top && b.bottom <= box.bottom
    })
    await v.selectText('Line 20 of', 'end')
    await press(v, 'ControlOrMeta+End', '199:20')
    await inView()
    await press(v, 'ControlOrMeta+Home', '0:0')
    await inView()
    await v.page.keyboard.type('Top. ')
    await press(v, 'ControlOrMeta+Shift+End', '0:5 199:20')
    await inView()
    await v.page.keyboard.press('Backspace')
    expect(await texts(v)).toEqual(['Top. '])
    expect(v.errors).toEqual([])
  })

  test('⌘↑ and ⌘↓ on a Mac do so too', async () => {
    const v = await open(four, {}, {}, true)
    await v.selectText('Third', 'end')
    await press(v, 'Meta+ArrowUp', '0:0')
    await press(v, 'Meta+ArrowDown', '3:7')
    await press(v, 'Meta+Shift+ArrowUp', '3:7 0:0')
    expect(v.errors).toEqual([])
  })

  test('from page to page, and out of a table', async () => {
    const v = await open(pages + table([['aa', 'bb']]), { sectPr: SMALL })
    await v.selectText('Page two first', 'start')
    await press(v, 'ArrowLeft', '1:13')
    await press(v, 'ArrowRight', '2:0')
    await v.selectText('bb', 'end')
    await press(v, 'ArrowDown', '4.0.1.0:2')
    await press(v, 'ArrowDown', '4.0.1.0:2')
    await v.selectText('aa', 'start')
    await press(v, 'ArrowLeft', '3:13')
    // the next page is not drawn while it is far below the view
    const w = await open(pages)
    await w.selectText('Page one last', 'end')
    await press(w, 'ArrowDown', '2:0')
    await press(w, 'ArrowUp', '1:0')
    expect([...v.errors, ...w.errors]).toEqual([])
  })

  test('past the last or the first cell that is seen, the keys do not go into a hidden row', async () => {
    const row = (text: string, hidden = false) => `<w:tr>${hidden ? '<w:trPr><w:hidden/></w:trPr>' : ''}<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>${para(text)}</w:tc></w:tr>`
    const grid = (rows: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>${rows}</w:tbl>`
    const v = await open(grid(row('unseen one', true) + row('aa')) + para('between') + grid(row('bb') + row('unseen two', true)))
    await v.selectText('aa', 'start')
    await press(v, 'ArrowUp', '0.1.0.0:0')
    await press(v, 'ArrowLeft', '0.1.0.0:0')
    await v.page.keyboard.type('Y')
    await v.selectText('bb', 'end')
    await press(v, 'ArrowDown', '2.0.0.0:2')
    await press(v, 'ArrowRight', '2.0.0.0:2')
    await v.page.keyboard.type('Z')
    await shows(v, '2.0.0.0:3')
    const xml = await (await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes])))).text('word/document.xml')
    expect([...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)/g)].map((m) => m[1])).toEqual(['unseen one', 'Yaa', 'between', 'bbZ', 'unseen two'])
    expect(v.errors).toEqual([])
  })
})

describe('the pointer (#186)', () => {
  test('a drag into the margin selects to the end of the line, and what is highlighted is what is deleted', async () => {
    const v = await open(four)
    await v.page.mouse.move(...(await point(v, 'Short', 5)))
    await v.page.mouse.down()
    await v.page.mouse.move(...(await point(v, 'Third', 10)), { steps: 3 })
    await v.page.mouse.move(...(await point(v, 'Third', 'R')), { steps: 3 })
    await shows(v, '1:5 2:33')
    // into the left margin and the header, back, and let go
    await v.page.mouse.move(...(await point(v, 'Short', 'L')), { steps: 3 })
    await shows(v, '1:5 1:0')
    await v.page.mouse.move(...(await point(v, 'First', 5, -80)), { steps: 3 })
    await shows(v, '1:5 0:5')
    await v.page.mouse.move(...(await point(v, 'Third', 'R')), { steps: 3 })
    await v.page.mouse.up()
    await shows(v, '1:5 2:33')
    await v.page.keyboard.press('Backspace')
    expect(await texts(v)).toEqual(['First paragraph here.', 'Short', 'Fourth.'])
    // one that begins in the margin, and Shift
    await v.page.mouse.move(...(await point(v, 'Short', 'L')))
    await v.page.mouse.down()
    await v.page.mouse.move(...(await point(v, 'Fourth', 3)), { steps: 4 })
    await v.page.mouse.up()
    await shows(v, '1:0 2:3')
    await click(v, ['First', 5], '0:5')
    await v.page.keyboard.down('Shift')
    await click(v, ['Short', 'R'], '0:5 1:5')
    await v.page.keyboard.up('Shift')
    await v.page.keyboard.type('X')
    expect(await texts(v)).toEqual(['FirstX', 'Fourth.'])
    expect(v.errors).toEqual([])
  })

  test('a click in a margin, in the header and between two pages puts the caret in the line beside it', async () => {
    const v = await open(pages, { sectPr: SMALL })
    await click(v, ['Page two last', 13], '3:13')
    await click(v, ['Page one last', 'L'], '1:0')
    await click(v, ['Page one last', 'R'], '1:13')
    await click(v, ['One', 'R', -40], '0:3')
    await click(v, ['Page two first', 'L', -50], '2:0')
    await v.page.keyboard.type('X')
    expect(await texts(v)).toEqual(['One', 'Page one last', 'XPage two first', 'Page two last'])
    expect(v.errors).toEqual([])
  })

  test('in columns, beside a table, in right-to-left text, and at the end of a line that goes on', async () => {
    const v = await open(para('left one') + para('left two') + para('left three') + table([['aa', 'bb'], ['cc', 'dd']], { widths: [900, 900] }) + para('שלום עולם', '<w:bidi/>') + para('一二三四五六七八九十'.repeat(12)))
    await click(v, ['bb', 'R'], '3.0.1.0:2')
    await click(v, ['cc', 'L'], '3.1.0.0:0')
    await click(v, ['שלום', 'R'], '4:0')
    await click(v, ['שלום', 'L'], '4:9')
    // the caret is shown at the end of the line clicked beside, not at the start of the next one
    await v.page.mouse.click(...(await point(v, '一', 'R')))
    const line = async () => {
      const n = Number((await shown(v)).split(':')[1])
      await v.page.keyboard.press('Shift+Home')
      return [n, await shown(v)] as const
    }
    const [n, sel] = await line()
    expect(n).toBeGreaterThan(20)
    expect(sel).toBe(`5:${n} 5:0`)
    const c = await open(Array.from({ length: 14 }, (_, i) => para(`c${i + 1}.`)).join(''), { sectPr: `${SMALL}<w:cols w:num="2" w:space="720"/>` })
    await click(c, ['c3.', 'L'], '2:0')
    await click(c, ['c14.', 0, 40], '13:0')
    expect([...v.errors, ...c.errors]).toEqual([])
  })

  test('two presses on the header or the footer: the dialog they open keeps the focus and what is typed', async () => {
    const zone = (tag: string) => `<w:${tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${para(`The ${tag}`)}</w:${tag}>`
    for (const [parts, dy] of [[{}, -60], [{ files: { 'word/header1.xml': zone('hdr') }, rels: '<Relationship Id="rId50" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>', sectPr: `<w:headerReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" w:type="default" r:id="rId50"/>${SMALL}` }, -30]] as const) {
      const v = await open(four, parts as DocxParts)
      const at = await point(v, 'First', 5, dy)
      await v.page.mouse.dblclick(...at)
      const field = v.page.getByRole('dialog').locator('input, textarea, [contenteditable]').first()
      await field.waitFor()
      await v.page.waitForTimeout(200)
      await v.page.keyboard.type('HEAD')
      expect(await v.page.evaluate(() => (document.activeElement as HTMLInputElement).value ?? document.activeElement!.textContent)).toContain('HEAD')
      expect(await v.page.locator('.de-pages [data-pa="0"]').first().textContent()).toBe('First paragraph here.')
      expect(v.errors).toEqual([])
    }
  })

  test('below the last line a press goes to its end, held, moved or let go at once', async () => {
    const v = await open(four)
    const at = await point(v, 'Fourth', 3, 120)
    for (const way of ['at once', 'held', 'moved'] as const) {
      await click(v, ['Short', 2], '1:2')
      await v.page.mouse.move(...at)
      await v.page.mouse.down()
      if (way === 'moved') await v.page.mouse.move(at[0] + 1, at[1])
      if (way !== 'at once') await v.page.waitForTimeout(200)
      await v.page.mouse.up()
      await v.page.waitForTimeout(100)
      await shows(v, '3:7')
    }
    // a field that gets the keyboard after a press keeps it
    await v.page.mouse.dblclick(...(await point(v, 'Short', 2)))
    await v.page.locator('.de-size-input').focus()
    await v.page.waitForTimeout(200)
    expect(await v.page.evaluate(() => document.activeElement!.className)).toContain('de-size-input')
    expect(v.errors).toEqual([])
  })

  test('a press in the empty part of a cell stays in that cell, held, moved or dragged', async () => {
    const lines = Array.from({ length: 5 }, (_, i) => para(`line ${i + 1}`)).join('')
    const cell = (inner: string, pr = '') => `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/>${pr}</w:tcPr>${inner}</w:tc>`
    const v = await open(`${para('Above')}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid><w:tr>${cell(para('aa'))}${cell(lines)}${cell(para('zz'), '<w:vAlign w:val="bottom"/>')}</w:tr></w:tbl>${para('Below')}`)
    /** in the column of `text`, level with `line` of the middle cell */
    const beside = async (text: string, line: string): Promise<[number, number]> => [(await point(v, text, 0))[0] + 40, (await point(v, line, 0))[1]]
    // (above the text the browser takes its start, below it its end: held or not, it is the same place)
    for (const [text, line, pa, o] of [['aa', 'line 4', '1.0.0.0', 2], ['zz', 'line 1', '1.0.2.0', 0]] as const) {
      const at = await beside(text, line)
      for (const way of ['at once', 'held', 'moved'] as const) {
        await click(v, ['Below', 2], '2:2')
        await v.page.mouse.move(...at)
        await v.page.mouse.down()
        if (way === 'moved') await v.page.mouse.move(at[0] + 1, at[1])
        if (way !== 'at once') await v.page.waitForTimeout(200)
        await v.page.mouse.up()
        await v.page.waitForTimeout(100)
        await shows(v, `${pa}:${o}`)
      }
      // a drag from there to the text of the same cell
      await v.page.mouse.move(...at)
      await v.page.mouse.down()
      await v.page.mouse.move(...(await point(v, text, 1)), { steps: 5 })
      await v.page.waitForTimeout(100)
      await v.page.mouse.up()
      await shows(v, `${pa}:${o} ${pa}:1`)
    }
    await v.page.mouse.click(...(await beside('aa', 'line 4')), { delay: 200 })
    await v.page.keyboard.type('X')
    // from the empty part of one cell into another
    await v.page.mouse.move(...(await beside('aa', 'line 4')))
    await v.page.mouse.down()
    await v.page.mouse.move(...(await point(v, 'line 2', 3)), { steps: 5 })
    await v.page.waitForTimeout(100)
    await v.page.mouse.up()
    expect((await shown(v)).split(' ')[0]).toStartWith('1.0.0.0:')
    expect(await v.page.locator('.de-pages td [data-pa]').allTextContents()).toEqual(['aaX', 'line 1', 'line 2', 'line 3', 'line 4', 'line 5', 'zz'])
    expect(v.errors).toEqual([])
  })

  test('what is selected after a click beside the page stays selected', async () => {
    const v = await open(four)
    await v.page.mouse.click(...(await v.page.evaluate(() => { const b = document.querySelector('.de-page')!.getBoundingClientRect(); return [b.left - 20, b.top + 200] as [number, number] })))
    await v.page.waitForTimeout(300)
    await v.page.evaluate(() => {
      const at = (i: number) => document.createTreeWalker(document.querySelector(`.de-pages [data-pa="${i}"]`)!, NodeFilter.SHOW_TEXT).nextNode()!
      getSelection()!.setBaseAndExtent(at(0), 2, at(2), 4)
    })
    await v.page.waitForTimeout(100)
    await shows(v, '0:2 2:4')
    expect(v.errors).toEqual([])
  })

  test('three clicks select the paragraph as before, and text that is only shown can be selected', async () => {
    const field = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`
    const toc = `<w:p>${field('begin')}<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>${field('separate')}<w:r><w:t>Contents one</w:t></w:r></w:p><w:p><w:r><w:t>Contents two</w:t></w:r>${field('end')}</w:p>`
    const v = await open(four + toc + para('Last.'))
    await v.page.mouse.click(...(await point(v, 'Short', 3)), { clickCount: 3 })
    await v.page.keyboard.type('Y')
    const b = (await v.page.getByText('Contents one').first().boundingBox())!
    await v.page.mouse.move(b.x + 2, b.y + b.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(b.x + b.width - 2, b.y + b.height / 2, { steps: 4 })
    await v.page.mouse.up()
    await v.page.waitForFunction(() => /^Contents/.test(getSelection()!.toString()))
    expect((await texts(v)).slice(0, 3)).toEqual(['First paragraph here.', 'Y', 'Third one, a bit longer than two.'])
    expect(v.errors).toEqual([])
  })
})

describe('Home and End on a Mac (#1163)', () => {
  const LONG = Array.from({ length: 40 }, (_, i) => `word${i}`).join(' ')
  const body =
    para('Heading', '<w:outlineLvl w:val="0"/>') + para(LONG) + para('') + table([['cell one', 'cell two']]) + para('אבג דהו זחט', '<w:bidi/>') + Array.from({ length: 60 }, (_, i) => para(`Line ${i}`)).join('')

  /** presses the key and tells whether the editor did it itself: a Linux browser would move the caret without that */
  const key = async (v: Viewer, keys: string) => {
    await v.page.evaluate(() => {
      const seen = (e: KeyboardEvent) => {
        if (e.key !== 'Home' && e.key !== 'End') return
        ;(window as any).__ours = e.defaultPrevented
        removeEventListener('keydown', seen)
      }
      addEventListener('keydown', seen)
    })
    await v.page.keyboard.press(keys)
    return v.page.evaluate(() => (window as any).__ours as boolean)
  }
  /** the offsets at which the lines of paragraph `pa` begin, then its length */
  const starts = (v: Viewer, pa: string) =>
    v.page.evaluate((pa) => {
      const p = document.querySelector<HTMLElement>(`.de-page-inner [data-pa="${pa}"]`)!
      const n = document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode() as Text
      const r = document.createRange()
      const out: number[] = []
      let top = -1
      for (let i = 0; i < n.length; i++) {
        r.setStart(n, i)
        r.setEnd(n, i + 1)
        const t = r.getBoundingClientRect().top
        if (t > top + 2) out.push(i), (top = t)
      }
      return [...out, n.length]
    }, pa)
  const put = async (v: Viewer, pa: string, o: number) => {
    await v.page.evaluate(
      ([pa, o]) => {
        document.querySelector<HTMLElement>('.de-pages')!.focus()
        const n = document.createTreeWalker(document.querySelector(`.de-page-inner [data-pa="${pa}"]`)!, NodeFilter.SHOW_TEXT).nextNode()!
        getSelection()!.collapse(n, o as number)
      },
      [pa, o] as const,
    )
    await v.page.waitForTimeout(100)
  }
  const scrolled = (v: Viewer) => v.page.locator('.de-scroll').evaluate((e) => e.scrollTop)

  test('they go to the start and the end of the line, select to it with Shift, and nothing scrolls', async () => {
    const v = await open(body, {}, {}, true)
    const at = await starts(v, '1')
    expect(at.length).toBeGreaterThan(3)
    const mid = at[1] + 8
    await put(v, '1', mid)
    expect(await key(v, 'Home')).toBe(true)
    await shows(v, `1:${at[1]}`)
    expect(await key(v, 'End')).toBe(true)
    // (the space the line ends with is before the caret or after it)
    const end = Number((await shown(v)).split(':')[1])
    expect([at[2] - 1, at[2]]).toContain(end)
    await put(v, '1', mid)
    expect(await key(v, 'Shift+Home')).toBe(true)
    await shows(v, `1:${mid} 1:${at[1]}`)
    await put(v, '1', mid)
    expect(await key(v, 'Shift+End')).toBe(true)
    await shows(v, `1:${mid} 1:${end}`)
    await put(v, '1', mid)
    await v.page.keyboard.press('Home')
    await v.page.keyboard.type('A')
    await v.page.keyboard.press('End')
    await v.page.keyboard.type('B')
    const now = (await texts(v))[1]
    expect(now.indexOf('A')).toBe(at[1])
    expect(now.indexOf('B')).toBeGreaterThan(at[1] + 20)
    expect(now.indexOf('B')).toBeLessThanOrEqual(at[2] + 1)
    expect(await scrolled(v)).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('a heading, an empty paragraph, a table cell and right-to-left text', async () => {
    const v = await open(body, {}, {}, true)
    const paragraph = (text: string) => v.page.evaluate((t) => [...document.querySelectorAll<HTMLElement>('.de-page-inner [data-pa]')].find((e) => e.textContent!.replace(/\u200b/g, '') === t)!.dataset.pa!, text)
    for (const [text, o] of [['Heading', 3], ['cell two', 4], ['אבג דהו זחט', 5]] as const) {
      const pa = await paragraph(text)
      await put(v, pa, o)
      expect(await key(v, 'Home')).toBe(true)
      await shows(v, `${pa}:0`)
      expect(await key(v, 'End')).toBe(true)
      await shows(v, `${pa}:${text.length}`)
    }
    const empty = await paragraph('')
    await v.page.locator(`.de-page-inner [data-pa="${empty}"]`).click()
    for (const k of ['Home', 'End', 'Shift+End', 'Shift+Home']) expect(await key(v, k)).toBe(true)
    await v.page.keyboard.type('X')
    expect(await texts(v)).toContain('X')
    expect(await scrolled(v)).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('with ⌘ or Ctrl they go to the ends of the document, and pages not edited keep them for the browser', async () => {
    const v = await open(body, {}, {}, true)
    await put(v, '0', 3)
    await v.page.keyboard.press('Control+End')
    await v.page.waitForFunction(() => document.querySelector('.de-scroll')!.scrollTop > 300)
    await press(v, 'Meta+Home', '0:0')
    const view = await open(body, {}, { editable: false }, true)
    expect(await key(view, 'End')).toBe(false)
    expect(view.errors).toEqual([])
    expect(v.errors).toEqual([])
  })
})
