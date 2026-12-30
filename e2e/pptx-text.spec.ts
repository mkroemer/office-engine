/** The text of a slide as the page draws it: tab stops (#262), equations (#263) and the smaller properties of #267. */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const shape = (id: number, x: number, y: number, w: number, h: number, paras: string, body = '', ln = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="T${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="EEF4FF"/></a:solidFill>${ln}</p:spPr>` +
  `<p:txBody><a:bodyPr${body}/><a:lstStyle/>${paras}</p:txBody></p:sp>`
const run = (text: string, attrs = '', kids = '') => `<a:r><a:rPr lang="en-US" sz="1800"${attrs}>${kids}</a:rPr><a:t>${text}</a:t></a:r>`
const para = (runs: string, pPr = '') => `<a:p>${pPr}${runs}</a:p>`
const COLUMNS = `<a:pPr><a:tabLst><a:tab pos="${emu(200)}"/><a:tab pos="${emu(400)}" algn="r"/></a:tabLst></a:pPr>`
const mr = (t: string) => `<m:r><a:rPr lang="en-US" sz="2400"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:latin typeface="Cambria Math"/></a:rPr><m:t>${t}</m:t></m:r>`
const EQUATION =
  `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><a14:m><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">` +
  `${mr('x=')}<m:f><m:num>${mr('−b±')}<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:sSup><m:e>${mr('b')}</m:e><m:sup>${mr('2')}</m:sup></m:sSup>${mr('−4ac')}</m:e></m:rad></m:num><m:den>${mr('2a')}</m:den></m:f></m:oMath></a14:m></mc:Choice></mc:AlternateContent>`
const line = (cmpd: string) => `<a:ln w="${emu(12)}" cmpd="${cmpd}"><a:solidFill><a:srgbClr val="203864"/></a:solidFill></a:ln>`
const cell = (t: string) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${para(run(t))}</a:txBody><a:tcPr/></a:tc>`
const table = (id: number, y: number, style: string, label: string) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="t${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${emu(860)}" y="${emu(y)}"/><a:ext cx="${emu(360)}" cy="${emu(80)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">` +
  `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${style}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="${emu(180)}"/><a:gridCol w="${emu(180)}"/></a:tblGrid><a:tr h="${emu(40)}">${cell(label)}${cell('b')}</a:tr><a:tr h="${emu(40)}">${cell('c')}${cell('d')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

const SLIDE = [
  shape(2, 20, 20, 460, 120, para(run('Name\tQty\tPrice', ' b="1"'), COLUMNS) + para(run('Apple\t12\t3.50'), COLUMNS) + para(run('Pear\t7\t10.25'), COLUMNS)),
  shape(3, 20, 160, 460, 90, para(run('Equation: ') + EQUATION)),
  shape(4, 20, 270, 460, 200,
    para(run('spaced out', ' spc="600"')) + para(run('Small Capitals', ' cap="small"')) + para(run('double', ' u="dbl"') + run(' ') + run('wavy', ' u="wavy"') + run(' ') + run('dotted struck', ' u="dotted" strike="sngStrike"')) +
      para(run('\uf0e0 arrow, \uf0fc check', '', '<a:sym typeface="Wingdings"/>')) + para(run('a big bullet'), '<a:pPr marL="457200" indent="-457200"><a:buSzPts val="4000"/><a:buChar char="•"/></a:pPr>')),
  shape(5, 500, 20, 340, 120, para(run('centred as a block')) + para(run('of two lines')), ' anchorCtr="1"'),
  shape(6, 500, 160, 160, 160, para(run('turned text')), ' rot="5400000" anchor="ctr"'),
  shape(7, 680, 160, 160, 70, '<a:p/>', '', line('dbl')),
  shape(8, 680, 250, 160, 70, '<a:p/>', '', line('thickThin')),
  table(9, 20, '{5940675A-B579-460E-94D1-54222C63F5DA}', 'grid'),
  table(10, 130, '{2D5ABB26-0587-4C30-8999-92F81FD0307C}', 'none'),
  shape(11, 500, 350, 700, 120, para(run('left\tcentre\tdecimal\tright'), TABS()) + para(run('a\tmiddle\t3.14159\tz'), TABS()) + para(run('\tb\t12.5\t100'), TABS())),
].join('')

function TABS() {
  return `<a:pPr><a:tabLst><a:tab pos="${emu(220)}" algn="ctr"/><a:tab pos="${emu(420)}" algn="dec"/><a:tab pos="${emu(670)}" algn="r"/></a:tabLst></a:pPr>`
}

/** the sample's first slide with the shapes above in place of its own, served as a file of its own */
function deck(shapes = SLIDE): Buffer {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  const at = xml.indexOf('</p:grpSpPr>') >= 0 ? xml.indexOf('</p:grpSpPr>') + '</p:grpSpPr>'.length : xml.indexOf('<p:grpSpPr/>') + '<p:grpSpPr/>'.length
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, at) + shapes + xml.slice(xml.indexOf('</p:spTree>')))
  return Buffer.from(zipSync(z))
}

const open = async (editable = true, shapes = SLIDE, before?: (v: Viewer) => Promise<unknown>, wait = true) => {
  const file = deck(shapes)
  const setup = async (v: Viewer) => {
    await v.page.route('**/gen/text.pptx', (r) => r.fulfill({ body: file }))
    await before?.(v)
  }
  const v = await viewer({ src: 'gen/text.pptx', editable, onSave: true }, { setup, wait })
  if (editable) await v.page.locator('.de-ebar').waitFor()
  return v
}

const el = (v: Viewer, id: number) => v.page.locator(`.de-slide-frame[data-slide="1"] [data-top="${id}"]`)

/** where `word` is drawn in shape `id`, px of the slide from the shape's left and top */
const at = (v: Viewer, id: number, word: string) =>
  v.page.evaluate(([id, word]) => {
    const box = document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"]`)!
    const b = box.getBoundingClientRect()
    const k = b.width / box.offsetWidth
    const walker = document.createTreeWalker(box, NodeFilter.SHOW_TEXT)
    for (let t = walker.nextNode(); t; t = walker.nextNode()) {
      const i = t.textContent!.indexOf(word as string)
      if (i < 0) continue
      const range = document.createRange()
      range.setStart(t, i)
      range.setEnd(t, i + (word as string).length)
      const r = range.getBoundingClientRect()
      return { left: (r.left - b.left) / k, right: (r.right - b.left) / k, top: (r.top - b.top) / k }
    }
    throw new Error(`no ${word}`)
  }, [id, word] as const)

/** the inset of a text box, px */
const L = 9.6

async function columns(v: Viewer, names = ['Qty', '12', '7'], prices = ['Price', '3.50', '10.25']) {
  for (const w of names) expect((await at(v, 2, w)).left).toBeCloseTo(L + 200, 0)
  for (const w of prices) expect(Math.abs((await at(v, 2, w)).right - (L + 400))).toBeLessThan(1)
}

describe('tab stops', () => {
  test('text after a tab stands at its stop: left, right, centred, decimal; on one line each', async () => {
    const v = await open(false)
    await el(v, 11).waitFor()
    
    await columns(v)
    const [c, m] = [await at(v, 11, 'centre'), await at(v, 11, 'middle')]
    expect((c.left + c.right) / 2).toBeCloseTo(L + 220, 0)
    expect((m.left + m.right) / 2).toBeCloseTo(L + 220, 0)
    expect((await at(v, 11, '.14159')).left).toBeCloseTo(L + 420, 0)
    expect((await at(v, 11, '.5')).left).toBeCloseTo(L + 420, 0)
    for (const w of ['right', 'z', '100']) expect(Math.abs((await at(v, 11, w)).right - (L + 670))).toBeLessThan(1)
    expect((await at(v, 11, 'z')).top).toBeCloseTo((await at(v, 11, 'middle')).top, 0)
  })

  test('a decimal stop goes by the number after the tab, not by the line after a break, read and edited (#318)', async () => {
    const stop = `<a:pPr><a:tabLst><a:tab pos="${emu(200)}" algn="dec"/></a:tabLst></a:pPr>`
    const slide = shape(2, 20, 20, 460, 160, para(run('a\t12.5') + '<a:br><a:rPr lang="en-US" sz="1800"/></a:br>' + run('3.75'), stop) + para(run('b\t0,125'), stop) + para(run('c\t1,234.25'), stop) + para(run('d\t7') + run(',', ' b="1"') + run('5'), stop))
    for (const editable of [false, true]) {
      const v = await open(editable, slide)
      await el(v, 2).waitFor()
      if (editable) {
        await el(v, 2).getByText('1,234.25').click()
        await v.page.locator('.de-txt-edit').waitFor()
        await v.page.waitForTimeout(200)
      }
      for (const w of ['.5', ',125', '.25']) expect((await at(v, 2, w)).left, w).toBeCloseTo(L + 200, 0)
    }
  })

  test('typing in a tabbed line keeps the columns, the caret goes before and after a tab, and the save keeps the stops', async () => {
    const v = await open()
    await el(v, 2).getByText('Apple').click()
    await v.page.locator('.de-txt-edit').waitFor()
    await columns(v)
    // to the end of the second line, back past "3.50": the caret is after the tab, then before it
    // (a click at the line's start: the Home key does not move the caret on a Mac)
    await v.page.locator('.de-txt-edit [data-pa="1"]').click({ position: { x: 1, y: 8 } })
    for (let i = 0; i < 'Apple\t12\t'.length; i++) await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.type('9')
    await v.page.keyboard.press('ArrowLeft')
    await v.page.keyboard.press('ArrowLeft')
    await v.page.keyboard.type('x')
    await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')!.textContent!.includes('12x\t93.50'))
    await columns(v, ['Qty', '12x', '7'], ['Price', '93.50', '10.25'])
    await v.page.keyboard.press('Escape')
    const saved = await v.save()
    const xml = strFromU8(unzipSync(saved.bytes)['ppt/slides/slide1.xml'])
    expect(xml).toContain('<a:t>Apple\t12x\t93.50</a:t>')
    expect(xml.split(`<a:tab pos="${emu(400)}" algn="r"/>`)).toHaveLength(4)
    const { engine } = await openFile(saved.bytes)
    const model: any = await engine.call('pptx.slide', [0])
    expect(model.els[0].text.paras[1].tabs).toEqual([{ pos: 200, a: 'left' }, { pos: 400, a: 'right' }])
  })
})

describe('equations, and the smaller properties of text', () => {
  test('an equation is typeset, in the editor too, where it is one thing the caret steps over', async () => {
    const v = await open()
    const math = el(v, 3).locator('math')
    await math.waitFor()
    expect((await math.locator('mfrac').boundingBox())!.height).toBeGreaterThan(30)
    expect(await math.evaluate((m) => [getComputedStyle(m).color, m.closest('span')!.style.fontSize])).toEqual(['rgb(192, 0, 0)', '24pt'])
    await el(v, 3).getByText('Equation').click()
    await v.page.locator('.de-txt-edit math').waitFor()
    const paraEnd = async () => {
      const p = v.page.locator('.de-txt-edit [data-pa="0"]')
      const box = (await p.boundingBox())!
      await p.click({ position: { x: box.width - 2, y: box.height / 2 } })
    }
    await paraEnd()
    await v.page.keyboard.press('ArrowLeft')
    await v.page.keyboard.type('!')
    await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')!.textContent!.startsWith('Equation: !'))
    await paraEnd()
    await v.page.keyboard.press('Backspace')
    await v.page.locator('.de-txt-edit math').waitFor({ state: 'detached' })
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.locator('.de-txt-edit math').waitFor()
  })

  test('centred and turned text, small capitals, symbols and double lines; the caret follows the turned text', async () => {
    const v = await open()
    const block = await at(v, 5, 'centred as a block')
    expect((block.left + block.right) / 2).toBeCloseTo(170, 0)
    expect((await at(v, 5, 'of two lines')).left).toBeCloseTo(block.left, 0)
    expect(await el(v, 4).getByText('Small Capitals').evaluate((e) => [getComputedStyle(e).fontVariantCaps, e.textContent])).toEqual(['small-caps', 'Small Capitals'])
    expect(await el(v, 4).innerText()).toContain('➔ arrow, ✓ check')
    // two lines, both over the fill: the last paths drawn
    expect(await el(v, 7).locator('path').evaluateAll((all) => all.slice(-2).map((p) => [p.getAttribute('stroke-width'), p.getAttribute('fill')]))).toEqual([['4', 'none'], ['4', 'none']])
    const turned = await el(v, 6).getByText('turned text').boundingBox()
    expect(turned!.height).toBeGreaterThan(turned!.width * 2)
    // a click near the end of the turned line (its lower end) puts the caret there
    await v.page.mouse.click(turned!.x + turned!.width / 2, turned!.y + turned!.height - 2)
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.type('!')
    await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')!.textContent === 'turned text!')
  })
})

/** puts the caret of the edited text before the character `o` of paragraph `pa` (after the one before it), or selects to `to` */
const select = (v: Viewer, pa: number, o: number, to = o) =>
  v.page.evaluate(([pa, o, to]) => {
    const p = document.querySelector(`.de-txt-edit [data-pa="${pa}"]`)!
    const where = (n: number): [Node, number] => {
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      for (let t = walker.nextNode(); t; t = walker.nextNode()) {
        // (an equation counts as one character)
        const atom = t.parentElement!.closest('[data-obj]')
        const len = atom ? 1 : t.textContent!.length
        if (n <= len) return atom ? [p, Array.from(p.childNodes).indexOf(atom as ChildNode) + 1] : [t, n]
        n -= len
        if (atom) while (walker.nextNode() && atom.contains(walker.currentNode));
      }
      return [p, p.childNodes.length]
    }
    getSelection()!.setBaseAndExtent(...where(o), ...where(to))
  }, [pa, o, to] as const)

/** what the paragraphs of the edited text read, their equations left out */
const lines = (v: Viewer) =>
  v.page.evaluate(() =>
    Array.from(document.querySelectorAll('.de-txt-edit [data-pa]'), (p) => {
      const copy = p.cloneNode(true) as HTMLElement
      for (const m of copy.querySelectorAll('math')) m.replaceWith('=')
      return copy.textContent!.replaceAll('\u200b', '')
    }),
  )

/** a letter composed by an input method, as an Android keyboard composes every word */
async function compose(v: Viewer, draft: string, text: string) {
  const c = await v.ctx.newCDPSession(v.page)
  for (const s of [draft, text]) await c.send('Input.imeSetComposition', { text: s, selectionStart: s.length, selectionEnd: s.length })
  await c.send('Input.insertText', { text })
  await c.detach()
}

const savedSlide = async (v: Viewer) => {
  await v.page.keyboard.press('Escape')
  return strFromU8(unzipSync((await v.save()).bytes)['ppt/slides/slide1.xml'])
}
const textsOf = (xml: string) => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join('')

describe('editing text with tabs and equations', () => {
  const STOPS = `<a:pPr><a:tabLst><a:tab pos="${emu(120)}"/><a:tab pos="${emu(240)}"/></a:tabLst></a:pPr>`
  const enter = async (v: Viewer, id: number) => {
    await el(v, id).locator('.de-txt > div').first().click()
    await v.page.locator('.de-txt-edit').waitFor()
  }

  test('an input method writes once: after a tab, before one, between two, and over one', async () => {
    const v = await open(true, shape(2, 20, 20, 460, 160, ['Apple\t', 'Pear\t12', 'a\tb\tc', 'one\ttwo'].map((t) => para(run(t), STOPS)).join('')))
    await enter(v, 2)
    const cases: [number, number, number, string][] = [
      [0, 6, 6, 'Apple\tá'],
      [1, 4, 4, 'Peará\t12'],
      [2, 2, 2, 'a\táb\tc'],
      [3, 2, 5, 'onáwo'],
    ]
    for (const [pa, o, to, want] of cases) {
      await select(v, pa, o, to)
      await compose(v, 'a', 'á')
      await v.page.waitForFunction(([pa, want]) => document.querySelector(`.de-txt-edit [data-pa="${pa}"]`)!.textContent!.replaceAll('\u200b', '') === want, [pa, want] as const, { timeout: 5000 }).catch(() => undefined)
      expect((await lines(v))[pa as number]).toBe(want)
    }
    expect(textsOf(await savedSlide(v))).toBe(cases.map((c) => c[3]).join(''))
  })

  test('an input method writes once right behind an equation at the end of a paragraph', async () => {
    const v = await open(true, shape(3, 20, 20, 460, 90, para(run('A ') + EQUATION)))
    await enter(v, 3)
    await select(v, 0, 3)
    await compose(v, 'a', 'á')
    await v.page.waitForTimeout(600)
    expect(await lines(v)).toEqual(['A =á'])
    expect(textsOf(await savedSlide(v)).replace(/^A /, '')).toBe('á')
  })

  test('a key lays out the tabs of the edited box only', async () => {
    const box = (id: number, y: number, text: string) => shape(id, 20, y, 460, 60, para(run(text), STOPS))
    const v = await open(true, box(2, 20, 'a\tb') + box(3, 100, 'c\td') + box(4, 180, 'none'))
    /** the shapes whose tabs were laid out by typing a letter */
    const laidByKey = async () => {
      await v.page.evaluate(() => {
        const w = window as any
        w.laid = new Set<string>()
        w.watch?.disconnect()
        w.watch = new MutationObserver((all) => all.forEach((m) => w.laid.add((m.target as Element).closest('[data-top]')!.getAttribute('data-top'))))
        w.watch.observe(document.querySelector('.de-slide-frame[data-slide="1"]')!, { subtree: true, attributeFilter: ['data-on'] })
      })
      await v.page.keyboard.type('x')
      // (before the edit is written and the slide read again, which lays all of them)
      const laid = await v.page.evaluate(() => [...(window as any).laid])
      await v.page.waitForTimeout(900)
      return laid
    }
    await enter(v, 4)
    expect(await laidByKey()).toEqual([])
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Escape')
    await enter(v, 2)
    await v.page.waitForTimeout(900)
    expect(await laidByKey()).toEqual(['2'])
  })

  test('cut and paste keeps the characters of a symbol font, on the page and in the file', async () => {
    const v = await open(true, shape(2, 20, 20, 460, 90, para(run('\uf0fc', '', '<a:sym typeface="Wingdings"/>') + run(' done'))))
    await enter(v, 2)
    await select(v, 0, 0, 1)
    // (what the editor's handler left on the clipboard, read by a listener after it)
    await v.page.evaluate(() =>
      document.addEventListener('cut', (e) => ((window as any).clip = Object.fromEntries([...e.clipboardData!.types].map((t) => [t, e.clipboardData!.getData(t)])))),
    )
    await v.page.keyboard.press('ControlOrMeta+x')
    await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')!.textContent === ' done')
    const clip: Record<string, string> = await v.page.evaluate(() => (window as any).clip)
    expect(Object.keys(clip).sort()).toEqual(['application/x-office-engine-slide-text', 'text/html', 'text/plain'])
    // for other programs: what is drawn, with its look and none of the viewer's attributes
    expect(clip['text/html']).toContain('✓')
    expect(clip['text/html']).toContain('Wingdings')
    expect(clip['text/html']).toContain('font-size:18pt')
    expect(clip['text/html']).not.toMatch(/data-|contenteditable|class=/)
    expect(clip['text/plain']).toBe('\uf0fc')
    await select(v, 0, 5)
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.page.waitForTimeout(600)
    expect(await lines(v)).toEqual([' done✓'])
    const xml = await savedSlide(v)
    expect(textsOf(xml)).toBe(' done\uf0fc')
    expect(xml).toMatch(/<a:sym typeface="Wingdings"\/><\/a:rPr><a:t>\uf0fc<\/a:t>/)
  })
})

describe('when tabs are laid out', () => {
  const STOP = `<a:pPr><a:tabLst><a:tab pos="${emu(200)}"/></a:tabLst></a:pPr>`

  test('a centred or right-aligned line counts its stops from the margin, as the PDF does', async () => {
    const paras = ['ctr', 'r'].map((algn, i) => para(run(`${'mn'[i]}0\t${'mn'[i]}1`), STOP.replace('<a:pPr>', `<a:pPr algn="${algn}">`))).join('')
    const v = await open(false, shape(2, 20, 20, 460, 90, paras))
    await el(v, 2).waitFor()
    for (const [w, algn] of [['m', 'ctr'], ['n', 'r']]) {
      const [a, b] = [await at(v, 2, `${w}0`), await at(v, 2, `${w}1`)]
      expect(b.left - a.left).toBeCloseTo(200, 0)
      if (algn === 'r') expect(Math.abs(b.right - (460 - L))).toBeLessThan(1)
      else expect((a.left + b.right) / 2).toBeCloseTo(230, 0)
    }
  })

  test('a slide drawn while hidden is laid out when it is shown', async () => {
    const v = await open(false, SLIDE, (v) =>
      v.page.addInitScript(() =>
        document.addEventListener('DOMContentLoaded', () => {
          const s = document.createElement('style')
          s.id = 'hide'
          s.textContent = 'body{display:none}'
          document.documentElement.appendChild(s)
        }),
      ),
      false,
    )
    await v.page.locator('.de-slide-frame[data-slide="1"] [data-top="2"]').waitFor({ state: 'attached' })
    await v.page.evaluate(() => document.getElementById('hide')!.remove())
    await v.page.waitForTimeout(500)
    await columns(v)
  })

  test('the cost of a layout grows with the number of text boxes, not with its square', async () => {
    const timed = async (count: number) => {
      const boxes = Array.from({ length: count }, (_, i) => shape(100 + i, (i % 20) * 60, Math.floor(i / 20) * 20, 60, 20, para(run('a\tb', ''), STOP))).join('')
      const v = await open(false, boxes)
      await v.page.waitForTimeout(1500)
      // (what a font that arrives does: all of them again)
      return v.page.evaluate(() => {
        const times = Array.from({ length: 5 }, () => {
          const t = performance.now()
          document.fonts.dispatchEvent(new Event('loadingdone'))
          document.body.getBoundingClientRect()
          return performance.now() - t
        })
        return times.sort((a, b) => a - b)[2]
      })
    }
    const [few, many] = [await timed(150), await timed(600)]
    console.log(`tab layout: 150 boxes ${few.toFixed(1)} ms, 600 boxes ${many.toFixed(1)} ms`)
    expect(many / few).toBeLessThan(9)
  }, 60_000)
})
