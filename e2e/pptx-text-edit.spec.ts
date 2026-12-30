/** The commands on the text of a slide, by their keys and buttons (#818 #821 #822 #823 #824 #694 #695) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const run = (text: string, rPr = '') => `<a:r><a:rPr lang="en-US"${rPr}/><a:t>${text}</a:t></a:r>`
/** a text box at `y` px of the slide (`data-top` is its id: 10, 11…) */
const box = (id: number, y: number, paras: string, body = '', style = '', fill = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="T${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="${y * 9525}"/><a:ext cx="6000000" cy="1200000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</p:spPr>` +
  `<p:txBody><a:bodyPr>${body}</a:bodyPr><a:lstStyle>${style}</a:lstStyle>${paras}</p:txBody></p:sp>`

/** the sample's first slide with these boxes in place of its own shapes */
async function open(...boxes: string[]) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + boxes.join('') + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/text.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/text.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
const shape = (v: Viewer, k: number) => v.page.locator(`.de-slide-frame[data-slide="1"] [data-top="${k + 10}"]`)
const enter = async (v: Viewer, k: number) => {
  await shape(v, k).click({ position: { x: 20, y: 14 } })
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.waitForFunction(() => document.activeElement?.classList.contains('de-txt-edit'))
}
const slideXml = async (v: Viewer) => strFromU8(unzipSync((await v.save()).bytes)['ppt/slides/slide1.xml'])
const texts = async (v: Viewer) => [...(await slideXml(v)).matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1])
/** longer than the pause after which what was typed is written and typing begins a new step */
const pause = (v: Viewer) => v.page.waitForTimeout(1800)
const key = (v: Viewer, k: string) => v.page.keyboard.press(k)
const shows = (v: Viewer, k: number, text: string) => v.page.waitForFunction(([s, t]) => document.querySelector(`[data-slide="1"] [data-top="${s}"]`)?.textContent === t, [String(k + 10), text] as const)
const anchored = async (v: Viewer) => / anchor="b"/.test(await slideXml(v))
const settled = (v: Viewer) => v.page.waitForTimeout(700)
/** the editor follows the selection a frame later: what a step's Undo brings back */
const followed = (v: Viewer) => v.page.evaluate(() => new Promise<void>((r) => requestAnimationFrame(() => requestAnimationFrame(() => r()))))

test('Undo in a box takes back the last action: the alignment, then what was typed before it; Redo brings both (#818)', async () => {
  const v = await open(box(10, 100, `<a:p>${run('Title 1')}</a:p>`))
  await enter(v, 0)
  await key(v, 'ControlOrMeta+a')
  await key(v, 'ArrowLeft')
  await v.page.keyboard.type('ABC ')
  await pause(v)
  await v.pick('Vertical align', 'Bottom')
  await settled(v)
  await key(v, 'ControlOrMeta+z')
  await settled(v)
  expect(await texts(v)).toEqual(['ABC Title 1'])
  expect(await anchored(v)).toBe(false)
  await key(v, 'ControlOrMeta+z')
  await shows(v, 0, 'Title 1')
  await key(v, 'ControlOrMeta+y')
  await shows(v, 0, 'ABC Title 1')
  await key(v, 'ControlOrMeta+y')
  await settled(v)
  expect(await anchored(v)).toBe(true)
  expect(v.errors).toEqual([])
})

test('Undo in another box, by the key and by the button, takes back what was typed in the first (#818)', async () => {
  const v = await open(box(10, 100, `<a:p>${run('First')}</a:p>`), box(11, 300, `<a:p>${run('Second')}</a:p>`))
  for (const by of ['key', 'button']) {
    await enter(v, 0)
    await key(v, 'ControlOrMeta+a')
    await key(v, 'ArrowRight')
    await v.page.keyboard.type(' WRONG')
    await enter(v, 1)
    if (by === 'key') await key(v, 'ControlOrMeta+z')
    else await v.btn('Undo').click()
    await shows(v, 0, 'First')
    expect(await texts(v)).toEqual(['First', 'Second'])
  }
  expect(v.errors).toEqual([])
})

test('Undo with nothing anywhere to take back leaves the text open; with all typing undone it goes on to what was before (#818)', async () => {
  const v = await open(box(10, 100, `<a:p>${run('First')}</a:p>`), box(11, 300, `<a:p>${run('Second')}</a:p>`))
  await enter(v, 0)
  await key(v, 'ControlOrMeta+z')
  await settled(v)
  await v.page.keyboard.type('!')
  await pause(v)
  await key(v, 'ControlOrMeta+z')
  await key(v, 'ControlOrMeta+z')
  await settled(v)
  expect(await v.page.locator('.de-txt-edit').count()).toBe(1)
  // typed in the second box after the first: two presses in the second take both back, one each
  await v.page.keyboard.type('!')
  await enter(v, 1)
  await v.page.keyboard.type('?')
  await pause(v)
  await key(v, 'ControlOrMeta+z')
  await key(v, 'ControlOrMeta+z')
  await settled(v)
  expect((await texts(v)).join('|')).not.toContain('!')
  expect((await texts(v)).join('|')).not.toContain('?')
  expect(v.errors).toEqual([])
})

test('the size buttons step each run from its own size (#821); a shrunk box says and takes the size of the file (#694)', async () => {
  const v = await open(box(10, 100, `<a:p>${run('Total ', ' sz="2400"')}${run('1,250', ' sz="4000"')}</a:p>`), box(11, 300, `<a:p>${run('Item one', ' sz="3200"')}</a:p>`, '<a:normAutofit fontScale="62500"/>'))
  await enter(v, 0)
  await key(v, 'ControlOrMeta+a')
  await v.btn('Increase font size').click()
  await settled(v)
  expect((await slideXml(v)).match(/ sz="\d+"/g)!.slice(0, 2)).toEqual([' sz="2800"', ' sz="4400"'])

  await enter(v, 1)
  await key(v, 'ControlOrMeta+a')
  const size = v.page.getByRole('textbox', { name: 'Font size' })
  const drawn = () => v.page.locator('.de-txt-edit [data-o]').first().evaluate((e) => parseFloat(getComputedStyle(e).fontSize))
  expect(await size.inputValue()).toBe('32')
  const before = await drawn()
  await v.btn('Increase font size').click()
  await settled(v)
  expect(await size.inputValue()).toBe('36')
  expect(await drawn()).toBeGreaterThan(before)
  expect(await slideXml(v)).toContain('sz="3600"')
  await size.fill('24')
  await size.press('Enter')
  await settled(v)
  expect(await slideXml(v)).toContain('sz="2400"')
  // (the text fits its box: the file's factor is worked out anew, and it is drawn at 24 pt, #228)
  expect(await drawn()).toBeCloseTo(32, 0)
  expect(v.errors).toEqual([])
})

test('typed into an empty box on a dark fill, the text has its colour from the first letter; a box emptied keeps its look (#695)', async () => {
  const white = '<a:lvl1pPr><a:defRPr sz="3200"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:defRPr></a:lvl1pPr>'
  const v = await open(
    box(10, 100, '<a:p><a:endParaRPr lang="en-US"/></a:p>', '', white, '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>'),
    box(11, 300, `<a:p>${run('Revenue', ' sz="4400" b="1"')}</a:p>`),
  )
  await enter(v, 0)
  const look = () => v.page.locator('.de-txt-edit [data-o]').first().evaluate((e) => [getComputedStyle(e).color, getComputedStyle(e).fontSize, getComputedStyle(e).fontWeight])
  // (the empty place itself, where the caret and a composition are: its color)
  expect((await look())[0]).toBe('rgb(255, 255, 255)')
  await v.page.keyboard.type('P')
  expect((await look())[0]).toBe('rgb(255, 255, 255)')

  await enter(v, 1)
  const full = await look()
  await key(v, 'ControlOrMeta+a')
  await key(v, 'Backspace')
  // (empty: the color and the size; the weight is the typed text's)
  expect((await look()).slice(0, 2)).toEqual(full.slice(0, 2))
  await settled(v)
  await v.page.keyboard.type('Cost')
  expect(await look()).toEqual(full)
  await settled(v)
  expect(await slideXml(v)).toContain('<a:r><a:rPr lang="en-US" sz="4400" b="1"/><a:t>Cost</a:t></a:r>')
  expect(v.errors).toEqual([])
})

test('Ctrl+B and Clear formatting reach the slide number of a line (#824, #823)', async () => {
  const field = '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US" sz="4000"/><a:t>1</a:t></a:fld>'
  const v = await open(box(10, 100, `<a:p>${run('Page ', ' sz="4000"')}${field}</a:p>`))
  await enter(v, 0)
  await key(v, 'ControlOrMeta+a')
  await key(v, 'ControlOrMeta+b')
  await settled(v)
  expect((await slideXml(v)).match(/ b="1"/g)).toHaveLength(2)
  await v.btn('Clear formatting').click()
  await settled(v)
  const xml = await slideXml(v)
  expect(xml).not.toContain(' sz="')
  expect(xml).not.toContain(' b="')
  expect(xml).toContain('type="slidenum"><a:rPr lang="en-US"/>')
  expect(v.errors).toEqual([])
})

test('select all stays one through keys that move nothing: the empty last paragraph is centred, and its end made bold', async () => {
  const p = (text: string) => `<a:p>${text ? run(text) : ''}</a:p>`
  const v = await open(box(10, 100, p('One') + p('Two') + p('')))
  await enter(v, 0)
  await key(v, 'ControlOrMeta+a')
  await settled(v)
  await key(v, 'ControlOrMeta+c')
  await key(v, 'F8')
  await key(v, 'ControlOrMeta+Shift+c')
  await v.btn('Center').click()
  await key(v, 'ControlOrMeta+c')
  await v.btn('Bold').click()
  await settled(v)
  const xml = await slideXml(v)
  expect(xml.match(/algn="ctr"/g)).toHaveLength(3)
  expect(xml).toMatch(/<a:endParaRPr[^>]* b="1"/)
  // moved away and selected again by hand down to the empty paragraph: that one is not selected
  await v.page.locator('.de-txt-edit [data-pa="0"]').click({ position: { x: 1, y: 8 } })
  await key(v, 'Shift+ArrowDown')
  await key(v, 'Shift+ArrowDown')
  await settled(v)
  await v.btn('Align right').click()
  await settled(v)
  const after = await slideXml(v)
  expect([after.match(/algn="r"/g)?.length, after.match(/algn="ctr"/g)?.length]).toEqual([2, 1])
  expect(v.errors).toEqual([])
})

test('a select-all that Undo gives back is one again: the empty last paragraph is centred with the rest', async () => {
  const p = (text: string) => `<a:p>${text ? run(text) : ''}</a:p>`
  const v = await open(box(10, 100, p('One') + p('Two') + p('')))
  await enter(v, 0)
  await key(v, 'ControlOrMeta+a')
  await settled(v)
  await v.page.keyboard.type('x')
  await key(v, 'ControlOrMeta+z')
  await settled(v)
  await v.btn('Center').click()
  await settled(v)
  expect((await slideXml(v)).match(/algn="ctr"/g)).toHaveLength(3)
  expect(v.errors).toEqual([])
})

/** the paragraphs of the first box, as saved and read again */
const savedParas = async (v: Viewer) => {
  const slide = (await (await openFile((await v.save()).bytes)).engine.call('pptx.slide', [0])) as any
  return slide.els.find((e: any) => e.sid === 10).text.paras
}

describe('the start of a bulleted line (#380)', () => {
  const lineStart = process.platform === 'darwin' ? 'Meta+ArrowLeft' : 'Home'
  const lineEnd = process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End'
  const item = (text: string, lvl = 0) => `<a:p><a:pPr marL="${342900 + lvl * 457200}" lvl="${lvl}" indent="-342900"><a:buChar char="${lvl ? '–' : '•'}"/></a:pPr>${run(text)}</a:p>`
  const beta = async (lvl = 1) => {
    const v = await open(box(10, 120, item('Alpha') + item('Beta', lvl)))
    await enter(v, 0)
    await v.page.locator('.de-txt-edit [data-pa="1"]').click({ position: { x: 200, y: 10 } })
    await caretIs(v, 1, 4)
    await followed(v)
    return v
  }
  /** the paragraph and offset of the caret, counted in the text */
  const caretIs = (v: Viewer, pa: number, o: number) =>
    v.page.waitForFunction(
      ([pa, o]) => {
        const s = getSelection()!
        const p = s.focusNode?.parentElement?.closest('[data-pa]') ?? (s.focusNode as Element | null)?.closest?.('[data-pa]')
        if (!s.focusNode || p?.getAttribute('data-pa') !== String(pa)) return false
        const r = document.createRange()
        r.selectNodeContents(p)
        r.setEnd(s.focusNode, s.focusOffset)
        return r.toString().length === o
      },
      [pa, o] as const,
    )
  const lines = (v: Viewer) =>
    v.page.evaluate(() => [...document.querySelectorAll('.de-txt-edit [data-pa]')].map((p) => [p.getAttribute('data-bul'), p.textContent!.replace('\u200b', '')]))

  test('what is typed after Home, ← or a click on the bullet goes before the text', async () => {
    for (const go of ['home', 'left', 'click']) {
      const v = await beta()
      if (go === 'home') await v.page.keyboard.press(lineStart)
      else if (go === 'left') for (let i = 0; i < 4; i++) await v.page.keyboard.press('ArrowLeft')
      else {
        const b = (await v.page.locator('.de-txt-edit [data-pa="1"] [data-o]').boundingBox())!
        await v.page.mouse.click(b.x - 14, b.y + b.height / 2)
      }
      await caretIs(v, 1, 0)
      await v.page.keyboard.type('X')
      expect(await lines(v)).toEqual([['•', 'Alpha'], ['–', 'XBeta']])
      await v.ctx.close()
    }
  })

  test('← at the start of an item goes to the end of the one before; a selection from the start holds no bullet', async () => {
    const v = await beta()
    await v.page.keyboard.press(lineStart)
    await v.page.keyboard.press('ArrowLeft')
    await caretIs(v, 0, 5)
    await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.press(`Shift+${lineEnd}`)
    expect(await v.page.evaluate(() => getSelection()!.toString())).toBe('Beta')
    await v.page.keyboard.type('Y')
    expect(await lines(v)).toEqual([['•', 'Alpha'], ['–', 'Y']])
  })

  test('Backspace at the start takes the bullet away first, then joins; Undo gives each back', async () => {
    const v = await beta()
    await v.page.keyboard.press(lineStart)
    await v.page.keyboard.press('Backspace')
    expect(await lines(v)).toEqual([['•', 'Alpha'], [null, 'Beta']])
    await v.page.keyboard.press('Backspace')
    expect(await lines(v)).toEqual([['•', 'AlphaBeta']])
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.keyboard.press('ControlOrMeta+z')
    expect(await lines(v)).toEqual([['•', 'Alpha'], ['–', 'Beta']])
  })

  test('a new empty item: one Backspace takes its bullet and keeps the line', async () => {
    const v = await beta()
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.press('Backspace')
    expect(await v.page.locator('.de-txt-edit [data-pa]').count()).toBe(3)
    await v.page.keyboard.type('plain')
    expect((await lines(v))[2]).toEqual([null, 'plain'])
  })

  test('Tab is a level at the start of an item and a tab within it', async () => {
    const v = await beta()
    await v.page.keyboard.press('ArrowLeft')
    // (Undo brings back the selection the editor had followed: a key later than a frame, as a person's is)
    await followed(v)
    await v.page.keyboard.press('Tab')
    expect((await lines(v))[1]).toEqual(['–', 'Bet\ta'])
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.keyboard.press(lineStart)
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.press('Tab')
    expect((await lines(v))[1]).toEqual(['–', 'Beta'])
    await v.page.keyboard.press('Escape')
    await v.page.waitForFunction(() => !document.querySelector('.de-txt-edit'))
    const paras = await savedParas(v)
    expect(paras.map((p: any) => [p.lvl ?? 0, p.runs.map((r: any) => r.text).join('')])).toEqual([[0, 'Alpha'], [3, 'Beta']])
  })

  test('words composed at the start of an item go into its text', async () => {
    const v = await beta()
    await v.page.keyboard.press(lineStart)
    const cdp = await v.ctx.newCDPSession(v.page)
    await cdp.send('Input.imeSetComposition', { text: 'd', selectionStart: 1, selectionEnd: 1 })
    await cdp.send('Input.imeSetComposition', { text: 'đ', selectionStart: 1, selectionEnd: 1 })
    await cdp.send('Input.insertText', { text: 'đ' })
    await caretIs(v, 1, 1)
    expect(await lines(v)).toEqual([['•', 'Alpha'], ['–', 'đBeta']])
  })
})

describe('copy, cut and paste of text (#379)', () => {
  const item = (text: string, rPr = '') => `<a:p><a:pPr marL="342900" indent="-342900"><a:buChar char="•"/></a:pPr>${run(text, rPr)}</a:p>`
  const lines = (v: Viewer) =>
    v.page.evaluate(() => [...document.querySelectorAll('.de-txt-edit [data-pa]')].map((p) => [p.getAttribute('data-bul'), p.textContent!.replace('\u200b', '')]))

  test('lines cut and pasted keep their bold and get no bullet in their text', async () => {
    const v = await open(box(10, 120, item('alpha', ' b="1"') + item('beta')))
    await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    await enter(v, 0)
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.press('ControlOrMeta+x')
    await v.page.waitForFunction(() => !document.querySelector('.de-txt-edit')!.textContent!.includes('alpha'))
    expect(await v.page.evaluate(() => navigator.clipboard.readText())).toBe('alpha\nbeta')
    await v.page.keyboard.press('ControlOrMeta+v')
    expect(await lines(v)).toEqual([['•', 'alpha'], ['•', 'beta']])
    const paras = await savedParas(v)
    expect(paras.map((p: any) => p.runs.map((r: any) => [r.text, !!r.b]))).toEqual([[['alpha', true]], [['beta', false]]])
  })

  test('formatted text of another program arrives with its levels and formats, in an empty box', async () => {
    const v = await open(box(10, 120, '<a:p><a:pPr marL="342900" indent="-342900"><a:buChar char="•"/></a:pPr><a:endParaRPr lang="en-US"/></a:p>'))
    await enter(v, 0)
    await v.page.evaluate(() => {
      const data = new DataTransfer()
      data.setData('text/html', '<meta charset="utf-8"><ul><li>one <b>bold</b><ul><li><span style="color:#ff0000;font-style:italic">nested</span></li></ul></li></ul>')
      data.setData('text/plain', 'one bold\nnested')
      document.querySelector('.de-txt-edit')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: data, bubbles: true, cancelable: true }))
    })
    expect(await lines(v)).toEqual([['•', 'one bold'], ['•', 'nested']])
    const paras = await savedParas(v)
    expect(paras.map((p: any) => [p.lvl ?? 0, p.runs.map((r: any) => [r.text, !!r.b, !!r.i, r.color === '#ff0000'])])).toEqual([
      [0, [['one ', false, false, false], ['bold', true, false, false]]],
      [1, [['nested', false, true, true]]],
    ])
    await v.page.locator('.de-txt-edit').focus()
  })
})

describe('the arrows leave a table cell at the ends of its text (#387)', () => {
  const cell = (text: string, attrs = '') => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${run(text, ' sz="1800"')}</a:p></a:txBody><a:tcPr${attrs}/></a:tc>`
  const row = (...cells: string[]) => `<a:tr h="952500">${cells.join('')}</a:tr>`
  const table = (...rows: string[]) =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="10" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="3810000" cy="1905000"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>${'<a:gridCol w="1905000"/>'.repeat(2)}</a:tblGrid>${rows.join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  /** the cell the caret is in and its offset there */
  const at = (v: Viewer) =>
    v.page.evaluate(() => {
      const td = document.querySelector('.de-txt-edit')?.closest('td')
      const s = getSelection()!
      const p = s.focusNode && (s.focusNode.nodeType === 1 ? (s.focusNode as Element) : s.focusNode.parentElement)!.closest('[data-pa]')
      if (!td || !p) return ''
      const r = document.createRange()
      r.selectNodeContents(p)
      r.setEnd(s.focusNode!, s.focusOffset)
      return `${td.getAttribute('data-cell')}@${r.toString().length}`
    })
  const lineStart = process.platform === 'darwin' ? 'Meta+ArrowLeft' : 'Home'
  const lineEnd = process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End'
  const goes = async (v: Viewer, k: string, to: string) => {
    await key(v, k)
    await v.page.waitForFunction(() => document.activeElement?.classList.contains('de-txt-edit'))
    await followed(v)
    expect([k, await at(v)]).toEqual([k, to])
  }
  const click = async (v: Viewer, c: string) => {
    await v.page.locator(`.de-slide-frame[data-slide="1"] [data-cell="${c}"]`).click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.waitForFunction(() => document.activeElement?.classList.contains('de-txt-edit'))
  }

  test('→ and ← go to the next and the cell before, ↓ and ↑ to the one below and above', async () => {
    const v = await open(table(row(cell('ab'), cell('cd')), row(cell('ef'), cell('gh'))))
    await click(v, '0,0')
    await key(v, lineEnd)
    await goes(v, 'ArrowRight', '0,1@0')
    await goes(v, 'ArrowLeft', '0,0@2')
    await goes(v, 'ArrowDown', '1,0@0')
    await key(v, lineStart)
    await goes(v, 'ArrowUp', '0,0@2')
    expect(v.errors).toEqual([])
  })

  test('turned text: an arrow leaves the cell only from an end of the text', async () => {
    const v = await open(table(row(cell('ab', ' vert="vert270"'), cell('cd', ' vert="vert"'))))
    await click(v, '0,1')
    // (← goes back a character in turned text on a Mac, and to the next line elsewhere: neither leaves from the middle)
    await v.page.evaluate(() => {
      const text = document.createTreeWalker(document.querySelector('.de-txt-edit [data-pa]')!, NodeFilter.SHOW_TEXT).nextNode()!
      getSelection()!.collapse(text, 1)
    })
    await key(v, 'ArrowLeft')
    await followed(v)
    expect(await at(v)).toStartWith('0,1@')
    await key(v, lineStart)
    await goes(v, 'ArrowLeft', '0,0@2')
    await goes(v, 'ArrowRight', '0,1@0')
    expect(v.errors).toEqual([])
  })
})

describe('text that shrinks to fit its box is shrunk as it is typed (#228)', () => {
  const line = (text: string) => `<a:p>${run(text, ' sz="2800"')}</a:p>`
  const bodyPr = async (v: Viewer) => /<a:bodyPr[^>]*?(\/>|>.*?<\/a:bodyPr>)/.exec(await slideXml(v))![0]
  /** how far the last line ends below the box (px) */
  const over = (v: Viewer) =>
    shape(v, 0).evaluate((s) => {
      const last = [...s.querySelectorAll('[data-pa], .de-txt > div')].at(-1)!.getBoundingClientRect()
      return Math.round(last.bottom - s.getBoundingClientRect().bottom)
    })
  const scale = async (v: Viewer) => Number(/fontScale="(\d+)"/.exec(await bodyPr(v))?.[1] ?? 100000)
  const lineEnd = process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End'

  test('lines past the box make it smaller, without them it is full size again; sizes stay the file’s', async () => {
    const v = await open(box(10, 100, line('one'), '<a:normAutofit/>'))
    await enter(v, 0)
    await key(v, lineEnd)
    for (let i = 0; i < 6; i++) {
      await key(v, 'Enter')
      await v.page.keyboard.type('more')
    }
    await pause(v)
    expect(await scale(v)).toBeLessThan(100000)
    expect(await over(v)).toBeLessThanOrEqual(1)
    expect([...(await slideXml(v)).matchAll(/ sz="(\d+)"/g)].map((m) => m[1]).filter((s) => s !== '2800')).toEqual([])
    for (let i = 0; i < 6 * 5; i++) await key(v, 'Backspace')
    await pause(v)
    expect(await texts(v)).toEqual(['one'])
    expect(await bodyPr(v)).toBe('<a:bodyPr><a:normAutofit/></a:bodyPr>')
    expect(v.errors).toEqual([])
  })

  test('in columns: the text is shrunk until it needs no further column', async () => {
    const v = await open(box(10, 100, line('one'), '<a:normAutofit/>').replace('<a:bodyPr>', '<a:bodyPr numCol="2">'))
    // (the box of text in columns holds the element that is typed in)
    await shape(v, 0).getByText('one').click()
    await v.page.locator('.de-txt-edit').waitFor()
    await key(v, lineEnd)
    for (let i = 0; i < 7; i++) {
      await key(v, 'Enter')
      await v.page.keyboard.type('more')
    }
    await pause(v)
    expect(await scale(v)).toBeLessThan(100000)
    expect(await over(v)).toBeLessThanOrEqual(1)
    expect(v.errors).toEqual([])
  })

  test('Undo brings the size back with the text, and a box nobody typed in is left as it is', async () => {
    const full = Array.from({ length: 7 }, (_, i) => line(`line ${i}`)).join('')
    const v = await open(box(10, 100, line('one'), '<a:normAutofit/>'), box(11, 300, full, '<a:normAutofit fontScale="90000"/>'))
    await enter(v, 1)
    await enter(v, 0)
    await key(v, lineEnd)
    for (let i = 0; i < 6; i++) await key(v, 'Enter')
    await v.page.keyboard.type('end')
    await pause(v)
    expect(await over(v)).toBeLessThanOrEqual(1)
    const bodies = async () => [...(await slideXml(v)).matchAll(/<a:bodyPr[^>]*?(?:\/>|>.*?<\/a:bodyPr>)/g)].map((m) => m[0])
    expect((await bodies())[1]).toBe('<a:bodyPr><a:normAutofit fontScale="90000"/></a:bodyPr>')
    const paragraphs = () => shape(v, 0).locator('[data-pa]').count()
    for (let i = 0; i < 12 && ((await paragraphs()) > 1 || (await texts(v))[0] !== 'one'); i++) {
      await key(v, 'ControlOrMeta+z')
      await settled(v)
    }
    expect((await texts(v))[0]).toBe('one')
    expect((await bodies())[0]).toBe('<a:bodyPr><a:normAutofit/></a:bodyPr>')
    expect(v.errors).toEqual([])
  })
})

test('what is typed into a box clicked right after typing in one that shrinks is all there', async () => {
  const line = `<a:p>${run('one', ' sz="2800"')}</a:p>`
  const v = await open(box(10, 100, line.repeat(4), '<a:normAutofit/>'), box(11, 300, `<a:p>${run('two')}</a:p>`))
  await enter(v, 0)
  // (the caret on the last line: a place the box clicked next has not)
  for (let i = 0; i < 4; i++) await key(v, 'ArrowDown')
  await v.page.keyboard.type('xx')
  // (at once: what was typed is written when the box is left)
  await enter(v, 1)
  await v.page.keyboard.type('ZZZZZ', { delay: 30 })
  await pause(v)
  const all = await texts(v)
  expect(all.at(-1)!.replace('ZZZZZ', '')).toBe('two')
  expect(all.at(-1)).toContain('ZZZZZ')
  expect(await slideXml(v)).toContain('lnSpcReduction')
  expect(v.errors).toEqual([])
})

test('↑ and ↓ leave a table cell from its first and last line only, where the text wraps', async () => {
  const cell = (text: string) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${run(text, ' sz="1800"')}</a:p></a:txBody><a:tcPr/></a:tc>`
  const table =
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="10" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="1600000" cy="1905000"/></p:xfrm>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="1600000"/></a:tblGrid>' +
    ['above', 'alpha bravo charlie delta echo foxtrot golf hotel', 'below'].map((t) => `<a:tr h="635000">${cell(t)}</a:tr>`).join('') +
    '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
  const v = await open(table)
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-cell="1,0"]').click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.waitForFunction(() => document.activeElement?.classList.contains('de-txt-edit'))
  const at = () => v.page.evaluate(() => {
    const s = getSelection()!
    const r = document.createRange()
    r.selectNodeContents(document.querySelector('.de-txt-edit [data-pa]')!)
    r.setEnd(s.focusNode!, s.focusOffset)
    return [document.querySelector('.de-txt-edit')!.closest('td')!.getAttribute('data-cell'), r.toString().length] as const
  })
  const press = async (k: string) => {
    await key(v, k)
    await followed(v)
    await followed(v)
    return at()
  }
  const start = process.platform === 'darwin' ? 'Meta+ArrowLeft' : 'Home'
  const end = process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End'
  for (let i = 0; i < 8; i++) await key(v, 'ArrowUp')
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-cell="1,0"]').click()
  await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')?.closest('td')?.getAttribute('data-cell') === '1,0')
  // to the start of the first line, then to the start of the second
  let o = (await at())[1]
  while (o > 0) o = (await press('ArrowLeft'))[1]
  const second = await press('ArrowDown')
  expect(second[0]).toBe('1,0')
  expect(second[1]).toBeGreaterThan(0)
  // ↑ from there is the first line, not the cell above; from the first, the cell above
  expect(await press('ArrowUp')).toEqual(['1,0', 0])
  expect((await press('ArrowUp'))[0]).toBe('0,0')
  // the end of the first line is on the first line too
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-cell="1,0"]').click()
  await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')?.closest('td')?.getAttribute('data-cell') === '1,0')
  o = (await at())[1]
  while (o > 0) o = (await press('ArrowLeft'))[1]
  await key(v, end)
  expect((await press('ArrowDown'))[0]).toBe('1,0')
  // to the last line: ↓ on it goes below
  for (let i = 0; i < 6 && (await at())[0] === '1,0' && (await at())[1] < 49; i++) await press('ArrowDown')
  await key(v, start)
  expect((await press('ArrowDown'))[0]).toBe('2,0')
  expect(v.errors).toEqual([])
})

test('copied from slides that are shown, the text has what it says itself: no drawn size, no bullet', async () => {
  const para = `<a:p><a:pPr marL="342900" indent="-342900"><a:buChar char="•"/></a:pPr>${run('Item ', ' sz="4000"')}${run('bold', ' sz="4000" b="1"')}</a:p>`
  const v = await open(box(10, 100, para + para, '<a:normAutofit fontScale="50000"/>'), box(11, 300, `<a:p>${run('plain words')}</a:p>`))
  const copied = (from: number, to: number) =>
    v.page.evaluate(([a, b]) => {
      const el = (id: number) => document.querySelector(`[data-slide="1"] [data-top="${id}"] .de-txt`)!
      const r = document.createRange()
      r.setStart(el(a), 0)
      r.setEnd(el(b), el(b).childNodes.length)
      getSelection()!.removeAllRanges()
      getSelection()!.addRange(r)
      const data = new DataTransfer()
      el(a).dispatchEvent(new ClipboardEvent('copy', { clipboardData: data, bubbles: true, cancelable: true }))
      return { plain: data.getData('text/plain'), html: data.getData('text/html') }
    }, [from, to] as const)
  const list = await copied(10, 10)
  expect(list.plain).toBe('Item bold\nItem bold')
  expect(list.html).toContain('<li><span style="font-size:40pt">Item </span>')
  expect(list.html).not.toMatch(/font-size:20pt|Calibri|color|•/)
  const words = await copied(11, 11)
  expect(words).toEqual({ plain: 'plain words', html: '<p>plain words</p>' })
  expect(v.errors).toEqual([])
})

describe('copy from slides that are shown, not edited (#379)', () => {
  const item = (text: string) => `<a:p><a:pPr marL="342900" indent="-342900"><a:buChar char="•"/></a:pPr>${run(text, ' sz="2800"')}</a:p>`
  const cell = (text: string) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${run(text, ' sz="1800"')}</a:p></a:txBody><a:tcPr/></a:tc>`
  const table =
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="20" name="G"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="2857500"/><a:ext cx="3810000" cy="1905000"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>${'<a:gridCol w="1905000"/>'.repeat(2)}</a:tblGrid>` +
    `<a:tr h="952500">${cell('c00')}${cell('c01')}</a:tr><a:tr h="952500">${cell('c10')}${cell('c11')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

  /** a deck of one slide with these shapes, shown; what a copy puts on the clipboard is noted */
  async function shownDeck(...shapes: string[]) {
    const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
    const xml = strFromU8(z['ppt/slides/slide1.xml'])
    z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shapes.join('') + xml.slice(xml.indexOf('</p:spTree>')))
    const pres = strFromU8(z['ppt/presentation.xml'])
    const first = pres.match(/<p:sldId [^>]*\/>/)![0]
    z['ppt/presentation.xml'] = strToU8(pres.replace(/(<p:sldIdLst>).*(<\/p:sldIdLst>)/s, `$1${first}$2`))
    const file = Buffer.from(zipSync(z))
    const v = await viewer({ src: 'gen/shown.pptx' }, { setup: (v) => v.page.route('**/gen/shown.pptx', (r) => r.fulfill({ body: file })) })
    await v.page.locator('.de-txt').first().waitFor()
    await v.page.evaluate(() => document.addEventListener('copy', (e) => ((window as any).copied = [e.defaultPrevented, e.clipboardData!.getData('text/plain'), e.clipboardData!.getData('text/html')])))
    return v
  }
  const copied = async (v: Viewer) => {
    await key(v, 'ControlOrMeta+c')
    return (await v.page.evaluate(() => (window as any).copied)) as [boolean, string, string]
  }

  test('all selected and copied: the text of the file, no bullet in it, its own size', async () => {
    const v = await shownDeck(box(10, 100, item('alpha') + item('beta')), box(11, 300, item('gamma')))
    await v.page.getByText('alpha').click()
    await key(v, 'ControlOrMeta+a')
    const [ours, plain, html] = await copied(v)
    expect([ours, plain]).toEqual([true, 'alpha\nbeta\ngamma'])
    expect(html).toContain('<ul>')
    expect(html).toContain('font-size:28pt')
    expect(html).not.toContain('•')
    expect(v.errors).toEqual([])
  })

  test('a part of a table: the rectangle that holds it, every cell under the one it was under', async () => {
    const v = await shownDeck(table)
    await v.page.getByText('c00').waitFor()
    await v.page.evaluate(() => {
      const at = (c: string) => document.createTreeWalker(document.querySelector(`[data-cell="${c}"]`)!, NodeFilter.SHOW_TEXT).nextNode()!
      getSelection()!.setBaseAndExtent(at('0,1'), 0, at('1,0'), 3)
      document.querySelector<HTMLElement>('.de-scroll')!.focus()
    })
    const [, plain, html] = await copied(v)
    expect(plain).toBe('\tc01\nc10\t')
    expect(html).toMatch(/<tr><td><\/td><td>.*c01.*<\/td><\/tr><tr><td>.*c10.*<\/td><td><\/td><\/tr>/s)
    expect(v.errors).toEqual([])
  })
})

test('on a Mac Home and End go to the ends of the line in a text box, and the list of slides does not scroll (#1163)', async () => {
  const v = await open(box(10, 100, `<a:p>${run('First line of the box')}</a:p><a:p/><a:p>${run('Third')}</a:p>`))
  await v.page.evaluate(() => Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel' }))
  await enter(v, 0)
  await v.page.evaluate(() => {
    addEventListener('keydown', (e: KeyboardEvent) => (e.key === 'Home' || e.key === 'End') && ((window as any).__ours = [...((window as any).__ours ?? []), e.defaultPrevented]))
    const n = document.createTreeWalker(document.querySelector('.de-txt-edit [data-pa="0"]')!, NodeFilter.SHOW_TEXT).nextNode()!
    getSelection()!.collapse(n, 8)
  })
  await followed(v)
  const scrolls = () => v.page.evaluate(() => [...document.querySelectorAll('*')].map((e) => e.scrollTop).join())
  const before = await scrolls()
  const lines = () => v.page.locator('.de-txt-edit [data-pa]').evaluateAll((els) => els.map((e) => e.textContent!.replaceAll('\u200b', '')))
  await key(v, 'Home')
  await v.page.keyboard.type('A')
  await key(v, 'End')
  await v.page.keyboard.type('B')
  await key(v, 'Shift+Home')
  await v.page.keyboard.type('New')
  expect(await lines()).toEqual(['New', '', 'Third'])
  await key(v, 'ArrowDown')
  await key(v, 'End')
  await key(v, 'Home')
  await v.page.keyboard.type('C')
  await key(v, 'ArrowDown')
  await key(v, 'Home')
  await key(v, 'Shift+End')
  await v.page.keyboard.type('Last')
  expect(await lines()).toEqual(['New', 'C', 'Last'])
  expect(await scrolls()).toBe(before)
  expect(await v.page.evaluate(() => (window as any).__ours)).toEqual([true, true, true, true, true, true, true])
  expect(await texts(v)).toEqual(['New', 'C', 'Last'])
  expect(v.errors).toEqual([])
})
