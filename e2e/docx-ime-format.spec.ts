/** The format chosen at the caret is that of the text composed there with an input method, as of text typed with plain keys (#668) */
import { describe, expect, test } from 'bun:test'
import { bareDocx, listParts, item, para, table, type DocxParts } from '../test/docx-builder'
import { zipOf } from '../test/odt-check'
import { docxBlocks, runsOf, useBrowser, viewer, type Viewer } from './harness'
import type { Paragraph } from '../src/core/docx/types'

useBrowser()

const run = (text: string, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
const wait = (v: Viewer, ms = 120) => v.page.waitForTimeout(ms)

async function open(body: string, parts: DocxParts = {}) {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1600, height: 900 } })
}

/** an input method: each of `steps` takes the place of the one before, the last is put in ('' last: given up). `over`: the letters before the caret it takes back first */
async function compose(v: Viewer, steps: string[], over = 0) {
  const cdp = await v.ctx.newCDPSession(v.page)
  for (const [i, text] of steps.entries()) {
    const at = over && !i ? await v.page.evaluate(() => {
      const s = getSelection()!
      const r = document.createRange()
      r.selectNodeContents(s.focusNode!.parentElement!.closest('[contenteditable=true]')!)
      r.setEnd(s.focusNode!, s.focusOffset)
      return r.toString().length
    }) : 0
    await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length, ...(at ? { replacementStart: at - over, replacementEnd: at } : {}) })
    await wait(v, 60)
  }
  if (steps.at(-1)) await cdp.send('Input.insertText', { text: steps.at(-1)! })
  await wait(v)
}
const spelled = (text: string) => Array.from(text, (_, i) => text.slice(0, i + 1))
const bold = (v: Viewer) => v.page.keyboard.press('ControlOrMeta+b')
/** the Bold button comes to be on, or off */
const boldIs = (v: Viewer, on: boolean) => v.page.waitForFunction((w) => document.querySelector('button[aria-label^="Bold"]')?.getAttribute('aria-pressed') === w, String(on), { timeout: 10_000 })
const paras = async (v: Viewer): Promise<Paragraph[]> => {
  const blocks = await docxBlocks((await v.save()).bytes)
  return blocks.flatMap((b) => (b.t === 'p' ? [b] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.filter((x): x is Paragraph => x.t === 'p'))) : []))
}
/** the saved text, bold parts between asterisks */
const text = async (v: Viewer) => (await paras(v)).map((q) => runsOf(q).map((r) => (r.s.b ? `*${r.text}*` : r.text)).join(''))
const shown = (v: Viewer) =>
  v.page.evaluate(() => [...document.querySelectorAll('.de-page-inner [data-pa]')].map((q) => [...q.querySelectorAll('[data-o]')].map((e) => (Number(getComputedStyle(e).fontWeight) > 500 ? `*${e.textContent}*` : e.textContent)).join('').replaceAll('\u200b', '')))

describe('a format chosen at the caret, then a word composed', () => {
  test('it is that of the word and the button stays on; the word after it goes on so; both are taken back by Undo', async () => {
    const v = await open(para('Alpha '))
    await v.selectText('Alpha ', 'end')
    await bold(v)
    const cdp = await v.ctx.newCDPSession(v.page)
    for (const t of ['v', 'vi', 'vie', 'viê', 'việ', 'việt']) {
      await cdp.send('Input.imeSetComposition', { text: t, selectionStart: t.length, selectionEnd: t.length })
      await wait(v, 60)
      await boldIs(v, true)
    }
    await cdp.send('Input.insertText', { text: 'việt' })
    await wait(v)
    await boldIs(v, true)
    await v.page.keyboard.type(' ')
    await compose(v, ['n', 'na', 'nam'])
    expect(await text(v)).toEqual(['Alpha *việt nam*'])
    expect(await shown(v)).toEqual(['Alpha *việt nam*'])
    for (let i = 0; i < 3 && (await shown(v))[0] !== 'Alpha '; i++) {
      await v.page.keyboard.press('ControlOrMeta+z')
      await wait(v)
    }
    expect(await text(v)).toEqual(['Alpha '])
    expect(v.errors).toEqual([])
  })

  test('each format gives what it gives with plain keys', async () => {
    const pick = async (v: Viewer, menu: string, n: number) => {
      await v.btn(menu).click()
      await v.page.locator('.de-tb-pop .de-tb-grid').first().locator('button').nth(n).click()
    }
    const formats: [string, (v: Viewer) => Promise<unknown>][] = [
      ['italic and underline', async (v) => { await v.page.keyboard.press('ControlOrMeta+i'); await v.page.keyboard.press('ControlOrMeta+u') }],
      ['size', async (v) => { const s = v.page.getByRole('textbox', { name: 'Font size' }); await s.fill('24'); await s.press('Enter') }],
      ['color', (v) => pick(v, 'Text color', 12)],
      ['highlight', (v) => pick(v, 'Highlight color', 3)],
      ['clear formatting', (v) => v.btn('Clear formatting').click()],
    ]
    const looks = async (v: Viewer) => (await paras(v)).map((q) => runsOf(q).map((r) => [r.text, r.s]))
    for (const [name, choose] of formats) {
      const v = await open(p(run('Alpha', '<w:b/><w:color w:val="C00000"/>')) + p(run('Beta ')))
      const at = async (place: string, how: (v: Viewer) => Promise<unknown>) => {
        await v.selectText(place, 'end')
        await wait(v)
        await choose(v)
        await wait(v)
        await how(v)
        await wait(v)
        const got = (await looks(v)).map((q) => q.filter(([t]) => t !== 'Beta ' && t !== 'Alpha'))
        while ((await shown(v)).join('|') !== '*Alpha*|Beta ') {
          await v.page.keyboard.press('ControlOrMeta+z')
          await wait(v)
        }
        return got
      }
      for (const place of ['Alpha', 'Beta ']) {
        const keys = await at(place, (x) => x.page.keyboard.type('word'))
        // (cleared, it is as the plain text before it: one run with it)
        expect(keys.flat().map(([t]) => t)).toEqual([name === 'clear formatting' && place === 'Beta ' ? 'Beta word' : 'word'])
        expect([name, place, await at(place, (x) => compose(x, spelled('word')))]).toEqual([name, place, keys])
      }
      expect(v.errors).toEqual([])
    }
  })

  test('in an empty paragraph, a list item, a table cell, inside a word, and off inside bold text', async () => {
    const v = await open(p() + item('One ') + table([['cell ', 'x']]) + para('middle') + p(run('strong', '<w:b/>')), listParts('<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'))
    await v.page.locator('.de-pages [data-pa]').first().click()
    await wait(v)
    await bold(v)
    await compose(v, ['に', 'にほ', 'にほん', '日本'])
    for (const [word, side] of [['One ', 'end'], ['cell ', 'end'], ['mid', 'end'], ['str', 'end']] as const) {
      await v.selectText(word, side)
      await wait(v)
      await bold(v)
      await compose(v, ['đ'])
    }
    expect(await text(v)).toEqual(['*日本*', 'One *đ*', 'cell *đ*', 'x', 'mid*đ*dle', '*str*đ*ong*'])
    expect(v.errors).toEqual([])
  })

  test('with Track changes on: the word is inserted, bold', async () => {
    const v = await open(para('Alpha '))
    await v.btn('Track changes').click()
    await v.selectText('Alpha ', 'end')
    await bold(v)
    await compose(v, ['b', 'be', 'beta'])
    const [q] = await paras(v)
    expect(runsOf(q).map((r) => [r.text, !!r.s.b, (r.tc as { k: string } | undefined)?.k])).toEqual([['Alpha ', false, undefined], ['beta', true, 'ins']])
    expect(v.errors).toEqual([])
  })
})

describe('when it is over', () => {
  test('a composition given up: the format is still chosen; the caret moved away and back: not', async () => {
    const v = await open(para('Alpha '))
    await v.selectText('Alpha ', 'end')
    await bold(v)
    await compose(v, ['b', 'be', ''])
    await boldIs(v, true)
    await compose(v, ['b', 'be'])
    expect(await shown(v)).toEqual(['Alpha *be*'])
    await v.page.keyboard.type(' ')
    await bold(v)
    await compose(v, ['b', ''])
    await boldIs(v, false)
    // (followed a frame at a time: away and back at once is no move)
    await v.page.keyboard.press('ArrowLeft')
    await boldIs(v, true)
    await v.page.keyboard.press('ArrowRight')
    await wait(v)
    await boldIs(v, true)
    await compose(v, ['c'])
    expect(await text(v)).toEqual(['Alpha *be c*'])
    expect(v.errors).toEqual([])
  })

  test('the caret moved by a click before or while a word is composed: text elsewhere has its own look', async () => {
    const v = await open(para('Alpha ') + para('Second'))
    await v.selectText('Alpha ', 'end')
    await bold(v)
    await v.selectText('Second', 'end')
    await wait(v)
    await compose(v, ['x', 'xy'])
    expect(await text(v)).toEqual(['Alpha ', 'Secondxy'])
    await v.selectText('Alpha ', 'end')
    await bold(v)
    const cdp = await v.ctx.newCDPSession(v.page)
    await cdp.send('Input.imeSetComposition', { text: 'be', selectionStart: 2, selectionEnd: 2 })
    await wait(v)
    const box = (await v.page.locator('.de-pages [data-pa]').nth(1).locator('[data-o]').first().boundingBox())!
    // (a press of the mouse has the input method put its text in first)
    await cdp.send('Input.insertText', { text: 'be' })
    await v.page.mouse.click(box.x + box.width - 1, box.y + box.height / 2)
    await wait(v)
    await boldIs(v, false)
    await compose(v, ['z'])
    expect(await text(v)).toEqual(['Alpha *be*', 'Secondxyz'])
    expect(v.errors).toEqual([])
  })
})

describe('letters already there, taken back by the input method and written anew', () => {
  test('they keep their look; what was chosen is for the letters after them', async () => {
    // [the paragraph, Bold chosen at its end, what is composed, how many letters are taken back, the result]
    const cases: [string, boolean, string[], number, string][] = [
      [p(run('Alpha '), run('vie', '<w:b/>')), false, ['viet', 'việt'], 3, 'Alpha *việt!*'],
      [para('Beta vie'), true, ['viet', 'việt'], 3, 'Beta việ*t!*'],
      [para('Gamma viet'), false, ['việt'], 4, 'Gamma việt!'],
      [p(run('Delta '), run('tieng', '<w:b/>')), false, ['tieengs', 'tiếng'], 5, 'Delta *tiếng!*'],
    ]
    for (const [body, chosen, steps, over, want] of cases) {
      const v = await open(body)
      await v.selectText(steps[0].slice(0, over) === 'tieen' ? 'tieng' : body.includes('viet') ? 'viet' : 'vie', 'end')
      await wait(v)
      if (chosen) await bold(v)
      await compose(v, steps, over)
      await v.page.keyboard.type('!')
      expect([await text(v), await shown(v)]).toEqual([[want], [want]])
      expect(v.errors).toEqual([])
    }
  })
})

describe('a word gone on with, and what else is in its paragraph', () => {
  const mark = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
  const field = (code: string, result: string) => `${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${mark('separate')}${result}${mark('end')}`
  const vie = run('vie', '<w:b/>')
  const REF = ['<w:bookmarkStart w:id="1" w:name="_Ref1"/>', '<w:bookmarkEnd w:id="1"/>']
  /** the result is the paragraph with "việ" in place of "vie", then "t" in italics too */
  const cases: [string, string, string][] = [
    ['a DATE field', p(vie, run(' see '), field('DATE', run('5'))), '*việt* see '],
    ['a DATE field right after it', p(run('On '), vie, field('DATE', run('5'))), 'On *việt*'],
    ['a DATE field before it', p(run('On '), field('DATE', run('5')), run(' '), vie), ' *việt*'],
    ['a page number', p(run('Page '), field('PAGE', run('1')), run(' '), vie), '*việt*'],
    ['the page number of a place', p(run('On '), vie, run(', page '), field('PAGEREF _Ref1 \\h', run('1')), run(' '), REF[0], run('here'), REF[1]), 'On *việt*, page '],
    ['a cross-reference', p(vie, run(' see '), field('REF _Ref1 \\h', run('there')), run(' '), REF[0], run('here'), REF[1]), '*việt* see there here'],
    ['a content control round it', p(run('Al '), `<w:sdt><w:sdtPr><w:id w:val="7"/><w:text/></w:sdtPr><w:sdtContent>${vie}</w:sdtContent></w:sdt>`, run(' b')), 'Al *việt* b'],
    ['right-to-left text', p(run('\u05d0\u05d1 ', '<w:rtl/>'), vie, run(' \u05d2', '<w:rtl/>')), '\u05d0\u05d1 *việt* \u05d2'],
    ['an equation', p('<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>', run(' '), vie, run(' b')), ' *việt* b'],
  ]
  test.each(cases)('%s: it keeps its look, and what is chosen is for the next letter', async (_, body, want) => {
    const v = await open(body)
    // (a date or a page number is worked out anew: what it shows is not looked at)
    const look = async () => runsOf((await paras(v))[0])
    await v.selectText('vie', 'end')
    await wait(v)
    await compose(v, ['việ'], 3)
    await v.page.keyboard.press('ControlOrMeta+i')
    await compose(v, ['việt'], 3)
    const runs = await look()
    expect(runs.filter((r) => r.s.b).map((r) => [r.text, !!r.s.i])).toEqual([['việ', false], ['t', true]])
    expect(runs.map((r) => (r.s.b ? `*${r.text}*` : r.text)).join('').replaceAll('**', '')).toContain(want)
    await v.page.keyboard.type('!')
    expect((await look()).filter((r) => r.s.b).map((r) => [r.text, !!r.s.i])).toEqual([['việ', false], ['t!', true]])
    expect(v.errors).toEqual([])
  })

  test('in a content control: chosen before letters that only stand for others, it is still there for the next', async () => {
    const v = await open(p(run('Al '), `<w:sdt><w:sdtPr><w:id w:val="7"/><w:text/></w:sdtPr><w:sdtContent>${run('vie')}</w:sdtContent></w:sdt>`, run(' b')))
    await v.selectText('vie', 'end')
    await wait(v)
    await bold(v)
    await compose(v, ['việ'], 3)
    await boldIs(v, true)
    await compose(v, ['t'])
    expect(await text(v)).toEqual(['Al việ*t* b'])
    const xml = await (await zipOf(new Blob([(await v.save()).bytes]))).text('word/document.xml')
    expect(xml.match(/<w:sdtContent>.*<\/w:sdtContent>/)![0].replace(/<[^>]*>/g, '')).toBe('việt')
    expect(v.errors).toEqual([])
  })
})

test('a format picked in the middle of a composition is for all of it, with the one chosen before', async () => {
  const pick: [string, (v: Viewer) => Promise<unknown>][] = [
    ['the button', (v) => v.btn('Italic').click()],
    ['the key', (v) => v.page.keyboard.press('ControlOrMeta+i')],
  ]
  for (const [name, italic] of pick) {
    const v = await open(p(run('Alpha '), run('under', '<w:u w:val="single"/>')))
    await v.selectText('Alpha ', 'end')
    await wait(v)
    await bold(v)
    const cdp = await v.ctx.newCDPSession(v.page)
    const step = async (text: string) => {
      await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length })
      await wait(v, 80)
    }
    await step('v')
    await step('vi')
    await italic(v)
    await wait(v)
    await boldIs(v, true)
    await step('việ')
    await cdp.send('Input.insertText', { text: 'việt' })
    await wait(v)
    await v.page.keyboard.type('!')
    expect([name, runsOf((await paras(v))[0]).map((r) => [r.text, !!r.s.b, !!r.s.i])]).toEqual([name, [['Alpha ', false, false], ['việt!', true, true], ['under', false, false]]])
    expect(await v.page.locator('.de-page-inner [data-pa]').first().innerText()).toBe('Alpha việt!under')
    expect(v.errors).toEqual([])
  }
})

test('in the text of a slide', async () => {
  const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  await v.pick('Insert', 'Text box')
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.type('Alpha ')
  await wait(v)
  await bold(v)
  await wait(v)
  await compose(v, ['v', 'vi', 'vie', 'việ', 'việt'])
  await boldIs(v, true)
  await v.page.keyboard.type(' ')
  await compose(v, ['n', 'na', 'nam'])
  const looks = await v.page.evaluate(() => [...document.querySelectorAll('.de-txt-edit [data-pa] [data-o]')].map((e) => (Number(getComputedStyle(e).fontWeight) > 500 ? `*${e.textContent}*` : e.textContent)))
  expect(looks).toEqual(['Alpha ', '*việt nam*'])
  expect(v.errors).toEqual([])
})
