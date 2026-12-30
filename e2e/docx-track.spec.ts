import { describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { wordDocx } from '../test/comments-builder'
import { bareDocx, wordPart } from '../test/docx-builder'
import { docxParas, useBrowser, viewer } from './harness'

useBrowser()

const SHOTS = process.env.E2E_SHOTS
const show = (p: Paragraph) => p.runs.map((r) => (r.t !== 'text' ? '￼' : r.tc ? `[${r.tc.k === 'ins' ? '+' : '-'}${r.text}]` : r.text)).join('')

const open = async (src = 'samples/tracked.docx') => {
  const v = await viewer({ src, editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  await v.page.waitForFunction(() => window.__events.some((e) => e.type === 'load'))
  await v.page.waitForTimeout(300)
  return v
}

describe('docx tracked changes', () => {
  test("the times of Word's comments and changes are those its users saw, those made here are saved as such (#765)", async () => {
    const own = 'xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du" w16du:dateUtc="2026-12-24T02:15:00Z"'
    const ins = (id: number, text: string, more = '') => `<w:p><w:ins w:id="${id}" w:author="Alice" w:date="2026-12-24T09:15:00Z" ${more}><w:r><w:t>${text}</w:t></w:r></w:ins></w:p>`
    const src = await wordDocx({ body: (ref) => ins(5, 'old') + ins(6, 'new', own) + `<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>noted</w:t></w:r><w:commentRangeEnd w:id="0"/>${ref(0)}</w:p>` })
    const b64 = Buffer.from(await src.arrayBuffer()).toString('base64')
    for (const [timezone, moment, offset] of [['Asia/Ho_Chi_Minh', '12/24/2026, 9:15:00 AM', 7], ['America/New_York', '12/23/2026, 9:15:00 PM', -5]] as const) {
      const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, editable: true, onSave: true }, { timezone, locale: 'en-US' })
      await v.page.locator('.de-ebar').waitFor()
      const title = async (text: string) => (await v.page.locator('.de-pages [data-tc="ins"]', { hasText: text }).first().getAttribute('title'))!.replace(/\s/g, ' ')
      expect(await title('old')).toContain('12/24/2026, 9:15:00 AM')
      expect(await title('new')).toContain(moment)
      await v.page.locator('[data-testid="de-comments-toggle"]').click()
      const time = v.page.locator('.de-cm-panel time').first()
      expect((await time.getAttribute('title'))!.replace(/\s/g, ' ')).toBe('11/1/2026, 10:00:00 AM')

      await v.btn('Track changes').click()
      await v.selectText('noted', 'end')
      await v.page.keyboard.type('!')
      await v.page.waitForTimeout(250)
      const made = (await docxParas((await v.save()).bytes)).flatMap((p) => p.runs.flatMap((r) => (r.t === 'text' && r.text === '!' ? [r.tc!] : [])))
      expect(made).toHaveLength(1)
      expect(Date.parse(made[0].date!) - Date.parse(made[0].utc!)).toBe(offset * 3_600_000)
      expect(Math.abs(Date.now() - Date.parse(made[0].utc!))).toBeLessThan(120_000)
      expect(v.errors).toEqual([])
    }
  })

  test('changes are shown, stepped through, accepted one by one and all at once', async () => {
    const v = await open()
    expect(await v.page.locator('.de-pages [data-tc="del"]').count()).toBeGreaterThanOrEqual(2)
    expect(await v.page.locator('.de-pages [data-tc="ins"]').count()).toBeGreaterThanOrEqual(3)
    const del = v.page.locator('.de-pages [data-tc="del"]').first()
    expect(await del.evaluate((el) => getComputedStyle(el).textDecorationLine)).toContain('line-through')
    expect(await del.getAttribute('title')).toContain('Deleted by Lan Nguyen')
    if (SHOTS) {
      await del.scrollIntoViewIfNeeded()
      await v.page.screenshot({ path: `${SHOTS}/tracked-changes.png` })
    }

    await v.selectText('Quarterly Report', 'start')
    await v.pick('Review changes', 'Next change')
    await v.page.waitForTimeout(150)
    expect(await v.page.evaluate(() => getSelection()!.toString())).toBe('24%')
    await v.pick('Review changes', 'Accept change')
    await v.page.waitForTimeout(250)
    expect(await v.toast()).toContain('1 change accepted')
    let ps = await docxParas((await v.save()).bytes)
    expect(show(ps.find((p) => show(p).startsWith('Revenue'))!)).toBe('Revenue grew [+31%] year over year')

    await v.pick('Review changes', 'Accept all changes')
    await v.page.waitForTimeout(300)
    ps = await docxParas((await v.save()).bytes)
    expect(ps.some((p) => p.runs.some((r) => r.t === 'text' && r.tc))).toBe(false)
    expect(show(ps.find((p) => show(p).startsWith('Expand'))!)).toBe('Expand to Vietnam')
    expect(v.errors).toEqual([])
  })

  test('track my changes: typing is underlined, Backspace strikes through; reject all puts the text back', async () => {
    const v = await open('samples/sample.docx')
    await v.btn('Track changes').click()
    expect(await v.btn('Track changes').getAttribute('class')).toContain('de-tb-on')
    await v.selectText('Hire the platform team', 'end')
    await v.page.keyboard.type(' now')
    await v.page.keyboard.press('Backspace')
    await v.page.keyboard.press('Backspace')
    await v.page.waitForTimeout(200)
    // " now" was mine: Backspace removes it for real (2 + 2 presses); the 5th takes "m" of "team", struck through
    await v.page.keyboard.press('Backspace')
    await v.page.keyboard.press('Backspace')
    await v.page.keyboard.press('Backspace')
    await v.page.waitForTimeout(250)
    let ps = await docxParas((await v.save()).bytes)
    expect(show(ps.find((p) => show(p).startsWith('Hire'))!)).toBe('Hire the platform tea[-m]')
    // typing at the caret, after "tea", goes in as inserted text, before the deletion
    await v.selectText('platform tea', 'end')
    await v.page.keyboard.type('ms')
    await v.page.waitForTimeout(250)
    ps = await docxParas((await v.save()).bytes)
    expect(show(ps.find((p) => show(p).startsWith('Hire'))!)).toBe('Hire the platform tea[+ms][-m]')
    expect(await v.page.locator('.de-pages [data-tc="ins"]').first().evaluate((el) => getComputedStyle(el).textDecorationLine)).toContain('underline')

    await v.pick('Review changes', 'Reject all changes')
    await v.page.waitForTimeout(300)
    ps = await docxParas((await v.save()).bytes)
    expect(show(ps.find((p) => show(p).startsWith('Hire'))!)).toBe('Hire the platform team')
    expect(v.errors).toEqual([])
  })

  test('typed and struck out a second apart: one insertion and one deletion; struck-through text inserted keeps its line', async () => {
    const v = await open('samples/sample.docx')
    await v.btn('Track changes').click()
    // the page's clock moves on a second at every reading: every key press is a second after the one before
    const clock = (on: boolean) =>
      v.page.evaluate((on) => {
        const w = window as unknown as { Date: DateConstructor; __Date?: DateConstructor }
        w.__Date ??= w.Date
        const D = w.__Date
        if (!on) return void (w.Date = D)
        let t = D.now()
        w.Date = class extends D {
          constructor(...a: unknown[]) {
            if (a.length) super(...(a as [number]))
            else super((t += 1000))
          }
          static override now() {
            return (t += 1000)
          }
        } as DateConstructor
      }, on)
    await v.selectText('Hire the platform team', 'end')
    await clock(true)
    await v.page.keyboard.type('xyz', { delay: 50 })
    await v.selectText('Hire the platform', 'end')
    await v.page.keyboard.press('Backspace')
    await v.page.keyboard.press('Backspace')
    await v.page.waitForTimeout(250)
    await clock(false)
    const ps = await docxParas((await v.save()).bytes)
    expect(show(ps.find((p) => show(p).startsWith('Hire'))!)).toBe('Hire the platfo[-rm] team[+xyz]')

    // the inserted text struck through (formatting is not tracked): both lines show, the change's and the text's own
    await v.selectText('xyz')
    await v.btn('Strikethrough').click()
    const xyz = v.page.locator('.de-pages [data-tc="ins"]', { hasText: 'xyz' })
    await v.page.waitForFunction(() => [...document.querySelectorAll('.de-pages [data-tc="ins"]')].some((el) => el.textContent === 'xyz' && getComputedStyle(el).textDecorationLine.includes('line-through')))
    expect(await xyz.evaluate((el) => getComputedStyle(el).textDecorationLine)).toContain('underline')
    expect(v.errors).toEqual([])
  })

  const made = async (...paras: string[]) => {
    const body = paras.map((p) => `<w:p><w:r><w:t xml:space="preserve">${p}</w:t></w:r></w:p>`).join('')
    const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
    const v = await open(`data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`)
    await v.btn('Track changes').click()
    return v
  }
  const saved = async (v: Awaited<ReturnType<typeof open>>) => (await docxParas((await v.save()).bytes)).map(show)

  test('Replace all with the caret elsewhere, and text composed before a word, are marked where they are (#631)', async () => {
    const v = await made('Alice pays the price and Alice signs', 'Pay the total within ten days', 'End')
    await v.selectText('End', 'start')
    await v.page.keyboard.press('ControlOrMeta+f')
    await v.page.getByPlaceholder('Find in document').fill('Alice')
    await v.btn('Replace').first().click()
    await v.page.getByPlaceholder('Replace with').fill('Bob')
    await v.page.getByRole('button', { name: 'All', exact: true }).click()
    await v.page.waitForTimeout(300)
    expect((await saved(v))[0]).toBe('[-Alice][+Bob] pays the price and [-Alice][+Bob] signs')
    await v.page.keyboard.press('Escape')

    await v.selectText('Pay the', 'end')
    const cdp = await v.ctx.newCDPSession(v.page)
    for (const text of [' f', ' fu', ' full']) {
      await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length })
      await v.page.waitForTimeout(80)
    }
    await cdp.send('Input.insertText', { text: ' full' })
    await v.page.waitForTimeout(300)
    expect((await saved(v))[1]).toBe('Pay the[+ full] total within ten days')
    expect(v.errors).toEqual([])
  })

  test('Enter and Backspace over a paragraph mark are marked, shown, and rejected (#770)', async () => {
    const v = await made('Alpha', 'Beta')
    const read = async () => (await docxParas((await v.save()).bytes)).map((p) => show(p) + (p.end ? `¶${p.end.k}` : ''))
    await v.selectText('Beta', 'start')
    await v.page.keyboard.press('Backspace')
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(300)
    expect(await read()).toEqual(['Alpha[+!]¶del', 'Beta'])
    await v.selectText('Beta', 'end')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.type('Gamma')
    await v.page.waitForTimeout(300)
    expect(await read()).toEqual(['Alpha[+!]¶del', 'Beta¶ins', '[+Gamma]'])
    const pilcrow = (i: number) => v.page.evaluate((i) => getComputedStyle(document.querySelectorAll('.de-pages .de-p')[i], '::after').content, i)
    expect([await pilcrow(0), await pilcrow(1), await pilcrow(2)]).toEqual(['"¶"', '"¶"', 'none'])
    await v.pick('Review changes', 'Reject all changes')
    await v.page.waitForTimeout(400)
    expect(await read()).toEqual(['Alpha', 'Beta'])
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(400)
    expect(await read()).toEqual(['Alpha[+!]¶del', 'Beta¶ins', '[+Gamma]'])
    await v.pick('Review changes', 'Accept all changes')
    await v.page.waitForTimeout(400)
    expect(await read()).toEqual(['Alpha!Beta', 'Gamma'])
    expect(v.errors).toEqual([])
  })
  test('Accept all takes the changes of the header, a table in a cell and a row too, and one Undo brings them back (#350)', async () => {
    const by = (id: number) => `w:id="${id}" w:author="Ann" w:date="2024-01-01T00:00:00Z"`
    const ins = (id: number, t: string) => `<w:p><w:ins ${by(id)}><w:r><w:t>${t}</w:t></w:r></w:ins></w:p>`
    const table = (rows: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`
    const row = (x: string, pr = '') => `<w:tr>${pr}<w:tc><w:tcPr/>${x}</w:tc></w:tr>`
    const P = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`
    const body = P('Alpha') + table(row(table(row(ins(1, 'Nested'))) + P('Cell')) + row(P('Gone'), `<w:trPr><w:del ${by(2)}/></w:trPr>`)) + P('Omega')
    const blob = await bareDocx(body, {
      files: { 'word/header1.xml': wordPart('hdr', ins(3, 'Heading')) },
      rels: '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      sectPr: '<w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/>',
    })
    const v = await open(`data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`)
    const marks = async () => {
      const zip = await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart])))
      return ((await zip.text('word/document.xml')) + (await zip.text('word/header1.xml'))).match(/<w:(ins|del) /g)?.length ?? 0
    }
    const text = () => v.page.evaluate(() => document.querySelector('.de-pages')!.textContent!)
    expect(await marks()).toBe(3)
    await v.selectText('Alpha', 'end')
    await v.pick('Review changes', 'Accept all changes')
    await v.page.waitForFunction(() => !document.querySelector('.de-pages [data-tc]') && !document.querySelector('.de-pages')!.textContent!.includes('Gone'))
    expect(await v.toast()).toContain('3 changes accepted')
    expect(await marks()).toBe(0)
    expect(await text()).toContain('Heading')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForFunction(() => document.querySelector('.de-pages')!.textContent!.includes('Gone'))
    expect(await marks()).toBe(3)
    expect(v.errors).toEqual([])
  })
  test('a row deleted and a row put in, and Delete over the table, stay on the page, marked and tinted (#667)', async () => {
    const row = (...t: string[]) => `<w:tr>${t.map((x) => `<w:tc><w:tcPr/><w:p><w:r><w:t>${x}</w:t></w:r></w:p></w:tc>`).join('')}</w:tr>`
    const P = (t: string) => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`
    const body = P('Fees, VAT included.') + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row('Item', 'Price')}${row('North', 'ten')}<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>${P('Wide')}</w:tc></w:tr></w:tbl>` + P('Deposit is 30 percent.')
    const v = await open(`data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')}`)
    await v.btn('Track changes').click()
    const cellOf = (t: string) => v.page.locator('.de-pages td', { hasText: t }).first()
    const menu = async (t: string, item: string) => {
      await cellOf(t).click({ button: 'right' })
      await v.page.getByRole('menuitem', { name: item }).click()
      await v.page.waitForTimeout(250)
    }
    await menu('North', 'Delete row')
    await menu('Item', 'Insert row above')
    const rows = () => v.page.evaluate(() => [...document.querySelectorAll('.de-pages tr')].map((r) => `${r.getAttribute('data-tc') ?? ''}|${r.textContent!.replace(/\u200b/g, '')}|${getComputedStyle(r.querySelector('td')!).backgroundImage !== 'none'}`))
    expect(await rows()).toEqual(['ins||true', '|ItemPrice|false', 'del|Northten|true', '|Wide|false'])
    expect(await cellOf('North').evaluate((el) => getComputedStyle(el.querySelector('[data-tc]')!).textDecorationLine)).toContain('line-through')
    if (SHOTS) await v.page.screenshot({ path: `${SHOTS}/tracked-rows.png` })
    // (a column under a cell that goes over two: said, and nothing done)
    await menu('Item', 'Delete column')
    expect(await v.toast()).toContain('Nothing was changed')
    expect(await rows()).toHaveLength(4)

    // typed over text, table and text
    await v.selectText('VAT', 'start')
    await v.page.keyboard.down('Shift')
    for (let i = 0; i < 40 && !(await v.page.evaluate(() => getSelection()!.toString().includes('Deposit'))); i++) await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.up('Shift')
    await v.page.keyboard.type('X')
    await v.page.waitForTimeout(300)
    // (the row put in here went for good)
    expect(await rows()).toEqual(['del|ItemPrice|true', 'del|Northten|true', 'del|Wide|true'])
    expect(await v.page.evaluate(() => document.querySelector('.de-pages')!.textContent)).toContain('VAT included.')
    await v.pick('Review changes', 'Reject all changes')
    await v.page.waitForFunction(() => !document.querySelector('.de-pages [data-tc]'))
    expect((await docxParas((await v.save()).bytes)).map(show)).toContain('Fees, VAT included.')
    expect(await rows()).toEqual(['|ItemPrice|false', '|Northten|false', '|Wide|false'])
    expect(v.errors).toEqual([])
  })
  test('a deleted row rejected at the caret stays in the columns that are changes, a column is rejected whole (#667)', async () => {
    const row = (...t: string[]) => `<w:tr>${t.map((x) => `<w:tc><w:tcPr/><w:p><w:r><w:t>${x}</w:t></w:r></w:p></w:tc>`).join('')}</w:tr>`
    const body = `<w:p><w:r><w:t>Fees</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row('Item', 'Note')}${row('North', 'box')}${row('South', 'bag')}</w:tbl><w:p/>`
    const v = await open(`data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')}`)
    await v.btn('Track changes').click()
    const cellOf = (t: string) => v.page.locator('.de-pages td', { hasText: t }).first()
    const rows = () => v.page.evaluate(() => [...document.querySelectorAll('.de-pages tr')].map((r) => [r, ...r.querySelectorAll('td')].map((x) => x.getAttribute('data-tc') ?? '').join('|')))
    for (const [t, item] of [['North', 'Delete row'], ['Item', 'Insert column right'], ['Note', 'Delete column']]) {
      await cellOf(t).click({ button: 'right' })
      await v.page.getByRole('menuitem', { name: item }).click()
      await v.page.waitForTimeout(250)
    }
    expect((await rows()).map((r) => r[0])).toEqual(['|', 'd', '|'])
    const columns = ['||ins|del', '||ins|del', '||ins|del']
    await cellOf('North').click()
    await v.pick('Review changes', 'Reject change')
    await v.page.waitForTimeout(250)
    expect(await rows()).toEqual(columns)
    await cellOf('bag').click()
    await v.pick('Review changes', 'Reject change')
    await v.page.waitForTimeout(250)
    expect(await rows()).toEqual(['||ins|', '||ins|', '||ins|'])
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(250)
    expect(await rows()).toEqual(columns)
    expect(v.errors).toEqual([])
  })
  test('a table in a cell of a deleted column is struck through with it (#667)', async () => {
    const tbl = (cells: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cells}</w:tr></w:tbl>`
    const cell = (x: string) => `<w:tc><w:tcPr/>${x}</w:tc>`
    const P = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`
    const blob = await bareDocx(P('Alpha') + tbl(cell(tbl(cell(P('Nested'))) + P('Under')) + cell(P('Beside'))) + P('Omega'))
    const v = await open(`data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`)
    await v.btn('Track changes').click()
    await v.page.locator('.de-pages p, .de-pages .de-p', { hasText: 'Under' }).last().click({ button: 'right' })
    await v.page.getByRole('menuitem', { name: 'Delete column' }).click()
    await v.page.waitForFunction(() => document.querySelector('.de-pages td[data-tc="del"]'))
    const lines = () => v.page.evaluate(() => ['Nested', 'Under', 'Beside'].map((t) => getComputedStyle([...document.querySelectorAll('.de-pages span[data-o]')].find((x) => x.textContent === t)!).textDecorationLine))
    expect(await lines()).toEqual(['line-through', 'line-through', 'none'])
    if (SHOTS) await v.page.screenshot({ path: `${SHOTS}/tracked-nested.png` })
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForFunction(() => !document.querySelector('.de-pages [data-tc]'))
    expect(await lines()).toEqual(['none', 'none', 'none'])
    expect(v.errors).toEqual([])
  })
  test('a row deleted in a Markdown or HTML file while changes are tracked is not in the file saved (#667)', async () => {
    const files = { 'a.md': '| Item | Price |\n| --- | --- |\n| North | 10 |\n| South | 20 |\n', 'a.html': '<table>\n<tr><td>Item</td><td>Price</td></tr>\n<tr><td>North</td><td>10</td></tr>\n<tr><td>South</td><td>20</td></tr>\n</table>\n' }
    for (const [name, table] of Object.entries(files)) {
      const text = name === 'a.md' ? `one\n\n${table}\nlast\n` : `<p>one</p>\n${table}<p>last</p>\n`
      const v = await viewer({ src: `data:text/${name === 'a.md' ? 'markdown' : 'html'};base64,${btoa(text)}`, name, editable: true, onSave: true })
      await v.btn('Track changes').click()
      await v.page.locator('.de-pages td', { hasText: 'North' }).first().click({ button: 'right' })
      await v.page.getByRole('menuitem', { name: 'Delete row' }).click()
      await v.page.waitForFunction(() => document.querySelector('.de-pages tr[data-tc="del"]'))
      const out = new TextDecoder().decode((await v.save()).bytes)
      expect(out).toBe(text.replace(/.*North.*\n/, ''))
      expect(v.errors).toEqual([])
    }
  })
})
