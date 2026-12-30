/** A paragraph or table row hidden whole takes no place on the page, and editing goes around it (#779) */
import { expect, test } from 'bun:test'
import type { Paragraph, Table } from '../src/core/docx/types'
import { bareDocx, para, wordPart } from '../test/docx-builder'
import { docxBlocks, docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const hidden = (text: string, pPr = '') => `<w:p><w:pPr>${pPr}<w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>${text}</w:t></w:r></w:p>`
const after = '<w:spacing w:after="200"/>'
const tr = (a: string, b: string) => `<w:tr><w:tc>${a}</w:tc><w:tc>${b}</w:tc></w:tr>`
const tbl = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="8"/><w:bottom w:val="single" w:sz="8"/><w:insideH w:val="single" w:sz="8"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${tr(para('row one'), para('one too'))}${tr(hidden('row two'), hidden('two too'))}${tr(para('row three'), para('three too'))}</w:tbl>`
const BODY = para('Question 1', after) + hidden('answer', after).repeat(8) + para('Question 2', after) + tbl + para('end')

const serve = async (body: string, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true, ...params }, { viewport: { width: 1400, height: 900 } })
}
/** the top of the paragraph or cell text, from the top of the first page (px at zoom 1) */
const tops = (v: Viewer, texts: string[]) =>
  v.page.evaluate((texts) => {
    const page = document.querySelector('.de-page-inner')!.getBoundingClientRect()
    const zoom = page.width / document.querySelector<HTMLElement>('.de-page-inner')!.offsetWidth
    return texts.map((t) => {
      const el = [...document.querySelectorAll('.de-page-inner [data-pa]')].find((e) => e.textContent === t)!
      return Math.round((el.getBoundingClientRect().top - page.top) / zoom)
    })
  }, texts)

const texts = ['Question 1', 'Question 2', 'row one', 'row three', 'end']

test('hidden paragraphs and rows take no place, and the file keeps them', async () => {
  const v = await serve(BODY)
  const got = await tops(v, texts)
  const plain = await (await serve(BODY.replaceAll(hidden('answer', after), '').replace(tr(hidden('row two'), hidden('two too')), ''))).page
  const want = await tops({ page: plain } as Viewer, texts)
  expect(got).toEqual(want)
  await v.edit()
  expect(await tops(v, texts)).toEqual(want)
  await v.selectText('end', 'end')
  await v.page.keyboard.type('!')
  const paras = await docxParas((await v.save()).bytes)
  expect(paras.map(paraText).filter((t) => t === 'Question 1').length).toBe(1)
  expect(paras.filter((p) => p.gone).length).toBe(8)
  expect(v.errors).toEqual([])
})

test('Backspace after hidden paragraphs joins the two that are seen, and keeps the hidden ones; so does Delete before them', async () => {
  for (const key of ['Backspace', 'Delete']) {
    const v = await serve(para('One') + hidden('answer') + hidden('other') + para('Two') + para('end'))
    await v.edit()
    await v.selectText(key === 'Backspace' ? 'Two' : 'One', key === 'Backspace' ? 'start' : 'end')
    await v.page.keyboard.press(key)
    await v.page.waitForTimeout(200)
    await v.page.keyboard.type('+')
    await v.page.waitForTimeout(200)
    const paras = await docxParas((await v.save()).bytes)
    expect(paras.map((p) => [paraText(p), !!p.gone])).toEqual([['One+Two', false], ['', true], ['', true], ['end', false]])
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(200)
    expect((await docxParas((await v.save()).bytes)).map((p) => [paraText(p), !!p.gone])).toEqual([['One', false], ['', true], ['', true], ['Two', false], ['end', false]])
    expect(v.errors).toEqual([])
  }
})

test('typing starts in the first paragraph that is there, and Tab goes past a hidden row', async () => {
  const v = await serve(hidden('secret') + tbl + para('end'))
  await v.edit()
  await v.page.locator('.de-page-inner [data-pa]', { hasText: 'one too' }).click()
  await v.page.keyboard.press('Tab')
  await v.page.waitForTimeout(150)
  await v.page.keyboard.type('X')
  await v.page.waitForTimeout(150)
  expect(await v.page.locator('.de-page-inner [data-pa]', { hasText: 'X' }).innerText()).toBe('X')
  const paras = await docxParas((await v.save()).bytes)
  expect(paras.map(paraText)).toContain('end')
  expect(v.errors).toEqual([])
})

test('the downloads, the web page and the counts have nothing of what is hidden whole', async () => {
  const v = await serve(BODY)
  const txt = (await v.downloadAs('Plain text')).text
  expect(txt.split('\n').slice(0, 2)).toEqual(['Question 1', 'Question 2'])
  expect(txt).not.toContain('\n\n')
  const web = (await v.downloadAs('Web page')).text
  expect(web).toContain('Question 2')
  expect(web).not.toContain('de-gone"')
  // the counts: the two questions, the four cells of the rows that are seen, the end
  await v.menu('Document details')
  await v.page.locator('.de-details').waitFor()
  await v.page.waitForTimeout(300)
  const rows = await v.page.locator('.de-details').evaluate((el) => Object.fromEntries([...el.querySelectorAll('dt')].map((dt) => [dt.textContent, dt.nextElementSibling!.textContent])))
  expect(rows.Paragraphs).toBe('7')
  expect(rows.Words).toBe('13')
  expect(v.errors).toEqual([])
})

test('Tab goes into a cell whose only paragraph is hidden by its mark, which has its line there', async () => {
  const cell = (c: string) => `<w:tc><w:tcPr><w:tcW w:w="2500" w:type="dxa"/></w:tcPr>${c}</w:tc>`
  const mark = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr></w:p>'
  const v = await serve(`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2500"/>'.repeat(3)}</w:tblGrid><w:tr>${cell(para('one'))}${cell(mark)}${cell(para('three'))}</w:tr></w:tbl>${para('end')}`)
  await v.edit()
  await v.selectText('one', 'end')
  await v.page.keyboard.press('Tab')
  await v.page.waitForTimeout(150)
  await v.page.keyboard.type('T')
  await v.page.waitForTimeout(150)
  const table = (await docxBlocks((await v.save()).bytes)).find((b) => b.t === 'tbl') as Table
  // (what is typed there takes the mark's look, hidden, as the file says: it is in the middle cell, and nothing else changed)
  const [a, b, c] = table.rows[0].cells.map((c) => c.blocks[0] as Paragraph)
  expect([paraText(a), paraText(c), b.runs.length]).toEqual(['one', 'three', 1])
  expect(v.errors).toEqual([])
})

// The space between two paragraphs is the larger of theirs (#665): a hidden one between them says nothing about it
test('around a hidden paragraph the space is that of the two seen, in the body, a cell, a header and a text box, and after an edit', async () => {
  const sp = (before: number, after: number, more = '') => `${more}<w:spacing w:before="${before * 20}" w:after="${after * 20}" w:line="400" w:lineRule="exact"/>`
  const off = hidden('secret', sp(40, 30))
  const group = (x: string, name: string) => para(`${name} one`, sp(0, 15)) + x + para(`${name} two`, sp(20, 0))
  const styles = '<w:style w:type="paragraph" w:styleId="Same"><w:name w:val="Same"/><w:pPr><w:contextualSpacing/></w:pPr></w:style>'
  const same = '<w:pStyle w:val="Same"/>'
  const names = ['body one', 'body two', 'style one', 'style two', 'cell one', 'cell two', 'head one', 'head two', 'box one', 'box two', 'end']
  const open = async (x: string, params = {}) => {
    const body =
      group(x, 'body') +
      para('style one', sp(0, 15, same)) + x + para('style two', sp(20, 0, same)) +
      `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${group(x, 'cell')}</w:tc></w:tr></w:tbl>` +
      `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:200pt;height:100pt"><v:textbox><w:txbxContent>${group(x, 'box')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>` +
      para('end')
    const blob = await bareDocx(body, {
      styles,
      files: { 'word/header1.xml': wordPart('hdr', group(x, 'head')) },
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      rels: '<Relationship Id="rH1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
      sectPr: '<w:headerReference w:type="default" r:id="rH1"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="360" w:footer="720" w:gutter="0"/>',
    })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true, ...params }, { viewport: { width: 1400, height: 900 } })
  }
  /** where each line of text stands, from the top of the page */
  const places = (v: Viewer) =>
    v.page.evaluate((names) => {
      const page = document.querySelector('.de-page-inner')!.getBoundingClientRect()
      return names.map((t) => {
        const el = [...document.querySelectorAll('.de-page-inner .de-p')].find((e) => e.textContent === t)
        if (!el) return [t, null]
        const r = document.createRange()
        r.selectNodeContents(el)
        return [t, Math.round(r.getBoundingClientRect().top - page.top)]
      })
    }, names)
  const v = await open(off)
  const w = await open('')
  expect(await places(v)).toEqual(await places(w))
  for (const one of [v, w]) {
    await one.edit()
    await one.selectText('body one', 'end')
    await one.page.keyboard.type(' ')
    await one.page.keyboard.press('Backspace')
    await one.page.waitForTimeout(300)
  }
  expect(await places(v)).toEqual(await places(w))
  expect(v.errors).toEqual([])
})

test('a box of borders goes on past a hidden paragraph', async () => {
  const side = 'w:val="single" w:sz="8" w:space="4"'
  const boxed = `<w:pBdr><w:top ${side}/><w:left ${side}/><w:bottom ${side}/><w:right ${side}/></w:pBdr>`
  const lines = (between: string) => para('start') + para('one', boxed) + between + para('two', boxed) + para('end')
  const tops_ = async (body: string) => {
    const v = await serve(body)
    return { v, tops: await tops(v, ['one', 'two', 'end']) }
  }
  const [with_, without] = [await tops_(lines(hidden('secret'))), await tops_(lines(''))]
  expect(with_.tops).toEqual(without.tops)
  expect(with_.v.errors).toEqual([])
})
