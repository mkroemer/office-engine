/** Headers and footers on screen show what each page knows (#773, #321) */
import { expect, test } from 'bun:test'
import { bareDocx, para, wordPart } from '../test/docx-builder'
import { docxParas, useBrowser, viewer } from './harness'

useBrowser()

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const chr = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
const t = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
const instr = (x: string) => `<w:r><w:instrText xml:space="preserve">${x}</w:instrText></w:r>`
const field = (code: string, result: string) => `${chr('begin')}${code}${chr('separate')}${t(result)}${chr('end')}`
const PAGE = field(instr(' PAGE '), '2')

test('a formula, IF and STYLEREF of each page; an edited heading shows at once; Find leaves them out', async () => {
  const heading = (x: string, more = '') => para(x, `<w:pStyle w:val="Heading1"/>${more}`)
  const BREAK = '<w:pageBreakBefore/>'
  const header = `<w:p>${t('Chapter: ')}${field(instr(' STYLEREF "heading 1" '), 'Alpha')}</w:p>`
  const footer = `<w:p>${t('Page ')}${field(instr(' = ') + PAGE + instr(' - 1 '), '1')}${t(' ')}${field(instr(' IF ') + PAGE + instr(' > 1 "continued" "first page" '), 'continued')}${t(' end')}</w:p>`
  const docx = await bareDocx(heading('Alpha') + heading('Beta', BREAK) + heading('Gamma', BREAK), {
    styles: '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>',
    files: { 'word/header1.xml': wordPart('hdr', header), 'word/footer1.xml': wordPart('ftr', footer) },
    rels: `<Relationship Id="rH" Type="${R}/header" Target="header1.xml"/><Relationship Id="rF" Type="${R}/footer" Target="footer1.xml"/>`,
    sectPr: '<w:headerReference w:type="default" r:id="rH"/><w:footerReference w:type="default" r:id="rF"/><w:pgSz w:w="12240" w:h="6000"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>',
  })
  const b64 = Buffer.from(await docx.arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  const edges = () => v.page.evaluate(() => [...document.querySelectorAll('.de-page')].map((p) => [...p.querySelectorAll('.de-hf')].map((e) => e.textContent!.replaceAll('\u00a0', ' ')).join(' / ')))
  const shows = async (want: string[]) => {
    for (let i = 0; i < 100 && JSON.stringify(await edges()) !== JSON.stringify(want); i++) await v.page.waitForTimeout(50)
    expect(await edges()).toEqual(want)
  }
  await shows(['Chapter: Alpha / Page 0 first page end', 'Chapter: Beta / Page 1 continued end', 'Chapter: Gamma / Page 2 continued end'])
  await v.selectText('Beta', 'end')
  await v.page.keyboard.type(' two')
  await shows(['Chapter: Alpha / Page 0 first page end', 'Chapter: Beta two / Page 1 continued end', 'Chapter: Gamma / Page 2 continued end'])
  // (the finder: the body's "Alpha", not the header's stored result; a header's own words still)
  const count = async (q: string) => {
    await v.page.keyboard.press('ControlOrMeta+f')
    await v.page.locator('.de-find input').first().fill(q)
    await v.page.waitForTimeout(300)
    const said = await v.page.locator('.de-find').textContent()
    await v.page.keyboard.press('Escape')
    return said
  }
  expect(await count('Alpha')).toContain('1 / 1')
  expect(await count('Chapter')).toContain('1 / 1')
  expect(await count('end')).toContain('1 / 1')
  // (nothing was written into the parts)
  expect(v.errors).toEqual([])
})

test('footnotes restart on each page and follow an edit; a section\'s letters; NOTEREF (#774)', async () => {
  const ref = (id: number) => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`
  const note = (id: number) => `<w:footnote w:id="${id}"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> note ${id}</w:t></w:r></w:p></w:footnote>`
  const marked = `<w:bookmarkStart w:id="0" w:name="_Ref1"/>${ref(4)}<w:bookmarkEnd w:id="0"/>`
  const body = `<w:p>${t('One')}${ref(1)}${t(' two')}${ref(2)}</w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr>${t('Three')}${ref(3)}${t(' four')}${marked}</w:p><w:p>${t('See ')}${field(instr(' NOTEREF _Ref1 \\h '), '4')}</w:p>`
  const docx = await bareDocx(body, {
    files: { 'word/footnotes.xml': wordPart('footnotes', [1, 2, 3, 4].map(note).join('')) },
    rels: `<Relationship Id="rN" Type="${R}/footnotes" Target="footnotes.xml"/>`,
    sectPr: '<w:footnotePr><w:numFmt w:val="lowerLetter"/><w:numRestart w:val="eachPage"/></w:footnotePr><w:pgSz w:w="12240" w:h="6000"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>',
  })
  const b64 = Buffer.from(await docx.arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  const texts = () => v.page.evaluate(() => [...document.querySelectorAll('.de-page [data-pa]')].map((e) => e.textContent!.replaceAll('\u00a0', ' ')))
  const shows = async (want: string[]) => {
    for (let i = 0; i < 100 && JSON.stringify(await texts()) !== JSON.stringify(want); i++) await v.page.waitForTimeout(50)
    expect(await texts()).toEqual(want)
  }
  await shows(['Onea twob', 'Threea fourb', 'See b'])
  // the first note deleted: the other of its page counts one less
  await v.selectText('One', 'end')
  await v.page.keyboard.press('Delete')
  await shows(['One twoa', 'Threea fourb', 'See b'])
  await v.page.keyboard.type('!')
  await shows(['One! twoa', 'Threea fourb', 'See b'])
  const saved = await v.save()
  expect((await docxParas(saved.bytes))[0].runs.map((r) => ('text' in r ? r.text : '')).join('')).toContain('One!')
  expect(v.errors).toEqual([])
})
