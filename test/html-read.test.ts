/** What an .html file opened as a document shows (see core/html.ts), and that a save keeps what it does not. */
import { expect, describe, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { decodeEntities } from '../src/core/html'
import { plainer, saveHtml } from '../src/core/htmlcheck'
import { Engine } from '../src/core/worker/engine'
import { docxBodyHtml } from '../src/react/file/text'

async function blocksOf(text: string, name = 'a.html'): Promise<any[]> {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(new TextEncoder().encode(text), { name })
  await engine.call('docx.start', [])
  return events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
}
const txt = (b: any) => (b.t === 'p' ? b.runs.map((r: any) => r.text ?? '').join('') : '')
const shown = async (src: string) => (await blocksOf(src)).map(txt)
const save = (src: string, blocks: Block[], images = new Map<string, string>()) => saveHtml(src, blocks, (t) => docxBodyHtml([t]), images, blocksOf)
async function saved(src: string, change: (blocks: any[]) => void, images?: Map<string, string>): Promise<string> {
  const blocks = await blocksOf(src)
  change(blocks)
  const { text, lost } = await save(src, blocks, images)
  expect(lost).toEqual([])
  return text
}

test('the named entities of HTML, as a browser reads them', () => {
  expect(decodeEntities('&hearts; &alpha;&Delta; &checkmark; &thetasym; &CounterClockwiseContourIntegral; &NotEqualTilde;')).toBe('♥ αΔ ✓ ϑ ∳ ≂̸')
  // without the ";" only the old ones are read
  expect(decodeEntities('&copy 2 &amp x &alpha x &nosuch; &constructor;')).toBe('© 2 & x &alpha x &nosuch; &constructor;')
})

describe('what a browser does not show', () => {
  const HIDDEN = [
    '<p hidden>one</p>',
    '<p style="color:red; display : none">two</p>',
    '<div style="visibility:hidden"><p>three</p></div>',
    '<p class="x y">five</p>',
    '<div id="pre">six</div>',
    '<table><tr style="display:none"><td>seven</td></tr></table>',
    '<p class="m">eight</p>',
  ]
  const src = `<html><head><style>\n/* c */ .y.x, div#pre { display: none }\n.m{display:none}\n@media screen { .z { display: none } .m { color: red } }\n</style></head>\n<body style="display:none">\n${HIDDEN.join('\n')}\n<p class="z">ok <span hidden>nine</span>end</p>\n</body></html>\n`

  test('is not shown: a hidden body, which a script shows, and what a @media query says apart', async () => {
    expect(await shown(src)).toEqual(['ok end'])
  })

  test('is shown where a later or more specific rule, the style attribute or a rule that cannot be judged shows it', async () => {
    for (const page of [
      '<style>.tab{display:none}.tab.on{display:block}</style><div class="tab on">t</div><div class="tab">no</div>',
      '<style>.m{display:none}</style><style>.m{display:block}</style><p class=m>t</p>',
      '<style>.m{display:none}</style><p class=m style="display:block">t</p>',
      '<div style="visibility:hidden"><p style="visibility:visible">t</p></div>',
      '<style>.a .m{display:block} .m{display:none}</style><p class=m>t</p>',
      '<style>@media screen { .m{display:block} } .m{display:none}</style><p class=m>t</p>',
      '<style>p{display:none!important}</style><p style="display:block">no</p><div>t</div>',
      '<style>.a:hover .m{display:block}</style><p style="display:none">no</p><p>t</p>',
      // (for Outlook alone: mails put it on what every other program is to show)
      '<p style="mso-hide:all">t</p><p style="display:none;mso-hide:all">no</p>',
    ]) expect(await shown(page)).toEqual(['t'])
  })

  test('is kept by a save, also when the paragraph around it is deleted', async () => {
    expect(await saved(src, (bs) => (bs[0].runs = [{ t: 'text', text: 'new', s: {} }]))).toBe(src.replace('ok <span hidden>nine</span>end', 'new<span hidden>nine</span>'))
    const gone = await saved(src.replace('</body>', '<p>last</p>\n</body>'), (bs) => void bs.splice(0, 1))
    for (const part of [...HIDDEN, '<span hidden>nine</span>']) expect(gone).toContain(part)
    expect(gone).not.toContain('ok')
  })
})

describe('alignment and indent', () => {
  const src = '<div style="text-align:center">\n<p>a</p>\n<p style="text-align: right; color:red">b</p>\n</div>\n<p align=right>c</p>\n<center>d</center>\n<p style="margin-left:96px">e</p>\n<p style="text-align:justify">f</p>\n'

  test('are shown', async () => {
    expect((await blocksOf(src)).map((b) => [b.ps.align ?? '', b.ps.indL ?? 0])).toEqual([['center', 0], ['right', 0], ['right', 0], ['center', 0], ['', 72], ['justify', 0]])
  })

  test('are written into the element of the paragraph when changed', async () => {
    const set = (k: number, ps: object) => (bs: any[]) => void Object.assign(bs[k].ps, ps)
    expect(await saved(src, set(0, { align: undefined }))).toBe(src.replace('<p>a', '<p style="text-align:left">a'))
    expect(await saved(src, set(1, { align: 'center' }))).toBe(src.replace('style="text-align: right; color:red"', 'style="color:red"'))
    expect(await saved(src, set(2, { align: undefined }))).toBe(src.replace('<p align=right>', '<p>'))
    expect(await saved(src, set(4, { indL: 36 }))).toBe(src.replace('margin-left:96px', 'margin-left:36pt'))
    expect(await saved('<p>x</p>', set(0, { align: 'right', indL: 36 }))).toBe('<p style="text-align:right;margin-left:36pt">x</p>')
  })
})

/** an edit that is shown is in the file, or is said not to be (#604: it was neither) */
describe('an edit that leaves the text as it was', () => {
  const src = '<!doctype html>\n<html><body>\n<p>Area is 120 m2 here.</p>\n<p>Second paragraph.</p>\n<p>Third paragraph.</p>\n</body></html>\n'
  const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

  test('a picture in a paragraph with text', async () => {
    const out = await saved(src, (bs) => bs[1].runs.push({ t: 'img', target: 'm', w: 0.75, h: 0.75 }), new Map([['m', PNG]]))
    expect(out).toBe(src.replace('Second paragraph.', `Second paragraph.<img src="${PNG}" alt="" width="1" height="1">`))
  })

  test('an alignment', async () => {
    expect(await saved(src, (bs) => (bs[1].ps = { ...bs[1].ps, align: 'center' }))).toBe(src.replace('<p>Second', '<p style="text-align:center">Second'))
  })

  test('a superscript', async () => {
    const out = await saved(src, (bs) => (bs[0].runs = [{ t: 'text', text: 'Area is 120 m', s: {} }, { t: 'text', text: '2', s: { va: 'sup' } }, { t: 'text', text: ' here.', s: {} }]))
    expect(out).toBe(src.replace('m2', 'm<sup>2</sup>'))
  })

  test('a font and a size', async () => {
    const out = await saved(src, (bs) => (bs[1].runs[0].s = { font: 'Arial', sz: 14 }))
    expect(out).toBe(src.replace('Second paragraph.', '<span style="font-size:14pt;font-family:Arial">Second paragraph.</span>'))
  })

  test('what a web page is given no form for is said', async () => {
    const looks: ((bs: any[]) => void)[] = [
      (bs) => (bs[1].ps = { ...bs[1].ps, line: 2 }),
      (bs) => (bs[1].ps = { ...bs[1].ps, before: 30 }),
      (bs) => (bs[1].ps = { ...bs[1].ps, pageBreakBefore: true }),
      (bs) => (bs[1].ps = { ...bs[1].ps, shd: '#ff0000' }),
      (bs) => (bs[1].runs[0].s = { caps: true }),
      // (a look no editor sets yet: it is told of all the same)
      (bs) => (bs[1].runs[0].s = { glow: true }),
    ]
    for (const look of looks) {
      const blocks = await blocksOf(src)
      look(blocks)
      expect((await save(src, blocks)).lost).toEqual(['Second paragraph.'])
    }
  })
})

test('a picture with its bytes in the file is shown and stays as it is written; one from the web is kept, not fetched', async () => {
  const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
  const src = `<p>one <img class="k" src="${PNG}" alt="dot" data-x=1> two</p>\n<p><img src="http://e.example/x.png"> web</p>\n`
  const blocks = await blocksOf(src)
  expect(blocks.map((b) => b.runs.map((r: any) => r.t))).toEqual([['text', 'img', 'text'], ['text']])
  const images = new Map([[blocks[0].runs[1].target, PNG]])
  expect(await saved(src, (bs) => (bs[0].runs[2].text = ' two!'), images)).toBe(src.replace(' two<', ' two!<'))
  expect(await saved(src, (bs) => void bs[0].runs.splice(1, 1), images)).toBe(src.replace(/<img class[^>]*> /, '&nbsp;'))
  expect(await saved(src, (bs) => (bs[1].runs[0].text = 'web!'), images)).toBe(src.replace(' web', ' web!'))
})

test('a Markdown file says what font, size or spacing it was not given (#604)', async () => {
  const src = '# Title\n\nSecond *paragraph*.\n\n- item `code`\n'
  const dropped = async (change: (bs: any[]) => void) => {
    const blocks = await blocksOf(src, 'a.md')
    change(blocks)
    return plainer(blocks, await blocksOf(src, 'a.md')).length
  }
  expect(await dropped(() => {})).toBe(0)
  expect(await dropped((bs) => (bs[1].runs[0].s = { ...bs[1].runs[0].s, font: 'Arial' }))).toBe(1)
  expect(await dropped((bs) => (bs[1].runs[0].s = { ...bs[1].runs[0].s, sz: 20 }))).toBe(1)
  expect(await dropped((bs) => (bs[1].ps = { ...bs[1].ps, line: 2 }))).toBe(1)
})

test('a box that begins a list item holds its text: the item keeps its bullet', async () => {
  const src = '<ul><li><center>one</center></li>\n<li><section>two<p>three</p></section></li>\n<li>four<center>five</center></li></ul>\n'
  const item = (await blocksOf('<ul><li>x</li></ul>'))[0]
  const blocks = await blocksOf(src)
  expect(blocks.map((b) => [txt(b), b.sid === item.sid, b.ps.align ?? 'left'])).toEqual([['one', true, 'center'], ['two', true, 'left'], ['three', false, 'left'], ['four', true, 'left'], ['five', false, 'center']])
  expect(await saved(src, (b) => ((b[0].runs[0].text = 'ONE'), (b[1].runs[0].text = 'TWO')))).toBe(src.replace('one', 'ONE').replace('two', 'TWO'))
})

test('a hidden part of a table is left out, and a form laid in the line stays in its sentence', async () => {
  const table = (tag: string) => `<table><${tag} style="display:none"><tr><td>no</td></tr></${tag}><tr><td>yes</td></tr></table>\n`
  for (const tag of ['thead', 'tbody', 'tfoot']) expect(JSON.stringify(await blocksOf(table(tag)))).not.toContain('"no"')
  expect(await shown('<div>Send <form style="display:inline"><b>it</b></form> now</div>\n')).toEqual(['Send it now'])
})
