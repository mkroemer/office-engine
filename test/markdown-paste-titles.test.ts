/** A link or a picture copied from one Markdown file into another keeps its title (#541) */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block } from '../src/core/docx/types'
import { unitsOfSource, type Run } from '../src/core/markdown/held'
import { parseSource } from '../src/core/markdown/blocks'
import type { Inline } from '../src/core/markdown/tree'
import { quoted, titleIn, titleMark } from '../src/core/markdown/titles'
import { opDelete, opInsert } from '../src/react/edit/input'
import { plen, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para } from './docx-builder'
import { load } from './docx-table-harness'

type D = Awaited<ReturnType<typeof load>>
const docs: D[] = []
afterEach(() => docs.splice(0).forEach((d) => d.close()))

async function open(src: string | Blob) {
  const d = await load(typeof src === 'string' ? new File([src], 'a.md') : src)
  docs.push(d)
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  return d
}
const text = async (d: D, md: string) => {
  const { saveMarkdown } = await import('../src/core/markdown/save')
  await d.settle()
  return saveMarkdown(md, d.st.blocks as Block[])
}
const clip = () => {
  const all = new Map<string, string>()
  return { files: [], setData: (t: string, x: string) => void all.set(t, x), getData: (t: string) => all.get(t) ?? '' } as unknown as DataTransfer
}
/** the clipboard with paragraph `pa` of `d` on it, from `o` */
function copied(d: D, pa = '0', o = 0, to?: number) {
  const c = clip()
  const p = d.ed.para(pa)!
  const s: Sel = { a: { pa, o }, f: { pa, o: to ?? plen(p.runs as RRun[]) } }
  d.ed.input.lastSel = s
  expect(d.ed.copy(s, c, false)).toBe(true)
  return c
}
async function pasteIn(d: D, c: DataTransfer, pa = '1', o?: number) {
  const at = { pa, o: o ?? plen(d.ed.para(pa)!.runs as RRun[]) }
  expect(d.ed.pasteRich((d.ed.input.lastSel = { a: at, f: at }), c)).toBe(true)
  await Bun.sleep(5)
  await d.settle()
}
const OTHER = 'to\n\nend\n'
/** `md` copied whole into another file, and that one saved */
async function across(md: string, other = OTHER) {
  const c = copied(await open(md))
  const d = await open(other)
  await pasteIn(d, c)
  return { ...(await text(d, other)), c, d }
}

test('what was pasted is copied, or cut with changes tracked, within the file it is in now', async () => {
  const want = '[site](http://e.example "T") and ![b](i/b.png "P")'
  const { d } = await across(want)
  const n = plen(d.ed.para('1')!.runs as RRun[])
  await pasteIn(d, copied(d, '1', 3, n), '0')
  expect(await text(d, OTHER)).toMatchObject({ text: `to${want}\n\nend${want}\n`, lost: [] })
  const { d: e } = await across(want)
  e.ed.tracking = true
  const c = clip()
  const s: Sel = { a: { pa: '1', o: 3 }, f: { pa: '1', o: n } }
  e.ed.input.lastSel = s
  expect(e.ed.copy(s, c, true)).toBe(true)
  await e.settle()
  await pasteIn(e, c, '0')
  expect((await text(e, OTHER)).text).toStartWith(`to${want}\n`)
})

test('the table of the issue', async () => {
  for (const [md, want] of [
    ['[site](http://e.example "Title")', '[site](http://e.example "Title")'],
    ['![logo](i/l.png "Title")', '![logo](i/l.png "Title")'],
    ['![logo][l]\n\n[l]: i/l.png "T"', '![logo](i/l.png "T")'],
    ['[site][l]\n\n[l]: http://e.example (T)', '[site](http://e.example "T")'],
    ['[![b](i/b.png "P")](http://e.example "L")', '[![b](i/b.png "P")](http://e.example "L")'],
    ['[![b](http://e.example/b.png "P")](http://e.example/b.png "L")', '[![b](http://e.example/b.png "P")](http://e.example/b.png "L")'],
    ['[http://e.example](http://e.example "T")', '[http://e.example](http://e.example "T")'],
    ['[a **b** c](http://e.example/ü?a=1&b=2 "T") d', '[a **b** c](http://e.example/ü?a=1&b=2 "T") d'],
    // (without one: as before)
    ['[site](http://e.example) and ![logo](i/l.png "")', '[site](http://e.example) and ![logo](i/l.png)'],
  ]) {
    const { text: t, lost } = await across(md)
    expect([t, lost]).toEqual([`to\n\nend${want}\n`, []])
  }
})

test('what a title may hold comes through: quotes, backslashes, signs of Markdown, other scripts; two lines are one', async () => {
  for (const [title, want] of [
    [`'say "hi"'`, 'say "hi"'],
    ['"a \\\\ b \\" c"', 'a \\ b " c'],
    ['"`x` $y$ <b> *z* _w_ | [q](r) &amp;amp;"', '`x` $y$ <b> *z* _w_ | [q](r) &amp;'],
    ['"Tiêu đề 標題 😀 ~50%~"', 'Tiêu đề 標題 😀 ~50%~'],
    ['"one\ntwo"', 'one two'],
  ]) {
    const { text: t } = await across(`[site](u.html ${title}) x \`c\` $`)
    const find = (list: Inline[]): string | undefined => list.map((n) => (n.t === 'link' ? n.title : undefined)).find(Boolean)
    const last = parseSource(t, true).blocks.at(-1) as { children: Inline[] }
    expect(find(last.children)).toBe(want)
  }
})

test('into a cell of a table, and out of one', async () => {
  const md = '| a | b |\n|---|---|\n| x |  |\n'
  const c = copied(await open('[site](http://e.example "a | b")'))
  const d = await open(md)
  await pasteIn(d, c, '0.1.1.0')
  const { text: t } = await text(d, md)
  expect(t).toContain('| x | [site](http://e.example "a \\| b") |')
  const from = await open(t)
  const again = await open(OTHER)
  await pasteIn(again, copied(from, '0.1.1.0'))
  expect((await text(again, OTHER)).text).toBe('to\n\nend[site](http://e.example "a | b")\n')
})

test('from file to file to file, and undone', async () => {
  const { d } = await across('[site](http://e.example "Title")')
  const c = copied(d, '1', 3)
  const third = await open(OTHER)
  await pasteIn(third, c)
  expect((await text(third, OTHER)).text).toBe('to\n\nend[site](http://e.example "Title")\n')
  third.ed.undo()
  expect((await text(third, OTHER)).text).toBe(OTHER)
  third.ed.redo()
  expect((await text(third, OTHER)).text).toBe('to\n\nend[site](http://e.example "Title")\n')
})

test('typed into the pasted link, or its picture with another alt text: the title stays; with another address it goes', async () => {
  const { d } = await across('[site](http://e.example "Title")')
  opInsert(d.ed, { a: { pa: '1', o: 5 }, f: { pa: '1', o: 5 } }, 'X')
  expect((await text(d, OTHER)).text).toBe('to\n\nend[siXte](http://e.example "Title")\n')
  const p = d.ed.para('1')!
  d.ed.replace(['1'], [{ ...p, runs: p.runs.map((r) => (r.t === 'text' && r.href ? { ...r, href: 'http://f.example' } : r)) }], d.ed.input.lastSel!)
  expect((await text(d, OTHER)).text).toBe('to\n\nend[siXte](http://f.example)\n')
})

test('two links side by side with one address and two titles stay two', async () => {
  expect((await across('[a](http://e.example "1")[b](http://e.example "2")')).text).toBe('to\n\nend[a](http://e.example "1")[b](http://e.example "2")\n')
})

describe('a link whose text is its own address', () => {
  /** `link` pasted into paragraph `pa` of `other` at `o` */
  async function put(link: string, other: string, pa: string, o: number, tracked = false) {
    const c = copied(await open(link))
    const d = await open(other)
    if (tracked) d.ed.tracking = true
    await pasteIn(d, c, pa, o)
    if (tracked) expect(d.ed.para(pa)!.runs.some((r) => r.tc?.k === 'ins')).toBe(true)
    return text(d, other)
  }
  const OWN = ['http://a.test', 'www.a.test', 'a@b.test']
  const linkOf = (t: string) => `[${t}](${t.startsWith('www') ? 'http://' : t.includes('@') ? 'mailto:' : ''}${t} "w2")`
  // what is before it in the file, and behind it; where it goes: the paragraph and the characters before it there
  const PLACES: [string, string, string, string, number][] = [
    ['between two spaces', 'Read ', ' today.\n', '0', 5],
    ['at the end', 'Intro text.', '\n', '0', 11],
    ['at the start', '', 'Intro text.\n', '0', 0],
    ['in a word', 'In', 'tro\n', '0', 2],
    ['in brackets', 'say (', ') and\n', '0', 5],
    ['in a heading', '# Head ', ' x\n\nb\n', '0', 5],
    ['in an item', '- one ', ' two\n- b\n', '0', 4],
    ['in a task', '- [ ] do ', ' it\n', '0', 5],
    ['in a quote', '> q ', ' r\n', '0', 2],
    ['in a cell', '| a | b |\n|---|---|\n| x ', ' y |  |\n', '0.1.0.0', 2],
    ["behind a footnote's mark", 'x[^1]', ' y\n\n[^1]: note\n', '0', 2],
    ['in a block of HTML', '<div>\nsome ', ' text\n</div>\n', '0', 11],
    ['behind a bare address', 'own <http://a.test>', ' z\n', '0', 17],
    ['before one', 'own ', '<http://a.test> z\n', '0', 4],
  ]
  for (const [what, before, after, pa, o] of PLACES)
    test(what, async () => {
      for (const own of OWN)
        for (const tracked of [false, true]) {
          // (a bare address of the file gets its brackets only where something stands against it)
          const { text: t, lost } = await put(linkOf(own), (before + after).replace(/<(http.*?)>/, '$1'), pa, o, tracked)
          expect([own, t, lost.filter((l) => l.what !== 'html')]).toEqual([own, before + linkOf(own) + after, []])
        }
    })
  test('with a word on both sides, and in one with bold', async () => {
    expect(await put('see [http://a.test](http://a.test "w2") now', 'Intro text.\n', '0', 11)).toEqual({ text: 'Intro text.see [http://a.test](http://a.test "w2") now\n', lost: [] })
    expect(await put('**[http://a.test](http://a.test "w2")**', 'Read  today.\n', '0', 5)).toEqual({ text: 'Read [**http://a.test**](http://a.test "w2") today.\n', lost: [] })
  })
  test('written by its reference in the first file', async () => {
    expect(await put('[http://a.test][r]\n\n[r]: http://a.test "w2"\n', 'Read  today.\n', '0', 5)).toEqual({ text: 'Read [http://a.test](http://a.test "w2") today.\n', lost: [] })
  })
  test('without a title it is bare, as before', async () => {
    for (const link of ['http://a.test', '<http://a.test>', '[http://a.test](http://a.test)']) expect(await put(link, 'Read  today.\n', '0', 5)).toEqual({ text: 'Read http://a.test today.\n', lost: [] })
  })
  test('over the same address of the file, which has no title', async () => {
    const c = copied(await open('[http://a.test](http://a.test "w2")'))
    const d = await open('Read http://a.test today.\n')
    d.ed.pasteRich((d.ed.input.lastSel = { a: { pa: '0', o: 5 }, f: { pa: '0', o: 18 } }), c)
    await Bun.sleep(5)
    expect(await text(d, 'Read http://a.test today.\n')).toEqual({ text: 'Read [http://a.test](http://a.test "w2") today.\n', lost: [] })
  })
})

test('an address that is text does not take in the "[" of a link behind it', async () => {
  const md = '- http://a.test [b](http://c.test "T")\n'
  const d = await open(md)
  opDelete(d.ed, { a: { pa: '0', o: 9 }, f: { pa: '0', o: 14 } })
  const { text: t, lost } = await text(d, md)
  expect([t, lost]).toEqual(['- http\\://a.[b](http://c.test "T")\n', []])
})

test('two links to one address, of which one has a title, are two', async () => {
  for (const md of ['[a](http://e.example "1")[b](http://e.example)', '[b](http://e.example)[a](http://e.example "1")']) expect((await across(md)).text).toBe(`to\n\nend${md}\n`)
  // (one of the file, and one pasted behind it)
  const md = '[a](http://e.example "1")\n'
  const d = await open(md)
  await pasteIn(d, copied(await open('[b](http://e.example)')), '0', 1)
  expect(await text(d, md)).toEqual({ text: '[a](http://e.example "1")[b](http://e.example)\n', lost: [] })
})

describe('in its own file', () => {
  test('a part of a link copied keeps the title, or the reference', async () => {
    const DEF = '\n[l]: http://e.example (L)\n'
    for (const [link, part] of [
      [`[site](http://e.example 'T')`, '[si](http://e.example "T")'],
      ['[site][l]', '[si][l]'],
      ['[l][]', '[l][]'],
      ['[l]', '[l]'],
      ['[http://e.example](http://e.example "T")', '[ht](http://e.example "T")'],
    ]) {
      const md = `${link} b\n\nend\n${DEF}`
      const d = await open(md)
      const c = copied(d, '0', 0, Math.min(2, plen(d.ed.para('0')!.runs as RRun[]) - 2))
      await pasteIn(d, c)
      expect(await text(d, md)).toEqual({ text: `${link} b\n\nend${part}\n${DEF}`, lost: [] })
      // (and right behind it they are two)
      d.ed.undo()
      await d.settle()
      await pasteIn(d, c, '0', plen(d.ed.para('0')!.runs as RRun[]) - 2)
      expect(await text(d, md)).toEqual({ text: `${link}${link === '[l]' ? '[]' : ''}${part} b\n\nend\n${DEF}`, lost: [] })
    }
  })
  test('another alt text leaves the title of a picture', async () => {
    const md = `![logo](i/l.png 'T') b\n`
    const d = await open(md)
    const p = d.ed.para('0')!
    d.ed.replace(['0'], [{ ...p, runs: p.runs.map((r) => (r.t === 'img' ? { ...r, alt: 'new' } : r)), edited: true }], { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } })
    expect(await text(d, md)).toEqual({ text: '![new](i/l.png "T") b\n', lost: [] })
  })
  test('a link of another file written alike, with the title of that file', async () => {
    const c = copied(await open('[site][l]\n\n[l]: http://e.example (theirs)\n'))
    const md = '[site][l] b\n\nend\n\n[l]: http://e.example (ours)\n'
    const d = await open(md)
    await pasteIn(d, c)
    expect(await text(d, md)).toEqual({ text: '[site][l] b\n\nend[site](http://e.example "theirs")\n\n[l]: http://e.example (ours)\n', lost: [] })
  })
})

test('a title that names a character is written so that every reader reads the name', async () => {
  expect((await across('[a](u "&amp;copy; & &amp;amp;")')).text).toBe('to\n\nend[a](u "&amp;copy; & &amp;amp;")\n')
})

test('in its own file a copy is written as the file has it', async () => {
  const md = `[site](http://e.example 'Title') ![logo][l]\n\nend\n\n[l]: i/l.png (T)\n`
  const d = await open(md)
  await pasteIn(d, copied(d))
  expect((await text(d, md)).text).toBe(`[site](http://e.example 'Title') ![logo][l]\n\nend[site](http://e.example 'Title') ![logo][l]\n\n[l]: i/l.png (T)\n`)
  expect(d.ed.para('1')!.runs.some((r) => /[lp]:/.test((r as { mk?: string }).mk ?? ''))).toBe(false)
})

describe('for others', () => {
  test('the clipboard has the title as HTML says it; a Word document takes the link without it', async () => {
    const c = copied(await open('[site](http://e.example "a \\"b\\" <c>") ![logo](i/l.png "P")'))
    expect(c.getData('text/html')).toContain('<a href="http://e.example" title="a &quot;b&quot; &lt;c&gt;">')
    expect(c.getData('text/html')).toContain(' title="P"')
    const word = await open(await bareDocx(para('x')))
    await pasteIn(word, c, '0')
    expect(await word.xml()).not.toMatch(/mdMark|%22|Title/)
  })
  test('the title of a link of a web page is left out, as before', async () => {
    const c = clip()
    c.setData('text/html', '<a href="http://e.example" title="Web">site</a>')
    const d = await open(OTHER)
    await pasteIn(d, c)
    expect((await text(d, OTHER)).text).toBe('to\n\nend[site](http://e.example)\n')
  })
  test('marks somebody made up: none, or a title and nothing else', async () => {
    const key = titleMark('l', 'http://e.example', 'x')!.split(':')[1]
    for (const [mark, want] of [
      [`l:${key}:%E0%A4`, ''],
      [`l:${key}:a%0A%0A%23%20b`, ' "a # b"'],
      [`l:${key}:a%22)%20%5Bx%5D(javascript:y`, ''],
      [`l:${key}:a%22)%20%5Bx%5D(y`, ' "a\\") [x](y"'],
      [`l:00000000:x`, ''],
    ]) {
      const c = clip()
      c.setData('text/html', `<a href="http://e.example"><span data-oe-mk="${mark}">site</span></a>`)
      const d = await open(OTHER)
      await pasteIn(d, c)
      expect((await text(d, OTHER)).text).toBe(`to\n\nend[site](http://e.example${want})\n`)
    }
  })
})

test('any title, written and read, is the same', () => {
  const PARTS = ['a', ' ', '"', '\\', '`', '$', '<', '>', '&amp;', '&', '|', '(', ')', '[', ']', '*', '_', '~', '!', 'é', '😀', "'", '#', ';', '%', '\\"', '$$', '<br>', '&#35;']
  let seed = 3
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  for (let i = 0; i < 20000; i++) {
    const title = 'x' + Array.from({ length: rnd(12) }, () => PARTS[rnd(PARTS.length)]).join('') + 'y'
    expect(titleIn(titleMark('l', 'u', title), 'l', 'u')).toBe(title)
    for (const [cell, html] of [[false, false], [true, false], [false, true]]) {
      const link = `before $ [s](u${quoted(title, cell, html)}) after $ *`
      if (html && /[<>\\`"]/.test(quoted(title, cell, html).slice(2, -1))) throw new Error(link)
      const nodes = parseSource(cell ? `| h |\n|---|\n| ${link} |\n` : link, true).blocks[0]
      const list = (nodes.t === 'table' ? nodes.rows[0][0] : (nodes as { children: Inline[] }).children) as Inline[]
      const l = list.find((n): n is Inline & { t: 'link' } => n.t === 'link')
      if (l?.title !== title) throw new Error(`${link} → ${JSON.stringify(list)}`)
    }
  }
})

test('the marks of a file, and its document, are as before', () => {
  const runs = (unitsOfSource('[a](u "T")').units[0] as unknown as { runs: Run[] }).runs
  expect(runs).toEqual([{ t: 'a', m: 0, href: 'u', mk: expect.stringMatching(/^[\da-f]{8}\.1$/) } as unknown as Run])
})

test('in a room the other one saves the title too', async () => {
  const c = copied(await open('[site](http://e.example "Title") ![logo](i/l.png "P")'))
  const hub = new CollabHub()
  const all = await Promise.all(
    ['A', 'B'].map(async (name) => {
      const e = await open(OTHER)
      registerHost(e.client, 'docx', { editor: e.ed, st: e.st })
      return { ...e, collab: startCollab(e.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
    }),
  )
  const quiet = async () => {
    for (let i = 0; i < 2000; i++) {
      await new Promise((r) => setTimeout(r, i < 10 ? 2 : 1))
      await Promise.all(all.map((x) => x.collab.session.idle()))
      if (all.every((x) => x.collab.session.rev === all[0].collab.session.rev && !x.ed.busy && x.collab.pending === 0 && x.collab.status === 'live')) return
    }
    throw new Error('did not settle')
  }
  await quiet()
  await pasteIn(all[0], c)
  await quiet()
  for (const x of all) expect((await text(x, OTHER)).text).toBe('to\n\nend[site](http://e.example "Title") ![logo](i/l.png "P")\n')
  all.forEach((x) => x.collab.close())
})
