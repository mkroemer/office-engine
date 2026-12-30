import { describe, expect, test } from 'bun:test'
import { threadsOf, type DocComment } from '../src/core/comments'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { classicDeck, commentDocx, HYPHEN_AND_ARROW, type Classic } from './comments-read-builder'

async function open(src: Blob) {
  const engine = new Engine(() => {})
  const info = await engine.open(src, {})
  if (info.kind === 'docx') await engine.call('docx.start', [])
  const list = async () => (await engine.call('comments.list', [])) as DocComment[]
  const set = (id: string, c: DocComment | null) => engine.call('comments.set', [id, c])
  const save = async () => (await engine.call('save', [])) as Blob
  return { engine, list, set, save }
}
/** the threads as text: `root < reply, reply` */
const threads = (list: DocComment[]) => threadsOf(list).map((t) => [t.root.text, ...t.replies.map((r) => r.text)])
const part = async (b: Blob, re: RegExp) => {
  const zip = await ZipArchive.open(new BlobSource(b))
  const e = zip.list().find((x) => re.test(x.name))
  return e ? zip.text(e.name) : ''
}
const deck = async (...list: Classic[]) => threads(await (await open(await classicDeck(list))).list())

describe('#353 a classic PowerPoint comment that answers another is a reply', () => {
  const thread: Classic[] = [
    { text: 'old one', idx: 1 },
    { text: 'I answer old one', idx: 1, author: 2, answers: [1, 1] },
    { text: 'alone', idx: 2 },
  ]
  test('one thread with its reply, and saved so after an edit', async () => {
    const d = await open(await classicDeck(thread))
    const list = await d.list()
    expect(threads(list)).toEqual([['old one', 'I answer old one'], ['alone']])
    const reply = list.find((c) => c.parent)!
    expect(reply.author.name).toBe('Bob')
    expect(reply.at).toBeUndefined()
    await d.set(reply.id, { ...reply, text: 'I answer again' })
    const out = await d.save()
    const xml = await part(out, /modernComment/)
    expect(xml.match(/<p188:cm /g)).toHaveLength(2)
    expect(xml.match(/<p188:reply /g)).toHaveLength(1)
    expect(await part(out, /comments\/comment1\.xml/)).toBe('')
    const again = await (await open(out)).list()
    expect(threads(again)).toEqual([['old one', 'I answer again'], ['alone']])
    expect(again).toEqual(await d.list())
  })

  test('a thread deleted takes its replies along', async () => {
    const d = await open(await classicDeck(thread))
    await d.set((await d.list()).find((c) => c.text === 'old one')!.id, null)
    expect(threads(await (await open(await d.save())).list())).toEqual([['alone']])
  })

  test('a reply that stands before what it answers, and a reply to a reply', async () => {
    expect(await deck({ text: 'c', idx: 3, answers: [1, 2] }, { text: 'b', idx: 2, answers: [1, 1] }, { text: 'a', idx: 1 })).toEqual([['a', 'c', 'b']])
  })

  test('the same number of two authors is not the same comment', async () => {
    expect(await deck({ text: 'a1', idx: 1 }, { text: 'b1', idx: 1, author: 2 }, { text: 'to b1', idx: 2, answers: [2, 1] })).toEqual([['a1'], ['b1', 'to b1']])
  })

  test('one that answers nothing there is, or itself in the end, is a thread of its own', async () => {
    expect(await deck({ text: 'a', idx: 1, answers: [1, 9] }, { text: 'b', idx: 2, answers: [1, 1] })).toEqual([['a', 'b']])
    expect(await deck({ text: 'a', idx: 1, answers: [1, 1] })).toEqual([['a']])
    expect(await deck({ text: 'a', idx: 1, answers: [1, 2] }, { text: 'b', idx: 2, answers: [1, 1] }, { text: 'c', idx: 3, answers: [1, 1] })).toEqual([['a'], ['b'], ['c']])
  })
})

describe('#353 hyphens and symbols are in the text of a Word comment', () => {
  const textOf = async (runs: string) => (await (await open(await commentDocx(runs))).list())[0].text
  const sym = (font: string, char: string) => `<w:r><w:sym w:font="${font}" w:char="${char}"/></w:r>`

  test('read, and still there after an edit', async () => {
    const d = await open(await commentDocx(HYPHEN_AND_ARROW))
    const c = (await d.list())[0]
    expect(c.text).toBe('non\u2011stop ➔ link')
    // (another comment edited: this one keeps its XML)
    const other = (await d.list())[2]
    await d.set(other.id, { ...other, text: 'Changed' })
    expect(await part(await d.save(), /comments\.xml/)).toContain('<w:sym w:font="Wingdings" w:char="F0E0"/>')
    await d.set(c.id, { ...c, text: `${c.text}!` })
    const out = await d.save()
    expect(await part(out, /comments\.xml/)).toContain('<w:t xml:space="preserve">non</w:t></w:r><w:r><w:noBreakHyphen/></w:r><w:r><w:t xml:space="preserve">stop ➔ link!</w:t>')
    expect((await (await open(out)).list())[0].text).toBe('non\u2011stop ➔ link!')
  })

  test('an optional hyphen, a letter of Symbol, a character of an ordinary font', async () => {
    expect(await textOf(`<w:r><w:t>co</w:t><w:softHyphen/><w:t>op</w:t></w:r>${sym('Symbol', 'F061')}${sym('Segoe UI Symbol', '2612')}${sym('Arial', 'F041')}`)).toBe('co\u00ADopα☒A')
  })

  test('a symbol only its font has a picture for keeps font and code when the comment is edited', async () => {
    const d = await open(await commentDocx(`<w:r><w:t>see </w:t></w:r>${sym('Wingdings', 'F026')}${sym('Webdings', 'F0FF')}`))
    const c = (await d.list())[0]
    expect(c.text).toBe('see \uF026\uF0FF')
    await d.set(c.id, { ...c, text: `${c.text} now` })
    const out = await d.save()
    expect(await part(out, /comments\.xml/)).toContain('<w:r><w:sym w:font="Wingdings" w:char="F026"/></w:r><w:r><w:sym w:font="Webdings" w:char="F0FF"/></w:r>')
    expect((await (await open(out)).list())[0].text).toBe('see \uF026\uF0FF now')
  })

  test('a code that is no character is nothing', async () => {
    for (const char of ['', 'xyz', '-1', '0', '1F', 'D83D', 'FFFFFFFF']) expect(await textOf(`<w:r><w:t>a</w:t></w:r>${sym('Arial', char)}<w:r><w:t>b</w:t></w:r>`)).toBe('ab')
  })
})
