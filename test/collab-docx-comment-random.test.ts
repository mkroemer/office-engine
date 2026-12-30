/** Three people decide, take back and set comments in one room, at random: all end with the same comments and file. */
import { afterEach, expect, test } from 'bun:test'
import type { DocComment } from '../src/core/comments'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, wordPart } from './docx-builder'
import { closeAll, room, settle, type Copy } from './docx-copies'

afterEach(closeAll)

const SEEDS = Number(process.env.OE_SEEDS ?? 70)
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const by = (id: number) => `w:id="${id}" w:author="Ann" w:date="2024-01-01T00:00:00Z"`
const comment = (id: number) => `<w:comment w:id="${id}" w:author="Ann"><w:p><w:ins ${by(2 * id + 1)}><w:r><w:t>new${id}</w:t></w:r></w:ins><w:del ${by(2 * id + 2)}><w:r><w:delText>old${id}</w:delText></w:r></w:del></w:p></w:comment>`
const mark = (id: number) => `<w:commentRangeStart w:id="${id}"/><w:r><w:t>Body${id}</w:t></w:r><w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`
const file = () =>
  bareDocx(`<w:p>${mark(0)}${mark(1)}</w:p>`, {
    files: { 'word/comments.xml': wordPart('comments', comment(0) + comment(1)) },
    rels: `<Relationship Id="rC" Type="${REL}/comments" Target="comments.xml"/>`,
    types: '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>',
  })

const list = async (c: Copy) => (await c.client.call('comments.list')) as DocComment[]

async function run(seed: number, src: Blob) {
  let s = (seed * 2654435761) % 2147483647 || 1
  const int = (n: number) => Math.floor(((s = (s * 48271) % 2147483647) / 2147483647) * n)
  const { copies, late } = await room(src, ['a', 'b', 'c'])
  const off = new Set<Copy>()
  const log: string[] = []
  let replies = 0
  for (let step = 0; step < 14; step++) {
    const i = int(copies.length)
    const c = copies[i]!
    const all = await list(c)
    const x = all[int(all.length || 1)]
    const set = async (id: string, value: DocComment | null) => {
      await c.client.call('comments.set', id, value)
    }
    const what = int(10)
    if (what === 0) off.has(c) ? (c.transport.connect(), off.delete(c)) : (c.transport.close(), off.add(c))
    else if (what === 1 || what === 2) await c.ed.reviewAll(what === 1)
    else if (what === 3) c.ed.undo()
    else if (what === 4) c.ed.redo()
    else if (x && what === 5 && x.done) await set(x.id, { ...x, done: false })
    else if (x && what === 6) await set(x.id, { ...x, done: !x.done })
    else if (x && what === 7) await set(x.id, { ...x, text: `typed${step}` })
    else if (x && what === 8) await set(x.id, null)
    else if (x && what === 9) {
      const id = (0x1a000000 + ++replies).toString(16).toUpperCase()
      await set(id, { id, parent: x.parent ?? x.id, text: `yes${step}`, author: { name: 'Ben' }, time: '2026-01-01T00:00:00Z' })
    }
    log.push(`${'abc'[i]}:${what}`)
    await Bun.sleep(int(6))
  }
  for (const c of off) c.transport.connect()
  await settle(...copies)
  const all = [...copies, await late()]
  await settle(...all)
  const seen = await Promise.all(
    all.map(async (c) => {
      const zip = await ZipArchive.open(new BlobSource(await c.client.call('save')))
      return JSON.stringify([await (c.client as unknown as { direct(m: string): Promise<string> }).direct('collab.digest'), await zip.text('word/comments.xml'), (await list(c)).map((o) => [o.id, o.text, !!o.done]).sort()])
    }),
  )
  closeAll()
  return new Set(seen).size === 1 ? '' : `seed ${seed}: ${log.join(' ')}\n${[...new Set(seen)].join('\n')}`
}

test(`${SEEDS} rooms of three end alike`, async () => {
  const src = await file()
  const bad: string[] = []
  for (let seed = 1; seed <= SEEDS; seed++) bad.push(await run(seed, src).catch((e: Error) => `seed ${seed}: ${e.message}`))
  expect(bad.filter(Boolean)).toEqual([])
}, SEEDS * 2000)
