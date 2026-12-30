/** The numbers of footnotes and endnotes after an edit that takes one away, brings one in or moves one (#755) */
import { afterEach, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, EditResult } from '../src/core/docx/types'
import { opBackspace, opDelete, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import type { RRun } from '../src/react/edit/rich'
import { bareDocx, table, wordPart } from './docx-builder'
import { closeAll, type Doc, open } from './odt-check'

afterEach(closeAll)

const t = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
const ref = (id: number, kind = 'footnote', own = '') => `<w:r><w:${kind}Reference${own ? ' w:customMarkFollows="1"' : ''} w:id="${id}"/>${own ? `<w:t>${own}</w:t>` : ''}</w:r>`
const p = (...x: string[]) => `<w:p>${x.join('')}</w:p>`
const docx = async (body: string, parts = {}) => open(await bareDocx(body, parts), {}, 'test.docx')
/** the text of each paragraph, those in cells and boxes too: a reference as [its number] */
const texts = (blocks: Block[]): string[] =>
  blocks.flatMap((b) =>
    b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => texts(c.blocks))) : b.t === 'p' ? [b.runs.map((r) => (r.t === 'ref' ? `[${r.text}]` : r.t === 'text' ? r.text : '')).join(''), ...b.runs.flatMap((r) => (r.t === 'box' ? texts(r.blocks) : []))] : [],
  )
const shown = (d: Doc) => texts(d.st.blocks)
/** what the document shows, once the saved file was found to show the same */
async function now(d: Doc) {
  await d.settle()
  const again = await open(await d.client.call('save'), {}, 'again.docx')
  expect(shown(d)).toEqual(shown(again))
  return shown(d)
}
/** a table with the mark of a note after the text of some cells */
const noted = (tbl: string, ids: Record<string, number>) => tbl.replace(/(<w:t[^>]*>(\w)<\/w:t><\/w:r>)/g, (all, _, text: string) => all + (ids[text] ? ref(ids[text]) : ''))
const THREE = p(t('Point 1'), ref(1)) + p(t('Point 2'), ref(2)) + p(t('Point 3'), ref(3))
/** deletes from the start of one paragraph to the start of another */
const cut = (d: Doc, from: string, to: string) => opDelete(d.ed, { a: { pa: d.at(from), o: 0 }, f: { pa: d.at(to), o: 0 } })

test('a paragraph with a note deleted: the notes after it count one less; Undo and Redo bring the numbers back', async () => {
  const d = await docx(THREE)
  expect(shown(d)).toEqual(['Point 1[1]', 'Point 2[2]', 'Point 3[3]'])
  cut(d, 'Point 1', 'Point 2')
  expect(await now(d)).toEqual(['Point 2[1]', 'Point 3[2]'])
  d.ed.undo()
  expect(await now(d)).toEqual(['Point 1[1]', 'Point 2[2]', 'Point 3[3]'])
  d.ed.redo()
  expect(await now(d)).toEqual(['Point 2[1]', 'Point 3[2]'])
  d.ed.undo()
  await d.settle()
  // (the numbers are no edits: one step was made, and one is undone)
  expect([d.ed.canUndo, d.ed.canRedo]).toEqual([false, true])
})

test('the mark alone deleted, and what was edited before that undone after it', async () => {
  const d = await docx(THREE)
  opInsert(d.ed, d.select('Point 3', 7), '!')
  opBackspace(d.ed, d.select('Point 1', 8))
  expect(await now(d)).toEqual(['Point 1', 'Point 2[1]', 'Point 3![2]'])
  d.ed.undo()
  expect(await now(d)).toEqual(['Point 1[1]', 'Point 2[2]', 'Point 3![3]'])
  d.ed.undo()
  expect(await now(d)).toEqual(['Point 1[1]', 'Point 2[2]', 'Point 3[3]'])
  d.ed.redo()
  d.ed.redo()
  expect(await now(d)).toEqual(['Point 1', 'Point 2[1]', 'Point 3![2]'])
})

test('paragraphs joined, split and moved', async () => {
  const d = await docx(THREE)
  opEnter(d.ed, d.select('Point 2', 5))
  expect(await now(d)).toEqual(['Point 1[1]', 'Point', ' 2[2]', 'Point 3[3]'])
  // the last one cut, and put before the first
  const [last] = d.st.blocks.slice(-1)
  const runs = (last as { runs: RRun[] }).runs
  opDelete(d.ed, d.select('Point 3'))
  await d.settle()
  opInsertRuns(d.ed, d.select('Point 1', 0), [runs])
  expect(await now(d)).toEqual(['Point 3[1]Point 1[2]', 'Point', ' 2[3]', ''])
})

test('text pasted with a mark that has another number by now', async () => {
  const d = await docx(THREE)
  const runs = (d.st.blocks[2] as { runs: RRun[] }).runs
  opBackspace(d.ed, d.select('Point 1', 8))
  await d.settle()
  // (a mark twice in the text names the same note: it has the number of the first)
  opInsertRuns(d.ed, d.select('Point 1', 7), [runs])
  expect(await now(d)).toEqual(['Point 1Point 3[1]', 'Point 2[2]', 'Point 3[1]'])
})

test('footnotes and endnotes count for themselves, from their first number in their format; a note with a mark of its own is not counted', async () => {
  const d = await docx(p(t('a'), ref(1), ref(1, 'endnote')) + p(t('b'), ref(2, 'footnote', '*'), ref(2, 'endnote')) + p(t('c'), ref(3), ref(3, 'endnote')), {
    rels: '<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
    types: '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>',
    files: { 'word/settings.xml': wordPart('settings', '<w:footnotePr><w:numFmt w:val="upperLetter"/><w:numStart w:val="3"/></w:footnotePr>') },
  })
  expect(shown(d)).toEqual(['a[C][i]', 'b[]*[ii]', 'c[D][iii]'])
  cut(d, 'a', 'b')
  expect(await now(d)).toEqual(['b[]*[i]', 'c[C][ii]'])
})

test('in tables: a row deleted, a mark deleted in a cell, the table deleted', async () => {
  const cells = noted(table([['x', 'y'], ['z', 'w']]), { x: 1, w: 2 })
  const d = await docx(cells + THREE.replaceAll('w:id="3"', 'w:id="5"').replaceAll('w:id="2"', 'w:id="4"').replaceAll('w:id="1"', 'w:id="3"'))
  expect(shown(d)).toEqual(['x[1]', 'y', 'z', 'w[2]', 'Point 1[3]', 'Point 2[4]', 'Point 3[5]'])
  d.select('x', 0)
  d.ed.tableOp('delRow')
  expect(await now(d)).toEqual(['z', 'w[1]', 'Point 1[2]', 'Point 2[3]', 'Point 3[4]'])
  opInsert(d.ed, d.select('w', 1), '!')
  expect(await now(d)).toEqual(['z', 'w![1]', 'Point 1[2]', 'Point 2[3]', 'Point 3[4]'])
  opBackspace(d.ed, d.select('w', 3))
  expect(await now(d)).toEqual(['z', 'w!', 'Point 1[1]', 'Point 2[2]', 'Point 3[3]'])
  d.ed.undo()
  await d.settle()
  d.select('z', 0)
  d.ed.tableOp('delTable')
  expect(await now(d)).toEqual(['Point 1[1]', 'Point 2[2]', 'Point 3[3]'])
  await d.undoAll()
  expect(await now(d)).toEqual(['x[1]', 'y', 'z', 'w[2]', 'Point 1[3]', 'Point 2[4]', 'Point 3[5]'])
})

test('a note below a table and in it: the marks in the table follow a deletion above it', async () => {
  const d = await docx(p(t('Point 1'), ref(1)) + p(t('gap')) + noted(table([['x', 'y']]), { x: 2 }) + p(t('end'), ref(3)))
  expect(shown(d)).toEqual(['Point 1[1]', 'gap', 'x[2]', 'y', 'end[3]'])
  const was = d.st.blocks[2]
  cut(d, 'Point 1', 'gap')
  expect(await now(d)).toEqual(['gap', 'x[1]', 'y', 'end[2]'])
  // (the history knows the table is the one it was)
  expect(d.ed.unnumbered(d.st.blocks[1])).toBe(was)
})

test('a mark struck out by a tracked change is counted as when the file is read, and no longer once the change is accepted', async () => {
  const d = await docx(p(t('Point 1'), `<w:del w:id="90" w:author="A">${ref(1)}</w:del>`) + p(t('Point 2'), ref(2)) + p(t('Point 3'), ref(3)))
  opInsert(d.ed, d.select('Point 1', 0), 'The ')
  expect(await now(d)).toEqual(['The Point 1[1]', 'Point 2[2]', 'Point 3[3]'])
  d.ed.review(true, true)
  expect(await now(d)).toEqual(['The Point 1', 'Point 2[1]', 'Point 3[2]'])
})

test('letters typed beside a mark: nothing is counted', async () => {
  const d = await docx(THREE)
  const answers: EditResult[] = []
  const call = d.client.call.bind(d.client) as (m: string, ...a: unknown[]) => Promise<unknown>
  d.client.call = ((m: string, ...a: unknown[]) => call(m, ...a).then((r) => (m === 'docx.edit' && answers.push(r as EditResult), r))) as typeof d.client.call
  opInsert(d.ed, d.select('Point 1', 7), 'a')
  await d.settle()
  opInsert(d.ed, d.select('Point 1', 0), 'b')
  await d.settle()
  expect(answers.map((r) => r.notes)).toEqual([undefined, undefined])
  opBackspace(d.ed, d.select('bPoint 1', 10))
  await d.settle()
  expect(answers[2].notes).toEqual({ 'foot:2': '1', 'foot:3': '2' })
})

test('two people: each copy counts the notes of the text both have', async () => {
  const hub = new CollabHub()
  const src = await bareDocx(THREE)
  const join = async (name: string) => {
    const d = await open(src, {}, 'test.docx')
    registerHost(d.client, 'docx', { editor: d.ed, st: d.st })
    return { ...d, collab: startCollab(d.client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } }) }
  }
  const [ann, bob] = [await join('Ann'), await join('Bob')]
  const quiet = async () => {
    for (let i = 0; i < 60; i++) await Bun.sleep(5)
    await ann.settle()
    await bob.settle()
  }
  await quiet()
  opBackspace(ann.ed, ann.select('Point 1', 8))
  opInsert(bob.ed, bob.select('Point 3', 7), '!')
  await quiet()
  const want = ['Point 1', 'Point 2[1]', 'Point 3![2]']
  expect([shown(ann), shown(bob)]).toEqual([want, want])
  ann.ed.undo()
  await quiet()
  const back = ['Point 1[1]', 'Point 2[2]', 'Point 3![3]']
  expect([shown(ann), shown(bob)]).toEqual([back, back])
  ann.collab.close()
  bob.collab.close()
})
