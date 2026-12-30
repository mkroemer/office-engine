// Rooms of a released build (see `scripts/room-log.ts`), replayed and joined by this one.
//
// A snapshot the release took of the whole log shows here what the release showed: that is what an upgrade relies on
// ("Upgrading" in docs/collaboration.md). Replaying the log itself need not: `CHANGED` says which cases do not, so that
// a change of an operation is seen.
import { describe, expect, test } from 'bun:test'
import { fromBase64, loadBuild, replay, type RoomFixture } from './room-log'
import docx from './fixtures/rooms/docx.json'
import pptx from './fixtures/rooms/pptx.json'
import xlsx from './fixtures/rooms/xlsx.json'

const build = await loadBuild(`${import.meta.dir}/..`)

/** replayed by this build, these show something else than they did where they were made */
const CHANGED = new Set([
  // (each is taken back where it was made, and is not here: the operation does something else since)
  'the line width of a shape that takes its line from the theme',
  'a chart duplicated',
  'a chart moved and turned',
  'a shape with an equation moved',
  'a number typed as a table header',
  'values typed over an array formula',
  'a paste over rows a filter hides',
  // (a clear takes the links of the cells since revision 28)
  'a clear over rows a filter hides',
])

for (const fixture of [docx, pptx, xlsx] as unknown as RoomFixture[]) {
  describe(`a ${fixture.format} room of release ${fixture.release}`, () => {
    const base = fromBase64(fixture.base)
    for (const c of fixture.cases) {
      test(`${c.name}: replayed`, async () => {
        const got = await replay(build, fixture.format, base, c.log)
        expect(got.errors).toEqual([])
        if (CHANGED.has(c.name)) expect(got.shown).not.toEqual(c.shown)
        else expect(got.shown).toEqual(c.shown)
      })
      if (c.old) {
        test(`${c.name}: joined from the release's snapshot`, async () => {
          const got = await replay(build, fixture.format, base, c.log, { snapshot: c.old!.snapshot, file: c.old!.file ? fromBase64(c.old!.file) : undefined })
          expect(got.errors).toEqual([])
          expect(got.shown).toEqual(c.shown)
        })
      }
    }
  })
}
