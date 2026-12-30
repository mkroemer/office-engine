/** A photo's EXIF turn written as none, for a browser that would apply it wherever it decodes the picture. */
import { expect, test } from 'bun:test'
import { pictureInfo, untagged } from '../src/core/picture'
import { drawsStored, storedPixels } from '../src/core/stored'
import { crc32 } from '../src/core/zipwrite'
import { jpeg, png, tiff } from './picture-bytes'

test('the orientation is written as none, in either byte order; all else stays', () => {
  const photo = jpeg(80, 40, { exif: { orientation: 6, dpi: 300 } })
  const out = untagged(photo)
  expect(out).toHaveLength(photo.length)
  expect(pictureInfo(out)).toEqual({ ...pictureInfo(photo)!, orientation: 1 })
  expect(pictureInfo(photo)!.orientation).toBe(6)
  expect(out.filter((v, i) => v !== photo[i]).length).toBe(1)
  // (nothing to do: the bytes themselves)
  for (const same of [jpeg(8, 8), jpeg(8, 8, { exif: { orientation: 1 } }), png(4, 4)]) expect(untagged(same)).toBe(same)
})

test('in a PNG the checksum of the chunk is said again', () => {
  const plain = png(4, 4)
  const exif = tiff({ orientation: 3 })
  const chunk = new Uint8Array(12 + exif.length)
  new DataView(chunk.buffer).setUint32(0, exif.length)
  chunk.set([...'eXIf'].map((c) => c.charCodeAt(0)), 4)
  chunk.set(exif, 8)
  new DataView(chunk.buffer).setUint32(8 + exif.length, crc32(chunk.subarray(4, 8 + exif.length)))
  // (after the header chunk)
  const photo = new Uint8Array([...plain.subarray(0, 33), ...chunk, ...plain.subarray(33)])
  expect(pictureInfo(photo)!.orientation).toBe(3)
  const out = untagged(photo)
  expect(pictureInfo(out)!.orientation).toBe(1)
  const view = new DataView(out.buffer)
  expect(view.getUint32(33 + 8 + exif.length)).toBe(crc32(out.subarray(33 + 4, 33 + 8 + exif.length)))
})

test('only the pictures of an Office file are shown without their tag: not those of a converted OpenDocument file', async () => {
  expect([undefined, {}, { converted: 'doc' }, { converted: 'rtf' }, { from: 'pages' }, { imported: 'markdown' }, { converted: 'odt' }, { converted: 'odp' }].map((i) => drawsStored(i as never))).toEqual([true, true, true, true, false, false, false, false])
  const blob = new Blob([jpeg(8, 4, { exif: { orientation: 8 } }) as Uint8Array<ArrayBuffer>], { type: 'image/jpeg' })
  expect(pictureInfo(new Uint8Array(await (await storedPixels(blob)).arrayBuffer()))!.orientation).toBe(1)
  const other = new Blob(['<svg/>'], { type: 'image/svg+xml' })
  expect(await storedPixels(other)).toBe(other)
})
