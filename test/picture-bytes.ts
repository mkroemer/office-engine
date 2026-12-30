/** The headers of picture files, as much as is read of them (`core/picture`). */
const u16 = (v: number) => [(v >> 8) & 255, v & 255]
const u32 = (v: number) => [...u16(v >>> 16), ...u16(v & 0xffff)]
const str = (s: string) => [...s].map((c) => c.charCodeAt(0))

/** a big-endian TIFF structure of one directory: what an EXIF block is */
export function tiff(tags: { w?: number; h?: number; orientation?: number; dpi?: number; unit?: number }) {
  const entries: number[][] = []
  const short = (tag: number, v: number) => entries.push([...u16(tag), ...u16(3), ...u32(1), ...u16(v), 0, 0])
  const n = [tags.w, tags.h, tags.orientation].filter((v) => v !== undefined).length + (tags.dpi ? 3 : 0)
  const after = 8 + 2 + n * 12 + 4
  const rational = (tag: number, at: number) => entries.push([...u16(tag), ...u16(5), ...u32(1), ...u32(at)])
  if (tags.w !== undefined) short(256, tags.w)
  if (tags.h !== undefined) short(257, tags.h)
  if (tags.orientation !== undefined) short(274, tags.orientation)
  if (tags.dpi) {
    rational(282, after)
    rational(283, after)
    short(296, tags.unit ?? 2)
  }
  return new Uint8Array([...str('MM'), 0, 42, ...u32(8), ...u16(n), ...entries.flat(), ...u32(0), ...(tags.dpi ? [...u32(tags.dpi), ...u32(1)] : [])])
}

/** an APP1 segment with an EXIF block */
export const exifSegment = (block: Uint8Array) => new Uint8Array([0xff, 0xe1, ...u16(block.length + 8), ...str('Exif'), 0, 0, ...block])

/** a JPEG's headers: no scan, which nothing that reads only the size asks for */
export function jpeg(w: number, h: number, opts: { jfif?: number; exif?: Parameters<typeof tiff>[0] } = {}) {
  const jfif = opts.jfif ? [0xff, 0xe0, 0, 16, ...str('JFIF'), 0, 1, 1, 1, ...u16(opts.jfif), ...u16(opts.jfif), 0, 0] : []
  return new Uint8Array([0xff, 0xd8, ...jfif, ...(opts.exif ? exifSegment(tiff(opts.exif)) : []), 0xff, 0xc0, 0, 17, 8, ...u16(h), ...u16(w), 3, 1, 0x11, 0, 2, 0x11, 0, 3, 0x11, 0, 0xff, 0xd9])
}

const chunk = (type: string, data: number[]) => [...u32(data.length), ...str(type), ...data, 0, 0, 0, 0]
/** a PNG's headers, with a pHYs chunk of `dpi` */
export const png = (w: number, h: number, dpi?: number) =>
  new Uint8Array([0x89, ...str('PNG'), 13, 10, 26, 10, ...chunk('IHDR', [...u32(w), ...u32(h), 8, 6, 0, 0, 0]), ...(dpi ? chunk('pHYs', [...u32(Math.round(dpi / 0.0254)), ...u32(Math.round(dpi / 0.0254)), 1]) : []), ...chunk('IDAT', [0])])
