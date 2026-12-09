/**
 * The shadow of a picture that is transparent in places: its alpha, made smaller, blurred and given the shadow's color,
 * written as a PNG of its own that is drawn under the picture (a PDF has no blur, and a shadow of the picture's frame
 * would show behind its transparent parts). What PowerPoint and the viewer's CSS `drop-shadow` draw.
 */
import { decodeGif, decodePng, sniffImage, type Pixels } from '../draw/image'
import type { ImageData, Rgba } from '../draw/types'
import { crc32 } from '../zipwrite'

/** the shadow's longer side, in pixels: a blurred shadow needs no more */
const MAX_SIDE = 256

export interface PictureShadow {
  image: ImageData
  /** where it is drawn, in the picture's px: it spreads past the picture by its blur */
  x: number
  y: number
  w: number
  h: number
}

/**
 * The shadow of `image` drawn over `w` × `h` px, blurred by `blur` px, in `color` (its alpha too); `opaque` for a
 * picture with no transparent pixels (its frame's shadow is its shadow), null for one that cannot be read. `inside`
 * (0-1 across and down the picture) is the shape it is cut to: what it leaves out casts no shadow.
 */
export async function pictureShadow(image: ImageData, color: Rgba, blur: number, w: number, h: number, inside?: (u: number, v: number) => boolean): Promise<PictureShadow | 'opaque' | null> {
  const kind = sniffImage(image.bytes)
  let px: Pixels
  try {
    if (kind === 'png') px = await decodePng(image.bytes)
    else if (kind === 'gif') px = decodeGif(image.bytes)
    else return null
  } catch {
    return null
  }
  if (!px.alpha) return 'opaque'
  if (!(w > 0) || !(h > 0)) return null
  // the alpha made smaller, each pixel the mean of those it covers
  const k = Math.min(1, MAX_SIDE / Math.max(px.w, px.h))
  const sw = Math.max(1, Math.round(px.w * k))
  const sh = Math.max(1, Math.round(px.h * k))
  // the blur in the shadow's pixels: its radius spreads past the picture
  const r = Math.max(0, blur) * (sw / w)
  const pad = Math.min(MAX_SIDE, Math.ceil(r))
  const W = sw + 2 * pad
  const H = sh + 2 * pad
  const a = new Float32Array(W * H)
  for (let y = 0; y < sh; y++) {
    const y0 = Math.floor((y * px.h) / sh)
    const y1 = Math.max(y0 + 1, Math.floor(((y + 1) * px.h) / sh))
    for (let x = 0; x < sw; x++) {
      const x0 = Math.floor((x * px.w) / sw)
      const x1 = Math.max(x0 + 1, Math.floor(((x + 1) * px.w) / sw))
      let sum = 0
      for (let yy = y0; yy < y1; yy++) for (let xx = x0; xx < x1; xx++) sum += px.alpha[yy * px.w + xx]
      a[(y + pad) * W + x + pad] = inside && !inside((x + 0.5) / sw, (y + 0.5) / sh) ? 0 : sum / ((y1 - y0) * (x1 - x0) * 255)
    }
  }
  // a Gaussian of half the radius as its deviation, as three box blurs each way
  // (a radius past the picture spreads it no further than its whole width: the work stays bounded)
  const box = Math.min(Math.max(W, H), Math.round(r / 2))
  if (box > 0) for (let pass = 0; pass < 3; pass++) boxBlur(a, W, H, box)
  // RGBA rows of the shadow's color, its alpha the blurred one times the color's
  const raw = new Uint8Array(H * (1 + W * 4))
  for (let y = 0; y < H; y++) {
    let at = y * (1 + W * 4)
    raw[at++] = 0
    for (let x = 0; x < W; x++) {
      raw[at++] = color.r
      raw[at++] = color.g
      raw[at++] = color.b
      raw[at++] = Math.round(Math.max(0, Math.min(1, a[y * W + x])) * color.a * 255)
    }
  }
  const bytes = await png(W, H, raw)
  const sx = w / sw
  const sy = h / sh
  return {
    // (keyed by all that makes it: the same picture at another size is blurred by other pixels)
    image: { bytes, type: 'image/png', ...(image.key ? { key: `${image.key}#shadow:${W}x${H}:${box}:${inside ? 'cut' : 'all'}:${color.r},${color.g},${color.b},${color.a}` } : {}) },
    x: pad ? -pad * sx : 0,
    y: pad ? -pad * sy : 0,
    w: W * sx,
    h: H * sy,
  }
}

/** a box blur of radius `r`, along the rows and then the columns, in place */
function boxBlur(a: Float32Array, W: number, H: number, r: number) {
  const line = new Float32Array(Math.max(W, H))
  const run = (n: number, get: (i: number) => number, set: (i: number, v: number) => void) => {
    for (let i = 0; i < n; i++) line[i] = get(i)
    let sum = 0
    for (let i = 0; i <= Math.min(r, n - 1); i++) sum += line[i]
    for (let i = 0; i < n; i++) {
      set(i, sum / (2 * r + 1))
      const out = i - r
      const inn = i + r + 1
      if (out >= 0) sum -= line[out]
      if (inn < n) sum += line[inn]
    }
  }
  for (let y = 0; y < H; y++) run(W, (i) => a[y * W + i], (i, v) => (a[y * W + i] = v))
  for (let x = 0; x < W; x++) run(H, (i) => a[i * W + x], (i, v) => (a[i * W + x] = v))
}

/** an 8-bit RGBA PNG of rows already filtered (filter 0) */
async function png(w: number, h: number, rows: Uint8Array): Promise<Uint8Array> {
  const zlib = new Uint8Array(await new Response(new Blob([rows as Uint8Array<ArrayBuffer>]).stream().pipeThrough(new CompressionStream('deflate') as unknown as TransformStream<Uint8Array, Uint8Array>)).arrayBuffer())
  const head = new Uint8Array(13)
  const dv = new DataView(head.buffer)
  dv.setUint32(0, w)
  dv.setUint32(4, h)
  head.set([8, 6, 0, 0, 0], 8)
  const chunks = [chunk('IHDR', head), chunk('IDAT', zlib), chunk('IEND', new Uint8Array(0))]
  const sig = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]
  const out = new Uint8Array(8 + chunks.reduce((n, c) => n + c.length, 0))
  out.set(sig)
  let at = 8
  for (const c of chunks) out.set(c, at), (at += c.length)
  return out
}

function chunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length)
  const dv = new DataView(out.buffer)
  dv.setUint32(0, data.length)
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i)
  out.set(data, 8)
  dv.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)) >>> 0)
  return out
}
