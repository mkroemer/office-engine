import { TOO_LARGE } from '../../collab/protocol'
import { pictureInfo, printedSize, type PictureInfo } from '../../core/picture'
import { SAVES_SOURCE } from '../../core/plain'
import { drawsStored } from '../../core/stored'
import type { OpenResult } from '../../core/worker/protocol'

/**
 * A picture as an Office file takes it. Word and PowerPoint have no SVG without a raster beside it, and no WebP at all:
 * an SVG is drawn to a PNG (the SVG kept beside it), a WebP to a PNG, or a JPEG when nothing of it is transparent. So is
 * what the file does not take and this browser shows (TIFF and HEIC in Safari, an icon).
 *
 * A photo with an EXIF turn is stored turned, without the tag: Office draws the stored pixels and applies no tag, and
 * a turn written beside them (as Word does) would be turned twice by a program that reads both.
 *
 * Drawn here, by the one who inserts: a canvas is the page's, and a room's copies are sent the same bytes.
 */
export interface OfficePicture {
  bytes: ArrayBuffer
  ext: string
  /** the SVG that `bytes` is the raster of */
  svg?: ArrayBuffer
  /** CSS px on paper (its pixels at its resolution); absent where the bytes do not say (an SVG): the browser is asked */
  size?: { w: number; h: number }
}

/** a picture that cannot be put in: of a type the file does not take and this browser does not show */
export class PictureError extends Error {
  constructor(readonly format: string) {
    super(`Unsupported image type ${format}`)
  }
}

/** the format to name to the person where `file` could not be put in; undefined: it is too large for the room, which has been said */
export function refusedFormat(e: unknown, file: Blob): string | undefined {
  if ((e as Error).message === TOO_LARGE) return undefined
  return e instanceof PictureError ? e.format : (file.type.split('/')[1] || 'unknown').toUpperCase()
}

/**
 * The CSS `image-orientation` of the pictures of a view. Office writes a photo's turn into the document and applies no
 * EXIF tag to what it has stored; a browser, a Markdown viewer and a mail program do apply it, and so it is for a file
 * shown as one of those (also one of Apple's apps, whose turn is the tag's).
 */
export const photoTurn = (info: OpenResult | undefined) => (drawsStored(info) ? 'none' : 'from-image')

/** what goes into a file as it is (an SVG and a WebP: see above) */
const TAKEN = new Set(['png', 'jpeg', 'gif', 'bmp', 'webp', 'svg'])

/** the long side of the raster of an SVG: three times its size, sharp for a small one, bounded for a large one */
const svgSide = (long: number) => Math.min(4096, Math.max(1024, long * 3))
/** the longest side a canvas is asked for */
const MOST_SIDE = 8192
/** and the pixels every browser gives a canvas, asked for where it gives none as large as the picture */
const SAFE_AREA = 16_000_000

/**
 * `file` as it goes into the document. As it is where the document is saved in its own format, which keeps it so (a
 * Markdown or HTML file; an OpenDocument text, save for the turn of a photo), and where it cannot be drawn (no canvas):
 * the console says why then. A `PictureError` where the file cannot take it and it cannot be drawn.
 */
export async function officePicture(file: Blob, info?: OpenResult): Promise<OfficePicture> {
  const bytes = await file.arrayBuffer()
  const is = pictureInfo(new Uint8Array(bytes))
  const type: string = is?.type ?? (file.type.split('/')[1] || (file as File).name?.split('.').pop() || 'unknown').replace('svg+xml', 'svg').toLowerCase()
  const ext = type === 'jpeg' ? 'jpg' : type
  // (saved as its source: the picture is in that file as given, and what reads it does the turn)
  const source = !!info?.imported && SAVES_SOURCE.has(info.imported)
  /** the size it is put in at: `turned`, with the sides of the stored pixels changed places */
  const sized = (of: PictureInfo | null, turned: boolean) =>
    !of || !(of.w > 0 && of.h > 0) ? {} : { size: source ? (turned ? { w: of.h, h: of.w } : { w: of.w, h: of.h }) : printedSize(of, turned) }
  // (kept with a tag that turns it: its frame is that of the pixels as stored, which is how Office draws them)
  const kept = () => ({ bytes, ext, ...(type === 'svg' ? {} : sized(is, source && !!is && is.orientation >= 5)) })
  const taken = TAKEN.has(type)
  const turn = !!is && is.orientation > 1 && !source
  const convert = !taken || ((type === 'svg' || type === 'webp') && !source && info?.ext !== 'odt')
  if (!turn && !convert) return kept()
  try {
    const drawn = await draw(file, type === 'svg' ? svgUrl(bytes) : null, type === 'png')
    if (drawn) {
      if (type === 'svg') return { ...drawn, svg: bytes }
      const out = pictureInfo(new Uint8Array(drawn.bytes))
      // (what the browser drew says whether it did the turn)
      const turned = !!is && !!out && is.orientation >= 5 && out.w > out.h !== is.w > is.h
      return { ...drawn, ...sized(is?.w ? is : out, turned) }
    }
    console.warn(`[office-engine] no canvas: the ${ext.toUpperCase()} picture is saved as it is`)
  } catch (e) {
    console.warn(`[office-engine] the ${ext.toUpperCase()} picture could not be drawn: it is saved as it is`, e)
  }
  if (!taken) throw new PictureError(ext.toUpperCase())
  return kept()
}

/**
 * An SVG as a `data:` address: a browser lets a canvas be read after drawing one with HTML in it (`foreignObject`, as
 * draw.io and Mermaid write) from such an address, and not from a `blob:` one.
 */
function svgUrl(bytes: ArrayBuffer): string {
  const b = new Uint8Array(bytes)
  let s = ''
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000))
  return `data:image/svg+xml;base64,${btoa(s)}`
}

/** `file` drawn (its EXIF turn done) and read back; `svgAt`: it is an SVG, loaded from there; `png`: it stays one */
async function draw(file: Blob, svgAt: string | null, png: boolean): Promise<OfficePicture | null> {
  if (typeof document === 'undefined' || typeof Image === 'undefined') return null
  const svg = svgAt !== null
  const url = svgAt ?? URL.createObjectURL(file)
  try {
    const img = new Image()
    await new Promise<void>((resolve, reject) => {
      img.onload = () => resolve()
      img.onerror = () => reject(new Error('not a picture'))
      img.src = url
    })
    const w = img.naturalWidth || 300
    const h = img.naturalHeight || 150
    const long = Math.max(w, h)
    const at = async (k: number): Promise<OfficePicture | null> => {
      const canvas = document.createElement('canvas')
      canvas.width = Math.max(1, Math.round(w * k))
      canvas.height = Math.max(1, Math.round(h * k))
      const g = canvas.getContext('2d')
      if (!g) return null
      g.drawImage(img, 0, 0, canvas.width, canvas.height)
      const type = !svg && !png && opaque(g.getImageData(0, 0, canvas.width, canvas.height).data) ? 'image/jpeg' : 'image/png'
      const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, type, 0.92))
      if (!blob || blob.type !== type) return null
      return { bytes: await blob.arrayBuffer(), ext: type === 'image/jpeg' ? 'jpg' : 'png' }
    }
    const k = (svg ? svgSide(long) : Math.min(long, MOST_SIDE)) / long
    const safe = Math.sqrt(SAFE_AREA / (w * h))
    if (safe >= k) return await at(k)
    // (a browser with no canvas that large gives none, or throws reading it)
    return (await at(k).catch(() => null)) ?? (await at(safe))
  } finally {
    if (!svg) URL.revokeObjectURL(url)
  }
}

/** whether every pixel of RGBA `data` is solid */
function opaque(data: Uint8ClampedArray): boolean {
  for (let i = 3; i < data.length; i += 4) if (data[i] !== 255) return false
  return true
}
