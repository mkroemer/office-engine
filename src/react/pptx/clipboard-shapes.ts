/**
 * Shapes on the clipboard. A copy event takes what it gets at once, and the parts a shape names are read by the
 * worker: so the view reads them as soon as shapes are selected, and the event writes what was read. To a paste in the
 * same page it says which copy it was, so that one not yet read is waited for.
 */
import { decode, encode, toB64 } from '../../collab/codec'
import { turnedSize } from '../../core/docx/shapes'
import { MAX_CLIP_BYTES, readableClip } from '../../core/pptx/clip'
import type { ShapeClip, SlideModel } from '../../core/pptx/types'
import { textsIn } from '../../core/pptx/targets'
import { framingOf, MAX_COPIED, pictureAddress } from '../common/copied-pictures'

export const SHAPES = 'application/x-office-engine-shapes'
/** a picture pasted into another program as part of the HTML, at most */
const MAX_HTML_PICTURE = 4 * 1024 * 1024

interface Copy {
  token: string
  /** what view and slide it was copied from: a paste there is put beside the original */
  at: string
  clip: Promise<ShapeClip | null>
}
let last: Copy | undefined

const escHtml = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!)

/** the texts of the shapes `tops`, a line for each paragraph */
const linesOf = (model: SlideModel | undefined, tops: number[]): string[] =>
  model ? tops.flatMap((t) => textsIn(model, t)).flatMap((b) => (b.empty ? [] : b.paras.map((p) => p.runs.map((r) => r.text).join('')))) : []

/**
 * writes the copy of shapes into `data`; `ready`: the clip, when it has been read by now; `shown`: the pictures of a
 * shape as they are on the slide
 */
export function writeShapes(data: DataTransfer, at: string, clip: Promise<ShapeClip | null>, ready: ShapeClip | null | undefined, model: SlideModel | undefined, tops: number[], shown: (top: number) => HTMLImageElement | null) {
  const token = Math.random().toString(36).slice(2)
  last = { token, at, clip }
  data.setData(SHAPES, encode({ token, at, ...(ready ? { clip: ready } : {}) }))
  const lines = linesOf(model, tops)
  data.setData('text/plain', lines.join('\n'))
  let html = lines.map((l) => `<p>${escHtml(l)}</p>`).join('')
  // a picture alone is a picture to other programs
  const pics = model?.els.filter((e) => e.top !== undefined && tops.includes(e.top)) ?? []
  const pic = pics.length === 1 && pics[0].t === 'pic' ? pics[0] : undefined
  const img = pic && shown(pic.top!)
  const frame = img ? framingOf(img) : undefined
  if (pic && (pic.crop?.some(Boolean) || pic.box.rot || pic.box.flipH || pic.box.flipV || frame?.clip)) {
    // (as it is seen: what was cut away does not go to other programs with it, nor where it cannot be drawn)
    const address = img && frame && pictureAddress(img, JSON.stringify([pic.target]), { ...MAX_COPIED }, frame)
    const size = turnedSize(pic.box.w, pic.box.h, pic.box.rot)
    if (address) html = `<img src="${escHtml(address)}" width="${Math.round(size.w)}" height="${Math.round(size.h)}">`
  } else {
    const part = pic && ready?.parts.find((p) => p.type.startsWith('image/') && p.data.length <= MAX_HTML_PICTURE)
    if (part) html = `<img src="data:${escHtml(part.type)};base64,${toB64(part.data)}">`
  }
  if (html) data.setData('text/html', html)
}

/** the shapes on the clipboard, and where they were copied from; undefined when it holds none */
export function readShapes(data: DataTransfer): { at: string; token: string; clip: Promise<ShapeClip | null> } | undefined {
  const raw = data.getData(SHAPES)
  // (a stranger's: base64 takes a third more than what it says)
  if (!raw || raw.length > MAX_CLIP_BYTES * 2) return
  let read: { token?: unknown; at?: unknown; clip?: unknown }
  try {
    read = decode(raw)
  } catch {
    return
  }
  if (!read || typeof read.token !== 'string') return
  const clip = last?.token === read.token ? last.clip : Promise.resolve(readableClip(read.clip) ? read.clip : null)
  return { at: String(read.at), token: read.token, clip }
}
