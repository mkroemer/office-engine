import { useEffect, useState } from 'react'
import { paintPixels, pictureSteps } from '../../core/pptx/paint'
import type { PicFx } from '../../core/pptx/types'

/**
 * A picture with its effects worked into its pixels, for what CSS cannot say: one color made another
 * (`a:clrChange`), and any effect of a picture that is a background (a filter or an opacity would take the element's
 * text along). By the same function as a PDF's pictures (`paintPixels`).
 */

/** pictures of more pixels than this are shown as they are: a canvas has no room for them in every browser */
const MAX_PIXELS = 1 << 24

interface Painted {
  url: Promise<string>
  users: number
  /** the URL, once painted */
  done?: string
  /** the bytes of the picture painted, held until its URL is released: 0 for one shown as it is */
  bytes: number
}

/**
 * The pictures painted, by source and effects: the same logo on every thumbnail is painted once. Those nothing shows
 * any more are kept, the latest released last, so that a slide scrolled back to has its pictures.
 */
const painted = new Map<string, Painted>()
const KEPT = { count: 64, bytes: 64 << 20 }

/** releases what is kept past `limits`, those released longest ago first */
export function dropPainted(all: Map<string, Painted>, limits: { count: number; bytes: number }, revoke: (url: string) => void) {
  const idle = [...all].filter(([, e]) => !e.users && e.done !== undefined)
  let count = 0
  let bytes = 0
  for (let i = idle.length - 1; i >= 0; i--) {
    const [key, e] = idle[i]
    count++
    bytes += e.bytes
    if (count <= limits.count && bytes <= limits.bytes) continue
    all.delete(key)
    if (e.bytes) revoke(e.done!)
  }
}
const drop = (limits: typeof KEPT) => dropPainted(painted, limits, (url) => URL.revokeObjectURL(url))
let trimming: ReturnType<typeof setTimeout> | undefined
let closing: ReturnType<typeof setTimeout> | undefined
/** After a picture was released: not at once, as a slide being drawn may show one before its effect holds it. When none is shown for a minute (the viewer is closed), all go. */
function trim() {
  trimming ??= setTimeout(() => {
    trimming = undefined
    drop(KEPT)
  }, 1000)
  clearTimeout(closing)
  closing = setTimeout(() => {
    if (![...painted.values()].some((e) => e.users)) drop({ count: 0, bytes: 0 })
  }, 60_000)
}

async function paint(src: string, fx: PicFx, alpha: number): Promise<{ url: string; bytes: number }> {
  const img = new Image()
  img.src = src
  await img.decode()
  const w = img.naturalWidth
  const h = img.naturalHeight
  if (!(w > 0 && h > 0 && w * h <= MAX_PIXELS)) return { url: src, bytes: 0 }
  const canvas = document.createElement('canvas')
  canvas.width = w
  canvas.height = h
  const g = canvas.getContext('2d', { willReadFrequently: true })!
  g.drawImage(img, 0, 0)
  const data = g.getImageData(0, 0, w, h)
  paintPixels(data.data, pictureSteps(fx), alpha)
  g.putImageData(data, 0, 0)
  const blob = await new Promise<Blob | null>((done) => canvas.toBlob(done))
  return blob ? { url: URL.createObjectURL(blob), bytes: blob.size } : { url: src, bytes: 0 }
}

/**
 * `url` with `fx` worked into its pixels, its transparency too with `faded` (else that is the element's to say): null
 * while that is being done. Without effects that need it, and for a picture that cannot be painted, `url` itself.
 */
export function usePaintedUrl(url: string | null | 'unsupported', fx: PicFx | undefined, faded: boolean): string | null | 'unsupported' {
  const alpha = faded ? (fx?.alpha ?? 1) : 1
  const needed = !!url && url !== 'unsupported' && !!fx && (alpha < 1 || !!pictureSteps(fx))
  const key = needed ? `${url}\n${alpha}\n${JSON.stringify(fx)}` : ''
  const [done, setDone] = useState<{ key: string; url: string }>()
  useEffect(() => {
    if (!key) return
    let entry = painted.get(key)
    if (!entry) {
      const made: Painted = { url: Promise.resolve(''), users: 0, bytes: 0 }
      made.url = paint(url!, fx!, alpha)
        .catch(() => ({ url: url!, bytes: 0 }))
        .then((p) => {
          made.bytes = p.bytes
          made.done = p.url
          // (no longer shown by the time it was painted)
          if (!made.users) trim()
          return p.url
        })
      painted.set(key, (entry = made))
    }
    const held = entry
    held.users++
    let live = true
    void held.url.then((u) => live && setDone({ key, url: u }))
    return () => {
      live = false
      if (--held.users) return
      // (the latest released goes last)
      painted.delete(key)
      painted.set(key, held)
      trim()
    }
    // (`key` says all of the others)
  }, [key])
  if (!needed) return url
  // (one painted before is there at once, with no blank while the effect runs)
  return done?.key === key ? done.url : (painted.get(key)?.done ?? null)
}
