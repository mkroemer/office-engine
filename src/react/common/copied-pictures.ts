/**
 * Pictures on the clipboard. A page shows its pictures from `blob:` addresses, which only it can read and only while it
 * is there: what is copied for another document, tab or program has to hold their bytes, as `data:` addresses. A copy
 * event takes nothing that comes later, so they are read off the pictures as shown, then and there.
 */
import { useEffect, type RefObject } from 'react'
import { turnedSize } from '../../core/docx/shapes'
import { getSel } from '../edit/input'

/** what the pictures of one copy may take together as `data:` addresses: their characters, and the pixels drawn for them (at the key press, about 50 ms a million) */
export const MAX_COPIED = { chars: 16_000_000, pixels: 1 << 24 }

/** the pictures of a page that a copy takes: not those drawn as a mark of the text (a picture bullet) */
export const PICTURES = 'img:not([data-oe-mark])'

/** how a picture stands in its frame, where that is not the whole bitmap upright */
export interface Framing {
  /** the frame's size, before a turn */
  w: number
  h: number
  /** fractions of the bitmap cut off the left, top, right and bottom */
  crop?: [number, number, number, number]
  /** degrees, clockwise */
  rot?: number
  flipH?: boolean
  flipV?: boolean
  /** the outline it is cut to, as SVG paths in the frame */
  clip?: string[]
}

/** what `PicView` says of the frame of a picture it draws (`data-oe-frame`) */
export const framingOf = (img: HTMLElement): Framing | undefined => (img.dataset.oeFrame ? (JSON.parse(img.dataset.oeFrame) as Framing) : undefined)

/**
 * The bytes of a picture shown, as an address another document can read: a `data:` URL, within `room`. `own`: its key
 * (see docx/own-pictures.ts). `frame`: what its frame makes of it (cut, turned, mirrored) is drawn into the pixels, as
 * they are seen.
 */
export function pictureAddress(img: HTMLImageElement | undefined, own: string, room: { chars: number; pixels: number }, frame?: Framing): string | undefined {
  let url = img?.src
  if (!img || !url) return undefined
  if (frame || !url.startsWith('data:')) {
    const { naturalWidth: w, naturalHeight: h } = img
    if (!w || !h) return undefined
    const [l, t, r, b] = frame?.crop ?? [0, 0, 0, 0]
    const [sw, sh] = [w * Math.max(0.01, 1 - l - r), h * Math.max(0.01, 1 - t - b)]
    // (the frame in the picture's own pixels: its proportion, not the bitmap's, and as many of them as the bitmap has)
    const k = frame ? Math.sqrt((sw * sh) / (Math.max(1, frame.w) * Math.max(1, frame.h))) : 0
    const [fw, fh] = frame ? [frame.w * k, frame.h * k] : [sw, sh]
    const rot = frame?.rot ?? 0
    const size = turnedSize(fw, fh, rot)
    const [cw, ch] = [Math.max(1, Math.round(size.w)), Math.max(1, Math.round(size.h))]
    if (cw * ch > room.pixels) return undefined
    room.pixels -= cw * ch
    const canvas = document.createElement('canvas')
    canvas.width = cw
    canvas.height = ch
    try {
      const g = canvas.getContext('2d')!
      g.translate(cw / 2, ch / 2)
      g.rotate((rot * Math.PI) / 180)
      g.scale(frame?.flipH ? -1 : 1, frame?.flipV ? -1 : 1)
      // (cut to several areas: to each in turn, so that what is in any of them is drawn)
      for (const d of frame?.clip ?? [undefined]) {
        g.save()
        if (d) {
          const area = new Path2D()
          area.addPath(new Path2D(d), new DOMMatrix([fw / frame!.w, 0, 0, fh / frame!.h, -fw / 2, -fh / 2]))
          g.clip(area, 'evenodd')
        }
        g.drawImage(img, l * w, t * h, sw, sh, -fw / 2, -fh / 2, fw, fh)
        g.restore()
      }
      // (the corners a turn that is no quarter, or an outline, leaves empty stay see-through)
      url = canvas.toDataURL(/\.jpe?g$/i.test(own.split('"')[1] ?? '') && rot % 90 === 0 && !frame?.clip ? 'image/jpeg' : 'image/png')
    } catch {
      return undefined
    }
  }
  if (url.length > room.chars) return undefined
  room.chars -= url.length
  return url
}

/**
 * A picture shown, for the clipboard of another document: its bytes as it is seen, none where they cannot be given, and
 * the size it takes there (that of its frame, turned).
 */
export function shownPicture(img: HTMLImageElement, room: { chars: number; pixels: number } | null): { data?: string; size?: { w: number; h: number } } {
  const frame = framingOf(img)
  const data = room ? pictureAddress(img, img.dataset.oeOwn ?? '', room, frame) : undefined
  return { data, size: frame && turnedSize(frame.w, frame.h, frame.rot) }
}

/**
 * A copy that is the browser's own (text selected on a page that is shown, not edited) is of the page as it is: its
 * pictures are given their bytes for as long as the browser takes to read them. One that cannot be (too large, not to
 * be read back, or `allowed` false: the host lets nothing be downloaded) keeps its address, and a paste says that it
 * was left out. A view or an editor that writes the clipboard itself has taken the event before it comes here.
 */
export function useCopiedPictures(root: RefObject<HTMLElement | null>, allowed: boolean) {
  useEffect(() => {
    const el = root.current
    if (!el || !allowed) return
    const doc = el.ownerDocument
    const onCopy = (e: ClipboardEvent) => {
      const sel = e.defaultPrevented ? null : getSel(el)
      if (!sel?.rangeCount || sel.isCollapsed) return
      const range = sel.getRangeAt(0)
      const room = { ...MAX_COPIED }
      const given: (() => void)[] = []
      for (const img of el.querySelectorAll<HTMLImageElement>(`${PICTURES}[src^="blob:"]`)) {
        if (!range.intersectsNode(img)) continue
        const { data, size } = shownPicture(img, room)
        if (!data) continue
        const { src, style, dataset } = img
        const [css, frame] = [style.cssText, dataset.oeFrame]
        img.setAttribute('src', data)
        // (the bytes are what the frame showed: what drew it so would do it again to them)
        if (size) style.cssText = `width: ${size.w}px; height: ${size.h}px`
        delete dataset.oeFrame
        given.push(() => {
          img.setAttribute('src', src)
          style.cssText = css
          if (frame) dataset.oeFrame = frame
        })
      }
      // (the browser writes the clipboard as this event returns, before any task)
      if (given.length) setTimeout(() => given.forEach((back) => back()))
    }
    doc.addEventListener('copy', onCopy)
    return () => doc.removeEventListener('copy', onCopy)
  }, [root, allowed])
}
