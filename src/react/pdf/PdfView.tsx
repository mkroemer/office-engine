/**
 * A PDF file, shown as it is: its pages drawn by pdf.js (the host's, see `pdfjs`) on canvases, its text in a layer of
 * its own over each page (selected, copied and found as text), its links followed, its notes read (`notes.tsx`). View only. The file's bytes are
 * read from the worker as pdf.js asks for them, so a large file on a server that serves ranges is not downloaded
 * whole before its first page shows. Only the pages near the view are drawn; the others are boxes of their size.
 */
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import type { PDFDocumentLoadingTask, PDFDocumentProxy, PDFPageProxy, RenderTask, TextLayer } from 'pdfjs-dist'
import { SourceError } from '../../core/source'
import type { DocumentClient } from '../../core/worker/client'
import { PasswordButton, PromptDialog, Toast, type PromptSpec } from '../common/Dialog'
import { isTextEntry, useLatest, useScroll, useSize } from '../common/hooks'
import { useFileOps, useSelectAll, useViewer } from '../common/Slots'
import { Status } from '../common/Status'
import { ZoomControl, type Zoom } from '../common/ZoomControl'
import { useControllerObserved, useViewCommands, type OutlineItem } from '../controller'
import { formatNumber, langOf, useStrings, type Strings } from '../strings'
import { BETWEEN_PAGES, endPage, PageTexts, selectedRange, selectionCopy } from './copy'
import { markBox, NoteCard, lookAtNote, noteAt, NoteMarks, notesOf, placeCard, type OpenNote, type PdfNote, type Placed } from './notes'
import { loadPdfJs, pdfAssets, type PdfJs } from './pdfjs'
import { printPdf } from './print'
import { Ranges, type Fault } from './ranges'
import { selectable } from './select'
import type { PdfJsSource } from './source'

const PAD = 24
const GAP = 16
/** CSS pixels per PDF point at 100 % (a point is 1/72 in, a CSS pixel 1/96 in) */
const PX = 96 / 72
/** pixels a page's canvas may hold: past them a page is drawn at a lower resolution (browsers refuse larger canvases) */
const MAX_PIXELS = 4096 * 4096
/** pages drawn past the view, in view heights, above and below */
const AHEAD = 1
/** bytes pdf.js asks for at a time */
const CHUNK = 256 * 1024
/** a new zoom is drawn once it has stopped changing for this long (ms): the pages are stretched until then */
const REDRAW_MS = 150
/** a page that is still not drawn this long after it came into the DOM says why, while parts do not come */
const LATE_MS = 800

interface Size {
  /** at 100 %, in points (times the page's user unit) */
  w: number
  h: number
}

interface Open {
  lib: PdfJs
  doc: PDFDocumentProxy
  /** the first page's size: every page's until its own is known */
  first: Size
  ranges: Ranges
  texts: PageTexts
}

/** why the file's parts are not coming, while some are given up */
function useFault(ranges: Ranges | null): Fault | null {
  const none = () => null
  return useSyncExternalStore(ranges?.subscribe ?? (() => () => {}), ranges?.fault ?? none, none)
}

/** part of the file did not come: why, and a way to ask again */
function Lost({ fault, ranges, say }: { fault: Fault; ranges: Ranges; say?: boolean }) {
  const t = useStrings()
  return (
    <div className="de-error" role={say ? 'status' : undefined} lang={langOf(t)}>
      <div>{t.pdf.fault[fault]}</div>
      <button
        type="button"
        className="de-btn"
        onClick={(e) => {
          // (the button goes: the keyboard stays with the pages)
          e.currentTarget.closest<HTMLElement>('.de-pdf')?.focus({ preventScroll: true })
          ranges.retry()
        }}
      >
        {t.pdf.retry}
      </button>
    </div>
  )
}

/** a destination in the file: an explicit one (`[page, /XYZ, left, top, zoom]`) or a name that stands for one */
type Dest = string | unknown[]

interface Link {
  /** box on the page at 100 %, in percent of its width and height */
  box: [number, number, number, number]
  url?: string
  dest?: Dest
  /** a named action (NextPage, PrevPage, FirstPage, LastPage) */
  action?: string
}

interface Bookmark {
  title: string
  level: number
  dest?: Dest | null
  url?: string | null
  /** the page its place is on, once read (-1: none) */
  page?: number
}

export interface PdfViewProps {
  client: DocumentClient
  /** pdf.js, which reads and draws the file: without it the view says it cannot show PDF files */
  pdfjs?: PdfJsSource
  initialZoom?: Zoom
  /** the notes of its annotations are marked and can be read (default true) */
  notes?: boolean
  onStatus?: (s: string) => void
}

/** the message for a file pdf.js does not open */
function failure(e: unknown, t: Strings): string {
  const name = (e as { name?: string })?.name
  if (name === 'PasswordException') return t.pdf.password
  if (name === 'InvalidPDFException') return t.pdf.damaged
  return (e as Error)?.message || String(e)
}

const SAFE_URL = /^(?:https?|mailto|tel):/i

/** the links of a page's annotations: web addresses, places in the file, page steps */
function linksOf(annotations: Record<string, unknown>[], page: PDFPageProxy): Link[] {
  const vp = page.getViewport({ scale: 1 })
  const out: Link[] = []
  for (const a of annotations) {
    if (a.subtype !== 'Link' || !Array.isArray(a.rect)) continue
    const url = typeof a.url === 'string' && SAFE_URL.test(a.url) ? a.url : undefined
    const dest = typeof a.dest === 'string' || Array.isArray(a.dest) ? (a.dest as Dest) : undefined
    const action = typeof a.action === 'string' ? a.action : undefined
    if (!url && !dest && !action) continue
    const [x1, y1, x2, y2] = vp.convertToViewportRectangle(a.rect as number[])
    const l = (Math.min(x1, x2) / vp.width) * 100
    const t = (Math.min(y1, y2) / vp.height) * 100
    out.push({ box: [l, t, (Math.abs(x2 - x1) / vp.width) * 100, (Math.abs(y2 - y1) / vp.height) * 100], url, dest, action })
  }
  return out
}

export function PdfView({ client, pdfjs, initialZoom = 'fit', notes = true, onStatus }: PdfViewProps) {
  const t = useStrings()
  const [open, setOpen] = useState<Open | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [prompt, setPrompt] = useState<PromptSpec | null>(null)
  // (a host's inline `() => import('pdfjs-dist')` is a new function with every render: the file is opened once)
  const pdfjsRef = useLatest(pdfjs)
  const hasPdfjs = !!pdfjs
  const tRef = useLatest(t)
  const [ranges, setRanges] = useState<Ranges | null>(null)
  const fault = useFault(ranges)
  /** set when the password dialog was closed: what takes the password, pdf.js waiting for it still */
  const [locked, setLocked] = useState<((password: string) => void) | null>(null)

  /** `unasked`: the file needs it, not a press of the reader's (see `PromptSpec`) */
  const askPassword = (update: (password: string) => void, wrong: boolean, unasked: boolean) => {
    const tt = tRef.current
    setPrompt({
      title: wrong ? tt.pdf.wrongPassword : tt.pdf.password,
      label: tt.pdf.passwordLabel,
      ok: tt.pdf.unlock,
      secret: true,
      // (as for an Office file's: a focus outside the viewer is not taken away)
      unasked,
      onOk: (pw) => {
        setLocked(null)
        update(pw)
      },
      onCancel: () => setLocked(() => update),
    })
  }
  const askRef = useLatest(askPassword)

  useEffect(() => {
    const src = pdfjsRef.current
    if (!src) {
      setError(tRef.current.pdf.noReader)
      return
    }
    let live = true
    let task: PDFDocumentLoadingTask | null = null
    let doc: PDFDocumentProxy | null = null
    setError(null)
    // the file's parts, from the worker (which reads a URL by ranges, a Blob by slices)
    const ranges = new Ranges((begin, end) => client.call('pdf.read', begin, end) as Promise<Uint8Array>)
    setRanges(ranges)
    const online = () => ranges.retry()
    window.addEventListener('online', online)
    void (async () => {
      const lib = await loadPdfJs(src)
      if (!live) return
      const size = client.size
      const head = await ranges.get(0, Math.min(size, CHUNK))
      if (!live) return
      // the file's bytes as pdf.js asks for them
      const range = new lib.PDFDataRangeTransport(size, head)
      range.requestDataRange = (begin: number, end: number) => void ranges.get(begin, end).then((bytes) => live && range.onDataRange(begin, bytes))
      task = lib.getDocument({
        range,
        length: size,
        rangeChunkSize: CHUNK,
        // what pdf.js would compile with new Function() it draws without (a page's CSP may refuse eval)
        isEvalSupported: false,
        ...pdfAssets(src),
      })
      task.onPassword = (update: (password: string) => void, reason: number) => {
        if (live) askRef.current(update, reason === lib.PasswordResponses.INCORRECT_PASSWORD, true)
      }
      doc = await task.promise
      if (!live) return
      const vp = (await doc.getPage(1)).getViewport({ scale: 1 })
      if (!live) return
      setOpen({ lib, doc, first: { w: vp.width, h: vp.height }, ranges, texts: new PageTexts(doc) })
    })().catch((e) => {
      if (live) setError(failure(e, tRef.current))
    })
    return () => {
      live = false
      ranges.close()
      window.removeEventListener('online', online)
      setOpen(null)
      setRanges(null)
      setLocked(null)
      setPrompt(null)
      // (ends the document's reading and frees what its pages hold)
      void (task ?? doc)?.destroy()
    }
  }, [client, hasPdfjs, pdfjsRef, tRef, askRef])

  if (error)
    return (
      <div className="de-center">
        <div className="de-error" role="alert" lang={langOf(t)}>
          <strong>{t.pdf.notShown}</strong>
          <div>{error}</div>
        </div>
      </div>
    )
  if (!open)
    return (
      <div className="de-center">
        {locked && !prompt ? (
          <div className="de-error" role="alert" lang={langOf(t)}>
            <strong>{t.pdf.notShown}</strong>
            <div>{t.pdf.password}</div>
            <PasswordButton onClick={() => askPassword(locked, false, false)} />
          </div>
        ) : fault && ranges ? (
          <Lost fault={fault} ranges={ranges} say />
        ) : (
          <div className="de-spinner" />
        )}
        {prompt && <PromptDialog spec={prompt} onClose={() => setPrompt(null)} />}
      </div>
    )
  return <PdfPages key={open.doc.fingerprints[0] ?? ''} open={open} client={client} initialZoom={initialZoom} notes={notes} onStatus={onStatus} />
}

function PdfPages({ open, client, initialZoom, notes, onStatus }: { open: Open; client: DocumentClient; initialZoom: Zoom; notes: boolean; onStatus?: (s: string) => void }) {
  const t = useStrings()
  const viewer = useViewer()
  const { ctl, headless } = viewer
  const { doc, lib, first, ranges, texts } = open
  const fault = useFault(ranges)
  const count = doc.numPages
  const [zoom, setZoom] = useState<Zoom>(initialZoom)
  const [scrollRef, size] = useSize<HTMLDivElement>()
  const scroll = useScroll(scrollRef)
  const pagesRef = useRef<HTMLDivElement>(null)

  // ---- pages whose part did not come: said once for all of them ----
  /** pages drawn before: what they need is here, and they are only drawn anew */
  const drawnBefore = useRef(new Set<number>())
  const [waiting, setWaiting] = useState(0)
  const onWaiting = useCallback((by: number) => setWaiting((n) => n + by), [])

  // ---- page sizes: the first page's for every page until a page's own is read ----
  const sizes = useRef<(Size | undefined)[]>([])
  const [sizesVer, setSizesVer] = useState(0)
  const onSize = useCallback((i: number, w: number, h: number) => {
    const was = sizes.current[i] ?? first
    sizes.current[i] = { w, h }
    if (Math.abs(was.w - w) > 0.01 || Math.abs(was.h - h) > 0.01) setSizesVer((v) => v + 1)
  }, [first])
  const sizeOf = (i: number) => sizes.current[i] ?? first

  // ---- layout ----
  const fit = size.w ? Math.max(0.2, Math.min(2, (size.w - PAD * 2) / (first.w * PX))) : 1
  const z = zoom === 'fit' ? Math.min(fit, 1.25) : zoom
  const s = z * PX
  // "Fit" is the first page's: one wider than it is drawn smaller, so that every page has its sides in view
  const room = zoom === 'fit' && size.w ? size.w - PAD * 2 : Infinity
  /** CSS pixels per point of a page `w` points wide */
  const scaleOf = useCallback((w: number) => Math.min(s, Math.max(0.2 * PX, room / w)), [s, room])
  const layout = useMemo(() => {
    const tops = new Float64Array(count + 1)
    let y = PAD
    let maxW = 0
    for (let i = 0; i < count; i++) {
      const sz = sizes.current[i] ?? first
      const k = scaleOf(sz.w)
      tops[i] = y
      y += sz.h * k + GAP
      maxW = Math.max(maxW, sz.w * k)
    }
    tops[count] = y - GAP + PAD
    return { tops, maxW, total: tops[count] }
  }, [count, scaleOf, first, sizesVer]) // eslint-disable-line react-hooks/exhaustive-deps
  const contentW = Math.max(size.w, layout.maxW + PAD * 2)
  /** the last page whose top is at or above `y` (0 when none is) */
  const pageAt = useCallback(
    (y: number) => {
      let lo = 0
      let hi = count - 1
      while (lo < hi) {
        const mid = (lo + hi + 1) >> 1
        if (layout.tops[mid] <= y) lo = mid
        else hi = mid - 1
      }
      return lo
    },
    [layout, count],
  )

  // the page in view: the one across the middle of the view, the last one at the end
  const atEnd = size.h > 0 && scroll.y + size.h >= layout.total - 2
  const current = count ? (atEnd ? count - 1 : pageAt(scroll.y + size.h / 2)) : 0
  const from = pageAt(scroll.y - AHEAD * size.h)
  const to = pageAt(scroll.y + size.h * (1 + AHEAD))

  // ---- the place in view, kept when the layout changes (zoom, a page's own size) ----
  /** `end`: the end of the file, at the bottom of the view */
  const anchor = useRef<{ index: number; frac: number; end?: boolean } | null>(null)
  /** where the view was put last. It stays the place meant until the reader scrolls away from it: a page's size read meanwhile moves what is around it, not the view */
  const put = useRef(-1)
  const layoutRef = useLatest({ layout, pageAt, scaleOf })
  useEffect(() => {
    const el = scrollRef.current
    if (!el) return
    const on = () => {
      if (Math.abs(el.scrollTop - put.current) < 1.5) return
      put.current = -1
      const { layout, pageAt, scaleOf } = layoutRef.current
      const i = pageAt(el.scrollTop)
      const sz = sizes.current[i] ?? first
      const h = sz.h * scaleOf(sz.w) + GAP
      anchor.current = { index: i, frac: (el.scrollTop - layout.tops[i]) / h }
    }
    el.addEventListener('scroll', on, { passive: true })
    return () => el.removeEventListener('scroll', on)
  }, [scrollRef, layoutRef, first])
  useLayoutEffect(() => {
    const el = scrollRef.current
    const a = anchor.current
    if (!el || !a) return
    const sz = sizeOf(a.index)
    const h = sz.h * scaleOf(sz.w) + GAP
    el.scrollTop = a.end ? el.scrollHeight : layout.tops[a.index] + a.frac * h
    if (put.current >= 0) put.current = el.scrollTop
  }, [layout]) // eslint-disable-line react-hooks/exhaustive-deps

  // ---- going to a page, a place in the file ----
  /** the page a destination is on, -1 when it is on none */
  const destPage = useCallback(
    async (d: Dest | null | undefined): Promise<{ index: number; dest: unknown[] } | null> => {
      const dest = typeof d === 'string' ? await doc.getDestination(d) : d
      if (!Array.isArray(dest) || !dest.length) return null
      const ref = dest[0]
      const index = typeof ref === 'number' ? ref : ref && typeof ref === 'object' ? await doc.getPageIndex(ref as Parameters<PDFDocumentProxy['getPageIndex']>[0]) : -1
      return index >= 0 && index < count ? { index, dest } : null
    },
    [doc, count],
  )
  const goPage = useCallback(
    (i: number, y = 0) => {
      const el = scrollRef.current
      if (!el || !count) return
      const k = Math.max(0, Math.min(count - 1, i))
      el.scrollTop = layout.tops[k] - PAD + y
      // (said at once: a page's size read just now would put the old place back before the scroll is heard of)
      const sz = sizes.current[k] ?? first
      anchor.current = { index: k, frac: (y - PAD) / (sz.h * scaleOf(sz.w) + GAP) }
      put.current = el.scrollTop
    },
    [scrollRef, count, layout, first, scaleOf],
  )
  /** End and Home: a scroll of the browser's own goes to the end known when the key is pressed, and stops at the first page size read on its way */
  const onKeyDown = (e: React.KeyboardEvent) => {
    const el = scrollRef.current
    const to = e.key === 'End' || (e.metaKey && e.key === 'ArrowDown') ? 'end' : e.key === 'Home' || (e.metaKey && e.key === 'ArrowUp') ? 'start' : null
    // (with Shift they are of the text selected)
    if (!el || !to || e.shiftKey || e.altKey || e.defaultPrevented || isTextEntry(e.target)) return
    e.preventDefault()
    if (to === 'start') return goPage(0)
    el.scrollTop = el.scrollHeight
    anchor.current = { index: count - 1, frac: 0, end: true }
    put.current = el.scrollTop
  }
  const goDest = useCallback(
    async (d: Dest | null | undefined) => {
      // (a place in a part that did not come is waited for: the click asks for it again)
      ranges.nudge()
      const at = await destPage(d).catch(() => null)
      if (!at) return
      const { index, dest } = at
      // /XYZ left top zoom: the place, else the top of the page. How far down it is, a page turned on its side (/Rotate
      // 90 or 270) has from `left`: without that one it is gone to its top
      const kind = (dest[1] as { name?: string } | undefined)?.name
      const left = kind === 'XYZ' || kind === 'FitV' || kind === 'FitBV' ? dest[2] : null
      const top = kind === 'XYZ' ? dest[3] : kind === 'FitH' || kind === 'FitBH' ? dest[2] : null
      let y = 0
      if (typeof top === 'number' || typeof left === 'number') {
        const page = await doc.getPage(index + 1)
        const own = page.getViewport({ scale: 1 })
        // (its size, which the place in view is kept by, may not have been read yet)
        onSize(index, own.width, own.height)
        if (typeof (own.rotation % 180 ? left : top) === 'number') y = Math.max(0, own.convertToViewportPoint(Number(left ?? 0), Number(top ?? 0))[1] * layoutRef.current.scaleOf(own.width) - 8)
      }
      goPage(index, y)
    },
    [doc, ranges, destPage, goPage, onSize, layoutRef],
  )
  const runAction = useCallback(
    (action: string) => {
      if (action === 'NextPage') goPage(current + 1)
      else if (action === 'PrevPage') goPage(current - 1)
      else if (action === 'FirstPage') goPage(0)
      else if (action === 'LastPage') goPage(count - 1)
    },
    [goPage, current, count],
  )

  // ---- the file's bookmarks, read while a host reads the controller ----
  const observed = useControllerObserved(ctl)
  const [bookmarks, setBookmarks] = useState<Bookmark[] | null>(null)
  useEffect(() => {
    if (!observed) return
    let live = true
    doc.getOutline().then(
      (tree) => {
        const out: Bookmark[] = []
        const walk = (items: typeof tree, level: number) => {
          for (const it of items ?? []) {
            out.push({ title: it.title, level, dest: it.dest as Dest | null, url: it.url })
            walk(it.items, level + 1)
          }
        }
        walk(tree, 0)
        if (!live) return
        setBookmarks(out)
        // the pages they are on, for the one in view
        void Promise.all(out.map((b) => (b.dest ? destPage(b.dest).then((at) => at?.index ?? -1, () => -1) : -1))).then((pages) => {
          if (live) setBookmarks(out.map((b, i) => ({ ...b, page: pages[i] })))
        })
      },
      () => live && setBookmarks([]),
    )
    return () => {
      live = false
    }
  }, [observed, doc, destPage])

  // ---- controller ----
  useEffect(() => {
    ctl?.update({ zoom: { value: zoom, effective: z } })
  }, [ctl, zoom, z])
  useEffect(() => {
    ctl?.update({ page: { current: current + 1, count } })
  }, [ctl, current, count])
  // the bookmark in view: the last one on a page at or before the page in view
  let inView = -1
  if (bookmarks) for (let i = 0; i < bookmarks.length; i++) if ((bookmarks[i].page ?? -1) >= 0 && bookmarks[i].page! <= current) inView = i
  useEffect(() => {
    if (!bookmarks?.length) return void ctl?.update({ outline: null })
    ctl?.update({
      outline: { kind: 'headings', items: bookmarks.map((b, i): OutlineItem => ({ id: String(i), title: b.title, level: b.level, current: i === inView })) },
    })
  }, [ctl, bookmarks, inView])
  useViewCommands(ctl, {
    setZoom,
    gotoPage: (n) => goPage(n - 1),
    goto: (id) => {
      const b = bookmarks?.[Number(id)]
      if (b?.dest) void goDest(b.dest)
      else if (b?.url && SAFE_URL.test(b.url)) window.open(b.url, '_blank', 'noopener,noreferrer')
    },
  })

  // ---- File menu: the file itself, its text, its details; Ctrl/⌘+A ----
  const [info, setInfo] = useState<Record<string, unknown> | null>(null)
  useEffect(() => {
    let live = true
    doc.getMetadata().then(
      (m) => live && setInfo((m.info ?? {}) as Record<string, unknown>),
      () => {},
    )
    return () => {
      live = false
    }
  }, [doc])
  /** an error of the file's parts in the reader's words */
  const inWords = (e: unknown): never => {
    throw e instanceof SourceError ? new Error(t.pdf.fault[e.fault]) : e
  }
  useFileOps({
    // (the whole file, read apart from pdf.js: all of it or an error, never a print with pages left blank)
    print: async () => printPdf((await client.call('save').catch(inWords)) as Blob),
    text: async () => (await ranges.guard(() => texts.range(0, count)).catch(inWords)).join(BETWEEN_PAGES) + '\n',
    stats: () => {
      const str = (k: string) => (typeof info?.[k] === 'string' && (info[k] as string).trim()) || ''
      const rows: [string, string][] = []
      const add = (label: string, v: string) => v && rows.push([label, v])
      add(t.details.core.title, str('Title'))
      add(t.details.core.creator, str('Author'))
      add(t.details.core.subject, str('Subject'))
      rows.push([t.pdf.pages, formatNumber(t, count)])
      rows.push([t.pdf.pageSize, t.format.inches(formatNumber(t, +(first.w / 72).toFixed(2)), formatNumber(t, +(first.h / 72).toFixed(2)))])
      add(t.pdf.version, str('PDFFormatVersion'))
      add(t.pdf.application, str('Creator'))
      add(t.pdf.producer, str('Producer'))
      return rows
    },
  })

  // ---- Ctrl/⌘+A and Ctrl/⌘+C: the text of pages that are not in the DOM (see `copy.ts`) ----
  /** the pages the two ends of a selection are in: they stay in the DOM, and so the selection does */
  const [held, setHeld] = useState<number[]>([])
  const [said, setSaid] = useState<{ text: string; ms?: number } | null>(null)
  const unsay = useCallback(() => setSaid(null), [])
  useSelectAll(() => {
    const el = pagesRef.current
    const sel = el?.ownerDocument.getSelection()
    const first = el?.firstElementChild?.firstChild
    const last = el?.lastElementChild?.firstChild
    if (!sel || !first || !last) return
    // from the node before all pages to the one after: whatever pages come into the DOM are between them
    // (not addRange: WebKit ignores one of nodes in a shadow root)
    sel.setBaseAndExtent(first, 0, last, 1)
    // read ahead, so that the copy has it at once (a part that does not come is told of when copied)
    void texts.range(0, count).catch(() => {})
  })
  const copy = (e: ClipboardEvent) => {
    const el = pagesRef.current
    // (a copy of a field's own text, of a host's own handler)
    if (!el || e.defaultPrevented || !e.clipboardData || isTextEntry(e.composedPath()[0] ?? null)) return
    const range = selectedRange(el)
    if (!range || range.collapsed) return
    const what = selectionCopy(el, range, count)
    if (!what) return
    e.preventDefault()
    const known: string[] = []
    for (let i = what.from; i < what.to; i++) {
      const s = texts.known(i)
      if (s === undefined) break
      known.push(s)
    }
    if (known.length === what.to - what.from) return e.clipboardData.setData('text/plain', what.join(known))
    // not all read yet: the clipboard is given a text to come, where the browser takes one
    const text = ranges.guard(() => texts.range(what.from, what.to)).then(what.join)
    const failed = (x: unknown) => setSaid({ text: `${x instanceof SourceError ? t.pdf.fault[x.fault] : (x as Error).message} ${t.pdf.notCopied}` })
    const again = () => text.then(() => setSaid({ text: t.pdf.copyAgain }), failed)
    // (of the window the view is in, and so what is written to it)
    const view = el.ownerDocument.defaultView
    const clipboard = view?.navigator.clipboard
    if (!clipboard?.write || typeof view!.ClipboardItem === 'undefined') {
      setSaid({ text: t.pdf.stillReading })
      return void again()
    }
    setSaid({ text: t.pdf.copying, ms: 60_000 })
    try {
      const item = new view!.ClipboardItem({ 'text/plain': text.then((s) => new view!.Blob([s], { type: 'text/plain' })) })
      void clipboard.write([item]).then(() => setSaid({ text: t.pdf.copied }), again)
    } catch {
      void again()
    }
  }
  const copyRef = useLatest(copy)
  useEffect(() => {
    const el = pagesRef.current
    const document = el?.ownerDocument
    if (!el || !document) return
    const onCopy = (e: ClipboardEvent) => copyRef.current(e)
    const onSelection = () => {
      const range = selectedRange(el)
      const ends: number[] = []
      if (range && !range.collapsed)
        for (const end of [false, true]) {
          const p = endPage(el, end ? range.endContainer : range.startContainer, end ? range.endOffset : range.startOffset, end)
          if (p) ends.push(Number(p.box.dataset.page) - 1)
        }
      setHeld((was) => (was.join() === ends.join() ? was : ends))
    }
    document.addEventListener('copy', onCopy)
    document.addEventListener('selectionchange', onSelection)
    return () => {
      document.removeEventListener('copy', onCopy)
      document.removeEventListener('selectionchange', onSelection)
    }
  }, [copyRef])

  // ---- the note that is open ----
  const [note, setNote] = useState<OpenNote | null>(null)
  const onNote = useCallback((page: number, n: PdfNote) => setNote((was) => (was?.page === page && was.note.id === n.id ? null : { page, note: n })), [])
  // (hidden by the host: not open again when they are shown again)
  useEffect(() => {
    if (!notes) setNote(null)
  }, [notes])
  const closeNote = useCallback(
    (back: boolean) => {
      const el = scrollRef.current
      if (back) (el?.querySelector<HTMLElement>(`[data-page="${(note?.page ?? 0) + 1}"] [data-note="${note?.note.id}"]`) ?? el)?.focus({ preventScroll: true })
      setNote(null)
    },
    [scrollRef, note],
  )

  const shown = new Set(held)
  // (its page is there as long as it is open: a zoom puts the view back only after the pages near the old place are chosen)
  if (note) shown.add(note.page)
  if (size.h > 0) for (let i = from; i <= to && i < count; i++) shown.add(i)
  // (in the file's order, which a selection across them follows)
  const mounted = [...shown].sort((a, b) => a - b)
  // (in the middle of the view, not of a wider page's width: that one would push the others out of it)
  const leftOf = (i: number) => Math.max(PAD, (size.w - sizeOf(i).w * scaleOf(sizeOf(i).w)) / 2)
  // ---- its card: at the mark, which a zoom and a narrower window move ----
  const cardRef = useRef<HTMLDivElement>(null)
  const noteAtRef = useRef<Placed | null>(null)
  let noteBox: Placed['at'] | null = null
  let noteScale = 0
  if (note) {
    const sz = sizeOf(note.page)
    const k = (noteScale = scaleOf(sz.w))
    const [x, y, w, h] = markBox(note.note, sz.w * k, sz.h * k)
    noteBox = [leftOf(note.page) + x, layout.tops[note.page] + y, w, h]
  }
  // (an effect of this component, not of the card: a child's would run before the one above has put the view back)
  useLayoutEffect(() => {
    const [el, card, was] = [scrollRef.current, cardRef.current, noteAtRef.current]
    if (!el || !card || !note || !noteBox) return void (noteAtRef.current = null)
    placeCard(card, noteBox, noteScale, el, was?.note === note.note ? was : undefined)
    noteAtRef.current = { note: note.note, at: noteBox, scale: noteScale, ...lookAtNote(card, noteBox, el) }
  }, [note, notes, noteBox?.join(), size.w, size.h]) // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    const el = scrollRef.current
    if (!el || !note) return
    const on = () => {
      const [card, at] = [cardRef.current, noteAtRef.current]
      if (!card || !at) return
      Object.assign(at, lookAtNote(card, at.at, el))
      // (as far away as pages are let go: closed, or the keys would go to something nobody sees)
      const { pageAt } = layoutRef.current
      if (note.page < pageAt(el.scrollTop - AHEAD * el.clientHeight) || note.page > pageAt(el.scrollTop + (1 + AHEAD) * el.clientHeight)) setNote(null)
    }
    el.addEventListener('scroll', on, { passive: true })
    return () => el.removeEventListener('scroll', on)
  }, [scrollRef, layoutRef, note])

  const pages: React.ReactNode[] = []
  if (size.h > 0)
    for (const i of mounted) {
      const sz = sizeOf(i)
      const k = scaleOf(sz.w)
      pages.push(
        <PdfPage
          key={i}
          doc={doc}
          lib={lib}
          index={i}
          ranges={ranges}
          fault={fault}
          drawnBefore={drawnBefore.current}
          onWaiting={onWaiting}
          s={k}
          top={layout.tops[i]}
          left={leftOf(i)}
          size={sz}
          label={t.pdf.page(i + 1, t.locale)}
          onSize={onSize}
          onDest={goDest}
          onAction={runAction}
          notes={notes}
          openNote={note?.page === i ? note.note.id : undefined}
          onNote={onNote}
        />,
      )
    }

  return (
    <div style={{ position: 'relative', flex: 1, minWidth: 0, minHeight: 0, display: 'flex' }}>
      <div ref={scrollRef} className="de-scroll de-pdf" tabIndex={0} onKeyDown={onKeyDown} style={{ outline: 'none' }} data-testid="de-pdf">
        <div ref={pagesRef} className="de-pdf-pages" style={{ position: 'relative', height: layout.total, width: contentW }}>
          {/* before and after all pages, what "select all" ends in (see `copy.ts`): not seen, not said, moving nothing */}
          <span className="de-pdf-edge" aria-hidden="true">
            {'\u00a0'}
          </span>
          {pages}
          <span className="de-pdf-edge" aria-hidden="true">
            {'\u00a0'}
          </span>
        </div>
        {notes && note && scrollRef.current && <NoteCard card={cardRef} note={note.note} scroller={scrollRef.current} onClose={closeNote} />}
      </div>
      <div className="de-pdf-said" role="status" lang={langOf(t)}>
        {waiting > 0 && fault ? t.pdf.fault[fault] : ''}
      </div>
      {!headless && <ZoomControl zoom={zoom} effective={z} onChange={setZoom} />}
      <Status text={count ? t.pdf.status(current + 1, count, t.locale) : ''} onStatus={onStatus} />
      {said && <Toast text={said.text} ms={said.ms} onDone={unsay} />}
    </div>
  )
}

interface PdfPageProps {
  doc: PDFDocumentProxy
  lib: PdfJs
  index: number
  ranges: Ranges
  fault: Fault | null
  drawnBefore: Set<number>
  /** the page starts (1) or stops (-1) saying that it waits */
  onWaiting: (by: number) => void
  /** CSS pixels per point */
  s: number
  top: number
  left: number
  size: Size
  label: string
  onSize: (i: number, w: number, h: number) => void
  onDest: (d: Dest) => void
  onAction: (a: string) => void
  notes: boolean
  openNote?: string
  onNote: (page: number, n: PdfNote) => void
}

function PdfPage({ doc, lib, index, ranges, fault, drawnBefore, onWaiting, s, top, left, size, label, onSize, onDest, onAction, notes, openNote, onNote }: PdfPageProps) {
  const boxRef = useRef<HTMLDivElement>(null)
  const textRef = useRef<HTMLDivElement>(null)
  const [page, setPage] = useState<PDFPageProxy | null>(null)
  const [links, setLinks] = useState<Link[]>([])
  const [pageNotes, setPageNotes] = useState<PdfNote[]>([])
  const openHere = useCallback((n: PdfNote) => onNote(index, n), [onNote, index])
  const drawn = useRef(false)
  /** a picture of the page is shown: while none is, a part of the file that did not come is said on the page */
  const [painted, setPainted] = useState(false)
  // (a page just come into the DOM is given the time to draw what is here before it is said to wait)
  const [late, setLate] = useState(false)
  useEffect(() => {
    if (drawnBefore.has(index)) return
    const timer = setTimeout(() => setLate(true), LATE_MS)
    return () => clearTimeout(timer)
  }, [drawnBefore, index])
  const lost = late && !painted ? fault : null
  const isLost = !!lost
  useEffect(() => {
    if (!isLost) return
    onWaiting(1)
    return () => onWaiting(-1)
  }, [isLost, onWaiting])

  // a page scrolled to asks again for what was given up
  useEffect(() => ranges.nudge(), [ranges])

  useEffect(() => {
    let live = true
    doc.getPage(index + 1).then(
      (p) => {
        if (!live) return
        const vp = p.getViewport({ scale: 1 })
        onSize(index, vp.width, vp.height)
        setPage(p)
        p.getAnnotations({ intent: 'display' }).then(
          (a) => {
            if (!live) return
            setLinks(linksOf(a as Record<string, unknown>[], p))
            setPageNotes(notesOf(a as Record<string, unknown>[], p, lib))
          },
          () => {},
        )
      },
      () => {},
    )
    return () => {
      live = false
    }
  }, [doc, lib, index, onSize])

  /** a click on marked text opens the note of the mark (one that ends a selection is of the text) */
  const onClick = (e: React.MouseEvent) => {
    const box = boxRef.current
    if (!box || !notes || !pageNotes.length || (e.target as Element).closest('a, button') || !(selectedRange(box)?.collapsed ?? true)) return
    const b = box.getBoundingClientRect()
    const n = noteAt(pageNotes, ((e.clientX - b.left) / b.width) * 100, ((e.clientY - b.top) / b.height) * 100)
    if (n) openHere(n)
  }

  // ---- the picture: drawn again once a new zoom stops changing (stretched until then) ----
  useEffect(() => {
    const box = boxRef.current
    if (!page || !box) return
    let task: RenderTask | null = null
    let canvas: HTMLCanvasElement | null = null
    const timer = setTimeout(
      () => {
        const vp = page.getViewport({ scale: s })
        const dpr = box.ownerDocument.defaultView?.devicePixelRatio || 1
        const out = Math.min(dpr, Math.sqrt(MAX_PIXELS / Math.max(1, vp.width * vp.height)))
        const c = (canvas = box.ownerDocument.createElement('canvas'))
        c.width = Math.max(1, Math.floor(vp.width * out))
        c.height = Math.max(1, Math.floor(vp.height * out))
        c.className = 'de-pdf-canvas'
        c.setAttribute('aria-hidden', 'true')
        const ctx = c.getContext('2d')
        if (!ctx) return
        task = page.render({ canvas: c, canvasContext: ctx, viewport: page.getViewport({ scale: s * out }) })
        task.promise.then(
          () => {
            // the new picture replaces the old one once it is drawn: no blank page while it draws
            const old = box.querySelector<HTMLCanvasElement>('canvas.de-pdf-canvas')
            if (old && old !== c) {
              old.width = old.height = 0
              old.remove()
            }
            box.prepend(c)
            canvas = null
            drawn.current = true
            drawnBefore.add(index)
            setPainted(true)
          },
          () => {},
        )
      },
      drawn.current ? REDRAW_MS : 0,
    )
    return () => {
      clearTimeout(timer)
      task?.cancel()
      // a canvas never shown gives its memory back at once
      if (canvas) canvas.width = canvas.height = 0
    }
  }, [page, s, drawnBefore, index])
  // (the shown canvas goes with the page; its pixels are freed at once, as some browsers keep them a while)
  useEffect(
    () => () => {
      for (const c of boxRef.current?.querySelectorAll('canvas') ?? []) c.width = c.height = 0
    },
    [],
  )

  // ---- the text: a layer of transparent runs over the picture, laid out again for a new zoom ----
  const textLayer = useRef<TextLayer | null>(null)
  const sRef = useLatest(s)
  useEffect(() => {
    const el = textRef.current
    if (!page || !el) return
    const layer = new lib.TextLayer({ textContentSource: page.streamTextContent(), container: el, viewport: page.getViewport({ scale: sRef.current }) })
    textLayer.current = layer
    let undo: (() => void) | null = null
    layer.render().then(
      () => {
        if (textLayer.current === layer) undo = selectable(el)
      },
      () => {},
    )
    return () => {
      layer.cancel()
      textLayer.current = null
      undo?.()
      el.replaceChildren()
    }
  }, [page, lib, sRef])
  useEffect(() => {
    if (!page) return
    const timer = setTimeout(() => textLayer.current?.update({ viewport: page.getViewport({ scale: s }) }), REDRAW_MS)
    return () => clearTimeout(timer)
  }, [page, s])

  useEffect(() => () => void page?.cleanup(), [page])

  return (
    <div
      ref={boxRef}
      className="de-pdf-page"
      role="region"
      aria-label={label}
      data-page={index + 1}
      onClick={onClick}
      style={{ top, left, width: size.w * s, height: size.h * s, ['--scale-factor' as string]: s, ['--user-unit' as string]: page?.userUnit ?? 1 }}
    >
      <div ref={textRef} className="textLayer" />
      {lost && (
        <div className="de-pdf-lost">
          <Lost fault={lost} ranges={ranges} />
        </div>
      )}
      {links.length > 0 && (
        <div className="de-pdf-links">
          {links.map((l, i) => (
            <a
              key={i}
              style={{ left: `${l.box[0]}%`, top: `${l.box[1]}%`, width: `${l.box[2]}%`, height: `${l.box[3]}%` }}
              {...(l.url
                ? { href: l.url, target: '_blank', rel: 'noopener noreferrer nofollow', title: l.url }
                : {
                    href: '#',
                    onClick: (e: React.MouseEvent) => {
                      e.preventDefault()
                      if (l.dest) onDest(l.dest)
                      else if (l.action) onAction(l.action)
                    },
                  })}
            />
          ))}
        </div>
      )}
      {notes && pageNotes.length > 0 && <NoteMarks notes={pageNotes} open={openNote} onOpen={openHere} />}
    </div>
  )
}
