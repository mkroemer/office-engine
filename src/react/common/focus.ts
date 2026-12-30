/**
 * Where the keyboard is, and where it goes next, in one place: the document of a viewer (where the focus goes back to
 * when a panel, a menu or a show closes), the ways from one part of the viewer to another, the key that lets Tab leave a
 * surface which types or moves with it, and whether the reader is at the keyboard.
 */
import { focusWithSelection } from '../edit/input'
import type { KeyPress } from './keys'

/** the focused element of the tree `el` is in (a shadow root has its own) */
export const activeIn = (el: Node) => (el.getRootNode() as Document | ShadowRoot).activeElement as HTMLElement | null

/** the focused element, down through shadow roots */
export function deepActive(doc: Document): HTMLElement | null {
  let at = doc.activeElement
  while (at?.shadowRoot?.activeElement) at = at.shadowRoot.activeElement
  return at as HTMLElement | null
}

// ---------------------------------------------------------------- keyboard or pointer

let keys = false
/** how often the pointer was pressed: an Escape of before a press arms no way out any more */
let presses = 0
const watched = new WeakSet<Window>()

/** notes, for the pages a viewer is in, whether the last thing the reader did was a key press or a press of the pointer */
export function watchInput(el: Element) {
  const win = el.ownerDocument.defaultView
  if (!win || watched.has(win)) return
  watched.add(win)
  win.addEventListener('keydown', () => (keys = true), true)
  win.addEventListener('pointerdown', () => ((keys = false), presses++), true)
}

/** the reader is at the keyboard: what opens now takes the focus. With the pointer it stays where it is */
export const byKeyboard = () => keys

// ---------------------------------------------------------------- what takes the keyboard

const CONTROLS = 'button, a[href], input, select, textarea, [tabindex], [contenteditable="true"]'

/** the controls in `el` that can have the focus: shown and not disabled */
export function controlsIn(el: Element): HTMLElement[] {
  return [...el.querySelectorAll<HTMLElement>(CONTROLS)].filter(
    (x) => !x.matches(':disabled, [type="hidden"], [aria-hidden="true"]') && x.getClientRects().length > 0 && getComputedStyle(x).visibility !== 'hidden',
  )
}

// ---------------------------------------------------------------- the document

/** what of a view holds the document: a text being edited, a grid, a list of slides or of pages, a source text */
const SURFACE = '.de-pages[contenteditable="true"], .de-grid, .de-xl-chartsheet, .de-cell-sink, .de-scroll [contenteditable="true"], .de-scroll, .de-src textarea'
const lastSurface = new WeakMap<Element, HTMLElement>()

/** notes a focus in the viewer `root`: the way back goes where the document last had the keyboard */
export function noteFocus(root: Element, target: EventTarget) {
  const el = target as HTMLElement
  if (el.matches?.(SURFACE)) lastSurface.set(root, el)
}

/**
 * Gives the keyboard back to the document of the viewer `root` (to what of it is in `within`, when given), its
 * selection as it was; false: nothing there takes it
 */
export function focusDocument(root: Element, within: Element = root): boolean {
  const last = lastSurface.get(root)
  const find = (q: string) => root.querySelector<HTMLElement>(q)
  for (const to of [last?.isConnected && root.contains(last) ? last : null, find('.de-pages[contenteditable="true"]'), find('.de-grid'), find('.de-xl-chartsheet'), find('.de-main .de-scroll'), find('.de-src-full textarea')]) {
    if (!to || !within.contains(to) || !to.getClientRects().length) continue
    focusWithSelection(to)
    const now = activeIn(to)
    // (a grid hands the keyboard on to the field in it)
    if (now === to || (!!now && to.contains(now))) return true
  }
  return false
}

/**
 * After something of the viewer that `from` is in closed: the keyboard goes back to the document, unless the focus is
 * somewhere by then. Not for a finger: an on-screen keyboard would come up unasked.
 */
export function returnToDocument(from: Element) {
  const root = from.closest('.de-root')
  if (!root) return
  const win = root.ownerDocument.defaultView
  if (!byKeyboard() && win?.matchMedia?.('(pointer: coarse)').matches) return
  setTimeout(() => {
    const now = deepActive(root.ownerDocument)
    if (root.isConnected && (!now || now === root.ownerDocument.body || !now.isConnected)) focusDocument(root)
  }, 0)
}

// ---------------------------------------------------------------- the parts of the viewer

/** the parts F6 goes through, in this order; `.de-main` is the document, with what lies over or beside it */
const REGIONS = ['.de-bar', '.de-ebar-host', '.de-outline', '.de-src-pane', '.de-main', '.de-find', '.de-cm-panel', '.de-tab-bar', '.de-zoom']

function focusRegion(root: Element, region: Element): boolean {
  if (region.matches('.de-main')) return focusDocument(root, region)
  const controls = controlsIn(region).filter((x) => x.tabIndex >= 0)
  // (in the source pane the text, not the buttons over it)
  const to = controls.find((x) => x.matches('[aria-selected="true"], textarea')) ?? controls[0]
  to?.focus({ preventScroll: true })
  return !!to && activeIn(to) === to
}

const regionsOf = (root: Element) => REGIONS.flatMap((q) => [...root.querySelectorAll(q)].slice(0, 1))

/**
 * The keyboard goes to the part after (before) the one that has it. With `round`, past the last one comes the first
 * again; without, false past the first and the last one.
 */
export function cycleRegion(root: Element, back: boolean, from = activeIn(root), round = false): boolean {
  const regions = regionsOf(root)
  // (the narrowest part around the focus: the find bar is inside the document's, the zoom inside the row of the sheet tabs)
  const own = regions.filter((r) => !!from && r.contains(from))
  const here = own.find((r) => !own.some((o) => o !== r && r.contains(o))) ?? root.querySelector('.de-main')
  const at = regions.indexOf(here!)
  const d = back ? -1 : 1
  for (let n = 1; n <= regions.length; n++) {
    let i = at + d * n
    if (round) i = ((i % regions.length) + regions.length) % regions.length
    if (i < 0 || i >= regions.length || i === at) break
    // (a part whose only controls are those of the part the keyboard is in is no step on)
    if (focusRegion(root, regions[i]) && activeIn(root) !== from) return true
  }
  return false
}

/** to the toolbar (its current control), or the title bar where there is none; false with neither */
export function focusToolbar(root: Element): boolean {
  return ['.de-ebar-host', '.de-bar'].some((q) => {
    const region = root.querySelector(q)
    return !!region && focusRegion(root, region)
  })
}

/**
 * Tab (with Shift: back) out of the document's surface `from`, which has a meaning of its own for the key: to the part
 * after it, else on from the viewer's last control. True: the key is used up here.
 */
export function leaveSurface(from: Element, back: boolean): boolean {
  const root = from.closest('.de-root')
  if (!root) return false
  if (cycleRegion(root, back, from as HTMLElement)) return true
  // nothing of the viewer on that side: the browser goes on from the viewer's end
  const all = controlsIn(root).filter((x) => x.tabIndex >= 0)
  all[back ? 0 : all.length - 1]?.focus({ preventScroll: true })
  return false
}

/** the key that goes to the toolbar: Alt+F10, and Alt+. (Ctrl+. on a Mac), which Office for the web has */
export const toolbarKey = (e: KeyPress & { shiftKey: boolean }, apple: boolean) =>
  !e.shiftKey && !e.metaKey && ((e.key === 'F10' && e.altKey && !e.ctrlKey) || (e.code === 'Period' && (apple ? e.ctrlKey && !e.altKey : e.altKey && !e.ctrlKey)))

// ---------------------------------------------------------------- Escape, then Tab

/**
 * The way out of a surface that uses Tab itself (a text, a grid, a source): after an Escape that nothing else used, Tab
 * and Shift+Tab are the browser's again. Any other key between the two, and Tab is the surface's.
 */
export class WayOut {
  private armed = false
  private since = 0

  /** an Escape was pressed that had no other use; `false` takes it back (the focus left). A press of the pointer does too */
  arm(on = true) {
    this.armed = on
    this.since = presses
  }

  /** for every key that is not that Escape: true where this one is the Tab that leaves */
  takes(e: { key: string; ctrlKey: boolean; metaKey: boolean; altKey: boolean }): boolean {
    // (Shift on its way to Shift+Tab is no key of its own)
    if (e.key === 'Shift') return false
    const was = this.armed && this.since === presses
    this.armed = false
    return was && e.key === 'Tab' && !e.ctrlKey && !e.metaKey && !e.altKey
  }
}
