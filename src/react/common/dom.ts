/**
 * The document and the window an element is in. Not always those of this script: a host may move `<office-viewer>` into a
 * frame of its page, where selections, events and sizes are that frame's, and elements made there are no instances of
 * the classes here.
 */

export const docOf = (el: Node | null | undefined): Document => el?.ownerDocument ?? document
export const winOf = (el: Node | null | undefined): Window & typeof globalThis => docOf(el).defaultView ?? window

/** instead of `instanceof Element` and `instanceof ShadowRoot`, which are of one window */
export const isElement = (x: unknown): x is Element => (x as Node | null)?.nodeType === 1
export const isShadow = (x: Node): x is ShadowRoot => x.nodeType === 11 && 'host' in x

/** observes in the window of `el`: an observer of another one is told of its sizes out of step, and complains of a loop */
export const sizeObserver = (el: Element, seen: ResizeObserverCallback): ResizeObserver => new (winOf(el).ResizeObserver)(seen)

/** the element that has the keyboard, in a frame of the script's page too, where its document only names the frame */
export function focused(): Element | null {
  let el = document.activeElement
  for (let inner: Element | null | undefined; (inner = (el as HTMLIFrameElement | null)?.contentDocument?.activeElement); ) el = inner
  return el
}

/** the selection of the document as the shadow root `rn` sees into it */
const composed = (s: Selection | null, rn: ShadowRoot): StaticRange | undefined =>
  (s as (Selection & { getComposedRanges?: (o: { shadowRoots: ShadowRoot[] }) => StaticRange[] }) | null)?.getComposedRanges?.({ shadowRoots: [rn] })[0]

/**
 * The selection, its nodes those inside the shadow root containing `node` when there is one (web component embeds).
 * Whatever is read of the selection is read through this: the document's own only names nodes outside that root.
 */
export function getSel(node: Node): Selection | null {
  const rn = node.getRootNode() as (ShadowRoot & { getSelection?: () => Selection | null }) | Document
  const doc = docOf(node)
  if (!isShadow(rn)) return doc.getSelection()
  if (typeof rn.getSelection === 'function') {
    const own = rn.getSelection()
    // (Chrome keeps a shadow root's selection object with the window it was first asked in: once the host has moved the
    // element into another document it says nothing, while the document's has a range in this root)
    const at = !own?.rangeCount && composed(doc.getSelection(), rn)
    if (!at || !rn.contains(at.startContainer)) return own
  }
  const s = doc.getSelection()
  // Safari, and that case of Chrome: the ends it names are outside the root, the composed range has those inside
  if (!s?.anchorNode || rn.contains(s.anchorNode)) return s
  const at = composed(s, rn)
  return at && rn.contains(at.startContainer) ? seenIn(s, rn) : s
}

/** the document's selection `s`, read by its composed range in `rn` (anew each time: it moves); its methods are its own */
function seenIn(s: Selection, rn: ShadowRoot): Selection {
  const end = (focus: boolean): [Node | null, number] => {
    const r = composed(s, rn)
    if (!r) return [null, 0]
    // (a range is in the order of the page: where the selection was made backwards, the browser says so)
    const last = focus !== ((s as Selection & { direction?: string }).direction === 'backward')
    return last ? [r.endContainer, r.endOffset] : [r.startContainer, r.startOffset]
  }
  return new Proxy(s, {
    get(t, key) {
      if (key === 'anchorNode') return end(false)[0]
      if (key === 'anchorOffset') return end(false)[1]
      if (key === 'focusNode') return end(true)[0]
      if (key === 'focusOffset') return end(true)[1]
      if (key === 'isCollapsed') return composed(t, rn)?.collapsed ?? true
      if (key === 'getRangeAt')
        return (i: number) => {
          const r = composed(t, rn)
          if (!r) return t.getRangeAt(i)
          const range = rn.ownerDocument.createRange()
          range.setStart(r.startContainer, r.startOffset)
          range.setEnd(r.endContainer, r.endOffset)
          return range
        }
      const value = Reflect.get(t, key) as unknown
      return typeof value === 'function' ? value.bind(t) : value
    },
  })
}
