import type { Inline } from '../../core/docx/types'

/**
 * A picture of this document on the clipboard. The page shows it from a `blob:` address, which says nothing of what it
 * is, so the `<img>` carries a key: a copy that could not give the picture's bytes along is known by it, and a paste
 * says that the picture was left out (see common/copied-pictures.ts).
 */
const tokens = new WeakMap<object, string>()

/** `client`: the document open; a key made for another one is not met in it */
export function pictureKey(client: object, x: Extract<Inline, { t: 'img' }>): string {
  let token = tokens.get(client)
  if (!token) tokens.set(client, (token = Math.random().toString(36).slice(2, 10)))
  return `${token} ${JSON.stringify([x.target, x.rid, x.src, x.w, x.h, x.alt])}`
}
