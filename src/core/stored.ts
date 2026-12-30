/**
 * Whether the pictures of an open file are drawn as their pixels are stored. Office writes a photo's turn into the
 * document and applies no EXIF tag to what it has stored; a browser, a Markdown viewer and a mail program do apply it,
 * and so it is for a file shown as one of those (also one of Apple's apps, whose turn is the tag's), and for one
 * converted from OpenDocument, whose frames are sized for the photo as the tag turns it.
 */
import { untagged } from './picture'
import type { OpenResult } from './worker/protocol'

export const drawsStored = (info: { imported?: OpenResult['imported'] | null; from?: OpenResult['from'] | null; converted?: OpenResult['converted'] | null } | undefined) =>
  !(info?.imported || info?.from || /^od[tsp]$/.test(info?.converted ?? ''))

/** `blob` with no EXIF turn: a browser shows, and a canvas draws, the pixels as stored */
export async function storedPixels(blob: Blob): Promise<Blob> {
  if (!/^image\/(jpeg|png|webp)$/i.test(blob.type)) return blob
  const bytes = new Uint8Array(await blob.arrayBuffer())
  const out = untagged(bytes)
  return out === bytes ? blob : new Blob([out as Uint8Array<ArrayBuffer>], { type: blob.type })
}
