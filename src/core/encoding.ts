/**
 * Text encodings of files that declare none. Old Excel for Vietnamese Windows saves CSV as Windows-1258, which
 * Windows-1252 (the fallback for bytes that are not UTF-8) reads as `NguyêÞn Vãn Ðýìc`.
 */

/** the tone marks (combining grave, acute, tilde, hook above, dot below) */
const TONE = /[\u0300\u0301\u0303\u0309\u0323]/g
/** a tone mark right after a vowel (the base letters Windows-1258 has: a e i o u y â ê ô ă ơ ư) */
const PAIR = /[aeiouyAEIOUY\u00e2\u00ea\u00f4\u00c2\u00ca\u00d4\u0103\u0102\u01a1\u01a0\u01b0\u01af][\u0300\u0301\u0303\u0309\u0323]/g
/**
 * Whether bytes that are not UTF-8 are Windows-1258 (Vietnamese): read as such, the text has tone marks (combining
 * U+0300 / 0301 / 0303 / 0309 / 0323) after vowels, and no more of them after anything else. Other languages' text
 * read this way has none after vowels: Italian ì / ò come after consonants, Portuguese ã / õ and Icelandic ð / þ
 * are single letters.
 */
export function isWindows1258(b: Uint8Array): boolean {
  // only high bytes matter, and a sample tells: the file is read whole where it is small
  const sample = b.length > 1 << 22 ? b.subarray(0, 1 << 22) : b
  let t: string
  try {
    t = new TextDecoder('windows-1258').decode(sample)
  } catch {
    return false
  }
  const pairs = t.match(PAIR)?.length ?? 0
  if (!pairs) return false
  const marks = t.match(TONE)?.length ?? 0
  // marks after something else than a vowel: not Vietnamese
  if (marks - pairs > pairs) return false
  return true
}

/** the label `TextDecoder` knows it by, or null for a label it does not know */
export function knownEncoding(label: string): string | null {
  try {
    return new TextDecoder(label.trim()).encoding
  } catch {
    return null
  }
}

/** Windows-1258 puts a letter and its tone mark apart (a + U+0301): the text is composed */
export const composes = (encoding: string) => encoding === 'windows-1258'

/** warning shown when a mostly UTF-8 file has invalid bytes decoded as U+FFFD */
export const UTF8_REPLACEMENT_WARNING = 'Some characters could not be read as UTF-8 and were replaced with \uFFFD.'

/** counts valid multi-byte UTF-8 sequences and invalid non-ASCII bytes in `b` */
export function utf8Stats(b: Uint8Array): { valid: number; bad: number } {
  let valid = 0
  let bad = 0
  const n = b.length
  for (let i = 0; i < n; ) {
    const c = b[i]
    if (c < 0x80) {
      i++
      continue
    }
    if (c >= 0xc2 && c <= 0xdf) {
      if (i + 1 < n && (b[i + 1] & 0xc0) === 0x80) {
        valid++
        i += 2
        continue
      }
    } else if (c >= 0xe0 && c <= 0xef) {
      if (i + 2 < n && (b[i + 2] & 0xc0) === 0x80) {
        const c1 = b[i + 1]
        if (c === 0xe0 ? c1 >= 0xa0 && c1 <= 0xbf : c === 0xed ? c1 >= 0x80 && c1 <= 0x9f : (c1 & 0xc0) === 0x80) {
          valid++
          i += 3
          continue
        }
      }
    } else if (c >= 0xf0 && c <= 0xf4) {
      if (i + 3 < n && (b[i + 2] & 0xc0) === 0x80 && (b[i + 3] & 0xc0) === 0x80) {
        const c1 = b[i + 1]
        if (c === 0xf0 ? c1 >= 0x90 && c1 <= 0xbf : c === 0xf4 ? c1 >= 0x80 && c1 <= 0x8f : (c1 & 0xc0) === 0x80) {
          valid++
          i += 4
          continue
        }
      }
    }
    bad++
    i++
  }
  return { valid, bad }
}

/**
 * Whether bytes that failed strict UTF-8 decoding are still UTF-8 with a few invalid bytes (rather than a single-byte
 * Windows code page): more valid multi-byte UTF-8 sequences than bad bytes.
 */
export function isMostlyUtf8(b: Uint8Array): boolean {
  const { valid, bad } = utf8Stats(b)
  return valid > 0 && valid > bad
}

