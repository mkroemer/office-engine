/**
 * Text encodings of files that declare none. Old Excel for Vietnamese Windows saves CSV as Windows-1258, which
 * Windows-1252 (the fallback for bytes that are not UTF-8) reads as `NguyêÞn Vãn Ðýìc`.
 */

/** the tone marks (combining grave, acute, tilde, hook above, dot below) */
const TONE = /[\u0300\u0301\u0303\u0309\u0323]/g
/** the vowels Windows-1258 has without a mark: a e i o u y â ê ô ă ơ ư */
const VOWEL = /[aeiouy\u00e2\u00ea\u00f4\u0103\u01a1\u01b0]/i
/**
 * A letter and its mark no other language writes: a vowel only Vietnamese has under one (`êÞ`, `ýò` in Windows-1252),
 * or a mark whose byte is a capital letter after a small one (`iÌ`, `aÒ`, `aÞ`).
 */
const SURE = /[^\x00-\x7f][\u0300\u0301\u0303\u0309\u0323]|[aeiouy][\u0300\u0303\u0309]/
/**
 * A Vietnamese syllable with its mark (T) after a, e, i, o, u or y: `cụ`, `hoạt`, `quý`. Spelling tells it from Italian:
 * c, g and ng are ch / k, gh / gi and ngh before e and i (so `ciò` and `giò` are none), and a mark is not at the end of
 * two vowels like `uiò`, nor after `sp` or `cr`. `Può` is left out by name: no word begins with p and u.
 */
const SYLLABLE = new RegExp(
  '^(?:[bdhklmnrstvx\u0111]|[ckt]h|tr|nh|ngh|qu|gi|gh|ph|p(?!u)|c(?![eiy])|n?g(?![ey]|i[\u0309\u0323]))?(?:aT[iouy]?|eTo?|iT[au]?|oT[aei]?|uT[aiy]?|yT|oaT[iy]?|oeT|ooT|uyTu?)(?:ch|c|nh|ng|n|m|p|t)?$'.replace(/T/g, '[\u0300\u0301\u0303\u0309\u0323]'),
  'i',
)
const LETTER = /[\p{L}\p{M}]/u
/** the longest syllable has 8 characters in Windows-1258: `nghiêÞng` is `nghiêng` and a mark */
const LONGEST = 8

/** the word around a mark at `i`, cut where it is longer than any syllable */
function wordAt(t: string, i: number): string {
  let from = i
  let to = i + 1
  while (from > 0 && i - from <= LONGEST && LETTER.test(t[from - 1])) from--
  while (to < t.length && to - i <= LONGEST && LETTER.test(t[to])) to++
  return t.slice(from, to)
}

/**
 * Whether bytes that are not UTF-8 are Windows-1258 (Vietnamese). Read as such, the text has tone marks (combining
 * U+0300 / 0301 / 0303 / 0309 / 0323) after vowels, and in Windows-1252 their bytes are Ì ì Þ Ò ò. Italian and Catalan
 * have ò and ì after vowels too (`può`, `iniziò`, `costituì`, `biòleg`), so such a mark counts only in what can be a
 * Vietnamese word. All other marks, those after consonants among them (`però`), speak against it.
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
  let sure = 0
  let fits = 0
  let marks = 0
  for (const m of t.matchAll(TONE)) {
    marks++
    const i = m.index
    if (!i || !VOWEL.test(t[i - 1])) continue
    if (SURE.test(t.slice(i - 1, i + 1))) sure++
    else if (SYLLABLE.test(wordAt(t, i))) fits++
  }
  const against = marks - sure - fits
  // (`Liò`, a name, could be a word: alone it must be more than what speaks against it)
  return sure ? sure + fits >= against : fits > against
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

