/** Symbol / Wingdings text: the characters of these fonts sit in U+F020…U+F0FF; where Unicode has the glyph, it is used instead */

// Adobe Symbol encoding, 0x20…0xFF (a space where the font has no glyph)
const SYMBOL =
  ' !∀#∃%&∋()∗+,−./0123456789:;<=>?≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_‾αβχδεφγηιϕκλμνοπθρστυϖωξψζ{|}∼ ' +
  ' '.repeat(32) +
  '€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…⏐⎯↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊〈®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪ 〉∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭ '

// the glyphs of Wingdings that have a Unicode counterpart in common use (pictograms, bullets, check marks, digits in
// circles, arrows). Those whose only counterpart is one few computers have a font for are left out: the font itself is
// more often there
const WINGDINGS: Record<number, string> = {
  0x21: '✏', 0x22: '✂', 0x23: '✁', 0x28: '☎', 0x29: '✆', 0x2a: '✉', 0x36: '⌛', 0x37: '⌨', 0x3e: '✇', 0x3f: '✍',
  0x41: '✌', 0x45: '☜', 0x46: '☞', 0x47: '☝', 0x48: '☟', 0x4a: '☺', 0x4c: '☹', 0x4e: '☠', 0x4f: '⚐',
  0x51: '✈', 0x52: '☼', 0x54: '❄', 0x56: '✞', 0x58: '✠', 0x59: '✡', 0x5a: '☪', 0x5b: '☯', 0x5c: 'ॐ', 0x5d: '☸', ...inRow(0x5e, '♈♉♊♋♌♍♎♏♐♑♒♓'),
  0x6c: '●', 0x6d: '❍', 0x6e: '■', 0x6f: '□', 0x70: '◻', 0x71: '❑', 0x72: '❒', 0x73: '⬧', 0x74: '⧫', 0x75: '◆', 0x76: '❖', 0x77: '⬥', 0x78: '⌧', 0x79: '⍓',
  0x7a: '⌘', 0x7b: '❀', 0x7c: '✿', 0x7d: '❝', 0x7e: '❞', ...inRow(0x80, '⓪➀➁➂➃➄➅➆➇➈➉⓿➊➋➌➍➎➏➐➑➒➓'), 0x9e: '·', 0x9f: '•',
  0xa1: '○', 0xa4: '◉', 0xa7: '▪', 0xa8: '◻', 0xaa: '✦', 0xab: '★', 0xac: '✶', 0xad: '✴', 0xae: '✹', 0xaf: '✵', 0xb1: '⌖', 0xb2: '⟡', 0xb3: '⌑', 0xb5: '✪', 0xb6: '✰',
  0xd5: '⌫', 0xd6: '⌦', 0xd8: '➢', 0xdf: '←', 0xe0: '➔', ...inRow(0xe1, '↑↓↖↗↙↘⬅'), 0xe8: '➔', ...inRow(0xe9, '⬆⬇⬉⬈⬋⬊⇦⇨⇧⇩⬄⇳⬁⬀⬃⬂'),
  0xfb: '✗', 0xfc: '✓', 0xfd: '☒', 0xfe: '☑',
}

// the same of the others
const WEBDINGS: Record<number, string> = { 0x33: '◄', 0x34: '►', 0x35: '▲', 0x36: '▼', 0x61: '✔', 0x63: '□', 0x67: '■', 0x6e: '●', 0x72: '✖', 0x79: '⊖', 0x98: '✯', 0xd9: '☁', 0xe8: 'Ⓟ' }
const WINGDINGS_2: Record<number, string> = {
  0x25: '✄', 0x26: '✀', 0x4f: '✗', 0x50: '✓', 0x51: '☒', 0x52: '☑', 0x54: '☒', 0x5d: '‽', ...inRow(0x69, '⓪①②③④⑤⑥⑦⑧⑨⑩⓿❶❷❸❹❺❻❼❽❾❿'),
  0x80: '☉', 0x82: '☽', 0x83: '☾', 0x85: '✝', 0x95: '⋅', 0x97: '⦁', 0x98: '●', 0x99: '○', 0x9d: '⊙', 0x9e: '⦿', 0xa1: '◾', 0xa2: '■', 0xa3: '□', 0xa8: '▣',
  0xad: '⬩', 0xae: '⬥', 0xaf: '◇', 0xb1: '◈', 0xb6: '⬪', 0xb7: '⬧', 0xb8: '◊', 0xba: '◖', 0xbb: '◗', 0xc0: '⬟', 0xc2: '⬣', 0xc3: '⬢', 0xeb: '✶', 0xf0: '✹', 0xf3: '✯', 0xf8: '※', 0xf9: '⁂',
}
const WINGDINGS_3: Record<number, string> = {
  ...inRow(0x21, '←→↑↓↖↗↙↘⇤⇥⤒⤓'), 0x31: '↔', 0x32: '↕', 0x52: '⎋', 0x53: '⌤', 0x54: '⌃', 0x55: '⌥', 0x56: '␣', 0x57: '⍽', 0x58: '⇪', ...inRow(0x66, '←→↑↓↖↗↙↘↔↕'),
  0x70: '▲', 0x71: '▼', 0x72: '△', 0x73: '▽', 0x74: '◄', 0x75: '►', 0x76: '◁', 0x77: '▷', 0x78: '◣', 0x79: '◢', 0x7a: '◤', 0x7b: '◥',
}

/** the glyphs of codes one after the other */
function inRow(from: number, glyphs: string): Record<number, string> {
  return Object.fromEntries([...glyphs].map((g, i) => [from + i, g]))
}

/** whether the font named is one whose characters are pictures */
export const isSymbolFont = (font: string | undefined): boolean => /^(symbol|webdings|wingdings( [23])?)$/i.test(font?.trim() ?? '')

/** what the character at code `c` (0x20-0xFF) of a symbol font shows as in Unicode; undefined: no counterpart here */
function glyphOf(font: string, c: number): string | undefined {
  // (the space of each is one)
  if (c === 0x20) return ' '
  const f = font.toLowerCase().trim()
  const m = f === 'symbol' ? SYMBOL[c - 0x20] : (f === 'wingdings' ? WINGDINGS : f === 'wingdings 2' ? WINGDINGS_2 : f === 'wingdings 3' ? WINGDINGS_3 : f === 'webdings' ? WEBDINGS : undefined)?.[c]
  return m === ' ' ? undefined : m
}

/**
 * `text` as it shows when its private-use characters are those of the symbol font `font`: each with a Unicode
 * counterpart becomes it, one UTF-16 unit for one, the others stay (for the font to draw). What is saved, copied from
 * the model or edited keeps the original characters.
 */
export function symbolShown(text: string, font: string): string {
  return text.replace(/[\uF020-\uF0FF]/g, (c) => glyphOf(font, c.charCodeAt(0) - 0xf000) ?? c)
}

/**
 * The other way a symbol font's characters are stored: the ordinary letters and signs typed while the font was chosen
 * (`a` of Symbol is α). `text` of a run set in `font`, each such character that shows as something else as the font's
 * code for it (U+F0xx); what has no counterpart, and what is outside U+0021 to U+00FF, stays.
 */
export function symbolTyped(text: string, font: string): string {
  return text.replace(/[\u0021-\u00ff]/g, (c) => ((glyphOf(font, c.charCodeAt(0)) ?? c) === c ? c : String.fromCharCode(0xf000 + c.charCodeAt(0))))
}

/** the codes the characters of a symbol font show as Unicode for, by font: the first of those that show alike */
const CODES = new Map<string, Map<string, string>>()

/** `text` of the symbol font `font` with each character that is one of its glyphs in Unicode as the font's code for it (U+F0xx) */
export function symbolCodes(text: string, font: string): string {
  const f = font.toLowerCase().trim()
  let codes = CODES.get(f)
  if (!codes) {
    CODES.set(f, (codes = new Map()))
    for (let c = 0xff; c > 0x20; c--) {
      const g = glyphOf(f, c)
      // (what is on a keyboard is typed as itself in a font that has letters there: Symbol)
      if (g && g > '\u007F') codes.set(g, String.fromCharCode(0xf000 + c))
    }
  }
  const map = codes
  return text.replace(/[\u0080-\uDFFF]/g, (c) => map.get(c) ?? c)
}

/**
 * `text` set in the font `font` with the characters it has no Unicode glyph for left as they are (U+F0xx, shown in the font).
 * Other fonts' text comes back unchanged.
 */
export function symbolToUnicode(text: string, font: string | undefined): string {
  const f = font?.toLowerCase().trim()
  return f === 'symbol' || f === 'wingdings' ? symbolShown(text, f) : text
}

/**
 * What the character `code` a file picks from the symbol font `font` (F061, or 61, of Symbol) shows as: its Unicode
 * counterpart, else the code in the private use area (U+F0xx: only the font has a picture for it, and no other
 * shows a letter there).
 */
export function symbolChar(font: string, code: number): string {
  const c = code >= 0xf000 ? code - 0xf000 : code
  return c >= 0x20 && c <= 0xff ? symbolShown(String.fromCharCode(0xf000 + c), font) : String.fromCharCode(code)
}
