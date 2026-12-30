/**
 * What a key press means as a shortcut, in one place: which modifier is the platform's command key, which letter the
 * key stands for whatever the keyboard layout, and how a shortcut is written in labels.
 */

/** macOS, iPadOS, iOS: Cmd is the command key, Ctrl+letter belongs to the system's text keys. (Read when asked: no `navigator` on a server.) */
export const isApple = () => typeof navigator !== 'undefined' && /Mac|iPhone|iPad|iPod/.test(navigator.platform)

/** what is read of a key press, so that DOM and React events both fit */
export interface KeyPress {
  key: string
  code: string
  ctrlKey: boolean
  metaKey: boolean
  altKey: boolean
  getModifierState?(key: 'AltGraph'): boolean
}

const ALNUM = /^[a-z0-9]$/i
const NON_LATIN = /^[\p{sc=Cyrillic}\p{sc=Greek}\p{sc=Hebrew}\p{sc=Arabic}\p{sc=Armenian}\p{sc=Georgian}\p{sc=Thai}\p{sc=Devanagari}\p{sc=Bengali}\p{sc=Tamil}\p{sc=Hangul}]$/u
// what the digit keys type by themselves on layouts that need Shift for the digits (French, Belgian, Czech, Slovak, Lithuanian)
const DIGIT_ROW = '&é"\'(-§è!_çà+ěščřžýáíľťąęėįųū'

/**
 * AltGr: the press types a character, it is no command. Windows sends it as Ctrl+Alt, and a browser may or may not
 * report `AltGraph` with it. Without that, Ctrl+Alt is told apart by `key`, which holds what the press types: a layout
 * without AltGr (US) gives the key's own letter or digit for Ctrl+Alt+M or Ctrl+Alt+1, a non-Latin one a letter of its
 * script, a French one `&`, `é`… on the digit keys. Anything else (`#`, `@`, `µ`, `²`, `{`, `ą`, a dead key) was typed
 * with AltGr.
 */
function altGr(e: KeyPress) {
  if (e.getModifierState?.('AltGraph')) return true
  if (!e.ctrlKey || !e.altKey) return false
  if (e.key === 'Dead') return true
  // (a named key, `Enter`, types nothing)
  if ([...e.key].length !== 1 || ALNUM.test(e.key) || NON_LATIN.test(e.key)) return false
  return !(/^Digit\d$/.test(e.code) && DIGIT_ROW.includes(e.key))
}

/**
 * The platform's command modifier is down for a shortcut: Cmd on Apple platforms; elsewhere Ctrl (or the Meta key),
 * unless the press is AltGr's.
 */
export function cmd(e: KeyPress): boolean {
  if (isApple()) return e.metaKey
  return (e.ctrlKey || e.metaKey) && !altGr(e)
}

/**
 * The letter or digit of a shortcut, lower case, whatever the layout: what the key types when that is a Latin letter or
 * a digit (so Ctrl+Z is the key labelled Z on AZERTY, QWERTZ and Dvorak), else what is printed at its place on a US
 * keyboard (Ctrl+я on a Russian one is Ctrl+Z). Any other key is itself.
 */
export function keyOf(e: Pick<KeyPress, 'key' | 'code'>): string {
  if (ALNUM.test(e.key)) return e.key.toLowerCase()
  const at = /^(?:Key([A-Z])|Digit(\d))$/.exec(e.code)
  if (at?.[2]) return at[2]
  // (punctuation of a Latin layout where US has a letter, as `,` on AZERTY, is not that letter)
  if (at?.[1] && !/^[!-~]$/.test(e.key)) return at[1].toLowerCase()
  return e.key
}

const US_SIGNS: Record<string, string> = { BracketLeft: '[', BracketRight: ']' }

/** `keyOf`, and for `[` and `]` too the key at their place where it types a letter of another script (`х`, `ъ`) */
export const usSign = (e: Pick<KeyPress, 'key' | 'code'>): string => (NON_LATIN.test(e.key) && US_SIGNS[e.code]) || keyOf(e)

/** F4 on its own: Repeat (with Alt or Ctrl it is the window's) */
export const repeatKey = (e: KeyPress & { shiftKey: boolean }) => e.key === 'F4' && !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey

const APPLE_NAMES: Record<string, string> = { mod: '⌘', ctrl: '⌃', shift: '⇧', alt: '⌥' }

/**
 * a shortcut as labels write it: `mod+shift+x` is `⌘⇧X` on Apple platforms, `Ctrl+Shift+X` elsewhere, with the names
 * the keys have in the language of `t` (`Strg+Umschalt+X`); English without it
 */
export function shortcut(keys: string, t?: { keys: Record<string, string> }): string {
  const apple = isApple()
  return keys
    .split('+')
    .map((k) => {
      const name = k === 'mod' ? 'ctrl' : k
      return (apple ? APPLE_NAMES[k] : undefined) ?? t?.keys[name] ?? name[0].toUpperCase() + name.slice(1)
    })
    .join(apple ? '' : '+')
}
