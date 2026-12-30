import { cmd, isApple, usSign, type KeyPress } from '../common/keys'

/** what a key press of Word (and of PowerPoint, in the text of a slide) asks for */
export type TextCommand =
  | 'replace' | 'left' | 'center' | 'right' | 'justify'
  | 'single' | 'double' | 'oneAndHalf'
  | 'indent' | 'outdent' | 'normal' | 'bullets' | 'font'
  | 'larger' | 'smaller' | 'sub' | 'sup' | 'clear' | 'copyFormat' | 'pasteFormat'
  | 'nbsp' | 'nbHyphen' | 'case'

const PLAIN: Record<string, TextCommand> = { l: 'left', e: 'center', r: 'right', j: 'justify', d: 'font', '[': 'smaller', ']': 'larger', '=': 'sub' }
const LINES: Record<string, TextCommand> = { 1: 'single', 2: 'double', 5: 'oneAndHalf' }

/**
 * The command of a key press, by Word's own keys; undefined: not one of them. Only the exact combination: a key with a
 * modifier more is another key. A letter or sign is the one the key types (on a layout of another script the one at its
 * place on a US keyboard), so what a layout has on AltGr, as `[` on a German one, has no command there.
 */
export function textCommand(e: KeyPress & { shiftKey: boolean }): TextCommand | undefined {
  const apple = isApple()
  if (e.key === 'F3') return e.shiftKey && !e.ctrlKey && !e.metaKey && !e.altKey ? 'case' : undefined
  const k = usSign(e)
  // (Word for Mac: Replace and Indent are on Control, as Cmd+H hides the application and Cmd+M its window)
  if (apple && e.ctrlKey && !e.metaKey && !e.altKey) return !e.shiftKey && k === 'h' ? 'replace' : e.shiftKey && k === 'm' ? 'indent' : undefined
  // (the Windows key is no Ctrl, and Ctrl is no Cmd)
  if (!cmd(e) || (apple ? e.ctrlKey : e.metaKey)) return undefined
  if (e.altKey) return e.shiftKey ? undefined : k === 'c' ? 'copyFormat' : k === 'v' ? 'pasteFormat' : undefined
  if (e.shiftKey) {
    if (e.code === 'Equal' && (k === '+' || k === '=')) return 'sup'
    if (e.code === 'Space') return apple ? undefined : 'nbsp'
    return k === '_' || (e.code === 'Minus' && k === '-') ? 'nbHyphen' : k === 'l' ? 'bullets' : k === 'n' ? 'normal' : k === 'm' ? 'outdent' : k === 'c' ? 'copyFormat' : undefined
  }
  // (not the digits of the number pad)
  if (/^Digit\d$/.test(e.code)) return LINES[k]
  if (!apple) {
    if (e.code === 'Space') return 'clear'
    if (k === 'h') return 'replace'
    if (k === 'm') return 'indent'
  }
  return Object.hasOwn(PLAIN, k) ? PLAIN[k] : undefined
}
