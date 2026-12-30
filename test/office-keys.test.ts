import { afterEach, describe, expect, test } from 'bun:test'
import { textCommand } from '../src/react/edit/text-keys'
import { sheetCommand } from '../src/react/xlsx/sheet-keys'

const own = Object.getOwnPropertyDescriptor(navigator, 'platform')
const on = (platform: 'Win32' | 'MacIntel') => Object.defineProperty(navigator, 'platform', { value: platform, configurable: true })
afterEach(() => {
  if (own) Object.defineProperty(navigator, 'platform', own)
  else delete (navigator as { platform?: string }).platform
})
/** `mods`: any of `ctrl shift alt meta graph` */
const press = (key: string, code: string, mods: string) => ({
  key,
  code,
  ctrlKey: mods.includes('ctrl'),
  altKey: mods.includes('alt'),
  metaKey: mods.includes('meta'),
  shiftKey: mods.includes('shift'),
  getModifierState: () => mods.includes('graph'),
})
type Row = [string, string, string, string, unknown]

const TEXT_WINDOWS: Row[] = [
  ['Ctrl+H', 'h', 'KeyH', 'ctrl', 'replace'],
  ['Ctrl+L', 'l', 'KeyL', 'ctrl', 'left'],
  ['Ctrl+E', 'e', 'KeyE', 'ctrl', 'center'],
  ['Ctrl+R', 'r', 'KeyR', 'ctrl', 'right'],
  ['Ctrl+J', 'j', 'KeyJ', 'ctrl', 'justify'],
  ['Ctrl+D', 'd', 'KeyD', 'ctrl', 'font'],
  ['Ctrl+1', '1', 'Digit1', 'ctrl', 'single'],
  ['Ctrl+2', '2', 'Digit2', 'ctrl', 'double'],
  ['Ctrl+5', '5', 'Digit5', 'ctrl', 'oneAndHalf'],
  ['Ctrl+M', 'm', 'KeyM', 'ctrl', 'indent'],
  ['Ctrl+Shift+M', 'M', 'KeyM', 'ctrl shift', 'outdent'],
  ['Ctrl+Shift+N', 'N', 'KeyN', 'ctrl shift', 'normal'],
  ['Ctrl+Shift+L', 'L', 'KeyL', 'ctrl shift', 'bullets'],
  ['Ctrl+]', ']', 'BracketRight', 'ctrl', 'larger'],
  ['Ctrl+[', '[', 'BracketLeft', 'ctrl', 'smaller'],
  ['Ctrl+=', '=', 'Equal', 'ctrl', 'sub'],
  ['Ctrl+Shift+=', '+', 'Equal', 'ctrl shift', 'sup'],
  ['Ctrl+Space', ' ', 'Space', 'ctrl', 'clear'],
  ['Ctrl+Shift+Space', ' ', 'Space', 'ctrl shift', 'nbsp'],
  ['Ctrl+Shift+-', '_', 'Minus', 'ctrl shift', 'nbHyphen'],
  ['Ctrl+Shift+C', 'C', 'KeyC', 'ctrl shift', 'copyFormat'],
  ['Ctrl+Alt+C', 'c', 'KeyC', 'ctrl alt', 'copyFormat'],
  ['Ctrl+Alt+V', 'v', 'KeyV', 'ctrl alt', 'pasteFormat'],
  // other layouts
  ['Russian Ctrl+R', 'к', 'KeyR', 'ctrl', 'right'],
  ['Russian Ctrl+]', 'ъ', 'BracketRight', 'ctrl', 'larger'],
  ['French Ctrl+1', '&', 'Digit1', 'ctrl', 'single'],
  ['German Ctrl+Shift+-', '_', 'Slash', 'ctrl shift', 'nbHyphen'],
  ['Dvorak Ctrl+R (the key labelled R)', 'r', 'KeyO', 'ctrl', 'right'],
  // left alone
  ['Ctrl+Shift+V pastes the text alone', 'V', 'KeyV', 'ctrl shift', undefined],
  ['Ctrl+Shift+R, reload', 'R', 'KeyR', 'ctrl shift', undefined],
  ['Ctrl+Alt+R', 'r', 'KeyR', 'ctrl alt', undefined],
  ['Ctrl+Alt+Shift+C', 'C', 'KeyC', 'ctrl alt shift', undefined],
  ['Windows key and R', 'r', 'KeyR', 'meta', undefined],
  ['Ctrl+Windows key and R', 'r', 'KeyR', 'ctrl meta', undefined],
  ['Ctrl+- and Ctrl+0, the zoom', '-', 'Minus', 'ctrl', undefined],
  ['Ctrl+0', '0', 'Digit0', 'ctrl', undefined],
  ['Ctrl+1 of the number pad', '1', 'Numpad1', 'ctrl', undefined],
  ['Ctrl++ of a German keyboard, the zoom', '+', 'BracketRight', 'ctrl', undefined],
  ['Polish AltGr+C types ć', 'ć', 'KeyC', 'ctrl alt', undefined],
  ['AltGr+V, reported', 'v', 'KeyV', 'ctrl alt graph', undefined],
  ['German AltGr+9 types ]', ']', 'Digit9', 'ctrl alt', undefined],
  ['R alone', 'r', 'KeyR', '', undefined],
  ['Ctrl+constructor is no key', 'toString', '', 'ctrl', undefined],
]
const TEXT_MAC: Row[] = [
  ['Cmd+R', 'r', 'KeyR', 'meta', 'right'],
  ['Cmd+E', 'e', 'KeyE', 'meta', 'center'],
  ['Ctrl+E, a text key', 'e', 'KeyE', 'ctrl', undefined],
  ['Ctrl+D, a text key', 'd', 'KeyD', 'ctrl', undefined],
  ['Ctrl+H, Replace', 'h', 'KeyH', 'ctrl', 'replace'],
  ['Cmd+M, the window', 'm', 'KeyM', 'meta', undefined],
  ['Ctrl+Shift+M', 'M', 'KeyM', 'ctrl shift', 'indent'],
  ['Cmd+Shift+M', 'm', 'KeyM', 'meta shift', 'outdent'],
  ['Cmd+[', '[', 'BracketLeft', 'meta', 'smaller'],
  ['Cmd+=', '=', 'Equal', 'meta', 'sub'],
  ['Cmd+Shift+=', '=', 'Equal', 'meta shift', 'sup'],
  ['Cmd+Shift+-', '-', 'Minus', 'meta shift', 'nbHyphen'],
  ['Cmd+Option+C', 'ç', 'KeyC', 'meta alt', 'copyFormat'],
  ['Cmd+Space, the system', ' ', 'Space', 'meta', undefined],
  ['Ctrl+Space, the system', ' ', 'Space', 'ctrl', undefined],
  ['Ctrl+Cmd+R', 'r', 'KeyR', 'ctrl meta', undefined],
]

describe.each([['Win32', TEXT_WINDOWS], ['MacIntel', TEXT_MAC]] as const)('#444 keys of Word, %s', (platform, rows) => {
  test.each(rows.map(([name, key, code, mods, is]) => ({ name, key, code, mods, is })))('$name', ({ key, code, mods, is }) => {
    on(platform)
    expect(textCommand(press(key, code, mods))).toBe(is as never)
  })
})

/** the last one: what is selected */
const SHEET: [...Row, string?][] = [
  ['Ctrl+Shift+1', '!', 'Digit1', 'ctrl shift', { numFmt: '#,##0.00' }],
  ['Ctrl+Shift+4', '$', 'Digit4', 'ctrl shift', { numFmt: '"$"#,##0.00' }],
  ['Ctrl+Shift+5', '%', 'Digit5', 'ctrl shift', { numFmt: '0%' }],
  ['Ctrl+Shift+~', '~', 'Backquote', 'ctrl shift', { numFmt: 'General' }],
  ['French Ctrl+Shift+5', '5', 'Digit5', 'ctrl shift', { numFmt: '0%' }],
  ['Ctrl+9', '9', 'Digit9', 'ctrl', { rows: 'hideRows' }],
  ['Ctrl+Shift+9', '(', 'Digit9', 'ctrl shift', { rows: 'unhideRows' }],
  ['Ctrl+0', '0', 'Digit0', 'ctrl', { rows: 'hideCols' }],
  ['Ctrl+Shift+0', ')', 'Digit0', 'ctrl shift', { rows: 'unhideCols' }],
  ['Ctrl+- on cells, the zoom', '-', 'Minus', 'ctrl', undefined],
  ['Ctrl+- on rows', '-', 'Minus', 'ctrl', { rows: 'delRow' }, 'row'],
  ['Ctrl+- on columns', '-', 'NumpadSubtract', 'ctrl', { rows: 'delCol' }, 'col'],
  ['Ctrl+- on the whole sheet', '-', 'Minus', 'ctrl', undefined, 'all'],
  ['Ctrl+Shift+= on rows', '+', 'Equal', 'ctrl shift', { rows: 'rowAbove' }, 'row'],
  ['Ctrl++ on columns', '+', 'NumpadAdd', 'ctrl', { rows: 'colLeft' }, 'col'],
  ['Shift+F11', 'F11', 'F11', 'shift', { do: 'addSheet' }],
  ['F11, full screen', 'F11', 'F11', '', undefined],
  ['Ctrl+Backspace', 'Backspace', 'Backspace', 'ctrl', { do: 'showActive' }],
  ['Backspace', 'Backspace', 'Backspace', '', undefined],
  ['Alt+PageDown', 'PageDown', 'PageDown', 'alt', { do: 'screenRight' }],
  ['Alt+PageUp', 'PageUp', 'PageUp', 'alt', { do: 'screenLeft' }],
  ['PageDown', 'PageDown', 'PageDown', '', undefined],
  ['Ctrl+1, Format cells', '1', 'Digit1', 'ctrl', { do: 'formatCells' }],
  ['Ctrl+`, show formulas', '`', 'Backquote', 'ctrl', { do: 'showFormulas' }],
  ['Ctrl+9 of the number pad', '9', 'Numpad9', 'ctrl', undefined],
  ['AltGr+9', ']', 'Digit9', 'ctrl alt', undefined],
  ['Cmd+Shift+4, a picture of the screen', '$', 'Digit4', 'meta shift', undefined],
  ['Cmd+0, the zoom', '0', 'Digit0', 'meta', undefined],
]
describe.each(['Win32', 'MacIntel'] as const)('#444 keys of Excel, %s', (platform) => {
  test.each(SHEET.map(([name, key, code, mods, is, whole]) => ({ name, key, code, mods, is, whole })))('$name', ({ key, code, mods, is, whole }) => {
    on(platform)
    expect(sheetCommand(press(key, code, mods), whole)).toEqual(is as never)
  })
})
