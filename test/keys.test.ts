import { afterEach, describe, expect, test } from 'bun:test'
import { en } from '../src/react/strings/en'
import { de } from '../src/react/strings/de'
import { cmd, keyOf, shortcut, type KeyPress } from '../src/react/common/keys'

const own = Object.getOwnPropertyDescriptor(navigator, 'platform')
const on = (platform: 'Win32' | 'MacIntel' | 'Linux x86_64') => Object.defineProperty(navigator, 'platform', { value: platform, configurable: true })
afterEach(() => {
  if (own) Object.defineProperty(navigator, 'platform', own)
  else delete (navigator as { platform?: string }).platform
})

/** `mods`: any of `ctrl alt meta graph` */
const press = (key: string, code: string, mods: string): KeyPress => ({
  key,
  code,
  ctrlKey: mods.includes('ctrl'),
  altKey: mods.includes('alt'),
  metaKey: mods.includes('meta'),
  getModifierState: () => mods.includes('graph'),
})

/** [what is pressed, key, code, modifiers, is a command, the shortcut's letter or digit] */
type Row = [string, string, string, string, boolean, string]

const WINDOWS: Row[] = [
  // AltGr types a character: no command, with or without `AltGraph` being reported
  ['French AltGr+3', '#', 'Digit3', 'ctrl alt', false, '3'],
  ['French AltGr+3, AltGraph reported', '#', 'Digit3', 'ctrl alt graph', false, '3'],
  ['French AltGr+0', '@', 'Digit0', 'ctrl alt', false, '0'],
  ['French AltGr+4', '{', 'Digit4', 'ctrl alt', false, '4'],
  ['French AltGr+2, a dead key', 'Dead', 'Digit2', 'ctrl alt', false, '2'],
  ['German AltGr+2', '²', 'Digit2', 'ctrl alt', false, '2'],
  ['German AltGr+Q', '@', 'KeyQ', 'ctrl alt', false, '@'],
  ['German AltGr+M', 'µ', 'KeyM', 'ctrl alt', false, 'm'],
  ['German AltGr+ß', '\\', 'Minus', 'ctrl alt', false, '\\'],
  ['Polish AltGr+A', 'ą', 'KeyA', 'ctrl alt', false, 'a'],
  ['Firefox AltGr: AltGraph alone', '#', 'Digit3', 'graph', false, '3'],
  // the real Ctrl+Alt shortcuts
  ['US Ctrl+Alt+M', 'm', 'KeyM', 'ctrl alt', true, 'm'],
  ['US Ctrl+Alt+1', '1', 'Digit1', 'ctrl alt', true, '1'],
  ['US Ctrl+Alt+F', 'f', 'KeyF', 'ctrl alt', true, 'f'],
  ['French Ctrl+Alt+1', '&', 'Digit1', 'ctrl alt', true, '1'],
  ['French Ctrl+Alt+3', '"', 'Digit3', 'ctrl alt', true, '3'],
  ['Czech Ctrl+Alt+2', 'ě', 'Digit2', 'ctrl alt', true, '2'],
  ['Lithuanian Ctrl+Alt+1', 'ą', 'Digit1', 'ctrl alt', true, '1'],
  ['Russian Ctrl+Alt+M', 'ь', 'KeyM', 'ctrl alt', true, 'm'],
  // the letter, whatever the layout
  ['US Ctrl+Z', 'z', 'KeyZ', 'ctrl', true, 'z'],
  ['US Ctrl+Shift+Z', 'Z', 'KeyZ', 'ctrl', true, 'z'],
  ['German Ctrl+Z (the key labelled Z)', 'z', 'KeyY', 'ctrl', true, 'z'],
  ['French Ctrl+A', 'a', 'KeyQ', 'ctrl', true, 'a'],
  ['French Ctrl+, is not Ctrl+M', ',', 'KeyM', 'ctrl', true, ','],
  ['Russian Ctrl+Z', 'я', 'KeyZ', 'ctrl', true, 'z'],
  ['Russian Ctrl+S', 'ы', 'KeyS', 'ctrl', true, 's'],
  ['Greek Ctrl+A', 'α', 'KeyA', 'ctrl', true, 'a'],
  ['Hebrew Ctrl+F', 'כ', 'KeyF', 'ctrl', true, 'f'],
  ['Arabic Ctrl+B', 'لا', 'KeyB', 'ctrl', true, 'b'],
  ['Thai Ctrl+K', 'า', 'KeyK', 'ctrl', true, 'k'],
  ['Ctrl+\\', '\\', 'Backslash', 'ctrl', true, '\\'],
  ['the Meta key, as before', 'b', 'KeyB', 'meta', true, 'b'],
  ['B alone', 'b', 'KeyB', '', false, 'b'],
  ['an arrow', 'ArrowUp', 'ArrowUp', 'ctrl', true, 'ArrowUp'],
]

const MAC: Row[] = [
  ['Cmd+B', 'b', 'KeyB', 'meta', true, 'b'],
  ['Ctrl+A, a text key', 'a', 'KeyA', 'ctrl', false, 'a'],
  ['Ctrl+B, a text key', 'b', 'KeyB', 'ctrl', false, 'b'],
  ['Ctrl+K, a text key', 'k', 'KeyK', 'ctrl', false, 'k'],
  ['Cmd+Option+M', 'µ', 'KeyM', 'meta alt', true, 'm'],
  ['Cmd+Option+1', '¡', 'Digit1', 'meta alt', true, '1'],
  ['Russian Cmd+Z', 'я', 'KeyZ', 'meta', true, 'z'],
]

for (const [platform, rows] of [['Win32', WINDOWS], ['Linux x86_64', WINDOWS], ['MacIntel', MAC]] as const) {
  describe(platform, () => {
    test.each(rows)('%s', (_, key, code, mods, isCommand, letter) => {
      on(platform)
      const e = press(key, code, mods)
      expect([cmd(e), keyOf(e)]).toEqual([isCommand, letter])
    })
  })
}

test('labels are written as the platform writes them', () => {
  const all = (t = en) => ['mod+b', 'mod+shift+l', 'mod+alt+1', 'mod+enter', 'shift+tab', 'alt+↓', 'ctrl+m'].map((k) => shortcut(k, t))
  on('Win32')
  expect(all()).toEqual(['Ctrl+B', 'Ctrl+Shift+L', 'Ctrl+Alt+1', 'Ctrl+Enter', 'Shift+Tab', 'Alt+↓', 'Ctrl+M'])
  // (as they stand on a German keyboard: #378)
  expect(all(de)).toEqual(['Strg+B', 'Strg+Umschalt+L', 'Strg+Alt+1', 'Strg+Eingabe', 'Umschalt+Tab', 'Alt+↓', 'Strg+M'])
  on('MacIntel')
  expect(all()).toEqual(['⌘B', '⌘⇧L', '⌘⌥1', '⌘Enter', '⇧Tab', '⌥↓', '⌃M'])
  expect(all(de)).toEqual(['⌘B', '⌘⇧L', '⌘⌥1', '⌘Eingabe', '⇧Tab', '⌥↓', '⌃M'])
})
