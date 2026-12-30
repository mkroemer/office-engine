/**
 * Whatever a person does to a document that takes tracked changes only (every key, every button of the toolbar, every
 * entry of the menus, dialogs, paste, drag): the file saved then, all its changes rejected, is the document as it was
 * (#296). What is done is drawn by lot. More of it: SEEDS=100 bun test ./e2e/docx-tracks-only.spec.ts
 */
import { expect, test } from 'bun:test'
import { Rng } from '../test/collab-fuzz-lib'
import { madeUp, PNG, rejected } from '../test/docx-tracks-only'
import { testTime, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const [FROM, SEEDS] = [Number(process.env.FROM ?? 1), Number(process.env.SEEDS ?? 3)]
const STEPS = 30

// (not Ctrl+P: the browser's own print dialog)
const KEYS = [...'abcdefghijklmnoqrstuvwxyz0123456789-=[]\\;\',./', 'Enter', 'Tab', 'Backspace', 'Delete', 'ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End', 'Space', 'Insert']
const HELD = ['', '', '', 'Shift+', 'ControlOrMeta+', 'ControlOrMeta+', 'ControlOrMeta+', 'ControlOrMeta+Shift+', 'ControlOrMeta+Shift+', 'ControlOrMeta+Alt+', 'Alt+', 'Alt+Shift+']
const HTML = [
  '<h1>Head</h1><ul><li>one</li></ul><p align="right">tail</p>',
  '<table><tr><td bgcolor="#ff0000">e</td><td>f</td></tr><tr><td><ul><li>g</li></ul></td><td>h</td></tr></table>',
  'a <b>bold</b> <a href="https://example.com">link</a>',
]

/** a place in the text shown: at a letter, or in an empty line */
async function place(v: Viewer, rng: Rng): Promise<{ x: number; y: number } | undefined> {
  const at = [rng.next(), rng.next()]
  return v.page.evaluate(([a, b]) => {
    const box = document.querySelector('.de-pages')!.parentElement!.getBoundingClientRect()
    const spots = [...document.querySelectorAll<HTMLElement>('.de-page .de-p, .de-page img')].flatMap((el) => {
      const r = el.getBoundingClientRect()
      return r.width && r.top > Math.max(box.top, 130) && r.bottom < innerHeight - 40 ? [{ el, r }] : []
    })
    const it = spots[Math.floor(a * spots.length)]
    if (!it) return undefined
    const range = document.createRange()
    range.selectNodeContents(it.el)
    const lines = [...range.getClientRects()].filter((r) => r.width > 1)
    const line = lines[Math.floor(b * 7919) % Math.max(1, lines.length)] ?? it.r
    return { x: line.left + b * line.width, y: line.top + line.height / 2 }
  }, at)
}

/** what is open beside the page is answered: a list by one of its entries, a dialog by a text and one of its buttons */
async function answer(v: Viewer, rng: Rng): Promise<string> {
  for (let i = 0; i < 2; i++) {
    const fields = v.page.locator('.de-dialog input:visible, .de-dialog textarea:visible')
    for (let k = 0; k < Math.min(3, await fields.count()); k++) await fields.nth(k).fill(rng.pick(['https://example.com', '#b', '12', ''])).catch(() => {})
    const all = v.page.locator('.de-dd-opt:not([aria-disabled=true]):not([disabled]):visible, .de-tb-pop button:not([disabled]):visible, .de-dialog button:not([disabled]):visible, .de-ctx [role=menuitem]:not([disabled]):visible')
    const n = await all.count()
    if (!n) return ''
    const it = all.nth(rng.int(n))
    const name = await it.innerText().catch(() => '')
    await it.click({ timeout: 1500 }).catch(() => {})
    if (!(await all.count())) return name
  }
  return 'answered twice'
}

const paste = (v: Viewer, html: string, picture: boolean) =>
  v.page.evaluate(
    ([html, png]) => {
      const data = new DataTransfer()
      if (png) data.items.add(new File([Uint8Array.from(atob(png), (c) => c.charCodeAt(0))], 'p.png', { type: 'image/png' }))
      else data.setData('text/html', html)
      document.activeElement?.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: data, bubbles: true, cancelable: true }))
    },
    [html, picture ? Buffer.from(PNG).toString('base64') : ''] as const,
  )

/** one thing a person does */
async function act(v: Viewer, rng: Rng): Promise<string> {
  const { page } = v
  const kind = rng.pick(['select', 'select', 'select', 'key', 'key', 'key', 'key', 'type', 'toolbar', 'toolbar', 'menu', 'menu', 'paste', 'drag', 'clipboard', 'find'] as const)
  switch (kind) {
    case 'select': {
      const [a, b] = [await place(v, rng), await place(v, rng)]
      if (!a || !b) return 'select nothing'
      const how = rng.int(5)
      if (how < 2) await page.mouse.click(a.x, a.y)
      else if (how === 2) await page.mouse.dblclick(a.x, a.y)
      else if (how === 3) await page.mouse.click(a.x, a.y, { clickCount: 3 })
      else {
        await page.mouse.click(a.x, a.y)
        await page.keyboard.down('Shift')
        await page.mouse.click(b.x, b.y)
        await page.keyboard.up('Shift')
      }
      await page.waitForTimeout(40)
      return `select ${how}`
    }
    case 'key': {
      const key = rng.pick(HELD) + rng.pick(KEYS)
      await page.keyboard.press(key)
      return `${key} ${await answer(v, rng)}`
    }
    case 'type':
      await page.keyboard.type(rng.pick(['a word', 'x', ' ']))
      return 'type'
    case 'toolbar': {
      const all = page.locator('.de-ebar button:not([disabled]):not([aria-disabled=true]):visible')
      const it = all.nth(rng.int(Math.max(1, await all.count())))
      const name = await it.getAttribute('aria-label')
      await it.click({ timeout: 1500 }).catch(() => {})
      return `button ${name} ${await answer(v, rng)}`
    }
    case 'menu': {
      const at = await place(v, rng)
      if (at) await page.mouse.click(at.x, at.y, { button: 'right' })
      const more = page.locator('.de-ctx [aria-haspopup]:not([disabled])')
      if (rng.chance(0.3) && (await more.count())) await more.first().hover({ timeout: 1000 }).catch(() => {})
      return `menu ${await answer(v, rng)}`
    }
    case 'paste': {
      const n = rng.int(HTML.length + 1)
      await paste(v, HTML[n] ?? '', n === HTML.length)
      await page.waitForTimeout(60)
      return `paste ${n}`
    }
    case 'clipboard':
      await page.keyboard.press(rng.pick(['ControlOrMeta+c', 'ControlOrMeta+x']))
      if (rng.chance(0.7)) {
        const at = await place(v, rng)
        if (at) await page.mouse.click(at.x, at.y)
      }
      await page.keyboard.press('ControlOrMeta+v')
      await page.waitForTimeout(60)
      return 'cut or copy, and paste'
    case 'drag': {
      const [from, to] = [await page.evaluate(() => {
        const s = getSelection()
        const r = s?.rangeCount && !s.isCollapsed ? [...s.getRangeAt(0).getClientRects()].find((x) => x.width > 3 && x.top > 130 && x.bottom < innerHeight - 40) : undefined
        return r ? { x: r.left + Math.min(8, r.width / 2), y: r.top + r.height / 2 } : undefined
      }), await place(v, rng)]
      if (!from || !to) return 'nothing to drag'
      await page.mouse.move(from.x, from.y)
      await page.mouse.down()
      await page.waitForTimeout(200)
      await page.mouse.move(from.x + 6, from.y, { steps: 3 })
      await page.mouse.move(to.x, to.y, { steps: 5 })
      await page.mouse.up()
      await page.waitForTimeout(60)
      return 'drag'
    }
    case 'find': {
      await page.keyboard.press('ControlOrMeta+h')
      const fields = page.locator('.de-find input:visible')
      if ((await fields.count()) < 2) return 'no replace'
      await fields.nth(0).fill(rng.pick(['a', 'e', 'cc', ' ']))
      await fields.nth(1).fill(rng.pick(['new', '']))
      const buttons = page.locator('.de-find button:not([disabled]):visible')
      for (let i = 0; i < 2; i++) await buttons.nth(rng.int(Math.max(1, await buttons.count()))).click({ timeout: 1000 }).catch(() => {})
      await page.keyboard.press('Escape')
      return 'replace'
    }
  }
}

for (let seed = FROM; seed < FROM + SEEDS; seed++)
  test(`every change made by hand is given back when all is rejected: ${seed}`, async () => {
    const rng = new Rng(seed * 31)
    const file = await madeUp(new Rng(seed))
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'case.docx', editable: true, onSave: true })
    v.page.on('filechooser', (c) => void c.setFiles({ name: 'p.png', mimeType: 'image/png', buffer: Buffer.from(PNG) }).catch(() => {}))
    v.page.on('dialog', (d) => void d.dismiss().catch(() => {}))
    await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    await v.page.locator('.de-pages[contenteditable]').waitFor()
    const steps: string[] = []
    for (let i = 0; i < STEPS; i++) {
      steps.push(await act(v, rng))
      // (what is still open would take the next key)
      if (await v.page.locator('.de-dd-pop, .de-tb-pop, .de-dialog, .de-ctx, .de-cm-draft').count()) await v.page.keyboard.press('Escape')
    }
    await v.page.waitForTimeout(150)
    const before = JSON.stringify(await rejected(file))
    const n = (await v.events('save')).length
    const save = v.barButton('Save')
    if (!(await save.isEnabled())) return
    await save.click()
    const e = await v.waitEvent('save', n + 1)
    const now = JSON.stringify(await rejected(new Blob([Buffer.from(e.b64 as string, 'base64')])))
    if (now !== before) throw new Error(`${steps.join('\n')}\nwas ${before}\nis  ${now}`)
    expect(v.errors).toEqual([])
  }, testTime(120_000))
