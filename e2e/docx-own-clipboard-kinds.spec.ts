/** copy, paste and drag in a Markdown, a web page and an OpenDocument file */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const FILES = [
  ['t.md', Buffer.from('# Head\n\nalpha **beta** gamma\n\n- item one\n- item two\n\nlast line\n')],
  ['t.html', Buffer.from('<!doctype html><html><body><h1>Head</h1><p>alpha <b>beta</b> gamma</p><ul><li>item one</li><li>item two</li></ul><p>last line</p></body></html>')],
  ['t.odt', readFileSync(`${SAMPLES}/sample.odt`)],
] as const

const shown = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-pages [data-pa]')].map((p) => [...p.childNodes].filter((n) => !(n as Element).classList?.contains('de-marker')).map((n) => n.textContent).join('').replace(/\u200b/g, '')))
const letters = (paras: string[]) => [...paras.join('')].sort().join('')

for (const [name, body] of FILES) {
  test(`${name}: a paragraph copied and pasted, a word dragged, and Undo`, async () => {
    const v = await viewer({ src: `gen/${name}`, name, editable: true, onSave: true }, { viewport: { width: 1400, height: 1800 }, setup: (v) => v.page.route(`**/gen/${name}`, (r) => r.fulfill({ body })) })
    await v.page.locator('.de-ebar').waitFor()
    await v.page.waitForTimeout(500)
    await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    const had = await shown(v)
    const wait = () => v.page.waitForTimeout(600)
    // the paragraph with most words, whole, before the start of the last one
    const [from, last] = await v.page.evaluate(() => {
      const all = [...document.querySelectorAll('.de-pages [data-pa]')]
      const long = all.map((p, i) => [p.textContent!.split(' ').length, i]).sort((a, b) => b[0] - a[0])[0][1]
      return [long, all.length - 1]
    })
    const set = (a: number, b: number) =>
      v.page.evaluate(([a, b]) => {
        const root = document.querySelector<HTMLElement>('.de-pages')!
        const all = root.querySelectorAll('[data-pa]')
        root.focus()
        getSelection()!.setBaseAndExtent(all[a], 0, all[a], b === 0 ? 0 : all[a].childNodes.length)
      }, [a, b] as const)
    await set(from, 1)
    await wait()
    await v.page.keyboard.press('ControlOrMeta+c')
    await set(last, 0)
    await wait()
    await v.page.keyboard.press('ControlOrMeta+v')
    await wait()
    const pasted = await shown(v)
    expect(pasted.join('').length).toBeGreaterThan(had.join('').length)
    // a word of it dragged to the end
    const at = (i: number, o: number) =>
      v.page.evaluate(([i, o]) => {
        const p = document.querySelectorAll('.de-pages [data-pa]')[i]
        const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        for (let n = w.nextNode(); n; n = w.nextNode()) {
          if (n.parentElement!.closest('.de-marker') || n.textContent!.length <= o) continue
          const r = document.createRange()
          r.setStart(n, o)
          r.setEnd(n, o + 1)
          const b = r.getBoundingClientRect()
          return { x: b.left + 1, y: b.top + b.height / 2 }
        }
        throw new Error('no text')
      }, [i, o] as const)
    await set(from, 1)
    await wait()
    await v.page.evaluate((i) => document.querySelectorAll('.de-pages [data-pa]')[i].scrollIntoView({ block: 'center' }), from)
    await wait()
    const a = await at(from, 1)
    const b = await at(from - 1, 1)
    await v.page.mouse.move(a.x, a.y)
    await v.page.mouse.down()
    await v.page.waitForTimeout(300)
    await v.page.mouse.move(a.x + 6, a.y, { steps: 3 })
    await v.page.mouse.move(b.x, b.y, { steps: 8 })
    await v.page.mouse.up()
    await wait()
    const dragged = await shown(v)
    expect(dragged).not.toEqual(pasted)
    expect(letters(dragged)).toBe(letters(pasted))
    await v.page.keyboard.press('ControlOrMeta+z')
    await wait()
    expect(await shown(v)).toEqual(pasted)
    await v.page.keyboard.press('ControlOrMeta+z')
    await wait()
    expect(await shown(v)).toEqual(had)
    expect((await v.save()).bytes.length).toBeGreaterThan(0)
    expect(v.errors).toEqual([])
  })
}
