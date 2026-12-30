import { describe, expect, test } from 'bun:test'
import { extOf } from '../src/core/plain'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

/** events of `<office-viewer>`, in order: what a page that embeds it hears */
type Heard = [string, unknown][]

/** the fixture page's element with a sheet of one cell, and its events noted; `take`: what the page does with a saved file */
async function embedded(take: 'waitUntil' | 'preventDefault' | 'reject' | 'reasons' | 'nobody', attrs: Record<string, string> = {}) {
  const v = await viewer({}, { page: 'embed.html' })
  await v.page.locator('#wc .de-page-inner').first().waitFor()
  await v.page.evaluate(
    ([take, attrs]) => {
      const w = window as any
      const el = document.getElementById('wc') as HTMLElement & { file?: Blob }
      w.heard = []
      w.files = []
      for (const type of ['dirty', 'rename']) el.addEventListener(type, (e) => w.heard.push([type, (e as CustomEvent).detail]))
      el.addEventListener('error', (e) => w.heard.push(['error', ((e as unknown as CustomEvent).detail as Error).message]))
      el.addEventListener('save', (e) => {
        const { file, name, waitUntil } = (e as CustomEvent).detail
        w.heard.push(['save', name])
        w.late = waitUntil
        if (take !== 'nobody') w.files.push(file)
        if (take === 'preventDefault') e.preventDefault()
        if (take === 'waitUntil') waitUntil(new Promise((r) => (w.stored = r)))
        if (take === 'reject') waitUntil(Promise.reject('no room left'))
        if (take === 'reasons') waitUntil(Promise.reject(w.reason))
      })
      for (const [k, x] of Object.entries(attrs as Record<string, string>)) el.setAttribute(k, x)
      el.setAttribute('name', 'numbers.csv')
      el.setAttribute('editable', '')
      el.file = new Blob(['first,second'])
    },
    [take, { save: 'host', 'file-menu': 'true', ...attrs }] as const,
  )
  await v.page.locator('#wc .de-grid').waitFor()
  return v
}
const heard = (v: Viewer) => v.page.evaluate(() => (window as any).heard as Heard)
const edit = async (v: Viewer, text: string) => {
  await v.page.locator('#wc .de-cell', { hasText: 'first' }).first().click()
  await v.page.keyboard.type(text)
  await v.page.keyboard.press('Enter')
}
const button = (v: Viewer, name: string) => v.page.locator('#wc .de-bar button.de-mode', { hasText: new RegExp(`^${name}$`) })
/** the controller says so (its state follows with the next render) */
const saysDirty = (v: Viewer, on: boolean) => v.page.waitForFunction((on) => (document.getElementById('wc') as any).controller.snapshot().dirty === on, on)

describe('<office-viewer> and the page that embeds it (#427)', () => {
  test('save="host": the page receives the file, and it is saved when the page has stored it', async () => {
    const v = await embedded('waitUntil', { download: 'false' })
    let downloads = 0
    v.page.on('download', () => downloads++)
    await edit(v, 'changed')
    await v.page.waitForFunction(() => (window as any).heard.length === 1)
    expect(await heard(v)).toEqual([['dirty', { dirty: true }]])
    await button(v, 'Save').click()
    await v.page.waitForFunction(() => (window as any).stored)
    // not stored yet
    await v.page.waitForTimeout(100)
    await saysDirty(v, true)
    await v.page.evaluate(() => (window as any).stored())
    await v.page.waitForFunction(() => (window as any).heard.length === 3)
    expect(await heard(v)).toEqual([['dirty', { dirty: true }], ['save', 'numbers.xlsx'], ['dirty', { dirty: false }]])
    const file = await v.page.evaluate(async () => [...new Uint8Array(await (window as any).files[0].arrayBuffer())].slice(0, 2))
    expect(String.fromCharCode(...file)).toBe('PK')
    expect(downloads).toBe(0)
    // once the event is over a promise has nothing to hold up
    expect(await v.page.evaluate(() => { try { (window as any).late(Promise.resolve()) } catch (e) { return (e as Error).message } })).toContain('after the save event')
    expect(v.errors).toEqual([])
  })

  test('controller.save(): stored at once with preventDefault, an error when the page could not store it or nobody took it', async () => {
    const save = (v: Viewer) => v.page.evaluate(() => (document.getElementById('wc') as any).controller.save().then(() => 'saved', (e: Error) => e.message) as Promise<string>)
    const v = await embedded('preventDefault')
    await edit(v, 'changed')
    expect(await save(v)).toBe('saved')
    await saysDirty(v, false)
    expect(v.errors).toEqual([])

    const w = await embedded('reject')
    await edit(w, 'changed')
    expect(await save(w)).toBe('no room left')
    await saysDirty(w, true)
    await w.page.locator('#wc .de-toast', { hasText: 'no room left' }).waitFor()

    const x = await embedded('nobody')
    await edit(x, 'changed')
    const said: string[] = []
    x.page.on('console', (m) => said.push(m.text()))
    expect(await save(x)).toBe('The page did not save the file.')
    await saysDirty(x, true)
    // (why is for the one who wrote the page)
    await x.page.locator('#wc .de-toast', { hasText: 'The page did not save the file.' }).waitFor()
    expect(said.some((t) => t.includes('No listener of the save event took the file'))).toBe(true)
  })

  test('a page that could not store the file, and says why in no words: the reader gets the text of the language', async () => {
    const v = await embedded('reasons')
    await edit(v, 'changed')
    const said = await v.page.evaluate(async () => {
      const w = window as any
      const el = document.getElementById('wc') as any
      const out: unknown[] = []
      const save = async (reason: unknown) => {
        w.reason = reason
        const e = await el.controller.save().then(() => null, (e: Error) => e)
        out.push([e?.message, e === reason, e?.cause === reason])
      }
      for (const reason of [{ status: 500 }, undefined, '', new Error('')]) await save(reason)
      const own = new Error('no room left')
      await save(own)
      el.strings = { bar: { notStored: 'Nicht gespeichert.' } }
      await save({ status: 500 })
      return out
    })
    const text = 'The page did not save the file.'
    expect(said).toEqual([[text, false, true], [text, false, true], [text, false, true], [text, false, true], ['no room left', true, false], ['Nicht gespeichert.', false, true]])
    await v.page.locator('#wc .de-toast', { hasText: 'Nicht gespeichert.' }).waitFor()
    await saysDirty(v, true)
    // each failed save is an `error` of the element, too
    expect((await heard(v)).filter(([type]) => type === 'error').length).toBe(6)
  })

  test('without save="host" the file is downloaded, as before; renaming and changes are heard', async () => {
    const v = await embedded('preventDefault', { save: 'true' })
    await edit(v, 'changed')
    const [file] = await Promise.all([v.page.waitForEvent('download'), button(v, 'Save').click()])
    expect(extOf(file.suggestedFilename())).toBe('xlsx')
    await v.page.waitForFunction(() => (window as any).heard.length === 2)
    await v.page.locator('#wc .de-file').click()
    await v.page.locator('#wc .de-dd-opt', { hasText: 'Rename…' }).click()
    await v.page.locator('#wc .de-dialog input').fill('budget')
    await v.page.keyboard.press('Enter')
    await v.page.waitForFunction(() => (window as any).heard.length === 3)
    expect(await heard(v)).toEqual([['dirty', { dirty: true }], ['dirty', { dirty: false }], ['rename', { name: 'budget.xlsx' }]])
    expect(v.errors).toEqual([])
  })

  test('taken out with unsaved changes and put back later: it says that there are none any more', async () => {
    const v = await embedded('waitUntil')
    await edit(v, 'changed')
    await v.page.waitForFunction(() => (window as any).heard.length === 1)
    // moved twice in one turn: nothing is lost, nothing is said
    await v.page.evaluate(() => {
      const el = document.getElementById('wc')!
      const [a, b] = [document.createElement('div'), document.createElement('div')]
      document.body.prepend(a, b)
      a.append(el)
      b.append(el)
    })
    await v.page.locator('#wc .de-cell', { hasText: 'changed' }).first().waitFor()
    expect(await heard(v)).toHaveLength(1)
    await v.page.evaluate(async () => {
      const el = document.getElementById('wc')!
      const at = el.parentElement!
      el.remove()
      await new Promise((r) => setTimeout(r, 50))
      at.append(el)
    })
    await v.page.locator('#wc .de-cell', { hasText: 'first' }).first().waitFor()
    expect(await heard(v)).toEqual([['dirty', { dirty: true }], ['dirty', { dirty: false }]])
    expect(v.errors).toEqual([])
  })
})
