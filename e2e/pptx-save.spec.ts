import { expect, test } from 'bun:test'
import { fromB64, openFile, useBrowser, viewer, type Viewer } from './harness'
import type { SlideModel } from '../src/core/pptx/types'
import { unzipBlob } from '../test/package-closed'
import { buildDeck, chart, group, sp, type Deck } from '../test/pptx-delete-deck'

useBrowser()

declare global {
  interface Window {
    __pptxSave: {
      holdEdit?: boolean
      /** the first edit is sent, and its answer kept back */
      holdAnswer?: boolean
      failEdit?: boolean
      failSave?: boolean
      holdHost?: boolean
      failHost?: boolean
      release?: () => void
      calls: string[]
    }
  }
}

/** Gate actual worker calls, without relying on debounce timing or worker speed. */
async function controlledViewer(mode: 'holdEdit' | 'holdAnswer' | 'failEdit' | 'holdHost') {
  const v = await viewer({ editable: true, onSave: true })
  await v.page.evaluate((mode) => {
    window.__pptxSave = { [mode]: true, calls: [] }
    window.__setProps({
      src: 'samples/sample.pptx',
      onLoad(client) {
        window.__events.push({ type: 'load', kind: client.kind })
        const call = client.call.bind(client)
        client.call = (async (method: string, ...args: unknown[]) => {
          const state = window.__pptxSave
          if (method === 'pptx.setText' || method === 'pptx.slides' || method === 'save') state.calls.push(method)
          if (method === 'pptx.setText') {
            if (state.failEdit) throw new Error('Slide commit rejected')
            if (state.holdEdit) {
              state.holdEdit = false
              await new Promise<void>((resolve) => { state.release = resolve })
            }
            if (state.holdAnswer) {
              state.holdAnswer = false
              const answer = await Reflect.apply(call, client, [method, ...args])
              await new Promise<void>((resolve) => { state.release = resolve })
              return answer
            }
          }
          if (method === 'save' && state.failSave) throw new Error('Serialization rejected')
          return Reflect.apply(call, client, [method, ...args])
        }) as typeof client.call
      },
      onSave: async (blob, name) => {
        const state = window.__pptxSave
        if (state.failHost) throw new Error('Host write rejected')
        const bytes = new Uint8Array(await blob.arrayBuffer())
        let binary = ''
        for (const byte of bytes) binary += String.fromCharCode(byte)
        window.__events.push({ type: 'save', name, b64: btoa(binary) })
        if (state.holdHost) {
          state.holdHost = false
          await new Promise<void>((resolve) => { state.release = resolve })
        }
      },
    })
  }, mode)
  await v.ready('pptx')
  return v
}

async function editTitle(v: Viewer) {
  await v.page.locator('.de-slide-frame').first().getByText('office-engine', { exact: true }).click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('ControlOrMeta+a')
}

async function savedRuns(b64: string) {
  const { engine } = await openFile(fromB64(b64))
  const slide = await engine.call('pptx.slide', [0]) as SlideModel
  return slide.els.flatMap((e) => e.t === 'shape' ? e.text?.paras.flatMap((p) => p.runs) ?? [] : [])
}

test('immediate keyboard save includes pending slide text and formatting', async () => {
  const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
  await editTitle(v)
  await v.page.keyboard.type('Saved before debounce')
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.press('ControlOrMeta+b')
  await v.page.keyboard.press('ControlOrMeta+s')
  const file = await v.waitEvent('save')
  const run = (await savedRuns(file.b64)).find((r) => r.text === 'Saved before debounce')
  expect(run).toBeDefined()
  expect(run?.b).toBe(true)
  await v.page.waitForFunction(() => !document.querySelector('.de-save-dirty'))
  expect((await v.events('dirty')).at(-1)?.dirty).toBe(false)
  // Undo after a successful save must become dirty again, and flush just like typing.
  await v.page.keyboard.press('ControlOrMeta+z')
  expect((await v.events('dirty')).at(-1)?.dirty).toBe(true)
  await v.page.keyboard.press('ControlOrMeta+s')
  const undone = await v.waitEvent('save', 2)
  expect((await savedRuns(undone.b64)).find((r) => r.text === 'Saved before debounce')?.b).not.toBe(true)
  expect(v.errors).toEqual([])
})

test('save awaits an in-flight commit and newer active edits; repeated shortcuts do not overlap', async () => {
  const v = await controlledViewer('holdEdit')
  await editTitle(v)
  await v.page.keyboard.type('First commit')
  await v.page.keyboard.press('Escape')
  await v.page.waitForFunction(() => !!window.__pptxSave.release)
  // Dispatch in the same turn to exercise the guard before React can render Saving….
  await v.page.evaluate((mod) => {
    for (let i = 0; i < 2; i++) document.activeElement!.dispatchEvent(new KeyboardEvent('keydown', { key: 's', [mod]: true, bubbles: true, cancelable: true }))
  }, process.platform === 'darwin' ? 'metaKey' : 'ctrlKey')
  expect(await v.events('save')).toHaveLength(0)
  expect(await v.page.evaluate(() => window.__pptxSave.calls)).toEqual(['pptx.setText'])
  await editTitle(v)
  await v.page.keyboard.type('Newest commit')
  await v.page.evaluate(() => window.__pptxSave.release!())
  const file = await v.waitEvent('save')
  expect((await savedRuns(file.b64)).some((r) => r.text === 'Newest commit')).toBe(true)
  await v.page.waitForFunction(() => !document.querySelector('.de-save-dirty'))
  expect(await v.page.evaluate(() => window.__pptxSave.calls)).toEqual(['pptx.setText', 'pptx.setText', 'save'])
  expect(v.errors).toEqual([])
})

const calls = (v: Viewer) => v.page.evaluate(() => window.__pptxSave.calls)
const bar = (v: Viewer, text: string) => v.page.waitForFunction((t) => document.querySelector('.de-bar')?.textContent?.includes(t), text, { timeout: 5000 })

/** the caret in the title of slide 2, all of it selected */
async function editSecond(v: Viewer) {
  await v.page.locator('.de-slide-frame[data-slide="2"]').getByText('Why it is fast', { exact: true }).click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('ControlOrMeta+a')
}

/** the title of each slide of the saved file */
async function savedTitles(v: Viewer) {
  await v.page.keyboard.press('ControlOrMeta+s')
  const { engine, info } = await openFile(fromB64((await v.waitEvent('save')).b64))
  const slides = await Promise.all(info.pptx!.slides.map((s) => engine.call('pptx.slide', [s.index]) as Promise<SlideModel>))
  return slides.map((s) => s.els.flatMap((e) => (e.t === 'shape' && e.text ? [e.text.paras.flatMap((p) => p.runs).map((r) => r.text).join('')] : []))[0])
}

for (const [command, status, titles] of [
  ['Move slide down', 'Slide 3 of 5', ['office-engine', 'Shapes & images', 'First and newest', 'Table', 'Chart (placeholder)']],
  ['Delete slide', ' of 4', ['office-engine', 'Shapes & images', 'Table', 'Chart (placeholder)']],
] as const)
  test(`${command} during a commit: the newest text is written to its own slide, before the command`, async () => {
    const v = await controlledViewer('holdAnswer')
    await editSecond(v)
    await v.page.keyboard.type('First')
    await v.page.waitForFunction(() => !!window.__pptxSave.release)
    await v.page.keyboard.type(' and newest')
    await v.pick('Slide', command)
    await v.page.evaluate(() => window.__pptxSave.release!())
    await bar(v, status)
    expect(await savedTitles(v)).toEqual([...titles])
    expect((await calls(v)).slice(0, 3)).toEqual(['pptx.setText', 'pptx.setText', 'pptx.slides'])
    // the command was the last edit: it is undone first, and the text is still there
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.locator('.de-slide-frame[data-slide="2"]').getByText('First and newest', { exact: true }).waitFor({ timeout: 5000 })
    await bar(v, ' of 5')
    expect(v.errors).toEqual([])
  })

test('the slides stay as they are while the text typed before is refused', async () => {
  const v = await controlledViewer('failEdit')
  await editSecond(v)
  await v.page.keyboard.type('Written later')
  const refused = v.page.waitForEvent('console', { predicate: (m) => m.text().includes('slides not changed'), timeout: 5000 })
  await v.pick('Slide', 'Duplicate slide')
  await refused
  expect(await calls(v)).not.toContain('pptx.slides')
  await v.page.evaluate(() => { window.__pptxSave.failEdit = false })
  await v.pick('Slide', 'Duplicate slide')
  await bar(v, ' of 6')
  expect((await savedTitles(v)).slice(0, 4)).toEqual(['office-engine', 'Written later', 'Written later', 'Shapes & images'])
  expect(v.errors.every((e) => /Slide commit rejected/.test(e))).toBe(true)
})

test('failed slide commits survive ending text editing; failed serialization also stays dirty for retry', async () => {
  const v = await controlledViewer('failEdit')
  await editTitle(v)
  await v.page.keyboard.type('Retained after failure')
  await v.page.keyboard.press('Escape')
  await v.page.waitForFunction(() => window.__pptxSave.calls.includes('pptx.setText'))
  await v.page.keyboard.press('ControlOrMeta+s')
  expect((await v.waitEvent('error')).message).toBe('Slide commit rejected')
  expect(await v.events('save')).toHaveLength(0)
  expect(await v.page.locator('.de-save-dirty').count()).toBe(1)
  expect((await v.events('dirty')).at(-1)?.dirty).toBe(true)

  await v.page.evaluate(() => { window.__pptxSave.failEdit = false; window.__pptxSave.failSave = true })
  await v.page.keyboard.press('ControlOrMeta+s')
  expect((await v.waitEvent('error', 2)).message).toBe('Serialization rejected')
  expect(await v.events('save')).toHaveLength(0)
  expect(await v.page.locator('.de-save-dirty').count()).toBe(1)

  await v.page.evaluate(() => { window.__pptxSave.failSave = false })
  await v.page.keyboard.press('ControlOrMeta+s')
  const file = await v.waitEvent('save')
  expect((await savedRuns(file.b64)).some((r) => r.text === 'Retained after failure')).toBe(true)
  await v.page.waitForFunction(() => !document.querySelector('.de-save-dirty'))
  expect(v.errors).toHaveLength(3)
  expect(v.errors.every((e) => /Slide commit rejected|Serialization rejected/.test(e))).toBe(true)
})

test('a slide edit the worker refuses every time stops failing saves once it is given up', async () => {
  const v = await controlledViewer('failEdit')
  await editTitle(v)
  await v.page.keyboard.type('Never accepted')
  await v.page.keyboard.press('Escape')
  await v.page.waitForFunction(() => window.__pptxSave.calls.includes('pptx.setText'))
  // sent again at each save, refused again: after the third refusal it is dropped
  await v.page.keyboard.press('ControlOrMeta+s')
  expect((await v.waitEvent('error')).message).toBe('Slide commit rejected')
  await v.page.keyboard.press('ControlOrMeta+s')
  expect((await v.waitEvent('error', 2)).message).toBe('Slide commit rejected')
  expect(await v.events('save')).toHaveLength(0)
  // the next save goes through, without the edit
  await v.page.keyboard.press('ControlOrMeta+s')
  const file = await v.waitEvent('save')
  expect((await savedRuns(file.b64)).some((r) => r.text === 'Never accepted')).toBe(false)
  expect(await v.page.evaluate(() => window.__pptxSave.calls.filter((c) => c === 'pptx.setText').length)).toBe(3)
})

test('edits during host save and host write failures remain dirty until the next successful save', async () => {
  const v = await controlledViewer('holdHost')
  const idle = () => v.page.locator('.de-save-dirty:not([aria-disabled="true"])').waitFor()
  await editTitle(v)
  await v.page.keyboard.type('First saved version')
  await v.page.keyboard.press('ControlOrMeta+s')
  const first = await v.waitEvent('save')
  await v.page.waitForFunction(() => !!window.__pptxSave.release)
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.type('Edited during save')
  await v.page.evaluate(() => window.__pptxSave.release!())
  await idle()
  expect(await v.events('save')).toHaveLength(1)
  expect((await savedRuns(first.b64)).some((r) => r.text === 'First saved version')).toBe(true)
  expect((await v.events('dirty')).at(-1)?.dirty).toBe(true)

  await v.page.evaluate(() => { window.__pptxSave.failHost = true })
  await v.page.keyboard.press('ControlOrMeta+s')
  expect((await v.waitEvent('error')).message).toBe('Host write rejected')
  await idle()
  await v.page.evaluate(() => { window.__pptxSave.failHost = false })
  await v.page.keyboard.press('ControlOrMeta+s')
  const latest = await v.waitEvent('save', 2)
  expect((await savedRuns(latest.b64)).some((r) => r.text === 'Edited during save')).toBe(true)
  await v.page.waitForFunction(() => !document.querySelector('.de-save-dirty'))
  expect(v.errors).toHaveLength(1)
  expect(v.errors.every((e) => /Host write rejected/.test(e))).toBe(true)
})

test('Save pressed while a save runs: what was edited since goes into one more', async () => {
  const v = await controlledViewer('holdHost')
  await editTitle(v)
  await v.page.keyboard.type('First saved version')
  await v.page.keyboard.press('ControlOrMeta+s')
  await v.waitEvent('save')
  await v.page.waitForFunction(() => !!window.__pptxSave.release)
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.type('Edited during save')
  await v.page.keyboard.press('ControlOrMeta+s')
  await v.page.keyboard.press('ControlOrMeta+s')
  expect(await v.events('save')).toHaveLength(1)
  await v.page.evaluate(() => window.__pptxSave.release!())
  const latest = await v.waitEvent('save', 2)
  expect((await savedRuns(latest.b64)).some((r) => r.text === 'Edited during save')).toBe(true)
  await v.page.waitForFunction(() => !document.querySelector('.de-save-dirty'))
  expect(await v.events('save')).toHaveLength(2)
  expect(v.errors).toEqual([])
})

test('completion of a save from a replaced document cannot clear the new document dirty state', async () => {
  const v = await controlledViewer('holdHost')
  await editTitle(v)
  await v.page.keyboard.type('Old document')
  await v.page.keyboard.press('ControlOrMeta+s')
  await v.waitEvent('save')
  await v.page.waitForFunction(() => !!window.__pptxSave.release)
  await v.page.evaluate(() => window.__setProps({ src: 'samples/sample.xlsx' }))
  await v.page.locator('.de-grid').waitFor()
  await v.typeCell('J10', 'New document edit')
  await v.page.evaluate(() => window.__pptxSave.release!())
  expect(await v.page.locator('.de-save-dirty').count()).toBe(1)
  expect((await v.events('dirty')).at(-1)?.dirty).toBe(true)
  // The replacement can save independently of the previous save session.
  expect((await v.save()).name).toBe('sample.xlsx')
  expect(v.errors).toEqual([])
})

test('unmounting the slide view during a flush cancels the stale save without an unhandled rejection', async () => {
  const v = await controlledViewer('holdEdit')
  await editTitle(v)
  await v.page.keyboard.type('Closing document')
  await v.page.keyboard.press('Escape')
  await v.page.waitForFunction(() => !!window.__pptxSave.release)
  await v.page.keyboard.press('ControlOrMeta+s')
  await v.page.evaluate(() => window.__setProps({ src: null }))
  await v.page.locator('.de-slide-inner').first().waitFor({ state: 'detached' })
  const closed = v.page.waitForEvent('console', { predicate: (m) => /slide edit failed.*Document closed/.test(m.text()) })
  await v.page.evaluate(() => window.__pptxSave.release!())
  // The background commit reports the closed client; save itself must not report a stale error.
  await closed
  expect(await v.events('save')).toHaveLength(0)
  expect(await v.events('error')).toHaveLength(0)
  expect(v.errors).toHaveLength(1)
  expect(v.errors.every((e) => /slide edit failed.*Document closed/.test(e))).toBe(true)
})

test('Office, text and printable exports await the same pending slide work', async () => {
  for (const format of ['PowerPoint presentation', 'Plain text', 'Web page']) {
    const v = await controlledViewer('holdEdit')
    await editTitle(v)
    await v.page.keyboard.type('Latest exported text')
    await v.page.keyboard.press('Escape')
    await v.page.waitForFunction(() => !!window.__pptxSave.release)
    const exporting = v.downloadAs(format)
    await v.page.waitForFunction(() => !!document.querySelector('.de-file:disabled'))
    expect(await v.page.evaluate(() => window.__pptxSave.calls)).toEqual(['pptx.setText'])
    await v.page.evaluate(() => window.__pptxSave.release!())
    const file = await exporting
    const text = format === 'PowerPoint presentation' ? JSON.stringify(await savedRuns(file.bytes.toString('base64'))) : file.text
    expect(text).toContain('Latest exported text')
    expect(v.errors).toEqual([])
  }
})

test('Rotate keeps a group\'s own flips, and is not offered for a chart (#269)', async () => {
  const flipped = sp(21).replace('<a:xfrm>', '<a:xfrm flipH="1">')
  const g = group(11, flipped + sp(22)).replace('<p:grpSpPr/>', '<p:grpSpPr><a:xfrm><a:off x="2000000" y="1000000"/><a:ext cx="3000000" cy="3000000"/><a:chOff x="2000000" y="1000000"/><a:chExt cx="3000000" cy="3000000"/></a:xfrm></p:grpSpPr>')
  const frame = chart(5, 'rIdNone').replace('<a:off x="500000" y="450000"/>', '<a:off x="7000000" y="4000000"/>')
  const deck: Deck = { els: [[11, g], [5, frame]], rels: [], parts: {}, types: {} }
  const b64 = Buffer.from(await (await buildDeck(deck)).arrayBuffer()).toString('base64')
  const v = await viewer({ editable: true, onSave: true })
  await v.page.evaluate((b64) => window.__setProps({ src: new File([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], 'turn.pptx') }), b64)
  await v.ready('pptx')
  const slide = v.page.locator('.de-slide-frame').first()
  const menu = v.page.locator('.de-menu, [role="menu"]')

  await slide.locator('[data-top="5"]').first().click({ button: 'right' })
  await menu.first().waitFor()
  expect(await v.page.getByRole('menuitem', { name: 'Rotate 90° clockwise' }).count()).toBe(0)
  await v.page.keyboard.press('Escape')
  expect(await v.page.getByTitle('Rotate', { exact: true }).count()).toBe(0)

  await slide.locator('[data-sid="22"]').click({ button: 'right' })
  await v.page.getByRole('menuitem', { name: 'Rotate 90° clockwise' }).click()
  await v.page.keyboard.press('ControlOrMeta+s')
  const file = await v.waitEvent('save')
  const xml = new TextDecoder().decode((await unzipBlob(fromB64(file.b64)))['ppt/slides/slide1.xml'])
  expect(/<p:grpSpPr><a:xfrm[^>]*>/.exec(xml)![0]).toBe('<p:grpSpPr><a:xfrm rot="5400000">')
  expect(v.errors).toEqual([])
})

test('an equation in a text is one unit under the keys, and cut and pasted it stays one', async () => {
  const math = (t: string) => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><a14:m><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>${t}</m:t></m:r></m:oMath></a14:m></mc:Choice></mc:AlternateContent>`
  const eq = math('E=mc')
  const shape = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="6000000" cy="1500000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>ab</a:t></a:r>${eq}<a:r><a:t>cd</a:t></a:r></a:p></p:txBody></p:sp>`
  const deck: Deck = { els: [[2, shape]], rels: [], parts: {}, types: {} }
  const b64 = Buffer.from(await (await buildDeck(deck)).arrayBuffer()).toString('base64')
  const v = await viewer({ editable: true, onSave: true })
  await v.page.context().grantPermissions(['clipboard-read', 'clipboard-write'])
  await v.page.evaluate((b64) => window.__setProps({ src: new File([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], 'eq.pptx') }), b64)
  await v.ready('pptx')
  await v.page.locator('.de-slide-frame').first().locator('[data-sid="2"]').getByText('E=mc').click()
  await v.page.locator('.de-txt-edit').waitFor()
  const text = () => v.page.locator('.de-txt-edit [data-pa="0"]').textContent()
  const keys = async (...k: string[]) => {
    for (const x of k) await v.page.keyboard.press(x)
  }
  // a click on it puts the caret beside it: one step goes past it, and what is typed there is outside it
  await keys('ArrowRight')
  await v.page.keyboard.type('x')
  expect(await text()).toBe('abE=mcxcd')
  const box = (await v.page.locator('.de-txt-edit [data-obj]').boundingBox())!
  await v.page.mouse.click(box.x + 3, box.y + box.height / 2)
  await v.page.keyboard.type('y')
  expect(await text()).toBe('abyE=mcxcd')
  await keys('Backspace')
  // cut with the character before it, pasted at the end
  await keys('ArrowRight', 'Shift+ArrowLeft', 'Shift+ArrowLeft', 'ControlOrMeta+x')
  expect(await text()).toBe('axcd')
  await keys('ArrowRight', 'ArrowRight', 'ArrowRight', 'ControlOrMeta+v')
  expect(await text()).toBe('axcdbE=mc')
  // Backspace takes it whole
  await keys('Backspace')
  expect(await text()).toBe('axcdb')
  await keys('ControlOrMeta+z')
  expect(await text()).toBe('axcdbE=mc')
  await keys('ControlOrMeta+s')
  const file = await v.waitEvent('save')
  const xml = new TextDecoder().decode((await unzipBlob(fromB64(file.b64)))['ppt/slides/slide1.xml'])
  expect(xml).toContain(eq)
  expect(v.errors).toEqual([])
})
