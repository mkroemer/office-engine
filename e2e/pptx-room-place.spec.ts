/** In a room, what others do to other shapes and slides leaves a person where they are, and shows where the others are (#433) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { en } from '../src/react/strings/en'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 18_000 + Math.floor(Math.random() * 1000)
const HTTP = `http://localhost:${PORT}`
let server: ReturnType<typeof Bun.spawn> | null = null
beforeAll(async () => {
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  for (let i = 0; i < 100; i++) {
    try {
      if ((await fetch(HTTP)).ok) return
    } catch {
      // not listening yet
    }
    await Bun.sleep(100)
  }
  throw new Error('no collaboration server')
})
afterAll(() => server?.kill())

async function pair(file = 'sample.pptx') {
  const id = `p${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: readFileSync(`${SAMPLES}/${file}`), headers: { 'X-File-Name': file } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: file, collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true })
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  return [await join('Ann'), await join('Bob')] as const
}
const goTo = async (v: Viewer, slide: number) => {
  await v.page.locator('.de-thumb').nth(slide - 1).click()
  await v.page.waitForFunction((n) => document.querySelector('.de-thumb[aria-current="true"] .de-thumb-n')?.textContent === String(n), slide)
}
const command = async (v: Viewer, slide: number, name: string) => {
  await v.page.locator('.de-thumb').nth(slide - 1).click({ button: 'right' })
  await v.page.getByRole('menuitem', { name }).click()
}
const shape = (v: Viewer, text: string) => v.page.locator('.de-slide-frame[data-slide="3"] [data-sid]', { hasText: text }).first()
/** the slide looked at: its number in the list, what it says, and how far it is from the top of the view */
const place = (v: Viewer) =>
  v.page.evaluate(() => {
    const n = document.querySelector('.de-thumb[aria-current="true"] .de-thumb-n')?.textContent
    const el = document.querySelector(`.de-slide-frame[data-slide="${n}"]`)
    return { n, text: el?.textContent?.slice(0, 24), top: el?.getBoundingClientRect().top ?? 0 }
  })
const until = async (what: () => Promise<unknown>, want: unknown) => {
  for (let i = 0; i < 80 && JSON.stringify(await what()) !== JSON.stringify(want); i++) await Bun.sleep(100)
  expect(await what()).toEqual(want)
}
/** `v` looks at the slide `was` is of, which is number `n` now, at the same place (a scroll position is rounded) */
const stays = async (v: Viewer, was: Awaited<ReturnType<typeof place>>, n: string) => {
  const seen = async () => {
    const p = await place(v)
    return [p.n, p.text, Math.abs(p.top - was.top) < 3]
  }
  await until(seen, [n, was.text, true])
}

test('another shape deleted: the text box being typed in keeps the keyboard', async () => {
  const [ann, bob] = await pair()
  for (const v of [ann, bob]) await goTo(v, 3)
  await shape(bob, 'Oval').locator('.de-txt').click()
  await bob.page.locator('.de-txt-edit').waitFor()
  await bob.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End')
  await bob.page.keyboard.type(' ONE')
  await shape(ann, 'Oval ONE').waitFor()
  await shape(ann, 'Rounded').locator('.de-txt').click()
  await ann.page.locator('.de-txt-edit').waitFor()
  await ann.page.keyboard.press('Escape')
  await ann.page.keyboard.press('Delete')
  await shape(bob, 'Rounded').waitFor({ state: 'detached' })
  await bob.page.keyboard.type(' TWO')
  for (const v of [ann, bob]) {
    await shape(v, 'Oval ONE TWO').waitFor()
    expect(v.errors).toEqual([])
  }
})

/** `v` selects these shapes of slide 3 */
async function select(v: Viewer, ...texts: string[]) {
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('Escape')
  await shape(v, texts[0]).locator('.de-txt').click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('Escape')
  for (const t of texts.slice(1)) await shape(v, t).locator('.de-txt').click({ modifiers: ['Shift'] })
}

// (shapes are grouped since #1078)
test.if('ungroup' in en.pptx)('the shape being typed in grouped, moved with its group, grouped again, ungrouped: the keyboard stays in it', async () => {
  const [ann, bob] = await pair()
  for (const v of [ann, bob]) await goTo(v, 3)
  await shape(bob, 'Oval').locator('.de-txt').click()
  await bob.page.locator('.de-txt-edit').waitFor()
  await bob.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End')
  let text = 'Oval'
  const top = () => shape(bob, 'Oval').getAttribute('data-top')
  /** Bob types on after what Ann does, which gives his shape another place among the elements */
  const after = async (act: () => Promise<unknown>, regroups = true) => {
    const was = await top()
    await act()
    if (regroups) await until(async () => (await top()) !== was, true)
    await bob.page.keyboard.type(String(text.length % 10))
    text += String(text.length % 10)
    for (const v of [ann, bob]) await shape(v, text).waitFor()
    expect(await bob.page.evaluate(() => document.activeElement?.classList.contains('de-txt-edit'))).toBe(true)
  }
  const press = (key: string) => () => ann.page.keyboard.press(key)
  await select(ann, 'Rounded', 'Oval')
  await after(press('ControlOrMeta+g'))
  await after(press('ArrowDown'), false)
  // a group in a group, and out of it again
  await shape(ann, 'Text box').locator('.de-txt').click({ modifiers: ['Shift'] })
  await after(press('ControlOrMeta+g'))
  await after(press('ControlOrMeta+Shift+g'))
  await select(ann, 'Rounded')
  await after(press('ControlOrMeta+Shift+g'))
  // (taken back before Bob types again)
  await select(ann, 'Rounded', 'Oval')
  await after(async () => {
    const was = await top()
    await ann.page.keyboard.press('ControlOrMeta+g')
    await until(async () => (await top()) !== was, true)
    await ann.page.keyboard.press('ControlOrMeta+z')
    await until(top, was)
  }, false)
  for (const v of [ann, bob]) expect(v.errors).toEqual([])
}, 60_000)

test('slides deleted, added and moved before the one looked at: it stays in view, at its place', async () => {
  const [ann, bob] = await pair()
  await goTo(bob, 3)
  const was = await place(bob)
  await command(ann, 1, 'Delete slide')
  await stays(bob, was, '2')
  await command(ann, 1, 'New slide')
  await stays(bob, was, '3')
  // one from after it to before it, and it itself
  await command(ann, 4, 'Move slide up')
  await stays(bob, was, '4')
  await command(ann, 4, 'Move slide up')
  await stays(bob, was, '3')
  // (the one looked at is deleted itself: the next one takes its place)
  await command(ann, 3, 'Delete slide')
  await bob.page.waitForFunction(() => document.querySelector('.de-status')?.textContent?.endsWith('of 4'))
  await until(async () => (await place(bob)).n, '3')
  expect(bob.errors).toEqual([])
})

test('two slides deleted before it at once, while the page is busy: the slide looked at stays in view', async () => {
  const [ann, bob] = await pair()
  await goTo(bob, 4)
  const was = await place(bob)
  const busy = bob.page.evaluate(() => {
    const end = performance.now() + 4000
    while (performance.now() < end);
  })
  for (const left of [4, 3]) {
    await command(ann, 1, 'Delete slide')
    await ann.page.waitForFunction((n) => document.querySelector('.de-status')?.textContent?.endsWith(`of ${n}`), left)
  }
  await busy
  await stays(bob, was, '2')
  expect(bob.errors).toEqual([])
})

test('the slide, and the sheet, another is on has a mark in the list', async () => {
  const [ann, bob] = await pair()
  const marked = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-thumb')].flatMap((t) => (t.querySelector('.de-peers-at') ? [[t.querySelector('.de-thumb-n')!.textContent, t.querySelector<HTMLElement>('.de-peers-at')!.title]] : [])))
  await goTo(bob, 3)
  await until(() => marked(ann), [['3', 'Bob']])
  await goTo(bob, 2)
  await until(() => marked(ann), [['2', 'Bob']])
  await until(() => marked(bob), [['1', 'Ann']])

  // the slide he is on deleted: he sees the next one, and is shown there; the last one: the one before it
  await goTo(bob, 3)
  await until(() => marked(ann), [['3', 'Bob']])
  const count = (v: Viewer) => v.page.locator('.de-thumb').count()
  for (const now of ['3', '3', '2']) {
    const n = await count(ann)
    await command(ann, 3, 'Delete slide')
    for (const v of [ann, bob]) await until(() => count(v), n - 1)
    await until(async () => (await place(bob)).n, now)
    await until(() => marked(ann), [[now, 'Bob']])
  }
  // and moved, with him or without
  await goTo(bob, 1)
  await until(() => marked(ann), [['1', 'Bob']])
  await command(ann, 1, 'Move slide down')
  // The two numbers agree before the move, too. Wait for both to show the new place.
  await until(async () => (await place(bob)).n, '2')
  await until(() => marked(ann), [['2', 'Bob']])

  const [cat, dan] = await pair('sample.xlsx')
  const tabs = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-tab')].flatMap((t, i) => (t.querySelector('.de-peers-at') ? [i] : [])))
  const at = await tabs(cat)
  await dan.page.getByRole('tab').nth(1).click()
  await until(async () => (await tabs(cat)).length, 1)
  expect(await tabs(cat)).not.toEqual(at)
  // the sheet deleted, then the first one: he is on another, and shown there
  const his = () => dan.page.evaluate(() => [...document.querySelectorAll('.de-tab')].findIndex((t) => t.matches('[aria-selected="true"]') || t.querySelector('[aria-selected="true"]')))
  for (const n of [1, 0]) {
    const sheets = await cat.page.getByRole('tab').count()
    await cat.page.getByRole('tab').nth(n).click({ button: 'right' })
    await cat.page.getByRole('menuitem', { name: 'Delete sheet' }).click()
    await cat.page.getByRole('button', { name: 'Delete', exact: true }).click()
    for (const v of [cat, dan]) await until(() => v.page.getByRole('tab').count(), sheets - 1)
    await until(async () => JSON.stringify(await tabs(cat)) === JSON.stringify([await his()]), true)
  }
  for (const v of [ann, bob, cat, dan]) expect(v.errors).toEqual([])
})
