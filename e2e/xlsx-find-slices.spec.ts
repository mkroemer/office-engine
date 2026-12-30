/**
 * Find in a long sheet is searched a slice at a time, and the matches far down the list are asked for in between: in
 * whatever order their answers come, and with another search begun meanwhile, every row is counted once (#740)
 */
import { expect, test } from 'bun:test'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const ROWS = 400_000
const ids = Array.from({ length: ROWS }, (_, i) => i + 1)
const BODY = Buffer.from(ids.join('\n') + '\n')
const having = (q: string) => ids.filter((i) => String(i).includes(q))

/**
 * The page holds every answer of the worker to Find while `__find.hold` is set: they are let through one at a time, in
 * the order the test chooses (`page`: the matches from the top of the sheet; `more`: the rows not searched yet).
 */
async function open() {
  const v = await viewer(
    { src: 'gen/find.csv', name: 'find.csv', editable: true },
    {
      wait: false,
      viewport: { width: 1000, height: 600 },
      setup: async (v) => {
        await v.page.route('**/gen/**', (r) => r.fulfill({ body: BODY }))
        await v.page.addInitScript(() => {
          const asked = new Map<number, string>()
          const find = { hold: false, held: [] as { kind: string; go: () => void }[] }
          ;(window as any).__find = find
          const post = Worker.prototype.postMessage
          Worker.prototype.postMessage = function (this: Worker, m: any, ...rest: any[]) {
            if (m?.method === 'xlsx.findPart') {
              const [, q, , part] = m.args
              asked.set(m.id, !q ? 'other' : part.r0 ? 'more' : part.from ? 'page' : 'first')
            }
            return (post as any).call(this, m, ...rest)
          } as typeof post
          const set = Object.getOwnPropertyDescriptor(Worker.prototype, 'onmessage')!.set!
          Object.defineProperty(Worker.prototype, 'onmessage', {
            set(on: (e: MessageEvent) => void) {
              set.call(this, (e: MessageEvent) => {
                const kind = asked.get(e.data?.id)
                if (kind && find.hold) find.held.push({ kind, go: () => on(e) })
                else on(e)
              })
            },
          })
        })
      },
    },
  )
  await v.page.waitForFunction((n) => document.querySelector('.de-bar .de-status')?.textContent?.startsWith(n) && !document.querySelector('.de-bar .de-status')!.textContent!.includes('loading'), ROWS.toLocaleString('en-US'), { timeout: 60_000 })
  await v.page.keyboard.press('ControlOrMeta+f')
  return v
}

const field = (v: Viewer) => v.page.locator('.de-find input').first()
const count = (v: Viewer) => v.page.locator('.de-find-count').innerText()
const hold = (v: Viewer, on: boolean) => v.page.evaluate((on) => void ((window as any).__find.hold = on), on)
/** lets the first held answer of `kind` through, once it has come; then the view has drawn it */
async function release(v: Viewer, kind: string) {
  await v.page.waitForFunction((k) => (window as any).__find.held.some((h: any) => h.kind === k), kind, { timeout: 30_000 })
  await v.page.evaluate(async (k) => {
    const held = (window as any).__find.held
    held.splice(held.findIndex((h: any) => h.kind === k), 1)[0].go()
    await new Promise((r) => requestAnimationFrame(() => setTimeout(r, 30)))
  }, kind)
}
/** lets all through, those held first */
const releaseAll = (v: Viewer) =>
  v.page.evaluate(() => {
    const find = (window as any).__find
    find.hold = false
    for (const h of find.held.splice(0)) h.go()
  })
const counted = (v: Viewer, n: number) => v.page.waitForFunction((n) => document.querySelector('.de-find-count')?.textContent?.endsWith(`/ ${n}`), n, { timeout: 60_000 })

/** a search under way, with more than the matches held counted: the next answer for more rows is held */
async function underWay(v: Viewer, q: string) {
  await hold(v, true)
  await field(v).fill(q)
  await release(v, 'first')
  for (let i = 0; i < 100 && !(Number((await count(v)).split('/ ')[1]?.replace(/\D/g, '')) > 20_000); i++) await release(v, 'more')
  // (the search goes on: there are rows left)
  expect(await count(v)).toMatch(/\+$/)
  await v.page.waitForFunction(() => (window as any).__find.held.some((h: any) => h.kind === 'more'))
}

for (const order of [['page', 'more'], ['more', 'page']] as const)
  test(`the last match asked for while rows are searched, answered ${order.join(' then ')}: each row counted once`, async () => {
    const v = await open()
    const all = having('1').length
    await underWay(v, '1')
    await field(v).press('Shift+Enter')
    await v.page.waitForFunction(() => (window as any).__find.held.some((h: any) => h.kind === 'page'))
    for (const kind of order) await release(v, kind)
    await releaseAll(v)
    await counted(v, all)
    // (and no more is added afterwards)
    await v.page.waitForTimeout(500)
    expect((await count(v)).split('/ ')[1]).toBe(String(all))
    await field(v).press('Shift+Enter')
    await field(v).press('Enter')
    await field(v).press('Shift+Enter')
    await v.page.waitForTimeout(500)
    expect(v.errors).toEqual([])
    await v.ctx.close()
  })

for (const order of [['page', 'more'], ['more', 'page']] as const)
  test(`another search begun while a page and more rows are on their way, old answers ${order.join(' then ')}`, async () => {
    const v = await open()
    await underWay(v, '1')
    await field(v).press('Shift+Enter')
    await v.page.waitForFunction(() => (window as any).__find.held.some((h: any) => h.kind === 'page'))
    await field(v).fill('2')
    await v.page.waitForFunction(() => (window as any).__find.held.some((h: any) => h.kind === 'first'))
    for (const kind of order) await release(v, kind)
    await releaseAll(v)
    await counted(v, having('2').length)
    await v.page.waitForTimeout(500)
    expect((await count(v)).split('/ ')[1]).toBe(String(having('2').length))
    expect(v.errors).toEqual([])
    await v.ctx.close()
  })
