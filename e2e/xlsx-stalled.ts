import { viewer } from './harness'

/**
 * The view hears of the first rows of each sheet only until `rest()`: what is picked before that is picked while the sheet loads,
 * however fast this machine reads (the worker's reports of further rows are held on their way).
 * `method`: the answers to these requests to the worker are held too, until `answer()`.
 */
export const openStalled = async (name: string, body: Buffer, method?: string) => {
  const v = await viewer(
    { src: `gen/${name}`, name, editable: true },
    {
      wait: false,
      viewport: { width: 1000, height: 600 },
      setup: async (v) => {
        await v.page.route('**/gen/**', (r) => r.fulfill({ body }))
        await v.page.addInitScript((method) => {
          const held: (() => void)[] = []
          const heard = new Set<number>()
          let open = false
          const asked = new Set<number>()
          const answers: (() => void)[] = []
          let answering = false
          const post = Worker.prototype.postMessage
          Worker.prototype.postMessage = function (this: Worker, m: any, ...more: any[]) {
            if (method && m?.method === method) asked.add(m.id)
            return (post as any).call(this, m, ...more)
          } as typeof post
          ;(window as any).__answer = () => {
            answering = true
            for (const f of answers.splice(0)) f()
          }
          ;(window as any).__rest = () => {
            open = true
            for (const f of held.splice(0)) f()
          }
          const set = Object.getOwnPropertyDescriptor(Worker.prototype, 'onmessage')!.set!
          Object.defineProperty(Worker.prototype, 'onmessage', {
            set(on: (e: MessageEvent) => void) {
              set.call(this, (e: MessageEvent) => {
                if (!answering && asked.has(e.data?.id)) answers.push(() => on(e))
                else if (!open && e.data?.event === 'xlsx:progress' && heard.has(e.data.data.sheet)) held.push(() => on(e))
                else {
                  if (e.data?.event === 'xlsx:progress') heard.add(e.data.data.sheet)
                  on(e)
                }
              })
            },
          })
        }, method)
      },
    },
  )
  await v.page.locator('.de-head-c').first().waitFor()
  return { v, rest: () => v.page.evaluate(() => (window as any).__rest()), answer: () => v.page.evaluate(() => (window as any).__answer()) }
}
