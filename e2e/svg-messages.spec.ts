import { describe, expect, test } from 'bun:test'
import { useBrowser, viewer, type Params } from './harness'

useBrowser()

const SVG = (body: string, close = '</svg>') => `<svg xmlns="http://www.w3.org/2000/svg" width="80" height="80">\n${body}\n${close}`
const show = (text: string, params: Partial<Params> = {}) => viewer({ src: `data:image/svg+xml,${encodeURIComponent(text)}`, name: 'logo.svg', ...params } as Params, { wait: false })

describe('#395 an SVG file', () => {
  test('dark theme: a drawing on nothing is on a gray checkerboard, far from black and from white, the light theme is as it was', async () => {
    const at = async (theme: string) => {
      const v = await show(SVG('<circle cx="40" cy="40" r="20"/>'), { theme } as Partial<Params>)
      const img = v.page.locator('[data-testid=de-picture] img')
      await img.waitFor()
      const box = (await img.boundingBox())!
      const png = (await v.page.screenshot({ clip: { x: box.x, y: box.y, width: 80, height: 80 } })).toString('base64')
      const px = await v.page.evaluate(async (b64) => {
        const bmp = await createImageBitmap(await (await fetch(`data:image/png;base64,${b64}`)).blob())
        const c = new OffscreenCanvas(80, 80).getContext('2d')!
        c.drawImage(bmp, 0, 0)
        const of = (x: number, y: number) => c.getImageData(x, y, 1, 1).data[0]
        return { middle: of(40, 40), corners: [of(2, 2), of(12, 2), of(2, 12), of(12, 12)] }
      }, png)
      expect(v.errors).toEqual([])
      return px
    }
    const dark = await at('dark')
    expect(dark.middle).toBeLessThan(10)
    // (far from black, and from white)
    expect(Math.min(...dark.corners)).toBeGreaterThan(140)
    expect(Math.max(...dark.corners)).toBeLessThan(190)
    expect(new Set(dark.corners).size).toBe(2)
    expect(new Set((await at('light')).corners).size).toBe(1)
  })

  test('a mistake in its text is told, with its place', async () => {
    const v = await show(SVG('<rect width="10" height="10">'))
    const alert = v.page.locator('.de-error[role=alert]')
    await alert.waitFor()
    expect(await alert.innerText()).toMatch(/^SVG picture not drawn\.\s+The file is not valid XML \(line 3, column \d+\)\. [^{}]*\brect\s*$/)
    const de = await show(SVG('<a>&nbsp;</a>'), { texts: 'de' } as Partial<Params>)
    await de.page.locator('.de-error[role=alert]').waitFor()
    expect(await de.page.locator('.de-error').innerText()).toMatch(/kein gültiges XML \(Zeile 2, Spalte \d+\)/)
  })

  test('one without a namespace, with a doctype or a byte order mark is drawn', async () => {
    for (const text of ['<svg width="20" height="20"><use xlink:href="#a"/><g id="a"/></svg>', `\uFEFF<?xml version="1.0" encoding="UTF-8"?><!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd">${SVG('')}`]) {
      const v = await show(text)
      await v.page.locator('[data-testid=de-picture] img').waitFor()
      expect(v.errors).toEqual([])
    }
  })
})
