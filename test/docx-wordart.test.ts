/** WordArt and text watermarks (#322): what is read of the file, and how the PDF draws them. The view: e2e/docx-wordart.spec.ts. */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import type { DrawItem } from '../src/core/draw/types'
import { DocxDocument } from '../src/core/docx/parser'
import { docxPages, readDocx } from '../src/core/docx/layout'
import type { Inline } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'
import { testFont } from './font-builder'

const TYPE = '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136"><v:path textpathok="t"/><v:textpath on="t" fitshape="t"/></v:shapetype>'
const art = (attrs: string, path: string, inner = '', style = '') => `<v:shape type="#_x0000_t136" style="width:300pt;height:75pt;${style}" ${attrs}>${inner}<v:textpath ${path}/></v:shape>`
const pict = (inner: string) => `<w:p><w:r><w:pict>${inner}</w:pict></w:r></w:p>`

async function open(body: string) {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body))))
  return readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
}
type Shape = Extract<Inline, { t: 'shape' }>
async function read(inner: string): Promise<Shape> {
  const { blocks } = await open(pict(inner))
  const p = blocks[0]
  return (p.t === 'p' ? p.runs[0] : undefined) as Shape
}

describe('WordArt read from the file', () => {
  test("Word's own watermark, with the shape type it writes before the shape", async () => {
    const x = await read(TYPE + art('fillcolor="silver" stroked="f"', 'style="font-family:&quot;Calibri&quot;;font-size:1pt;font-weight:bold;font-style:italic" string="DRAFT"', '<v:fill opacity=".5"/>', 'position:absolute;rotation:315;z-index:-1'))
    expect([x.w, x.h, x.fl?.behind]).toEqual([300, 75, true])
    expect(x.wm).toEqual({ text: 'DRAFT', font: expect.stringContaining('Calibri'), b: true, i: true, color: '#c0c0c0', opacity: 0.5, rot: 315 })
  })

  test('opacity in each way it is written, turns in 65536ths, an outline, lines', async () => {
    const opacity = async (v: string) => (await read(art('', 'string="A"', `<v:fill opacity="${v}"/>`))).wm!.opacity
    expect(await Promise.all(['32768f', '25%', '0', '2', 'x'].map(opacity))).toEqual([0.5, 0.25, 0, 1, undefined])
    expect((await read(art('', 'string="A"', '', 'rotation:-2949120fd'))).wm!.rot).toBe(-45)
    expect((await read(art('filled="f" strokecolor="red" fillcolor="blue"', 'string="A"'))).wm!.color).toBe('#ff0000')
    expect((await read(art('', 'string="A&#13;&#10;B"'))).wm!.text).toBe('A\nB')
  })

  test('a shape beside a shape type of WordArt is a shape', async () => {
    const x = await read(`${TYPE}<v:oval style="width:100pt;height:40pt" fillcolor="#00b050"/>`)
    expect(x.wm).toBeUndefined()
    expect(x.diagram?.els).toHaveLength(1)
  })
})

/** a group 200 x 100 pt large in 4000 x 2000 numbers of its own, over a yellow ground */
const group = (inner: string, attrs = 'coordsize="4000,2000"', style = '', ground = 'left:0;top:0;width:4000;height:2000') =>
  `<v:group style="position:absolute;margin-left:10pt;margin-top:10pt;width:200pt;height:100pt;${style}" ${attrs}>${TYPE}<v:rect style="position:absolute;${ground}" fillcolor="yellow"/>${inner}</v:group>`
const member = (place: string, path = 'string="HELLO"') => `<v:shape type="#_x0000_t136" style="position:absolute;${place}" fillcolor="red"><v:fill opacity=".5"/><v:textpath style="font-family:&quot;Test Em&quot;" ${path}/></v:shape>`
const HELLO = 'left:500;top:500;width:3000;height:1000'
/** the WordArt of a run in pt of its group: left, top, width, height */
const placed = (x: Shape) => x.arts?.map((a) => [a.wm.text, ...[a.box.x, a.box.y, a.box.w, a.box.h].map((v) => Math.round(v * 75) / 100)])

describe('WordArt in a group', () => {
  test('has its place and size in the numbers of the group, over the shapes beside it', async () => {
    const x = await read(group(member(HELLO)))
    expect([x.w, x.h, x.fl?.x, x.fl?.y, x.wm]).toEqual([200, 100, 10, 10, undefined])
    expect(placed(x)).toEqual([['HELLO', 25, 25, 150, 50]])
    expect(x.arts![0].wm).toEqual({ text: 'HELLO', font: expect.stringContaining('Test Em'), color: '#ff0000', opacity: 0.5 })
    expect(x.diagram!.els.map((e) => [e.t, e.box.w])).toEqual([['shape', expect.closeTo(266.67, 1)]])
  })
  test('where the numbers do not begin at 0, and in a group in a group', async () => {
    const at = 'left:-500;top:1500;width:3000;height:1000'
    expect(placed(await read(group(member(at), 'coordorigin="-1000,1000" coordsize="4000,2000"', '', 'left:-1000;top:1000;width:4000;height:2000')))).toEqual([['HELLO', 25, 25, 150, 50]])
    // (the inner group is the right half of the outer one: 100 x 100 pt)
    const inner = `<v:group style="position:absolute;left:2000;top:0;width:2000;height:2000" coordorigin="10,10" coordsize="100,100">${member('left:20;top:30;width:80;height:20')}</v:group>`
    expect(placed(await read(group(inner + member(HELLO, 'string="B"'))))).toEqual([['HELLO', 110, 20, 80, 20], ['B', 25, 25, 150, 50]])
  })
  test('turns with its group', async () => {
    const x = await read(group(`<v:group style="position:absolute;left:0;top:0;width:4000;height:2000;rotation:90" coordsize="4000,2000">${member(`${HELLO};rotation:-30`)}</v:group>`))
    expect(((x.arts![0].wm.rot ?? 0) + 360) % 360).toBe(60)
  })
  test('is left out where it is hidden, and so is that of a hidden group', async () => {
    const x = await read(group(member(`${HELLO};visibility:hidden`)))
    expect([x.arts, x.wm, x.diagram?.els.length]).toEqual([undefined, undefined, 1])
    const y = await read(`${group(member(HELLO), 'coordsize="4000,2000"', 'visibility:hidden')}<v:rect style="width:50pt;height:20pt" fillcolor="blue"/>`)
    expect([y.w, y.h, y.arts, y.wm]).toEqual([50, 20, undefined, undefined])
  })
})

test('a text path that is off: the shape is drawn without its text, alone and in a group', async () => {
  const x = await read('<v:rect style="width:100pt;height:40pt" fillcolor="#00b050"><v:textpath on="f" string="NO"/></v:rect>')
  expect([x.w, x.h, x.wm, x.diagram?.els.length]).toEqual([100, 40, undefined, 1])
  expect((await read(TYPE + art('', 'on="false" string="NO"'))).wm).toBeUndefined()
  const y = await read(group(member(HELLO, 'on="f" string="NO"') + member(HELLO, 'on="t" string="YES"')))
  expect(placed(y)).toEqual([['YES', 25, 25, 150, 50]])
})

describe('WordArt in the PDF', () => {
  const groups = async (path: string) => drawn(art('fillcolor="silver"', `style="font-family:&quot;Test Em&quot;" ${path}`, '<v:fill opacity=".5"/>'))
  const drawn = async (inner: string) => {
    const [page] = await docxPages(await open(pict(inner)), {
      fonts: new FontBook([{ family: 'Test Em', src: testFont({ family: 'Test Em', advance: 1000, space: 500 }) }]), part: async () => null, onWarning: () => {},
    })
    const all = (items: DrawItem[]): Extract<DrawItem, { t: 'group' }>[] => items.flatMap((i) => (i.t === 'group' ? [i, ...all(i.items)] : []))
    return all(page.items).filter((g) => g.opacity === 0.5)
  }
  test('is as wide and as high as its shape', async () => {
    const [g] = await groups('string="DRAFT"')
    const [a, b, c, d] = g.transform!
    // (500 px wide and 110 high at its size: 400 × 100 px)
    expect([a * 500, b, c, d * 110].map((v) => Math.round(v * 100) / 100)).toEqual([400, 0, 0, 100])
  })
  test('that of a group is at its place in it, as large as the group makes it', async () => {
    const at = async (inner: string) => (await drawn(group(inner)))[0].transform!
    const [a, b, c, d, e] = await at(member(HELLO))
    expect([a * 500, b, c, d * 110].map((v) => Math.round(v * 100) / 100)).toEqual([200, 0, 0, 66.67])
    const [, , , , right] = await at(member('left:1000;top:500;width:3000;height:1000'))
    expect(right - e).toBeCloseTo(100 / 3)
  })
  test('its lines share the height', async () => {
    const [one, two] = await groups('string="DRAFT&#10;AB"')
    expect(one.transform![3] * 110).toBeCloseTo(50)
    expect(two.transform![0] * 200).toBeCloseTo(400)
    expect(two.transform![5] - one.transform![5]).toBeCloseTo(50)
  })
})
