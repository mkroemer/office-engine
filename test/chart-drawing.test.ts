import { describe, expect, test } from 'bun:test'
import { DEFAULT_THEME } from '../src/core/theme'
import { readChart, type ChartModel, type RangeReader } from '../src/core/xlsx/chart'
import { renderChart } from '../src/core/xlsx/chart-svg'
import { textWidth } from '../src/core/diagram/svg'
import { parseXml } from '../src/core/xml'

const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const pts = (xs: (string | number | null)[]) => `<c:ptCount val="${xs.length}"/>${xs.map((x, i) => (x === null ? '' : `<c:pt idx="${i}"><c:v>${x}</c:v></c:pt>`)).join('')}`
const str = (xs: (string | number | null)[]) => `<c:strLit>${pts(xs)}</c:strLit>`
const nums = (xs: (string | number | null)[], f = 'General') => `<c:numLit><c:formatCode>${f}</c:formatCode>${pts(xs)}</c:numLit>`
const Q = ['Q1', 'Q2', 'Q3']

interface Ser {
  order?: number
  cats?: string
  /** elements before `c:cat` / after `c:val` */
  before?: string
  after?: string
}
const ser = (i: number, name: string, values: (number | null)[], o: Ser = {}) =>
  `<c:ser><c:idx val="${i}"/><c:order val="${o.order ?? i}"/><c:tx><c:v>${name}</c:v></c:tx>${o.before ?? ''}<c:cat>${o.cats ?? str(Q)}</c:cat><c:val>${nums(values)}</c:val>${o.after ?? ''}</c:ser>`
const axis = (tag: string, id: number, cross: number, pos: string, extra = '', reverse = false) =>
  `<c:${tag}><c:axId val="${id}"/><c:scaling><c:orientation val="${reverse ? 'maxMin' : 'minMax'}"/></c:scaling><c:axPos val="${pos}"/>${tag === 'valAx' ? '<c:majorGridlines/>' : ''}${extra}<c:crossAx val="${cross}"/></c:${tag}>`
const AXES = axis('catAx', 1, 2, 'b') + axis('valAx', 2, 1, 'l')
const IDS = '<c:axId val="1"/><c:axId val="2"/>'
const bar = (series: string, o: { dir?: string; grouping?: string; extra?: string } = {}) =>
  `<c:barChart><c:barDir val="${o.dir ?? 'col'}"/><c:grouping val="${o.grouping ?? 'clustered'}"/>${series}${o.extra ?? ''}${IDS}</c:barChart>`
const line = (series: string, extra = '') => `<c:lineChart><c:grouping val="standard"/>${series}${extra}${IDS}</c:lineChart>`
const two = ser(0, 'North', [20, 35, 30]) + ser(1, 'South', [15, 10, 25])

const chart = (plot: string, o: { legend?: string; top?: string } = {}) =>
  `<c:chartSpace ${NS}>${o.top ?? ''}<c:chart><c:autoTitleDeleted val="1"/><c:plotArea>${plot}</c:plotArea>${o.legend === undefined ? '' : `<c:legend><c:legendPos val="${o.legend}"/></c:legend>`}</c:chart></c:chartSpace>`

async function model(xml: string, read: RangeReader = async () => null): Promise<ChartModel> {
  const m = await readChart(parseXml(xml), { theme: DEFAULT_THEME, date1904: false, read })
  expect(m).not.toBeNull()
  return m!
}
async function draw(xml: string, w = 480, h = 320): Promise<string> {
  const svg = renderChart(await model(xml), w, h)
  expect(svg).not.toMatch(/NaN|Infinity/)
  return svg
}

interface Text {
  text: string
  x: number
  y: number
}
/** the picture's texts, in drawing order, turned ones with their angle's anchor point */
const texts = (svg: string): Text[] => [...svg.matchAll(/<text x="([-\d.]+)" y="([-\d.]+)"[^>]*>([^<]*)<\/text>/g)].map((m) => ({ x: Number(m[1]), y: Number(m[2]), text: m[3] }))
const at = (svg: string, text: string) => {
  const t = texts(svg).find((x) => x.text === text)
  expect(t, `"${text}" is drawn`).toBeDefined()
  return t!
}
const attr = (tag: string, name: string) => Number(new RegExp(` ${name}="([-\\d.]+)"`).exec(tag)![1])
/** the bars (the rects inside the plot's clip) */
const bars = (svg: string) =>
  [...(svg.split('clip-path="url(#de-plot)">')[1] ?? '').split('</g>')[0].matchAll(/<rect [^>]*\/>/g)].map((m) => ({
    x: attr(m[0], 'x'),
    y: attr(m[0], 'y'),
    w: attr(m[0], 'width'),
    h: attr(m[0], 'height'),
    fill: /fill="([^"]+)"/.exec(m[0])![1],
  }))

describe('axes and their labels', () => {
  const profit = ser(0, 'Profit', [20, -30, 15])
  const catAx = (pos: string, v = 'nextTo') => axis('catAx', 1, 2, pos, `<c:tickLblPos val="${v}"/>`)

  test('with negative values the category labels stand next to the axis at zero, over the bars', async () => {
    const svg = await draw(chart(bar(profit) + catAx('b') + axis('valAx', 2, 1, 'l')))
    const zero = at(svg, '0').y
    for (const q of Q) expect(at(svg, q).y - zero).toBeLessThan(30)
    expect(at(svg, 'Q1').y).toBeGreaterThan(zero)
    expect(at(svg, '-40').y - at(svg, 'Q1').y).toBeGreaterThan(80)
    // drawn after the bars, so that a bar below zero does not cover its name
    expect(svg.indexOf('>Q2<')).toBeGreaterThan(svg.lastIndexOf('<rect'))
  })

  test('labels "low" stay at the bottom, "high" go to the top; a value axis "high" goes right', async () => {
    const low = await draw(chart(bar(profit) + catAx('b', 'low') + axis('valAx', 2, 1, 'l')))
    expect(at(low, 'Q1').y).toBeGreaterThan(at(low, '-40').y)
    const high = await draw(chart(bar(profit) + catAx('b', 'high') + axis('valAx', 2, 1, 'l', '<c:tickLblPos val="high"/>')))
    expect(at(high, 'Q1').y).toBeLessThan(at(high, '30').y)
    expect(at(high, '30').x).toBeGreaterThan(at(high, 'Q3').x)
  })

  test('a horizontal bar chart: the names next to the axis at zero', async () => {
    const svg = await draw(chart(bar(profit, { dir: 'bar' }) + catAx('l') + axis('valAx', 2, 1, 'b')))
    const zero = at(svg, '0').x
    expect(zero - at(svg, 'Q1').x).toBeCloseTo(4, 0)
  })

  test('bars with the categories reversed: the value axis moves to the top', async () => {
    const plot = (reverse: boolean) => bar(two, { dir: 'bar' }) + axis('catAx', 1, 2, 'l', '', reverse) + axis('valAx', 2, 1, 'b')
    const svg = await draw(chart(plot(true)))
    expect(at(svg, '0').y).toBeLessThan(at(svg, 'Q1').y)
    expect(at(await draw(chart(plot(false))), '0').y).toBeGreaterThan(at(svg, 'Q3').y)
  })

  test('a reversed value axis takes the category axis and its labels to the top', async () => {
    const svg = await draw(chart(bar(two) + axis('catAx', 1, 2, 'b') + axis('valAx', 2, 1, 'l', '', true)))
    expect(at(svg, 'Q1').y).toBeLessThan(at(svg, '0').y)
  })

  test('a scatter chart crosses its axes at zero, the labels beside them', async () => {
    const xy = `<c:ser><c:idx val="0"/><c:order val="0"/><c:xVal>${nums([-5, -2, 6])}</c:xVal><c:yVal>${nums([-3, 5, 9])}</c:yVal></c:ser>`
    const svg = await draw(chart(`<c:scatterChart><c:scatterStyle val="lineMarker"/>${xy}${IDS}</c:scatterChart>` + axis('valAx', 1, 2, 'b') + axis('valAx', 2, 1, 'l')))
    // the Y labels stand left of zero, in the middle of the plot, and the X labels under zero
    const corner = at(svg, '-6')
    expect(at(svg, '10').x).toBeGreaterThan(corner.x + 50)
    expect(corner.y).toBeLessThan(at(svg, '-4').y)
  })

  test('a scatter line is straight or a curve as its series says, else as the chart style does', async () => {
    const xy = (i: number, smooth: string) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:xVal>${nums([1, 2, 3, 4])}</c:xVal><c:yVal>${nums([2, 9, 3, 3])}</c:yVal>${smooth}</c:ser>`
    const curved = async (style: string, ...smooth: string[]) => {
      const svg = await draw(chart(`<c:scatterChart>${style && `<c:scatterStyle val="${style}"/>`}${smooth.map((s, i) => xy(i, s)).join('')}${IDS}</c:scatterChart>` + axis('valAx', 1, 2, 'b') + axis('valAx', 2, 1, 'l')))
      return [...svg.matchAll(/<path d="M[-\d. ]+(L|C)/g)].map((m) => m[1] === 'C')
    }
    const [no, yes, bare] = ['<c:smooth val="0"/>', '<c:smooth val="1"/>', '<c:smooth/>']
    // each series of one chart by its own word
    for (const style of ['smoothMarker', 'smooth']) expect(await curved(style, no, yes, bare, '')).toEqual([false, true, true, true])
    for (const style of ['lineMarker', 'line', '']) expect(await curved(style, no, yes, bare, '')).toEqual([false, true, true, false])
    // a line chart has no such style: without a word its lines are straight
    const lines = await draw(chart(line([no, yes, bare, ''].map((after, i) => ser(i, 'S', [2, 9, 3], { after })).join('')) + AXES))
    expect([...lines.matchAll(/<path d="M[-\d. ]+(L|C)/g)].map((m) => m[1])).toEqual(['L', 'C', 'C', 'L'])
  })

  test('long category labels end inside the chart, cut where they would take too much of it', async () => {
    const names = Array.from({ length: 8 }, (_, i) => `Category ${i + 1} quarterly total`)
    const svg = await draw(chart(bar(ser(0, 'V', [1, 2, 3, 4, 5, 6, 7, 8], { cats: str(names) })) + AXES))
    const first = texts(svg).find((t) => t.text.startsWith('Category 1'))!
    // turned by 45°, ending at its category: it runs that much of its width to the left
    const { textWidth } = await import('../src/core/diagram/svg')
    expect(first.x - textWidth(first.text, 13.33) * Math.SQRT1_2).toBeGreaterThan(0)
    const huge = await draw(chart(bar(ser(0, 'V', [1], { cats: str(['word '.repeat(2000)]) }), { dir: 'bar' }) + AXES))
    const cut = texts(huge).find((t) => t.text.startsWith('word'))!
    expect(cut.text.endsWith('…')).toBe(true)
    expect(cut.x - textWidth(cut.text, 13.33)).toBeGreaterThan(0)
  })

  test('tickLblSkip labels every n-th category', async () => {
    const svg = await draw(chart(bar(two) + axis('catAx', 1, 2, 'b', '<c:tickLblSkip val="2"/>') + axis('valAx', 2, 1, 'l')))
    expect(svg).toContain('>Q3<')
    expect(svg).not.toContain('>Q2<')
  })

  test('rounded corners of the chart area', async () => {
    expect(await draw(chart(bar(two) + AXES, { top: '<c:roundedCorners val="1"/>' }))).toContain('rx="8"')
    expect(await draw(chart(bar(two) + AXES, { top: '<c:roundedCorners val="0"/>' }))).not.toContain('rx="8"')
  })
})

describe('multi-level categories', () => {
  const lvl = (xs: [number, string][]) => `<c:lvl>${xs.map(([i, v]) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:lvl>`
  const cache = `<c:multiLvlStrCache><c:ptCount val="4"/>${lvl([[0, 'Q1'], [1, 'Q2'], [2, 'Q1'], [3, 'Q2']])}${lvl([[0, '2025'], [2, '2026']])}</c:multiLvlStrCache>`
  const cats = (f: string) => `<c:multiLvlStrRef>${f ? `<c:f>${f}</c:f>` : ''}${cache}</c:multiLvlStrRef>`
  const columns = (f: string, dir = 'col') => chart(bar(ser(0, 'Sales', [1, 2, 3, 4], { cats: cats(f) }), { dir }) + AXES)
  const cells = (values: (string | number | null)[], cols: number, hidden: boolean[] = []): RangeReader => async () => ({
    values,
    formats: values.map(() => undefined),
    hidden: values.map((_, k) => !!hidden[k]),
    cols,
  })
  const read = (m: ChartModel) => [m.groups[0].series[0].cats, m.groups[0].series[0].catLevels]
  const WANT = [['Q1', 'Q2', 'Q1', 'Q2'], [['2025', '', '2026', '']]]

  test('saved levels, and cells by columns or by rows: the innermost labels the points', async () => {
    expect(read(await model(columns('')))).toEqual(WANT)
    expect(read(await model(columns('S!$A$1:$B$4'), cells([2025, 'Q1', null, 'Q2', 2026, 'Q1', null, 'Q2'], 2)))).toEqual(WANT)
    expect(read(await model(columns('S!$A$1:$D$2'), cells([2025, null, 2026, null, 'Q1', 'Q2', 'Q1', 'Q2'], 4)))).toEqual(WANT)
  })

  test('a group whose first row is hidden is named at its first row shown', async () => {
    const m = await model(columns('S!$A$1:$B$4').replace('</c:chart>', '<c:plotVisOnly val="1"/></c:chart>'), async (ref) => {
      const hidden = [false, false, false, false, true, true, false, false]
      if (ref === 'S!$A$1:$B$4') return (await cells([2025, 'Q1', null, 'Q2', 2026, 'Q1', null, 'Q2'], 2, hidden)(ref))!
      return null
    })
    // (the values, saved in the file, are not filtered here: only the categories' reference is read)
    expect(m.groups[0].series[0].cats.slice(0, 3)).toEqual(['Q1', 'Q2', 'Q1'])
  })

  test('the outer level is written under the inner one, centered over its categories, with lines between', async () => {
    const svg = await draw(columns(''))
    const [q1, q2, y1, y2] = [texts(svg).filter((t) => t.text === 'Q1'), texts(svg).filter((t) => t.text === 'Q2'), at(svg, '2025'), at(svg, '2026')]
    expect([q1.length, q2.length]).toEqual([2, 2])
    expect(y1.y).toBeGreaterThan(q1[0].y)
    expect(y1.x).toBeCloseTo((q1[0].x + q2[0].x) / 2, 0)
    expect(y2.x).toBeCloseTo((q1[1].x + q2[1].x) / 2, 0)
    const bar0 = await draw(columns('', 'bar'))
    expect(at(bar0, '2025').x).toBeLessThan(at(bar0, 'Q1').x)
    // noMultiLvlLbl: the innermost alone
    expect(await draw(columns('').replace('<c:crossAx val="2"/>', '<c:crossAx val="2"/><c:noMultiLvlLbl val="1"/>'))).not.toContain('>2025<')
  })
})

describe('series and legend order', () => {
  test('series are drawn and listed by c:order, colored by c:idx', async () => {
    const m = await model(chart(bar(ser(0, 'North', [20, 35, 30], { order: 1 }) + ser(1, 'South', [15, 10, 25], { order: 0 })) + AXES, { legend: 'r' }))
    expect(m.groups[0].series.map((s) => [s.name, s.fill])).toEqual([['South', '#ed7d31'], ['North', '#4472c4']])
    const svg = renderChart(m, 480, 320)
    expect(at(svg, 'South').y).toBeLessThan(at(svg, 'North').y)
    expect(bars(svg)[0].fill).toBe('#ed7d31')
  })

  test('a long name in the legend is written in several lines, whole, inside the chart and off the plot', async () => {
    const A = 'Total revenue of the northern region before discounts and returns'
    const B = 'Orders'
    const xml = (pos: string, a = A) => chart(bar(ser(0, a, [20, 35, 30]) + ser(1, B, [15, 10, 25])) + AXES, { legend: pos })
    const names = (svg: string) => texts(svg).filter((t) => !/^(Q\d|-?\d+)$/.test(t.text))
    const keys = (svg: string) => [...svg.matchAll(/<rect x="([-\d.]+)" y="([-\d.]+)" width="([\d.]+)" height="\3"/g)].map((m) => ({ x: +m[1], y: +m[2] + +m[3] / 2 }))
    for (const [pos, w] of [['r', 480], ['tr', 480], ['l', 480], ['b', 300], ['t', 300], ['r', 200]] as const) {
      const svg = await draw(xml(pos), w)
      const lines = names(svg)
      const mine = lines.slice(0, -1)
      expect(mine.length).toBeGreaterThan(1)
      expect(mine.map((t) => t.text).join(' ')).toBe(A)
      for (const t of lines) expect(t.x + textWidth(t.text, 10 * 96 / 72)).toBeLessThanOrEqual(w)
      // one under the other, each a line down, at one left edge; the other name is clear of them
      for (let i = 1; i < mine.length; i++) (expect(mine[i].x).toBe(mine[0].x), expect(mine[i].y - mine[i - 1].y).toBeGreaterThan(12))
      const other = lines.at(-1)!
      expect(other.text).toBe(B)
      if (other.x === mine[0].x) expect(other.y - mine.at(-1)!.y).toBeGreaterThan(12)
      // the key at the first line
      expect(keys(svg)).toHaveLength(2)
      expect(Math.abs(keys(svg)[0].y - (mine[0].y - 4.5))).toBeLessThan(3)
      // off the plot: the columns begin after a legend at the left, end before one at the right
      const box = bars(svg)
      if (pos === 'l') expect(Math.min(...box.map((b) => b.x))).toBeGreaterThan(Math.max(...lines.map((t) => t.x + textWidth(t.text, 10 * 96 / 72))))
      if (pos === 'r') expect(Math.max(...box.map((b) => b.x + b.w))).toBeLessThan(keys(svg)[0].x)
    }
    // short names: one line, as ever
    expect(names(await draw(xml('r', 'Sales'))).map((t) => t.text)).toEqual(['Sales', B])
  })

  test('beside a plot that the file places, a long legend name has the room that is free there', async () => {
    const A = 'Total revenue of the northern region before discounts and returns, all branches'
    const B = 'Costs of the southern region with rent, wages and energy, all of the branches'
    const inner = (x: number, y: number, w: number, h: number, target = '<c:layoutTarget val="inner"/>') =>
      `<c:layout><c:manualLayout>${target}<c:xMode val="edge"/><c:yMode val="edge"/><c:x val="${x}"/><c:y val="${y}"/><c:w val="${w}"/><c:h val="${h}"/></c:manualLayout></c:layout>`
    const plot = bar(ser(0, A, [20, 35, 30]) + ser(1, B, [15, 10, 25]))
    const title = '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Quarter</a:t></a:r></a:p></c:rich></c:tx></c:title>'
    const turned = '<c:txPr><a:bodyPr rot="-5400000"/><a:p/></c:txPr>'
    const split = (svg: string) => {
      const all = texts(svg)
      const own = (t: Text) => /^(Q\d|-?\d+|Quarter)$/.test(t.text)
      return { names: all.filter((t) => !own(t)), others: all.filter(own) }
    }
    const PX = 96 / 72
    const right = (t: Text) => t.x + textWidth(t.text, 10 * PX)

    // no room for a second line under the plot: a name stays in its line, as it was before names took several
    const low = split(await draw(chart(inner(0.1, 0.05, 0.85, 0.78) + plot + AXES, { legend: 'b' })))
    expect(low.names).toHaveLength(2)
    for (const t of low.names) (expect(t.text).toEndWith('…'), expect(right(t)).toBeLessThanOrEqual(480))
    // the same above it
    const high = split(await draw(chart(inner(0.1, 0.13, 0.85, 0.75) + plot + AXES, { legend: 't' })))
    expect(high.names).toHaveLength(2)
    expect(Math.max(...high.names.map((t) => t.y))).toBeLessThan(0.13 * 320)

    // room for them: whole, and under what the axis has there, also a title and turned labels
    for (const [h, extra] of [[0.6, ''], [0.52, title], [0.5, turned]] as const) {
      const svg = await draw(chart(inner(0.1, 0.05, 0.85, h) + plot + axis('catAx', 1, 2, 'b', extra) + axis('valAx', 2, 1, 'l'), { legend: 'b' }))
      const { names, others } = split(svg)
      expect(names.map((t) => t.text).join(' ')).toBe(`${A} ${B}`)
      const lowest = Math.max(...others.map((t) => t.y + (extra === turned && /^Q/.test(t.text) ? textWidth(t.text, 10 * PX) : 0)))
      expect(names[0].y - 10 * PX).toBeGreaterThanOrEqual(lowest - 1)
    }

    // beside it: as wide as the free part, off the axis' numbers and the columns
    for (const pos of ['l', 'r', 'tr']) for (const target of [undefined, '']) {
      const svg = await draw(chart(inner(pos === 'l' ? 0.32 : 0.1, 0.05, 0.6, 0.8, target) + plot + AXES, { legend: pos }))
      const { names, others } = split(svg)
      expect(names.length).toBeGreaterThan(4)
      expect(names.map((t) => t.text).join(' ')).toBe(`${A} ${B}`)
      if (pos === 'l') expect(Math.max(...names.map(right))).toBeLessThan(Math.min(...others.map((t) => t.x - (/^\d+$/.test(t.text) ? textWidth(t.text, 10 * PX) : 0))))
      else expect(Math.min(...names.map((t) => t.x))).toBeGreaterThan(Math.max(...bars(svg).map((b) => b.x + b.w)))
    }
    // no room beside it: one line a name
    for (const pos of ['l', 'r']) expect(split(await draw(chart(inner(0.02, 0.05, 0.96, 0.8) + plot + AXES, { legend: pos }))).names).toHaveLength(2)

    // 3D columns and a pie: the same
    const solid = (h: number) => chart(inner(0.1, 0.05, 0.85, h) + plot.replaceAll('barChart>', 'bar3DChart>') + AXES, { legend: 'b' }).replace('<c:plotArea>', '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D><c:plotArea>')
    expect(split(await draw(solid(0.78))).names).toHaveLength(2)
    expect(split(await draw(solid(0.6))).names.map((t) => t.text).join(' ')).toBe(`${A} ${B}`)
    const round = (h: number) => chart(inner(0.3, 0.05, 0.4, h) + `<c:pieChart><c:varyColors val="1"/>${ser(0, 'P', [1, 2], { cats: str([A, B]) })}</c:pieChart>`, { legend: 'b' })
    expect(split(await draw(round(0.85))).names).toHaveLength(2)
    expect(split(await draw(round(0.65))).names.map((t) => t.text).join(' ')).toBe(`${A} ${B}`)
  })

  test('a legend name without a space is broken within it, and names too long for the chart end in an ellipsis', async () => {
    const legend = async (names: string[], pos = 'r', h = 320) => {
      const svg = await draw(chart(bar(names.map((n, i) => ser(i, n, [i + 1])).join('')) + AXES, { legend: pos }), 480, h)
      return texts(svg).filter((t) => !/^(Q\d|-?[\d.]+)$/.test(t.text))
    }
    const word = 'Donaudampfschifffahrtsgesellschaftskapitänswitwenrente'
    const parts = await legend([word])
    expect(parts.length).toBeGreaterThan(1)
    expect(parts.map((t) => t.text).join('')).toBe(word)
    // what is one character to a reader is not taken apart
    for (const one of ['😀', 'e\u0301', '👩\u200d💻', '👍🏽', '👩🏽\u200d💻', '🇻🇳', '1\ufe0f\u20e3']) {
      for (const before of ['', 'i', 'ii', 'a', 'aa', 'W']) {
        const lines = await legend([before + one.repeat(60)])
        expect(lines.length).toBeGreaterThan(1)
        expect([one, before, lines.map((t) => t.text.replaceAll(one, '')).join('')]).toEqual([one, before, before])
      }
    }
    for (const pos of ['r', 'b']) {
      const lines = await legend(['a long name '.repeat(5000), 'Orders'], pos)
      expect(lines.length).toBeLessThan(30)
      expect(lines.some((t) => t.text.endsWith('…'))).toBe(true)
      expect(lines.at(-1)!.text).toBe('Orders')
      for (const t of lines) (expect(t.y).toBeLessThanOrEqual(320), expect(t.y).toBeGreaterThan(0))
    }
    // many names: the long ones get fewer lines before one falls out below
    const many = Array.from({ length: 12 }, (_, i) => `Series number ${i} with a name that is long`)
    const lines = await legend(many)
    expect(Math.max(...lines.map((t) => t.y))).toBeLessThanOrEqual(320)
    for (const n of many) expect(lines.some((t) => n.startsWith(t.text.replace('…', '').trim()))).toBe(true)
  })

  test('a legend name too long to be laid out ends in an ellipsis where there would be room for all its lines, too', async () => {
    const legend = async (name: string, w: number, h: number) => {
      const svg = await draw(chart(bar(ser(0, name, [1])) + AXES, { legend: 'r' }), w, h)
      return texts(svg).filter((t) => !/^(Q\d|-?[\d.]+)$/.test(t.text)).map((t) => t.text)
    }
    for (const n of [1001, 1500]) for (const unit of ['word ', '😀', 'a😀', '👩\u200d💻', 'e\u0301'])
      for (const [w, h] of [[3000, 1500], [600, 400]]) {
        // (the last character is told from the others)
        const name = unit.repeat(n).slice(0, n - 1).replace(/[\uD800-\uDBFF]$/, 'x') + 'z'
        const lines = await legend(name, w, h)
        const said = lines.join(unit === 'word ' ? ' ' : '')
        expect(said.endsWith('…')).toBe(true)
        expect(name.startsWith(said.slice(0, -1).trimEnd())).toBe(true)
        // no half of a character
        expect(said).not.toMatch(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|\ufffd/)
      }
    // as many as are laid out: whole
    const whole = 'word '.repeat(200).trim()
    expect((await legend(whole, 3000, 1500)).join(' ')).toBe(whole)
    // spaces behind a name are not a part left out
    expect((await legend(`${whole}${' '.repeat(500)}`, 3000, 1500)).join(' ')).toBe(whole)
  })

  test('a deleted legend entry stays with its series when the order moves it', async () => {
    const xml = chart(bar(ser(0, 'North', [1], { order: 1 }) + ser(1, 'South', [1], { order: 0 })) + AXES, { legend: 'r' })
    const svg = await draw(xml.replace('<c:legendPos val="r"/>', '<c:legendPos val="r"/><c:legendEntry><c:idx val="0"/><c:delete val="1"/></c:legendEntry>'))
    expect(svg).toContain('>South<')
    expect(svg).not.toContain('>North<')
  })

  test('stacked columns and areas beside the plot are listed from the top of the stack', async () => {
    const above = async (plot: string, legend: string) => {
      const svg = await draw(chart(plot + AXES, { legend }))
      return at(svg, 'South').y < at(svg, 'North').y || (at(svg, 'South').y === at(svg, 'North').y && at(svg, 'South').x < at(svg, 'North').x)
    }
    const area = `<c:areaChart><c:grouping val="stacked"/>${two}${IDS}</c:areaChart>`
    expect(await above(bar(two, { grouping: 'stacked' }), 'r')).toBe(true)
    expect(await above(bar(two, { grouping: 'percentStacked' }), 'l')).toBe(true)
    expect(await above(area, 'r')).toBe(true)
    expect(await above(bar(two, { grouping: 'stacked' }), 'b')).toBe(false)
    expect(await above(bar(two), 'r')).toBe(false)
    expect(await above(bar(two, { grouping: 'stacked', dir: 'bar' }), 'r')).toBe(false)
  })
})

describe('date axes', () => {
  const dates = (xs: number[]) => `<c:numRef><c:numCache><c:formatCode>d\\-mmm</c:formatCode>${pts(xs)}</c:numCache></c:numRef>`
  const JAN1 = 46023
  const plot = (xs: number[], ax = '') => chart(line(ser(0, 'V', xs.map((_, i) => i + 1), { cats: dates(xs) })) + axis('dateAx', 1, 2, 'b', ax) + axis('valAx', 2, 1, 'l'))
  const labels = (svg: string) => texts(svg).map((t) => t.text).filter((t) => /-[A-Z]/.test(t))

  test('labels at regular steps over the whole span, not at the points alone', async () => {
    const got = labels(await draw(plot([JAN1, JAN1 + 1, JAN1 + 30])))
    expect(got.length).toBeGreaterThan(4)
    expect(got[0]).toBe('1-Jan')
    const days = got.map((t) => Number(t.split('-')[0]))
    expect(new Set(days.slice(1).map((d, i) => d - days[i])).size).toBe(1)
  })

  test("the file's major unit, in its time unit", async () => {
    const got = labels(await draw(plot([JAN1, JAN1 + 120], '<c:baseTimeUnit val="days"/><c:majorUnit val="1"/><c:majorTimeUnit val="months"/>')))
    expect(got).toEqual(['1-Jan', '1-Feb', '1-Mar', '1-Apr', '1-May'])
  })

  test('points are joined in the order of their dates', async () => {
    const svg = await draw(plot([JAN1 + 30, JAN1, JAN1 + 1]))
    const d = /<path d="M([^"]*)"/.exec(svg)![1]
    const xs = d.split(/[ML]/).map((p) => Number(p.trim().split(' ')[0]))
    expect(xs).toEqual([...xs].sort((a, b) => a - b))
  })

  test('dates far apart, a major unit of 0, dates no calendar has', async () => {
    for (const xs of [[1, 2_000_000], [-5e15, 5e15], [JAN1, JAN1]]) {
      const svg = await draw(plot(xs, '<c:majorUnit val="0"/><c:baseTimeUnit val="days"/>'))
      expect(svg.length).toBeLessThan(100_000)
    }
    await draw(plot([1, 2_000_000], '<c:majorUnit val="1"/><c:baseTimeUnit val="days"/>'))
  })
})

describe('data labels', () => {
  const C15 = 'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"'
  const dl = (extra = '') => `<c:dLbls>${extra}<c:showVal val="1"/></c:dLbls>`
  const north = (o: Ser) => ser(0, 'North', [21, 33, 27], o)
  const fill = (svg: string, text: string) => new RegExp(`fill="([^"]+)"[^>]*>${text}<`).exec(svg)![1]

  test('an area chart shows its values at the top of each point', async () => {
    const svg = await draw(chart(`<c:areaChart><c:grouping val="standard"/>${north({ after: dl() })}${IDS}</c:areaChart>` + AXES))
    expect(at(svg, '33').y).toBeLessThan(at(svg, '21').y)
  })

  test("a point's own text, with runs and fields, in place of its value", async () => {
    const own = `<c:dLbl><c:idx val="1"/><c:tx><c:rich><a:p><a:r><a:rPr b="1" sz="1400"/><a:t>Record! </a:t></a:r><a:fld type="VALUE" id="{1}"><a:t>[VALUE]</a:t></a:fld></a:p></c:rich></c:tx></c:dLbl>`
    const svg = await draw(chart(bar(north({ after: dl(own) })) + AXES))
    expect(svg).toContain('<tspan font-size="18.67" font-weight="bold">Record! </tspan><tspan>33</tspan>')
    expect(texts(svg).filter((t) => t.text === '33')).toHaveLength(0)
  })

  test('texts from a range of cells, cached and read, with the separator', async () => {
    const after = (f: string) =>
      dl(`<c:separator>; </c:separator><c:extLst><c:ext ${C15}><c15:showDataLabelsRange val="1"/></c:ext></c:extLst>`) +
      `<c:extLst><c:ext ${C15}><c15:datalabelsRange>${f}<c15:dlblRangeCache>${pts(['low', 'top', 'mid'])}</c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>`
    const xml = (f: string) => chart(bar(north({ after: after(f) })) + AXES)
    expect(await draw(xml(''))).toContain('>low; 21<')
    const m = await model(xml('<c15:f>S!$C$1:$C$3</c15:f>'), async () => ({ values: ['a', 'b', 'c'], formats: [], hidden: [false, false, false] }))
    expect(renderChart(m, 480, 320)).toContain('>b; 33<')
  })

  test('a line chart puts labels where the file says: below, right, left', async () => {
    const place = async (pos: string) => at(await draw(chart(line(north({ after: dl(pos) })) + AXES)), '33')
    const [above, below, right, left] = [await place(''), await place('<c:dLblPos val="b"/>'), await place('<c:dLblPos val="r"/>'), await place('<c:dLblPos val="l"/>')]
    expect(below.y).toBeGreaterThan(above.y + 20)
    expect(right.x).toBeGreaterThan(above.x)
    expect(left.x).toBeLessThan(above.x)
  })

  test('a label moved away keeps a line to its point where the chart shows leader lines', async () => {
    const pie = (leaders: number) =>
      chart(`<c:pieChart><c:varyColors val="1"/>${north({ after: dl(`<c:dLbl><c:idx val="1"/><c:layout><c:manualLayout><c:x val="0.2"/><c:y val="0.2"/></c:manualLayout></c:layout><c:showVal val="1"/></c:dLbl><c:showLeaderLines val="${leaders}"/>`) })}</c:pieChart>`)
    const moved = await draw(pie(1))
    expect(moved).toContain('<line ')
    expect(await draw(pie(0))).not.toContain('<line ')
    const still = await draw(pie(0).replace('<c:x val="0.2"/><c:y val="0.2"/>', ''))
    expect(at(moved, '33').x - at(still, '33').x).toBeCloseTo(96, 0)
  })

  test('the color where the file gives none: the text color, white or black on a fill it cannot be read on', async () => {
    const stacked = (color: string, values = [21, 33, 27]) =>
      chart(bar(ser(0, 'A', values, { before: `<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr>`, after: dl() }), { grouping: 'stacked' }) + AXES)
    expect(fill(await draw(stacked('1F3864')), '33')).toBe('#ffffff')
    expect(fill(await draw(stacked('FFE699')), '33')).toBe('#595959')
    // wider than its column: in the text color, which can be read beside it too
    const wide = await draw(stacked('1F3864', [1234567890, 2234567890, 3]), 240, 200)
    expect(fill(wide, '1234567890')).toBe('#595959')
    // the file's color is kept
    const own = stacked('1F3864').replace('<c:dLbls>', '<c:dLbls><c:txPr><a:p><a:pPr><a:defRPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr>')
    expect(fill(await draw(own), '33').toLowerCase()).toBe('#ff0000')
  })

  test('an axis title from a cell, and display units with their name', async () => {
    const value = (extra: string) => chart(bar(ser(0, 'V', [500000, 3000000])) + axis('catAx', 1, 2, 'b') + axis('valAx', 2, 1, 'l', extra))
    const title = `<c:title><c:tx><c:strRef><c:f>S!$A$1</c:f><c:strCache>${pts(['Cached name'])}</c:strCache></c:strRef></c:tx></c:title>`
    expect(await draw(value(title))).toContain('>Cached name<')
    const m = await model(value(title), async () => ({ values: ['From cell'], formats: [], hidden: [false] }))
    expect(renderChart(m, 480, 320)).toContain('>From cell<')
    const svg = await draw(value('<c:dispUnits><c:builtInUnit val="millions"/><c:dispUnitsLbl/></c:dispUnits>'))
    expect(svg).toContain('>Millions<')
    expect(svg).toContain('>2.5<')
    expect(svg).not.toContain('>500000<')
    for (const by of ['0', '-5', 'NaN', '1e999']) expect(await draw(value(`<c:dispUnits><c:custUnit val="${by}"/></c:dispUnits>`))).toContain('>3000000<')
  })

  test('the values in data labels are in the display units of their axis', async () => {
    const unit = (u: string, name = '') => `<c:dispUnits>${u}${name}</c:dispUnits>`
    const M = unit('<c:builtInUnit val="millions"/>')
    const [a, b] = [74_460_000, -58_200_000]
    const v = (i: number, o: Ser = {}, values = [a, null, b]) => ser(i, 'V', values, { after: dl('<c:numFmt formatCode="#,##0.0" sourceLinked="0"/>'), ...o })
    const axes = (u: string, id = 1) => axis('catAx', id, id + 1, 'b') + axis('valAx', id + 1, id, 'l', u)
    const has = async (plot: string, ...want: string[]) => {
      const svg = await draw(chart(plot))
      for (const w of want) expect(svg).toContain(`>${w}<`)
      return svg
    }
    for (const plot of [bar(v(0)), bar(v(0), { dir: 'bar' }), bar(v(0), { grouping: 'stacked' }), line(v(0)), `<c:areaChart>${v(0)}${IDS}</c:areaChart>`, `<c:radarChart><c:radarStyle val="marker"/>${v(0)}${IDS}</c:radarChart>`])
      expect(await has(plot + axes(M), '74.5', '-58.2')).not.toContain('>74,460,000.0<')
    const xy = v(0).replace('<c:cat>', '<c:xVal>').replace('</c:cat>', '</c:xVal>').replace('<c:val>', '<c:yVal>').replace('</c:val>', '</c:yVal>')
    // (the unit of the X axis is not that of the Y values)
    await has(`<c:scatterChart>${xy}${IDS}</c:scatterChart>` + axis('valAx', 1, 2, 'b', M) + axis('valAx', 2, 1, 'l', unit('<c:custUnit val="1000"/>')), '74,460.0')
    // each series by the axis it is on; a pie has none
    const two = bar(v(0)) + line(v(1, {}, [2_000_000, 1, 3])).replaceAll(IDS, '<c:axId val="3"/><c:axId val="4"/>')
    await has(two + axes(M) + axes(unit('<c:builtInUnit val="thousands"/>'), 3), '74.5', '2,000.0')
    await has(two + axes(M) + axes('', 3), '74.5', '2,000,000.0')
    await has(two + axes('') + axes(M, 3), '74,460,000.0', '2.0')
    // the source's format, a value as a field of the label's own text, and what is no value of the axis: a share, a text of a cell
    await has(bar(v(0, { after: dl() })) + axes(M), '74.46', '-58.2')
    const own = '<c:dLbls><c:dLbl><c:idx val="0"/><c:tx><c:rich><a:p><a:fld type="VALUE"><a:t>[VALUE]</a:t></a:fld></a:p></c:rich></c:tx><c:showVal val="1"/></c:dLbl><c:showVal val="1"/></c:dLbls>'
    expect(await draw(chart(bar(v(0, { after: own })) + axes(M)))).toMatch(/<tspan[^>]*>74\.46</)
    for (const bad of ['0', '-5', 'x']) await has(bar(v(0)) + axes(unit(`<c:custUnit val="${bad}"/>`)), '74,460,000.0')
  })

  test("a format linked to the source is the values' own", async () => {
    const svg = await draw(chart(bar(ser(0, 'V', [0.5]).replace('General', '0%')) .replace('</c:ser>', `${dl('<c:numFmt formatCode="General" sourceLinked="1"/>')}</c:ser>`) + AXES))
    expect(svg).toContain('>50%<')
  })
})

describe('trend lines, error bars, the data table, drop lines', () => {
  const Y = [12, 19, 15, 28, 33, 30]
  const six = str(['a', 'b', 'c', 'd', 'e', 'f'])
  const series = (after: string, values = Y) => ser(0, 'North', values, { cats: six, after })
  const trend = (type: string, extra = '') => `<c:trendline><c:trendlineType val="${type}"/>${extra}<c:dispRSqr val="1"/><c:dispEq val="1"/></c:trendline>`
  const columns = (after: string, values = Y) => chart(bar(series(after, values)) + AXES, { legend: 'r' })
  const equation = async (xml: string) => texts(await draw(xml)).filter((t) => /^(y =|R²)/.test(t.text)).map((t) => t.text)

  test('linear, polynomial, exponential, power and logarithmic fits, with their equations and R²', async () => {
    expect(await equation(columns(trend('linear')))).toEqual(['y = 4.1429x + 8.3333', 'R² = 0.8013'])
    const x = [1, 2, 3, 4, 5, 6]
    expect(await equation(columns(trend('poly', '<c:order val="2"/>'), x.map((v) => 2 * v * v - 3 * v + 5)))).toEqual(['y = 2x² - 3x + 5', 'R² = 1'])
    expect((await equation(columns(trend('exp'), x.map((v) => 3 * Math.exp(0.5 * v)))))[0]).toBe('y = 3e^(0.5x)')
    expect((await equation(columns(trend('power'), x.map((v) => 3 * v ** 1.5))))[0]).toBe('y = 3x^1.5')
    expect((await equation(columns(trend('log'), x.map((v) => 4 * Math.log(v) + 1))))[0]).toBe('y = 4ln(x) + 1')
    expect((await equation(columns(trend('linear', '<c:intercept val="0"/>'), x.map((v) => 7 * v))))[0]).toBe('y = 7x')
  })

  test('a polynomial over dates as X keeps its curve on the points', async () => {
    const xs = [45000, 45001, 45002, 45003, 45004, 45005, 45006, 45007]
    const ys = xs.map((x) => (x - 45003) ** 3)
    const { fitTrend } = await import('../src/core/xlsx/chart-stats')
    const fit = fitTrend({ type: 'poly', order: 6 } as never, xs, ys)!
    xs.forEach((x, i) => expect(fit.at(x)).toBeCloseTo(ys[i], 4))
  })

  test('a moving average starts where its first period is full', async () => {
    const { movingAverage } = await import('../src/core/xlsx/chart-stats')
    expect(movingAverage([1, 2, 3, 4], [3, 6, null, 9], 2)).toEqual([{ x: 2, y: 4.5 }, { x: 3, y: 6 }, { x: 4, y: 9 }])
    const svg = await draw(columns('<c:trendline><c:trendlineType val="movingAvg"/><c:period val="3"/></c:trendline>'))
    expect(svg).toContain('>3 per. Mov. Avg. (North)<')
    expect(/<path d="M[^"]*"/.exec(svg)![0].split('L')).toHaveLength(4)
  })

  test('a forecast has bands of its own past the categories', async () => {
    const xml = (f: number) => columns(`<c:trendline><c:trendlineType val="linear"/><c:forward val="${f}"/></c:trendline>`)
    const [plain, ahead] = [await draw(xml(0)), await draw(xml(3))]
    expect(bars(ahead)[0].w).toBeLessThan(bars(plain)[0].w * 0.75)
    // the axis takes the forecast in
    expect(ahead).toContain('>50<')
    expect(plain).not.toContain('>50<')
  })

  test('hostile trend lines: no fit, huge orders, periods and forecasts, values of zero or less', async () => {
    for (const t of [trend('poly', '<c:order val="1000000"/>'), trend('exp'), trend('log'), trend('poly', '<c:forward val="1e300"/>'), trend('movingAvg', '<c:period val="1e9"/>'), trend('nonsense')])
      for (const values of [[0, -1, 5], [4], [], [7, 7, 7]]) expect((await draw(columns(t, values))).length).toBeLessThan(500_000)
    await draw(columns('<c:errBars><c:errValType val="percentage"/><c:val val="1e308"/></c:errBars>', [1e308, -1e308]))
    const many = columns(trend('poly', '<c:order val="6"/>'), Array.from({ length: 100_000 }, (_, i) => i % 7))
    const began = performance.now()
    renderChart(await model(many), 480, 320)
    expect(performance.now() - began).toBeLessThan(5000)
  })

  const errors = (kind: string, val: number, extra = '', type = 'both') =>
    `<c:errBars><c:errBarType val="${type}"/><c:errValType val="${kind}"/><c:val val="${val}"/>${extra}</c:errBars>`
  /** the upright lines in the error bars' ink, as [x, top, bottom] */
  const uprights = (svg: string) =>
    [...svg.matchAll(/<line x1="([\d.]+)" y1="([\d.]+)" x2="([\d.]+)" y2="([\d.]+)" fill="none" stroke="#595959"/g)]
      .map((m) => m.slice(1).map(Number))
      .filter(([x1, y1, x2, y2]) => x1 === x2 && y1 !== y2)
      .map(([x, a, , b]) => [x, Math.min(a, b), Math.max(a, b)])

  test('error bars stand on their bars, as long as their kind says; the axis takes them in', async () => {
    const svg = await draw(columns(errors('fixedVal', 5)))
    const [first] = uprights(svg)
    const b = bars(svg)[0]
    expect(first[0]).toBeCloseTo(b.x + b.w / 2, 1)
    // 5 either way of 12: 10 units long, the bar 12
    expect((first[2] - first[1]) / b.h).toBeCloseTo(10 / 12, 2)
    const pct = uprights(await draw(columns(errors('percentage', 50, '', 'plus'))))
    expect(pct).toHaveLength(6)
    expect((await draw(columns(errors('fixedVal', 100)))).includes('>-100<')).toBe(true)
    const { errorLengths } = await import('../src/core/xlsx/chart-stats')
    const of = (kind: string, value: number) => errorLengths({ kind, value, side: 'both' } as never, [1, 2, 3, null])
    expect(of('stdErr', 0)[0]!.plus).toBeCloseTo(1 / Math.sqrt(3))
    expect(of('stdDev', 2)[0]).toEqual({ at: 2, minus: 2, plus: 2 })
    expect(of('percentage', 10)[3]).toBeNull()
  })

  test('custom error lengths, from the values saved with them', async () => {
    const lit = `<c:plus><c:numLit>${pts([9, null, null, null, null, 3])}</c:numLit></c:plus>`
    expect(uprights(await draw(columns(errors('cust', 0, lit, 'plus'))))).toHaveLength(2)
  })

  test('the data table lists the values under the plot, in place of the category labels', async () => {
    const table = '<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>'
    const svg = await draw(chart(bar(two) + AXES + table))
    for (const t of ['North', 'South', 'Q1', '35', '25']) expect(svg).toContain(`>${t}<`)
    expect(texts(svg).filter((t) => t.text === 'Q1')).toHaveLength(1)
    expect(at(svg, 'South').y).toBeGreaterThan(at(svg, 'North').y)
    expect(at(svg, 'North').y).toBeGreaterThan(at(svg, 'Q1').y)
    // too large a table is left out, and the categories keep their labels
    const many = Array.from({ length: 3000 }, (_, i) => `c${i}`)
    const large = await draw(chart(bar(ser(0, 'North', many.map(() => 1), { cats: str(many) })) + AXES + table))
    expect(large).toContain('>c0<')
    expect(large).not.toContain('>North<')
  })

  test('drop lines, high-low lines and up-down bars of a line chart', async () => {
    const lines = (svg: string) => svg.match(/<line /g)!.length
    const plain = lines(await draw(chart(line(two) + AXES)))
    expect(lines(await draw(chart(line(two, '<c:dropLines/>') + AXES)))).toBe(plain + 3)
    expect(lines(await draw(chart(line(two, '<c:hiLowLines/>') + AXES)))).toBe(plain + 3)
    expect(bars(await draw(chart(line(two, '<c:upDownBars><c:gapWidth val="150"/></c:upDownBars>') + AXES))).filter((b) => b.w > 10)).toHaveLength(3)
    const area = `<c:areaChart><c:grouping val="standard"/>${two}<c:dropLines/>${IDS}</c:areaChart>`
    expect(lines(await draw(chart(area + AXES)))).toBe(plain + 3)
  })
})

/** the flat texts whose boxes (their estimated width, a line high) reach out of a picture of `w` × `h` */
const outside = (svg: string, w: number, h: number) =>
  [...svg.matchAll(/<text x="([-\d.]+)" y="([-\d.]+)"([^>]*)>([^<]*)<\/text>/g)].flatMap(([, x, y, attrs, text]) => {
    if (attrs.includes('transform')) return []
    const size = Number(/font-size="([\d.]+)"/.exec(attrs)![1])
    const anchor = /text-anchor="(\w+)"/.exec(attrs)?.[1]
    const wide = textWidth(text, size, attrs.includes('bold'))
    const left = Number(x) - (anchor === 'middle' ? wide / 2 : anchor === 'end' ? wide : 0)
    const mid = Number(y) - size * 0.35
    return left < -0.5 || left + wide > w + 0.5 || mid - size * 0.6 < -0.5 || mid + size * 0.6 > h + 0.5 ? [text] : []
  })

test('no tick label leaves the chart, whichever way the axes run and however long their numbers', async () => {
  const fmt = (f: string) => (f ? `<c:numFmt formatCode="${f}" sourceLinked="0"/>` : '')
  const scatter = (xs: number[], ys: number[]) =>
    `<c:scatterChart><c:ser><c:idx val="0"/><c:tx><c:v>N</c:v></c:tx><c:xVal>${nums(xs)}</c:xVal><c:yVal>${nums(ys)}</c:yVal></c:ser>${IDS}</c:scatterChart>`
  // (too small for its labels and legend together, a chart moves the labels in over the plot)
  const data = { up: [20, 35, 30], down: [-20, -35, -30], mixed: [20, -20, 15], wide: [-1000, 800, 1000] }
  const wrong: string[] = []
  for (const [sign, values] of Object.entries(data))
    for (const reverse of [false, true])
      for (const format of ['', '&quot;USD &quot;#,##0.00']) {
        const series = ser(0, 'N', values)
        const val = axis('valAx', 2, 1, 'b', fmt(format), reverse)
        const cat = (pos: string) => axis('catAx', 1, 2, pos, '', reverse)
        const second = (dir: string) =>
          bar(series, { dir }) +
          `<c:lineChart>${ser(1, 'R', values.map((v) => v / 100))}<c:axId val="3"/><c:axId val="4"/></c:lineChart>` +
          cat('l') + axis('valAx', 2, 1, dir === 'bar' ? 'b' : 'l', fmt(format), reverse) +
          axis('catAx', 3, 4, 'b', '<c:delete val="1"/>') + axis('valAx', 4, 3, dir === 'bar' ? 't' : 'r', `${fmt('0%')}<c:crosses val="max"/>`)
        const plots = {
          hbar: bar(series, { dir: 'bar' }) + cat('l') + val,
          percent: bar(series + ser(1, 'S', values), { dir: 'bar', grouping: 'percentStacked', extra: '<c:overlap val="100"/>' }) + cat('l') + axis('valAx', 2, 1, 'b', '', reverse),
          column: bar(series) + cat('b') + axis('valAx', 2, 1, 'l', fmt(format), reverse),
          noCats: line(series) + axis('catAx', 1, 2, 'b', '<c:delete val="1"/>') + axis('valAx', 2, 1, 'l', fmt(format), reverse),
          hsecond: second('bar'),
          vsecond: second('col'),
          scatter: scatter(values, values) + axis('valAx', 1, 2, 'b', fmt(format), reverse) + axis('valAx', 2, 1, 'l', fmt(format), reverse),
        }
        for (const [kind, plot] of Object.entries(plots))
          for (const [w, h] of [[160, 100], [300, 200], [460, 290], [900, 500]])
            for (const legend of [undefined, 'l', 'r']) {
              const out = outside(await draw(chart(plot, { legend }), w, h), w, h)
              if (out.length) wrong.push(`${kind} ${sign} ${reverse ? 'reversed ' : ''}${format ? 'long ' : ''}${w}x${h} ${legend ?? ''}: ${out.join(' | ')}`)
            }
      }
  expect(wrong.slice(0, 12)).toEqual([])
  expect(wrong.length).toBe(0)
})

test('the end labels of a horizontal axis stay centered on their ticks: the plot gives them the room', async () => {
  const series = ser(0, 'N', [-1000, 800, 1000])
  const scatter = `<c:scatterChart><c:ser><c:idx val="0"/><c:tx><c:v>N</c:v></c:tx><c:xVal>${nums([-1000, 800, 1000])}</c:xVal><c:yVal>${nums([1, 2, 3])}</c:yVal></c:ser>${IDS}</c:scatterChart>`
  for (const reverse of [false, true])
    for (const plot of [bar(series, { dir: 'bar' }) + axis('catAx', 1, 2, 'l') + axis('valAx', 2, 1, 'b', '', reverse), scatter + axis('valAx', 1, 2, 'b', '', reverse) + axis('valAx', 2, 1, 'l')]) {
      const svg = await draw(chart(plot), 460, 290)
      const lines = [...svg.matchAll(/<line x1="([-\d.]+)"/g)].map((m) => Number(m[1]))
      for (const end of ['-1500', '1500']) {
        const label = texts(svg).find((t) => t.text === end) ?? at(svg, end === '1500' ? '1200' : '-1200')
        expect(Math.min(...lines.map((x) => Math.abs(x - label.x)))).toBeLessThan(0.1)
      }
    }
})

describe('the color of a label on a mark', () => {
  const dl = '<c:dLbls><c:dLblPos val="ctr"/><c:showVal val="1"/></c:dLbls>'
  const sp = (fill: string) => `<c:spPr>${fill}</c:spPr>${dl}`
  const solid = (hex: string, alpha?: number) => `<a:solidFill><a:srgbClr val="${hex}">${alpha === undefined ? '' : `<a:alpha val="${alpha}"/>`}</a:srgbClr></a:solidFill>`
  /** the colors of the labels "22" of a bar chart of six categories, every value 22 */
  const colors = async (fill: string, dir = 'col', h = 290, under?: string) => {
    const s = `<c:ser><c:idx val="0"/><c:tx><c:v>N</c:v></c:tx>${sp(fill)}<c:cat>${str(['a', 'b', 'c', 'd', 'e', 'f'])}</c:cat><c:val>${nums([22, 22, 22, 22, 22, 22])}</c:val></c:ser>`
    const m = await model(chart(bar(s, { dir }) + AXES))
    const svg = renderChart(under ? { ...m, under, bg: null } : m, 460, h)
    return [...new Set([...svg.matchAll(/fill="([^"]+)"[^>]*>22</g)].map((x) => x[1]))]
  }

  test('a thin horizontal bar that holds the digits holds them: white on a dark fill', async () => {
    const svg = await draw(chart(bar(ser(0, 'N', [22, 22, 22, 22, 22, 22], { cats: str(['a', 'b', 'c', 'd', 'e', 'f']) }), { dir: 'bar' }) + AXES), 460, 200)
    const h = Math.min(...bars(svg).map((b) => b.h))
    expect([h > 10, h < 15]).toEqual([true, true])
    expect(await colors(solid('1F3864'), 'bar', 200)).toEqual(['#ffffff'])
    // one too thin for them keeps the text's color, which is read where it spills
    expect(await colors(solid('1F3864'), 'bar', 100)).toEqual(['#595959'])
  })

  test('a fill is judged as it looks over what lies behind it', async () => {
    expect(await colors(solid('1F3864'))).toEqual(['#ffffff'])
    // nearly clear over the white of the page: white text would vanish
    expect(await colors(solid('1F3864', 10000))).toEqual(['#595959'])
    // and over a dark background the same bar is dark
    expect(await colors(solid('FFFFFF', 10000), 'col', 290, '#101010')).toEqual(['#ffffff'])
    // a gradient by the mean of its stops, a pattern by the mix of its two colors: not by one end of them
    const grad = (a: string, b: string) => `<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="${a}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${b}"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>`
    expect(await colors(grad('002060', 'DDEBF7'))).toEqual(await colors(solid('6F85AC')))
    const patt = `<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="000000"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>`
    expect(await colors(patt)).toEqual(await colors(solid('808080')))
  })
})

describe('a point without a fill', () => {
  const dPt = (k: number, look: string) => `<c:dPt><c:idx val="${k}"/><c:spPr>${look}</c:spPr></c:dPt>`
  const NONE = '<a:noFill/>'
  const RED = '<a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dash"/></a:ln>'
  const solid = (c: string) => `<a:solidFill><a:srgbClr val="${c}"/></a:solidFill>`
  /** the third of three points without a fill */
  const third = (look = NONE, o: Ser = {}) => ser(0, 'S', [3, 1, 4], { cats: str(['Done', 'Left', 'Hidden']), ...o, before: dPt(0, solid('00B894')) + dPt(1, solid('B2BEC3')) + dPt(2, look) + (o.before ?? '') })
  const round = (kind: string, s = third(), vary = 1, more = '') => `<c:${kind}><c:varyColors val="${vary}"/>${s}${more}</c:${kind}>`
  /** what is painted: every fill and outline of the picture's shapes, the canvas and the axes' lines left out */
  const paint = (svg: string) => [...svg.matchAll(/<(?:path|rect|circle|polygon) [^>]*?fill="([^"]+)"(?: stroke="([^"]+)")?/g)].slice(1).flatMap((m) => [m[1], m[2] ?? 'none']).filter((c) => c !== 'none' && c !== '#d9d9d9')
  const seen = async (plot: string, legend: 'r' | 'none' = 'r') => new Set(paint(await draw(chart(plot, legend === 'r' ? { legend } : {}))))

  test('cannot be seen, and has no key, in every kind of chart that fills its points', async () => {
    // (the white line between slices goes round those that are seen)
    for (const kind of ['doughnutChart', 'pieChart']) for (const vary of [0, 1]) expect(await seen(round(kind, third(), vary))).toEqual(new Set(['#00b894', '#ffffff', '#b2bec3', ...(vary ? [] : ['#4472c4'])]))
    // (without varied colors the key is the series')
    for (const dir of ['col', 'bar']) expect(await seen(bar(third(), { dir }) + AXES, 'none')).toEqual(new Set(['#00b894', '#b2bec3']))
    const xy = `<c:bubbleChart>${third().replace('<c:cat>', '<c:xVal>').replace('</c:cat>', '</c:xVal>').replace('<c:val>', '<c:yVal>').replace('</c:val>', `</c:yVal><c:bubbleSize>${nums([1, 2, 3])}</c:bubbleSize>`)}${IDS}</c:bubbleChart>`
    expect(await seen(xy + axis('valAx', 1, 2, 'b') + axis('valAx', 2, 1, 'l'), 'none')).toEqual(new Set(['#00b894', '#b2bec3']))
    // in the pie, in the second plot, and the slice the second plot stands for (the point after the last)
    const of = (type: string, look: string) => `<c:ofPieChart><c:ofPieType val="${type}"/><c:varyColors val="1"/>${third(look, { before: dPt(3, NONE) })}</c:ofPieChart>`
    for (const type of ['pie', 'bar']) expect(await seen(of(type, NONE), 'none')).toEqual(new Set(['#00b894', '#ffffff', '#b2bec3']))
    const keys = [...(await draw(chart(round('pieChart'), { legend: 'r' }))).matchAll(/<rect [^>]*fill="([^"]+)"\/><text [^>]*>([^<]+)</g)].map((m) => [m[2], m[1]])
    expect(keys).toEqual([['Done', '#00b894'], ['Left', '#b2bec3'], ['Hidden', 'none']])
  })

  test('is not there in 3D either, and nor is a whole series without a fill', async () => {
    const view = '<c:view3D><c:rotX val="20"/><c:rotY val="20"/></c:view3D>'
    const blue = (svg: string) => svg.match(/<(?:polygon|stop) [^>]*(?:fill|stop-color)="#[0-9a-f]{6}"/g)?.length ?? 0
    const shapes = async (s: string, shape = 'box') => blue(await draw(chart(`<c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/>${s}<c:shape val="${shape}"/>${IDS}</c:bar3DChart>` + AXES).replace('<c:plotArea>', `${view}<c:plotArea>`)))
    const pie = async (s: string) => blue(await draw(chart(round('pie3DChart', s)).replace('<c:plotArea>', `${view}<c:plotArea>`)))
    const empty = ser(0, 'S', [0, 0, 0])
    const all = [0, 1, 2].map((k) => dPt(k, NONE)).join('')
    for (const s of [ser(0, 'S', [3, 1, 4], { before: all }), ser(0, 'S', [3, 1, 4], { before: `<c:spPr>${NONE}</c:spPr>` })]) {
      for (const shape of ['box', 'cylinder', 'cone']) expect(await shapes(s, shape)).toBe(await shapes(empty))
      expect(await pie(s)).toBe(0)
    }
    expect(await shapes(third())).toBeGreaterThan(await shapes(empty))
    expect(await pie(third())).toBeGreaterThan(0)
    // a round one with an outline is that alone: no gradient of no color
    const outlined = await draw(chart(`<c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/>${third(NONE + RED)}<c:shape val="cylinder"/>${IDS}</c:bar3DChart>` + AXES).replace('<c:plotArea>', `${view}<c:plotArea>`))
    expect(outlined).not.toContain('stop-color="none"')
    expect(outlined).toMatch(/fill="none" stroke="#ff0000"/i)
  })

  test('with an outline of its own is that outline, in its key too', async () => {
    for (const plot of [round('doughnutChart', third(NONE + RED)), round('pieChart', third(NONE + RED)), bar(third(NONE + RED), { extra: '<c:varyColors val="1"/>' }) + AXES]) {
      const svg = await draw(chart(plot, { legend: 'r' }))
      expect(svg.match(/fill="none" stroke="#ff0000" stroke-width="2" stroke-dasharray="[^"]+"/gi)?.length).toBe(2)
    }
    // an outline it says it has not is not its series'
    const s = third(`${NONE}<a:ln>${NONE}</a:ln>`).replace('<c:dPt>', `<c:spPr>${solid('112233')}${RED}</c:spPr><c:dPt>`)
    expect(((await draw(chart(bar(s) + AXES))).match(/stroke="#ff0000"/gi) ?? []).length).toBe(2)
  })

  test('its value keeps its place, its label is read on what lies behind it, and it hides nothing', async () => {
    const LABELS = '<c:dLbls><c:dLblPos val="ctr"/><c:showVal val="1"/></c:dLbls>'
    const dark = `<c:spPr>${solid('101010')}</c:spPr>`
    const svg = await draw(chart(bar(third(NONE, { before: LABELS }).replace('<c:dPt>', `${dark}<c:dPt>`)) + AXES))
    const shown = await draw(chart(bar(third('', { before: LABELS }).replace('<c:dPt>', `${dark}<c:dPt>`)) + AXES))
    // (the label comes after the axis' own 4)
    const color = (x: string) => [...x.matchAll(/fill="([^"]+)"[^>]*>4</g)].at(-1)![1]
    expect([color(svg), color(shown)]).toEqual(['#595959', '#ffffff'])
    expect(bars(svg).map(({ fill: _, ...box }) => box)).toEqual(bars(shown).map(({ fill: _, ...box }) => box))
    // a negative value that would be white is not there either; nor is that of a series without a fill
    const invert = '<c:invertIfNegative val="1"/>'
    for (const before of [invert + dPt(0, NONE), `<c:spPr>${NONE}</c:spPr>${invert}`]) expect(bars(await draw(chart(bar(ser(0, 'S', [-4], { before })) + AXES)))[0].fill).toBe('none')
    expect(bars(await draw(chart(bar(ser(0, 'S', [-4], { before: invert })) + AXES)))[0].fill).toBe('#ffffff')
  })

  test('a pie or ring whose series has no fill is not painted; a point of it with a fill is', async () => {
    const s = ser(0, 'S', [3, 1, 4], { before: `<c:spPr>${NONE}</c:spPr>${dPt(1, solid('B2BEC3'))}` })
    for (const kind of ['pieChart', 'doughnutChart']) for (const vary of [0, 1]) expect(await seen(round(kind, s, vary))).toEqual(new Set(['#b2bec3', '#ffffff']))
  })

  test('a marker without a fill is hollow; without a line too it is not there', async () => {
    const marked = (look: string) => draw(chart(line(ser(0, 'S', [3, 1, 4], { before: `<c:spPr>${RED}</c:spPr><c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr>${look}</c:spPr></c:marker>` })) + AXES))
    const circle = (svg: string) => /<circle [^>]*?r="[^"]+"([^>]*)\/>/.exec(svg)![1].trim()
    expect(circle(await marked(NONE)).toLowerCase()).toBe('fill="none" stroke="#ff0000" stroke-width="1"')
    expect(circle(await marked(`${NONE}<a:ln>${NONE}</a:ln>`))).toBe('fill="none"')
    expect(circle(await marked('')).toLowerCase()).toBe('fill="#ff0000" stroke="#ff0000" stroke-width="1"')
    // a point of a line has no fill to leave out: its key in a legend by points keeps its color
    const keys = await draw(chart(line(ser(0, 'S', [3, 1, 4], { before: dPt(2, NONE) }), '<c:varyColors val="1"/>') + AXES, { legend: 'r' }))
    expect(keys).not.toContain('fill="none"/><text')
  })
})

describe("the x of a trend line's equation", () => {
  const trend = '<c:trendline><c:trendlineType val="linear"/><c:dispEq val="1"/></c:trendline>'
  const equation = async (axisTag: string, dates: number[], extra = '') => {
    const s = `<c:ser><c:idx val="0"/><c:tx><c:v>N</c:v></c:tx>${trend}<c:cat>${nums(dates)}</c:cat><c:val>${nums([10, 13, 16, 19])}</c:val></c:ser>`
    const svg = await draw(chart(line(s) + axis(axisTag, 1, 2, 'b', extra) + axis('valAx', 2, 1, 'l')))
    return { svg, text: texts(svg).find((t) => t.text.startsWith('y = '))!.text }
  }

  test('on a date axis it is the date serial, on a text axis 1, 2, 3', async () => {
    const days = [45000, 45001, 45002, 45003]
    expect((await equation('dateAx', days)).text).toBe('y = 3x - 134990')
    expect((await equation('catAx', days)).text).toBe('y = 3x + 7')
  })

  test('the line still lies on its points, a month apart too', async () => {
    // the 15ths of four months, a value per day of 0.1
    const firsts = [45306, 45337, 45366, 45397]
    const s = `<c:ser><c:idx val="0"/><c:marker><c:symbol val="circle"/></c:marker>${trend}<c:cat>${nums(firsts)}</c:cat><c:val>${nums(firsts.map((d) => (d - 45000) / 10))}</c:val></c:ser>`
    const svg = await draw(chart(line(s) + axis('dateAx', 1, 2, 'b', '<c:baseTimeUnit val="months"/>') + axis('valAx', 2, 1, 'l')))
    expect(texts(svg).some((t) => t.text === 'y = 0.1x - 4500')).toBe(true)
    const [x1, y1, x2, y2] = [...[...svg.matchAll(/<path d="M([-\d.]+) ([-\d.]+) L([-\d.]+) ([-\d.]+)"/g)].at(-1)!].slice(1).map(Number)
    const marks = [...svg.matchAll(/<circle cx="([-\d.]+)" cy="([-\d.]+)"/g)].map((m) => [Number(m[1]), Number(m[2])])
    expect(marks.length).toBe(4)
    expect(Math.hypot(x1 - marks[0][0], y1 - marks[0][1])).toBeLessThan(1)
    expect(Math.hypot(x2 - marks[3][0], y2 - marks[3][1])).toBeLessThan(1)
  })
})

test("R² of a trend line held at an intercept, as Excel's chart computes it", async () => {
  const r2 = async (intercept: number) => {
    const trend = `<c:trendline><c:trendlineType val="linear"/><c:intercept val="${intercept}"/><c:dispRSqr val="1"/></c:trendline>`
    const s = `<c:ser><c:idx val="0"/>${trend}<c:cat>${str(['a', 'b', 'c', 'd'])}</c:cat><c:val>${nums([5, 7, 6, 9])}</c:val></c:ser>`
    return texts(await draw(chart(line(s) + AXES))).find((t) => t.text.startsWith('R²'))!.text
  }
  // x = 1…4, y = 5 7 6 9. Held at 0 the slope is 73/30 and R² is Σfitted²/Σy² = (73²/30)/191, as LINEST without a
  // constant gives it
  expect(await r2(0)).toBe(`R² = ${Number((73 ** 2 / 30 / 191).toFixed(4))}`)
  // held elsewhere, the squared correlation of the values and the line's: that of y with x
  expect(await r2(2)).toBe(`R² = ${Number((5.5 ** 2 / (5 * 8.75)).toFixed(4))}`)
})

test('the equations of two trend lines that end together do not lie on each other', async () => {
  const trend = '<c:trendline><c:trendlineType val="linear"/><c:dispEq val="1"/><c:dispRSqr val="1"/></c:trendline>'
  const series = [0, 1, 2].map((i) => `<c:ser><c:idx val="${i}"/>${trend}<c:cat>${str(['a', 'b', 'c', 'd'])}</c:cat><c:val>${nums([5 + i / 10, 7, 6, 9])}</c:val></c:ser>`).join('')
  const svg = await draw(chart(line(series) + AXES))
  const ys = texts(svg).filter((t) => /^(y = |R²)/.test(t.text)).map((t) => t.y).sort((a, b) => a - b)
  expect(ys.length).toBe(6)
  for (let k = 1; k < ys.length; k++) expect(ys[k] - ys[k - 1]).toBeGreaterThanOrEqual(13)
})

test('the labels inside the slices of a pie share one color', async () => {
  const pie = (fills: string[], values = [30, 25, 20]) => {
    const points = fills.map((f, i) => `<c:dPt><c:idx val="${i}"/><c:spPr><a:solidFill><a:srgbClr val="${f}"/></a:solidFill></c:spPr></c:dPt>`).join('')
    return chart(`<c:pieChart><c:varyColors val="1"/><c:ser><c:idx val="0"/>${points}<c:dLbls><c:showVal val="1"/></c:dLbls><c:cat>${str(['a', 'b', 'c'])}</c:cat><c:val>${nums(values)}</c:val></c:ser></c:pieChart>`)
  }
  const colors = async (fills: string[]) => [...(await draw(pie(fills))).matchAll(/fill="([^"]+)"[^>]*>(?:30|25|20)</g)].map((m) => m[1])
  // the text's color where every slice lets it be read
  expect(await colors(['FFFFFF', 'DDEBF7', 'FFF2CC'])).toEqual(['#595959', '#595959', '#595959'])
  // white on three dark slices; black where one of them is too light for white
  expect(await colors(['1F3864', '7F0000', '14361F'])).toEqual(['#ffffff', '#ffffff', '#ffffff'])
  expect(await colors(['4472C4', 'ED7D31', 'FFC000'])).toEqual(['#000000', '#000000', '#000000'])
  // no one color can be read on both black and white: each its own
  expect(await colors(['000000', 'FFFFFF', 'FFFFFF'])).toEqual(['#ffffff', '#595959', '#595959'])
})

describe('pie of pie and bar of pie', () => {
  const five = str(['a', 'b', 'c', 'd', 'e'])
  const LABELS = '<c:dLbls><c:showCatName val="1"/><c:showPercent val="1"/></c:dLbls>'
  const ofPie = (type: string, extra = '', before = LABELS) =>
    chart(`<c:ofPieChart><c:ofPieType val="${type}"/><c:varyColors val="1"/>${ser(0, 'Alpha', [50, 30, 10, 6, 4], { cats: five, before })}<c:gapWidth val="100"/>${extra}</c:ofPieChart>`)
  const slices = (svg: string) => [...svg.matchAll(/<path d="M([-\d.]+) ([-\d.]+) L[-\d.]+ [-\d.]+ A([-\d.]+) [^"]*" fill="([^"]+)"/g)].map((m) => ({ cx: Number(m[1]), r: Number(m[3]), fill: m[4] }))
  const inSecond = async (split: string) => {
    const s = slices(await draw(ofPie('pie', split)))
    const main = Math.max(...s.map((x) => x.r))
    return s.filter((x) => x.r < main).length
  }

  test('the last third of the points are in a second pie, and stand in the first as "Other"', async () => {
    const svg = await draw(ofPie('pie'))
    const s = slices(svg)
    // a, b, c and "Other" in the pie; d and e beside it, at three quarters of its size
    expect(s.length).toBe(6)
    const [big, small] = [s.slice(0, 4), s.slice(4)]
    expect(new Set(big.map((x) => x.r)).size).toBe(1)
    expect(small[0].r / big[0].r).toBeCloseTo(0.75, 2)
    expect(small[0].cx).toBeGreaterThan(big[0].cx + big[0].r)
    // each percentage is of the whole
    for (const t of ['Other', '10%', 'd', '6%', 'e', '4%']) expect(svg).toContain(`>${t}<`)
    // no lines between them unless the file has them
    expect(svg).not.toContain('<line')
    expect((await draw(ofPie('pie', '<c:serLines/>'))).match(/<line /g)?.length).toBe(2)
    expect(await draw(ofPie('pie', '<c:serLines><c:spPr><a:ln><a:noFill/></a:ln></c:spPr></c:serLines>'))).not.toContain('<line')
  })

  test('which points go there, by the split the file says', async () => {
    const by = (type: string, pos?: number) => `<c:splitType val="${type}"/>${pos === undefined ? '' : `<c:splitPos val="${pos}"/>`}`
    expect(await inSecond(by('pos', 3))).toBe(3)
    // values below 31, and shares below 10 %
    expect(await inSecond(by('val', 31))).toBe(4)
    expect(await inSecond(by('percent', 10))).toBe(2)
    const named = `${by('cust')}<c:custSplit><c:secondPiePt val="0"/><c:secondPiePt val="4"/></c:custSplit>`
    const svg = await draw(ofPie('pie', named))
    // (a and e: 54 % of the whole)
    expect(svg).toContain('>54%<')
    expect(await inSecond('<c:secondPieSize val="50"/>')).toBe(2)
  })

  test('a bar of pie stacks them in a column, as high as their shares of each other', async () => {
    const svg = await draw(ofPie('bar', '<c:serLines/>'))
    expect(slices(svg).length).toBe(4)
    const column = [...svg.matchAll(/<rect [^>]*\/>/g)].map((m) => m[0]).filter((t) => t.includes('stroke="#ffffff"'))
    const [d, e] = column.map((t) => ({ x: attr(t, 'x'), y: attr(t, 'y'), h: attr(t, 'height') }))
    expect(column.length).toBe(2)
    expect(d.h / e.h).toBeCloseTo(1.5, 2)
    expect(e.y).toBeCloseTo(d.y + d.h, 1)
    expect(d.x).toBeGreaterThan(Math.max(...slices(svg).map((x) => x.cx + x.r)))
  })

  test('the "Other" slice has the look and label of the point after the last', async () => {
    const own = '<c:dPt><c:idx val="5"/><c:spPr><a:solidFill><a:srgbClr val="123456"/></a:solidFill></c:spPr></c:dPt>'
    expect((await draw(ofPie('pie', '', own + LABELS))).toLowerCase()).toContain('#123456')
    const text = '<c:dLbls><c:dLbl><c:idx val="5"/><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Rest</a:t></a:r></a:p></c:rich></c:tx><c:showVal val="1"/></c:dLbl><c:showCatName val="1"/></c:dLbls>'
    const svg = await draw(ofPie('pie', '', text))
    expect(svg).toContain('>Rest<')
    expect(svg).not.toContain('>Other<')
  })

  test('nothing to take out leaves a plain pie; everything taken out leaves "Other" alone', async () => {
    const split = (pos: number) => `<c:splitType val="pos"/><c:splitPos val="${pos}"/>`
    const none = await draw(ofPie('pie', split(0)))
    expect(slices(none).length).toBe(5)
    expect(none).not.toContain('>Other<')
    const all = await draw(ofPie('bar', split(99)))
    expect(all).toContain('>Other<')
    expect(all.match(/<circle /g)?.length).toBe(1)
  })
})

describe('the steps of a date axis left to Excel', () => {
  const labels = async (dates: number[], extra = '') => {
    const s = ser(0, 'Alpha', dates.map((_, k) => k + 1), { cats: nums(dates, 'd-mmm-yy') })
    const svg = await draw(chart(line(s) + axis('dateAx', 1, 2, 'b', `<c:numFmt formatCode="d-mmm-yy" sourceLinked="0"/>${extra}`) + axis('valAx', 2, 1, 'l')))
    return texts(svg).map((t) => t.text).filter((t) => t.includes('-'))
  }

  test('days apart over a month are labeled every few days', async () => {
    const l = await labels([45292, 45293, 45322])
    expect(l[0]).toBe('1-Jan-24')
    for (const t of l) expect(t).toMatch(/-Jan-24$/)
    expect(l.length).toBeGreaterThan(5)
  })

  test('over years, by whole months or years', async () => {
    // 1 January 2020 to 1 January 2024
    const l = await labels([43831, 44200, 45292])
    expect(l[0]).toBe('1-Jan-20')
    expect(l.length).toBeGreaterThan(3)
    for (const t of l) expect(t).toMatch(/^1-(Jan|Jul)-/)
    // twenty years: years
    for (const t of await labels([36526, 40000, 43831])) expect(t).toMatch(/^1-Jan-/)
  })

  test('a step that fits one month is one month', async () => {
    // 1 January to 29 February 2024 on a chart so narrow that a label takes 29 to 31 days
    const at = ser(0, 'Alpha', [1, 2, 3], { cats: nums([45292, 45323, 45351], 'd-mmm-yy') })
    const svg = await draw(chart(line(at) + axis('dateAx', 1, 2, 'b', '<c:numFmt formatCode="d-mmm-yy" sourceLinked="0"/>') + axis('valAx', 2, 1, 'l')), 130, 200)
    expect(texts(svg).map((t) => t.text).filter((t) => t.includes('-'))).toEqual(['1-Jan-24', '1-Feb-24'])
  })

  test('the file that gives a major unit keeps it', async () => {
    expect((await labels([45292, 45293, 45322], '<c:majorUnit val="7"/>')).slice(0, 3)).toEqual(['1-Jan-24', '8-Jan-24', '15-Jan-24'])
  })
})
