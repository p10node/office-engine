// Where a chart's value axis begins and ends and its step, against the axes Excel draws for the same charts.
import { describe, expect, test } from 'bun:test'
import { DEFAULT_THEME } from '../src/core/theme'
import { readChart } from '../src/core/xlsx/chart'
import { niceScale, renderChart } from '../src/core/xlsx/chart-svg'
import { parseXml } from '../src/core/xml'

const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
type Values = (number | null)[]
type Ends = [min: number, max: number, step: number]

interface Spec {
  /** the chart's element, without `Chart`: `line`, `bar`, `radar`, `surface3D`… */
  type: string
  values: Values[]
  /** the X values of a scatter or bubble chart */
  x?: number[]
  grouping?: 'clustered' | 'standard' | 'stacked' | 'percentStacked'
  across?: boolean
  smooth?: boolean
  blanks?: 'gap' | 'zero'
  bubbleScale?: number
  /** elements of the value axis' scaling: `<c:min val="0"/>` */
  scaling?: string
  /** the number format of the value axis' labels */
  format?: string
  /** the size of all text, points */
  font?: number
  /** the value axis has a title */
  title?: boolean
  /** the labels of the value axis are bold */
  bold?: boolean
  /** of the other axis: whether it has a title, is deleted or has no labels, and the size of its labels */
  other?: { title?: boolean; deleted?: boolean; bare?: boolean; font?: number }
  /** another chart on the same axes: its element without `Chart`, and its values */
  also?: Spec
  view?: string
  w?: number
  h?: number
}

const pts = (xs: readonly (string | number | null)[]) => `<c:ptCount val="${xs.length}"/>${xs.map((v, i) => (v === null ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('')}`
const nums = (xs: Values, format = 'General') => `<c:numLit><c:formatCode>${format}</c:formatCode>${pts(xs)}</c:numLit>`

const look = (attrs: string) => `<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr${attrs}/></a:pPr></a:p></c:txPr>`

/** the chart's element, and its axes' ids */
function group(s: Spec): string {
  const xy = s.type === 'scatter' || s.type === 'bubble'
  const kind = s.type.startsWith('bar') ? `<c:barDir val="${s.across ? 'bar' : 'col'}"/>` : s.type === 'radar' ? '<c:radarStyle val="marker"/>' : s.type === 'scatter' ? '<c:scatterStyle val="lineMarker"/>' : ''
  const series = s.values.map((v, i) => {
    const [cat, val] = xy ? ['xVal', 'yVal'] : ['cat', 'val']
    const smooth = s.type === 'line' || s.type === 'scatter' || s.smooth ? `<c:smooth val="${s.smooth ? 1 : 0}"/>` : ''
    const sizes = s.type === 'bubble' ? `<c:bubbleSize>${nums(v.map((_, k) => k + 1))}</c:bubbleSize>` : ''
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:${cat}>${xy ? nums(s.x!) : `<c:strLit>${pts(v.map((_, k) => 'abcdef'[k]))}</c:strLit>`}</c:${cat}><c:${val}>${nums(v)}</c:${val}>${sizes}${smooth}</c:ser>`
  })
  const grouping = /^(bar|line|area)/.test(s.type) ? `<c:grouping val="${s.grouping ?? (s.type.startsWith('bar') ? 'clustered' : 'standard')}"/>` : ''
  const overlap = s.type === 'bar' && s.grouping?.includes('tacked') ? '<c:overlap val="100"/>' : ''
  return `<c:${s.type}Chart>${kind}${grouping}${series.join('')}${overlap}${s.bubbleScale ? `<c:bubbleScale val="${s.bubbleScale}"/>` : ''}<c:axId val="1"/><c:axId val="2"/>${s.type.startsWith('surface') ? '<c:axId val="3"/>' : ''}</c:${s.type}Chart>`
}

function xml(s: Spec): string {
  const xy = s.type === 'scatter' || s.type === 'bubble'
  const [low, side] = s.across ? ['l', 'b'] : ['b', 'l']
  const o = s.other ?? {}
  const title = '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>Region</a:t></a:r></a:p></c:rich></c:tx></c:title>'
  const first = `<c:delete val="${o.deleted ? 1 : 0}"/><c:axPos val="${low}"/>${o.title ? title : ''}${o.bare ? '<c:tickLblPos val="none"/>' : ''}${o.font ? look(` sz="${o.font * 100}"`) : ''}<c:crossAx val="2"/>`
  return `<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="1"/>${s.view ?? ''}<c:plotArea>${group(s)}${s.also ? group(s.also) : ''}${
    xy ? `<c:valAx><c:axId val="1"/><c:scaling/>${first}</c:valAx>` : `<c:catAx><c:axId val="1"/>${first}</c:catAx>`
  }<c:valAx><c:axId val="2"/><c:scaling>${s.scaling ?? ''}</c:scaling><c:delete val="0"/><c:axPos val="${side}"/>${s.title ? title : ''}<c:numFmt formatCode="${s.format ?? (s.grouping === 'percentStacked' ? '0.0%' : 'General')}" sourceLinked="0"/>${s.bold ? look(' b="1"') : ''}<c:crossAx val="1"/></c:valAx>${
    s.type.startsWith('surface') ? '<c:serAx><c:axId val="3"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="1"/></c:serAx>' : ''
  }</c:plotArea><c:dispBlanksAs val="${s.blanks ?? 'gap'}"/></c:chart>${s.font ? look(` sz="${s.font * 100}"`) : ''}</c:chartSpace>`
}

const modelOf = (s: Spec) => readChart(parseXml(xml(s)), { theme: DEFAULT_THEME, date1904: false, read: async () => null })

/** the value axis as it is drawn: its first and last label and the step between them, up the side or `across` */
async function ends(s: Spec, across = !!s.across): Promise<Ends> {
  const model = await modelOf(s)
  const svg = renderChart(model!, s.w ?? 480, s.h ?? 288)
  expect(svg).not.toMatch(/NaN|Infinity/)
  const labels = [...svg.matchAll(/<text x="[-\d.]+" y="[-\d.]+"([^>]*)>(-?[\d.]+)(%?)<\/text>/g)]
  const v = labels.filter((m) => m[1].includes('text-anchor="end"') !== across).map((m) => (m[3] ? Number(m[2]) / 100 : Number(m[2])))
  const near = (x: number) => Number(x.toPrecision(8))
  return [v[0], v[v.length - 1], near(v[1] - v[0])]
}

/** the size of most charts measured */
const PLAIN = { w: 384, h: 260, font: 10 }
const line = (v: Values, o: Partial<Spec> = {}): Spec => ({ type: 'line', values: [v], ...o })
const fixed = (o: { min?: number; max?: number }) => (o.max === undefined ? '' : `<c:max val="${o.max}"/>`) + (o.min === undefined ? '' : `<c:min val="${o.min}"/>`)
const scale = (lo: number, hi: number, o: Parameters<typeof niceScale>[2] = {}): Ends => {
  const s = niceScale(lo, hi, { ticks: 10, ...o })
  return [s.min, s.max, s.ticks[1] - s.ticks[0]].map((v) => Number(v.toPrecision(8))) as Ends
}

describe('chart axes: values close together', () => {
  test('the axis starts half their spread below them, and not a step lower', async () => {
    expect(await ends(line([98, 99, 100]))).toEqual([97, 100.5, 0.5])
    expect(await ends(line([500, 530, 560]))).toEqual([470, 570, 10])
    expect(await ends({ type: 'area', values: [[98, 99, 100]] })).toEqual([97, 100.5, 0.5])
    expect(scale(-560, -500)).toEqual([-570, -470, 10])
  })

  test('a sixth of the largest value apart is still close; further apart, or all alike, zero is in view', () => {
    expect(scale(50, 60)[0]).toBe(44)
    expect(scale(49, 60)[0]).toBe(0)
    expect(scale(-60, -50)[1]).toBe(-44)
    expect(scale(60, 60)[0]).toBe(0)
  })

  test('the points of a scatter chart have the same room on both sides', async () => {
    const chart: Spec = { type: 'scatter', values: [[98, 99, 100]], x: [500, 530, 560] }
    expect(await ends(chart)).toEqual([97.5, 100.5, 0.5])
    expect(await ends(chart, true)).toEqual([490, 570, 10])
    expect(await ends({ type: 'scatter', values: [[84, 90, 100]], x: [46000, 46100, 46200] })).toEqual([82, 102, 2])
  })

  test('bubbles have the room their size may take, past zero too', async () => {
    const chart: Spec = { type: 'bubble', values: [[98, 99, 100]], x: [500, 530, 560] }
    expect(await ends(chart)).toEqual([97.5, 100.5, 0.5])
    expect(await ends(chart, true)).toEqual([490, 570, 10])
    expect(await ends({ type: 'bubble', values: [[10, 20, 100]], x: [1, 2, 3] })).toEqual([-20, 120, 20])
    expect(await ends({ type: 'bubble', values: [[20.1, 21.3, 22.5]], x: [1, 2, 3], bubbleScale: 200 })).toEqual([19, 23.5, 0.5])
    expect(await ends({ type: 'bubble', values: [[44.9, 50.8, 56.8]], x: [1, 2, 3], bubbleScale: 30 })).toEqual([0, 60, 10])
  })

  test('bubbles below zero and at zero, on both axes', async () => {
    const below: Spec = { type: 'bubble', values: [[-5, 10, 30]], x: [-3, 4, 9], ...PLAIN }
    expect(await ends(below)).toEqual([-15, 40, 5])
    expect(await ends(below, true)).toEqual([-5, 15, 5])
    expect(await ends({ type: 'bubble', values: [[-5, -10, -30]], x: [-3, -4, -9], ...PLAIN })).toEqual([-35, 0, 5])
    const none: Spec = { type: 'bubble', values: [[0, 0]], x: [1, 2], ...PLAIN }
    expect(await ends(none)).toEqual([-0.2, 1, 0.2])
    expect(await ends(none, true)).toEqual([0, 2.5, 0.5])
  })

  test('columns and points on the same axis: the room of columns', async () => {
    const also: Spec['also'] = { type: 'scatter', values: [[98.5, 99, 99.5]], x: [1, 2, 3] }
    expect(await ends({ type: 'bar', values: [[98, 99, 100]], also, ...PLAIN })).toEqual([97, 100.5, 0.5])
  })
})

describe('chart axes: as many steps as there is room for, ten at most', () => {
  test('the step is the smallest that fits: what is to be seen is not rounded', () => {
    expect(scale(0, 99.5 / 1.05)).toEqual([0, 100, 10])
    expect(scale(0, 100.5 / 1.05)).toEqual([0, 120, 20])
    // ten steps' worth, whose rounded ends are eleven apart
    expect(scale(0.994, 1.12)).toEqual([0.92, 1.14, 0.02])
  })

  test('ends and steps that fit but for the last digit of a sum fit', () => {
    // (0.9 - 0.6 is a little more than 0.3, 1.1 - 0.5 than 0.6, and so on)
    const at = (lo: number, hi: number, o: Parameters<typeof niceScale>[2]) => niceScale(lo, hi, { room: 'none', ticks: 3, ...o }).ticks.map((v) => Number(v.toPrecision(12)))
    expect(at(0.6, 0.9, { min: 0.6 })).toEqual([0.6, 0.7, 0.8, 0.9])
    expect(at(0.5, 1.1, { min: 0.5 })).toEqual([0.5, 0.7, 0.9, 1.1])
    expect(at(1.7, 1.8, {})).toEqual([1.65, 1.7, 1.75, 1.8])
    expect(at(-1.8, -1.7, {})).toEqual([-1.8, -1.75, -1.7, -1.65])
    // zero is zero, not what is left of 0.3 - 3 × 0.1
    expect(niceScale(0, 0.3, { room: 'none', ticks: 3, max: 0.3 }).ticks[0]).toBe(0)
    // and a step far past the values is still one
    expect(niceScale(0, 1, { major: 1e12 })).toMatchObject({ min: 0, max: 1e12 })
  })

  test('one where there is no room at all', () => {
    for (const ticks of [0.9, 0, -3]) expect(scale(0, 30, { ticks })).toEqual([0, 50, 50])
  })

  test('up the side by the height of the labels', async () => {
    const steps = async (top: number, h: number, font: number) => {
      const [min, max, step] = await ends(line([0, top / 2.1, top / 1.05], { w: 110, h, font, format: '0.00' }))
      return Math.round((max - min) / step)
    }
    expect(await steps(3.95, 105, 8)).toBe(2)
    expect(await steps(5.9, 150, 10)).toBe(3)
    expect(await steps(9.95, 303, 14)).toBe(10)
    expect(await steps(3.95, 219, 20)).toBe(2)
    expect(await steps(7.95, 355, 20)).toBe(8)
  })

  test('along the bottom by their width, that of the bare number', async () => {
    const bars = (top: number, w: number, format: string) => ends({ type: 'bar', across: true, values: [[0, top / 1.05]], w, h: 150, format })
    expect(await bars(3.95, 242, '0')).toEqual([0, 4, 1])
    expect(await bars(3.95, 130, '0')).toEqual([0, 5, 5])
    expect(await bars(3.95, 450, '0.00')).toEqual([0, 4, 0.5])
    expect(await bars(3.95e6, 272, '0.00')).toEqual([0, 4e6, 1e6])
    expect(await bars(3.95e6, 488, '0.00')).toEqual([0, 4e6, 1e6])
    expect(await bars(3.95e10, 272, '0')).toEqual([0, 4e10, 2e10])
    expect(await bars(3.95e10, 560, '0')).toEqual([0, 4e10, 1e10])
    expect(await bars(7.95e10, 680, '0')).toEqual([0, 8e10, 2e10])
    // (0.3 has the width of 0.3, not of 0.30000000000000004)
    expect(await ends({ type: 'bar', across: true, values: [[0.5, 0.93]], w: 560, h: 150, font: 10 })).toEqual([0, 1, 0.1])
  })

  test('bold labels have the steps of plain ones', async () => {
    for (const bold of [false, true]) expect(await ends({ type: 'bar', across: true, values: [[1.9e6, 3.95e6]], w: 584, h: 150, font: 10, bold })).toEqual([0, 4.5e6, 5e5])
  })

  describe('up the side there is a line of labels below', () => {
    // (the first height with four steps, or eight, and one a little lower)
    const steps = async (h: number, other: Spec['other'], o: Partial<Spec> = {}) => {
      const [min, max, step] = await ends({ type: 'bar', values: [[10, 20, 37.9]], w: 300, h, font: 10, other, ...o })
      return (max - min) / step
    }

    test('of the size of the axis\' own, whatever is there', async () => {
      for (const other of [{}, { font: 6 }, { font: 28 }, { bare: true }, { deleted: true }]) {
        expect([other, await steps(121, other), await steps(130, other), await steps(190, other), await steps(198, other)]).toEqual([other, 2, 4, 4, 8])
      }
      const points: Partial<Spec> = { type: 'scatter', x: [1, 2, 3] }
      expect([await steps(121, { font: 18 }, points), await steps(128, { font: 18 }, points)]).toEqual([2, 4])
    })

    test('and the title of the other axis', async () => {
      for (const o of [{}, { type: 'scatter', x: [1, 2, 3] }]) {
        expect([await steps(142, { title: true }, o), await steps(149, { title: true }, o)]).toEqual([2, 4])
        expect([await steps(212, { title: true }, o), await steps(219, { title: true }, o)]).toEqual([4, 8])
      }
    })
  })

  test('along the bottom the title of the other axis is beside it', async () => {
    const bars = (w: number, title: boolean) => ends({ type: 'bar', across: true, values: [[20, 37.9]], w, h: 120, font: 10, other: { title } })
    expect(await bars(450, false)).toEqual([0, 40, 5])
    expect(await bars(450, true)).toEqual([0, 40, 10])
    expect(await bars(464, true)).toEqual([0, 40, 5])
    const points = (w: number, title: boolean) => ends({ type: 'scatter', values: [[1, 2, 3]], x: [10, 20, 37.9], w, h: 150, font: 10, title }, true)
    expect(await points(248, false)).toEqual([0, 40, 10])
    expect(await points(248, true)).toEqual([0, 40, 20])
    expect(await points(452, true)).toEqual([0, 40, 10])
    expect(await points(464, true)).toEqual([0, 40, 5])
  })
})

describe('chart axes: ends the file fixes', () => {
  test('a fixed minimum hides a value far below it, which then takes no room above', async () => {
    expect(await ends({ type: 'line', values: [[12, 20, 30], [15, -1000, 10]], scaling: fixed({ min: 0 }) })).toEqual([0, 35, 5])
    expect(await ends({ type: 'bar', values: [[31, 28, -41, 25]], scaling: fixed({ min: 0 }) })).toEqual([0, 35, 5])
  })

  test('the steps are counted from the fixed end', async () => {
    const at = (v: Values, o: { min?: number; max?: number }) => ends(line(v, { w: 300, scaling: fixed(o) }))
    expect(await at([-24.8, 21.2, 67.2], { min: -33.6 })).toEqual([-33.6, 86.4, 20])
    expect(await at([-60.9, -31.4, -1.99], { max: 11.1 })).toEqual([-68.9, 11.1, 10])
    expect(await at([33.3, 63.4, 93.6], { max: 87.6 })).toEqual([-2.4, 87.6, 10])
  })

  test('an end fixed past all the values: the axis goes on to zero, or as far again away from it', () => {
    expect(scale(4, 20, { min: 100 })).toEqual([100, 200, 10])
    expect(scale(4, 20, { min: 30 })).toEqual([30, 60, 5])
    expect(scale(4, 20, { max: -5 })).toEqual([-10, -5, 0.5])
    expect(scale(4, 20, { max: 2 })).toEqual([0, 2, 0.2])
    expect(scale(-20, -4, { min: -2 })).toEqual([-2, 0, 0.2])
  })

  test('an end fixed right on the last value', async () => {
    expect(scale(-30, -10, { max: -30 })).toEqual([-60, -30, 5])
    expect(await ends(line([10, 20, 30], { ...PLAIN, scaling: fixed({ min: 30 }) }))).toEqual([30, 60, 5])
    expect(await ends(line([10, 20, 30], { ...PLAIN, scaling: fixed({ max: 10 }) }))).toEqual([0, 10, 1])
  })

  test('a minimum above the maximum: the axis is upside down', async () => {
    const label = async (scaling: string) => [...renderChart((await modelOf(line([10, 20, 30], { ...PLAIN, scaling })))!, 384, 260).matchAll(/y="([\d.]+)"[^>]*text-anchor="end"[^>]*>(\d+)</g)].map((m) => [Number(m[2]), Number(m[1])])
    const turned = await label(fixed({ min: 50, max: 5 }))
    expect(turned.map((l) => l[0])).toEqual([5, 10, 15, 20, 25, 30, 35, 40, 45, 50])
    expect(turned[0][1]).toBeLessThan(turned[9][1])
    // (and the right way up again where the file turns it too)
    const back = await label('<c:orientation val="maxMin"/>' + fixed({ min: 50, max: 5 }))
    expect(back[0][1]).toBeGreaterThan(back[9][1])
    expect(await ends(line([10, 20, 30], { ...PLAIN, scaling: fixed({ min: 10, max: 10 }) }))).toEqual([10, 35, 5])
  })
})

describe('chart axes: stacks', () => {
  const share = (values: Values[], o: Partial<Spec> = {}) => ends({ type: 'bar', grouping: 'percentStacked', values, w: 300, ...o })

  test('100 % columns go as far below zero as their negative shares, with no room past them', async () => {
    expect(await share([[70, 75, 80, 90], [-30, -25, -20, -10]])).toEqual([-0.4, 1, 0.2])
    expect(await share([[80, 70, 90], [-20, -5, -10]])).toEqual([-0.2, 1, 0.2])
    expect(await share([[10, 50, 40], [-90, -50, -20]])).toEqual([-1, 0.8, 0.2])
    expect(await share([[-10, -50, -40], [-90, -50, -20]])).toEqual([-1, 0, 0.1])
  })

  test('100 % areas and lines by their running shares', async () => {
    expect(await share([[98, 99, 98], [2, 1, 2]], { type: 'area' })).toEqual([0.97, 1, 0.005])
    expect(await share([[10, 50, 40], [-90, -50, -20]], { type: 'line' })).toEqual([-0.8, 0.8, 0.2])
    expect(await share([[10, 50, 40], [-90, -50, -20]], { type: 'area' })).toEqual([-0.8, 0.8, 0.2])
  })

  test('stacked columns and areas by the ends of all their parts, the first ones too', async () => {
    const stack = (type: string, values: Values[]) => ends({ type, grouping: 'stacked', values, w: 300 })
    expect(await stack('bar', [[90, 95, 98], [2, 3, 1]])).toEqual([84, 100, 2])
    expect(await stack('bar', [[490, 500], [10, 20]])).toEqual([475, 525, 5])
    expect(await stack('area', [[490, 500], [10, 20]])).toEqual([475, 525, 5])
    expect(await stack('area', [[10, 20, 30], [-15, -20, -5]])).toEqual([-10, 35, 5])
    // an empty part ends where the one before it does: at zero, when it is the first
    for (const type of ['bar', 'area']) {
      expect(await stack(type, [[490, 500], [null, 10]])).toEqual([480, 515, 5])
      expect(await stack(type, [[null, 490], [500, 10]])).toEqual([0, 600, 100])
    }
  })

  test('stacked lines by the sums, an empty cell is zero there too; smooth ones with their turns', async () => {
    expect(await ends({ type: 'line', grouping: 'stacked', values: [[490, 500], [null, 10]], ...PLAIN })).toEqual([480, 515, 5])
    expect(await ends({ type: 'line', grouping: 'stacked', values: [[null, 490], [500, 10]], ...PLAIN })).toEqual([0, 600, 100])
    expect(await ends({ type: 'line', grouping: 'stacked', smooth: true, values: [[10, 60, 50, 10], [5, 35, 40, 5]], ...PLAIN })).toEqual([0, 120, 20])
  })

  test('100 % of nothing', async () => {
    expect(await share([[0, 0], [0, 0]], PLAIN)).toEqual([0, 1, 0.1])
  })

  test('a line on the axis of 100 % columns has no room past it either', async () => {
    const mixed = (v: Values) => share([[30, 40, 50], [70, 60, 50]], { ...PLAIN, format: 'General', also: { type: 'line', values: [v] } })
    expect(await mixed([0.3, 0.5, 0.9])).toEqual([0, 1, 0.1])
    expect(await mixed([3, 5, 9])).toEqual([0, 9, 1])
    expect(await mixed([1, 2, 7.9])).toEqual([0, 8, 1])
  })
})

describe('chart axes: no room past the largest value', () => {
  const radar = (v: number[], o: Partial<Spec> = {}) => ends({ type: 'radar', values: [v], w: 300, ...o })

  test('a radar chart ends on it, in as many rings as there is room for', async () => {
    expect(await radar([90, 100, 80, 70, 60])).toEqual([0, 100, 20])
    expect(await radar([101, 40, 60, 20, 80])).toEqual([0, 120, 20])
    expect(await radar([7, 3, 5, 2, 4])).toEqual([0, 7, 1])
    expect(await radar([100, 98, 99, 98.5, 99.5])).toEqual([97, 100, 0.5])
  })

  test('the rings of large and small radar charts', async () => {
    expect(await radar([2.31, 2.34, 1.89, 1.35, 3.24, 2.47, 4.9], { w: 463, h: 340, font: 12 })).toEqual([0, 5, 1])
    expect(await radar([198.06, 234.77, 355.62, 583.6, 446.87, 608.69, 810], { w: 498, h: 210, font: 18 })).toEqual([0, 1000, 500])
    expect(await radar([118.44, 186.29, 175.52, 290], { w: 652, h: 190, font: 12 })).toEqual([0, 300, 100])
    expect(await radar([380.95, 227.36, 231.05, 342.34, 810], { w: 610, h: 505, font: 9 })).toEqual([0, 900, 100])
    expect(await radar([133.88, 72.77, 73.2, 390], { w: 582, h: 400, font: 12 })).toEqual([0, 400, 50])
    expect(await radar([7.5, 4.54, 3.32, 5.35, 9.9], { w: 897, h: 375, font: 9 })).toEqual([0, 10, 1])
    expect(await radar([1.48, 2.84, 4.67, 6.9], { w: 344, h: 285, font: 18 })).toEqual([0, 8, 2])
    expect(await radar([2.85, 1.08, 0.78, 3.34, 3.26, 5], { w: 428, h: 205, font: 16 })).toEqual([0, 6, 2])
    expect(await radar([13.1, 31.02, 16.87, 50], { w: 855, h: 485, font: 18 })).toEqual([0, 50, 10])
  })

  const RIGHT = '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D>'
  const TURNED = '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="0"/><c:perspective val="30"/></c:view3D>'

  test('so do 3D columns, lines and areas', async () => {
    const col = (v: number[], h = 288) => ends({ type: 'bar3D', values: [v], view: RIGHT, w: 400, h })
    expect(await col([98, 99, 100])).toEqual([97, 100, 0.5])
    expect(await col([500, 530, 560])).toEqual([470, 560, 10])
    expect(await col([10, 20, 30])).toEqual([0, 30, 5])
    expect(await col([30, 60, 100], 340)).toEqual([0, 100, 10])
  })

  test('the steps of a 3D axis have the room it takes in the picture, not the whole height of the plot', async () => {
    const turned = (type: string, v: number[], h = 288) => ends({ type, values: [v], view: TURNED, format: '0.0000', w: 400, h })
    expect(await turned('line3D', [10, 20, 30])).toEqual([0, 30, 5])
    expect(await turned('line3D', [30, 60, 100], 340)).toEqual([0, 100, 20])
    // (lines are drawn straight in 3D, also where the file says smooth)
    expect(await ends({ type: 'line3D', values: [[10, 95, 95, 10]], smooth: true, view: TURNED, w: 400, h: 340 })).toEqual([0, 100, 20])
    expect(await turned('area3D', [500, 530, 560])).toEqual([450, 600, 50])
    expect(await turned('area3D', [-5, 50, 95])).toEqual([-50, 100, 50])
  })

  test('3D bars by the length they have along the bottom', async () => {
    const bars = (w: number) => ends({ type: 'bar3D', across: true, values: [[10, 20, 37.9]], view: RIGHT, w, h: 200, font: 10 })
    expect(await bars(260)).toEqual([0, 40, 20])
    expect(await bars(280)).toEqual([0, 40, 10])
    expect(await bars(520)).toEqual([0, 40, 5])
  })

  test('surfaces: six steps at most, five in one seen from above', async () => {
    const values = [[98, 99, 100], [98.5, 99, 99.5]]
    expect(await ends({ type: 'surface3D', values, view: RIGHT, w: 400 })).toEqual([97, 100, 0.5])
    expect(await ends({ type: 'surface3D', values: [[0, 50, 100], [20, 70, 30]], view: RIGHT, w: 400 })).toEqual([0, 100, 20])
    const bands = async (v: number[][]) => {
      const model = await readChart(parseXml(xml({ type: 'surface', values: v }).replace('<c:dispBlanksAs', '<c:legend><c:legendPos val="r"/></c:legend><c:dispBlanksAs')), { theme: DEFAULT_THEME, date1904: false, read: async () => null })
      return [...renderChart(model!, 400, 300).matchAll(/>(-?[\d.]+-[\d.]+)</g)].map((m) => m[1])
    }
    expect(await bands(values)).toEqual(['97-98', '98-99', '99-100'])
    expect(await bands([[10, 20, 15], [4, 6, 8]])).toEqual(['0-5', '5-10', '10-15', '15-20'])
    expect(await bands([[0, 50, 101], [20, 70, 30]])).toEqual(['0-50', '50-100', '100-150'])
  })

  test('an empty cell of a surface is zero, whatever the chart says', async () => {
    for (const blanks of ['gap', 'zero'] as const) {
      expect(await ends({ type: 'surface3D', values: [[490, null, 500], [495, 492, 498]], view: RIGHT, blanks, ...PLAIN })).toEqual([0, 500, 100])
    }
  })

  test('a surface keeps the ends the file fixes', async () => {
    expect(await ends({ type: 'surface3D', values: [[10, 20, 30], [15, 12, 20]], view: RIGHT, scaling: fixed({ min: 5 }), ...PLAIN })).toEqual([5, 30, 5])
  })
})

describe('chart axes: what is to be seen', () => {
  test('a smooth line may turn past its points', async () => {
    const v = [10, 95, 95, 10]
    expect(await ends(line(v, { w: 300, smooth: true }))).toEqual([0, 120, 20])
    expect(await ends(line(v, { w: 300 }))).toEqual([0, 100, 10])
    expect(await ends(line([5.85, 86.3, 9.08, 3.22, 52], { w: 300, smooth: true }))).toEqual([-10, 100, 10])
    expect(await ends({ type: 'scatter', values: [[13.6, 67.6, 0.353, 13.1, 2.34]], x: [1, 2, 3, 4, 5], smooth: true, w: 300 })).toEqual([-10, 80, 10])
  })

  test('the axis goes by the curve at a third, half and two thirds of the way between two points, as in Excel', async () => {
    // the ends and steps of Excel's axes
    const small: [Values, Ends][] = [
      [[366, 376, 389, 335, 370, 325], [250, 400, 50]],
      [[279, 242, 252, 283], [220, 300, 20]],
      [[-33, 19, -19, 48, 50, -25], [-40, 80, 20]],
      [[49, 13, 60, 1, 14], [0, 80, 20]],
      [[399, 335, 351, 374], [300, 450, 50]],
      [[165, 103, 146, 173, 189, 130], [0, 200, 50]],
      [[-2, 14, 56, 45, 17], [-20, 60, 20]],
      [[225, 202, 235, 229, 210, 197], [160, 240, 20]],
      [[73, 73, 79, 137, 135, 77], [0, 200, 50]],
      [[26, 36, -8, 30, -20], [-40, 40, 20]],
      [[306, 302, 268, 320, 312], [240, 340, 20]],
      [[371, 413, 351, 363], [300, 420, 20]],
      [[22, 17, 0, 70, 53], [-20, 80, 20]],
      [[308, 306, 277, 285], [260, 320, 20]],
    ]
    for (const [v, e] of small) expect([v, await ends(line(v, { w: 290, h: 145, smooth: true }))]).toEqual([v, e])
    // (in the third the curve comes to 0, a third of the way from 2 to 10)
    const large: [Values, Ends][] = [
      [[344, 287, 302, 318], [0, 400, 50]],
      [[18, 1, 87, 54, 25], [-10, 100, 10]],
      [[3, 6, 5, 45, 2, 10, 42, 49], [0, 60, 10]],
      [[16, 40, 26, 43, 22, 94, 81], [0, 120, 20]],
    ]
    for (const [v, e] of large) expect([v, await ends(line(v, { w: 440, h: 330, smooth: true }))]).toEqual([v, e])
    // points at uneven places
    for (const [v, x, e] of [
      [[25, 40, 75, 17, 2, 57], [6, 8, 10, 17, 21, 23], [0, 80, 20]],
      [[354, 389, 393, 335, 355, 402, 367], [1, 2, 8, 15, 24, 27, 29], [0, 500, 100]],
      [[22, 0, 9, 37, 15, 43, 81], [5, 10, 13, 16, 23, 30, 37], [0, 100, 20]],
    ]) expect([v, await ends({ type: 'scatter', values: [v], x, smooth: true, w: 290, h: 145 })]).toEqual([v, e as Ends])
    // the curve goes 0.003 below zero just before the 0
    expect((await ends(line([120, 0, 124, 122, 121], { w: 300, smooth: true })))[0]).toBe(0)
  })

  test('empty cells drawn as zero are on the axis of columns and areas too', async () => {
    for (const type of ['bar', 'area']) {
      expect(await ends({ type, values: [[490, null, 500]], blanks: 'zero', w: 300 })).toEqual([0, 600, 100])
      expect(await ends({ type, values: [[490, null, 500]], w: 300 })).toEqual([484, 502, 2])
    }
  })

  test('and on those of bubbles and stock charts', async () => {
    const stock = { type: 'stock', values: [[490, null, 500], [480, null, 485], [485, null, 492]], ...PLAIN }
    const bubble = { type: 'bubble', values: [[490, null, 500]], x: [1, 2, 3], ...PLAIN }
    expect([await ends({ ...stock, blanks: 'gap' }), await ends({ ...bubble, blanks: 'gap' })]).toEqual([[470, 505, 5], [488, 502, 2]])
    expect([await ends({ ...stock, blanks: 'zero' }), await ends({ ...bubble, blanks: 'zero' })]).toEqual([[0, 600, 100], [-100, 600, 100]])
  })

  test('nor is a line drawn to a zero that is not on its axis', async () => {
    const own = '<c:spPr><a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr>'
    const charts: Spec[] = [
      { type: 'line', grouping: 'stacked', values: [[490, null, 500]], blanks: 'zero' },
      { type: 'line', grouping: 'stacked', values: [[490, 495, 500], [10, null, 14]], blanks: 'zero' },
      { type: 'stock', values: [[490, null, 500], [480, null, 485], [485, null, 492]], blanks: 'zero' },
    ]
    for (const s of charts) {
      const model = await readChart(parseXml(xml(s).replaceAll('<c:cat>', own + '<c:cat>')), { theme: DEFAULT_THEME, date1904: false, read: async () => null })
      const lines = [...renderChart(model!, 480, 288).matchAll(/<path [^>]*?\bd="([^"]+)"/g)].flatMap((m) => [...m[1].matchAll(/[-\d.]+ ([-\d.]+)/g)].map((p) => Number(p[1])))
      for (const y of lines) expect(y).toBeLessThan(288)
    }
  })

  test('one is always on a log axis', async () => {
    const log = async (v: number[]) => (await ends(line(v, { scaling: '<c:logBase val="10"/>' }))).slice(0, 2)
    expect(await log([20, 50, 90])).toEqual([1, 100])
    expect(await log([0.2, 0.5, 0.9])).toEqual([0.1, 1])
    expect(await log([0.002, 0.03, 0.07])).toEqual([0.001, 1])
  })
})
