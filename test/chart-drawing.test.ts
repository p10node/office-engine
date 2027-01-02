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

async function model(xml: string, read: RangeReader = async () => null, left = false): Promise<ChartModel> {
  const m = await readChart(parseXml(xml), { theme: DEFAULT_THEME, date1904: false, read, left })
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

test('saved values that do not say how many they are (`c:ptCount` is optional) are drawn as those that do', async () => {
  const counted = bar(two)
  const uncounted = counted.replace(/<c:ptCount [^>]*>/g, '')
  expect(uncounted).not.toBe(counted)
  expect(await draw(chart(uncounted))).toBe(await draw(chart(counted)))
  // (a last point far away is held to the most points a chart is given)
  const far = chart(uncounted.replace('idx="2"><c:v>30', 'idx="4000000000"><c:v>30'))
  expect((await model(far)).groups[0].series[0].values.length).toBeLessThanOrEqual(100_000)
})

test("a pie's label with the share: its number format is that of the share, the value has its cell's", async () => {
  const label = async (inside: string, format = 'General') => {
    const cells = `<c:numRef><c:f>S!B1:B2</c:f><c:numCache><c:formatCode>${format}</c:formatCode>${pts([10, 29.5])}</c:numCache></c:numRef>`
    const svg = await draw(chart(`<c:pieChart>${ser(0, 'S', [1, 1], { before: `<c:dLbls>${inside}</c:dLbls>` }).replace(/<c:val>.*<\/c:val>/, `<c:val>${cells}</c:val>`)}</c:pieChart>`))
    // (a line for each part, of the first slice first)
    return texts(svg).slice(0, inside.split('<c:show').length - 1).map((t) => t.text).join(' ')
  }
  const code = (f: string, linked = 0) => `<c:numFmt formatCode="${f}" sourceLinked="${linked}"/>`
  const [value, share] = ['<c:showVal val="1"/>', '<c:showPercent val="1"/>']
  expect(await label(code('0.0%') + value + share)).toBe('10 25.3%')
  expect(await label(code('0.0%') + value + share, '0.00')).toBe('10.00 25.3%')
  expect(await label(code('0.0') + share)).toBe('0.3')
  expect(await label(code('#,##0') + value + share)).toBe('10 0')
  // one that says nothing, or is the cells' own
  for (const f of ['', code('General'), code('0.0', 1)]) expect(await label(f + value + share)).toBe('10 25%')
  // without the share it is the value's
  expect(await label(code('0.0') + value)).toBe('10.0')
})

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

describe('titles without a size', () => {
  const rich = (props: string) => `<c:title><c:tx><c:rich><a:bodyPr/><a:p>${props}<a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title>`
  const EMPTY = '<a:pPr><a:defRPr/></a:pPr>'
  const chartOf = (o: { size?: number; title?: string; axisTitle?: string }) =>
    `<c:chartSpace ${NS}><c:chart>${o.title ?? ''}<c:plotArea>${bar(ser(0, 'Sales', [20, 35, 30]))}${axis('catAx', 1, 2, 'b', o.axisTitle)}${axis('valAx', 2, 1, 'l')}</c:plotArea></c:chart>${o.size ? `<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="${o.size * 100}"/></a:pPr></a:p></c:txPr>` : ''}</c:chartSpace>`

  test("a chart's is a fifth larger than its text, and bold", async () => {
    // written, from a cell, from the series' name, and where the file has no title at all
    const cell = `<c:title><c:tx><c:strRef><c:f>S!$A$1</c:f><c:strCache>${pts(['Sales'])}</c:strCache></c:strRef></c:tx></c:title>`
    for (const title of [rich(EMPTY), cell, '<c:title/>', '']) {
      // (18 pt where a file of Office 2007 says no size at all, and the 10 pt of the other texts in later ones)
      expect((await model(chartOf({ title }))).title).toMatchObject({ text: 'Sales', size: 18, bold: true })
      if (title) expect((await model(chartOf({ title }), undefined, true)).title).toMatchObject({ text: 'Sales', size: 10, bold: true })
      for (const left of [false, true]) if (title || !left) expect((await model(chartOf({ title, size: 15 }), undefined, left)).title).toMatchObject({ size: 18, bold: true })
    }
    const own = '<a:pPr><a:defRPr sz="2000" b="0"/></a:pPr>'
    expect((await model(chartOf({ title: rich(own), size: 15 }))).title).toMatchObject({ size: 20, bold: false })
  })

  test('a chart that has none is given the name of its one series, a scatter chart too, or of the first of a pie', async () => {
    const plot = (group: string, axes = AXES) => `<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="0"/><c:plotArea>${group}${axes}</c:plotArea></c:chart></c:chartSpace>`
    const xy = (i: number, name: string) => `<c:ser><c:idx val="${i}"/><c:tx><c:v>${name}</c:v></c:tx><c:xVal><c:numLit>${pts([1, 2, 3])}</c:numLit></c:xVal><c:yVal><c:numLit>${pts([4, 6, 5])}</c:numLit></c:yVal></c:ser>`
    const [a, b] = [ser(0, 'First', [1, 2]), ser(1, 'Second', [3, 4])]
    const of = (kind: string, sers: string) => plot(`<c:${kind}Chart>${sers}</c:${kind}Chart>`, '')
    const scatter = (sers: string) => plot(`<c:scatterChart><c:scatterStyle val="lineMarker"/>${sers}<c:axId val="1"/><c:axId val="2"/></c:scatterChart>`, axis('valAx', 1, 2, 'b') + axis('valAx', 2, 1, 'l'))
    const titled = async (xml: string) => (await model(xml)).title?.text
    expect([await titled(scatter(xy(0, 'Points'))), await titled(scatter(xy(0, 'Points') + xy(1, 'More')))]).toEqual(['Points', undefined])
    expect([await titled(of('pie', a)), await titled(of('pie', a + b))]).toEqual(['First', 'First'])
    expect([await titled(of('doughnut', a)), await titled(of('doughnut', a + b))]).toEqual(['First', undefined])
    // a title that has no text of its own, over several
    const empty = (xml: string) => xml.replace('<c:autoTitleDeleted val="0"/>', '<c:title/>')
    expect([await titled(empty(of('pie', a + b))), await titled(empty(of('doughnut', a + b)))]).toEqual(['First', 'Chart Title'])
  })

  test("an axis' has the size of the text, and is bold", async () => {
    const title = async (size?: number) => (await model(chartOf({ axisTitle: rich(EMPTY), size }))).axes[0].title
    expect(await title()).toMatchObject({ size: 10, bold: true })
    expect(await title(15)).toMatchObject({ size: 15, bold: true })
  })

  test('a text without defaults is 18 pt and plain, whatever the size of the text', async () => {
    for (const size of [undefined, 12]) {
      const m = await model(chartOf({ title: rich(''), axisTitle: rich(''), size }))
      for (const t of [m.title, m.axes[0].title]) expect(t).toMatchObject({ text: 'Sales', size: 18, bold: false })
    }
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
    const title = '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>Quarter</a:t></a:r></a:p></c:rich></c:tx></c:title>'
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

describe('an automatic axis of categories (#1611)', () => {
  // 5 Jan, 2 Feb, 2 Mar, 6 Apr 2026, 4 Jan, 1 Feb 2027, as in the report
  const STOCK = [46027, 46055, 46083, 46118, 46391, 46419]
  const ranged = (xs: (string | number | null)[], format: string, kind = 'num') => `<c:${kind}Ref><c:f>S!$A$2:$A$7</c:f><c:${kind}Cache>${format ? `<c:formatCode>${format}</c:formatCode>` : ''}${pts(xs)}</c:${kind}Cache></c:${kind}Ref>`
  const AUTO = '<c:auto val="1"/>'
  const value = axis('valAx', 2, 1, 'l')
  const S = (cats: string, n = 6) => ser(0, 'Stock', [120, 95, 80, 140, 60, 45].slice(0, n), { cats })
  const PLOTS: [string, (s: string) => string][] = [
    ['line', line],
    ['bar', bar],
    ['area', (s) => `<c:areaChart><c:grouping val="standard"/>${s}${IDS}</c:areaChart>`],
  ]
  const pair = async (group: (s: string) => string, cats: string, extra = AUTO) => [await draw(chart(group(S(cats)) + axis('catAx', 1, 2, 'b', extra) + value)), await draw(chart(group(S(cats)) + axis('catAx', 1, 2, 'b') + value)), await draw(chart(group(S(cats)) + axis('dateAx', 1, 2, 'b') + value))]

  test('dates stand where they are in time, as on an axis of dates', async () => {
    for (const [name, group] of PLOTS) {
      const [auto, text, date] = await pair(group, ranged(STOCK, 'mmm yy'))
      expect([name, auto === date, auto === text]).toEqual([name, true, false])
    }
    const xs = bars((await pair(bar, ranged(STOCK, 'mmm yy')))[0]).map((b) => b.x)
    // nine months between April and January, one between January and February
    expect((xs[4] - xs[3]) / (xs[5] - xs[4])).toBeCloseTo(9, 2)
    // a label on every category is not one on every day
    expect((await pair(line, ranged(STOCK, 'mmm yy'), AUTO + '<c:tickLblSkip val="1"/>'))[0]).toBe((await pair(line, ranged(STOCK, 'mmm yy')))[2])
  })

  test('a column has the room of a month where all dates are a month or more apart, of a year where they are years apart', async () => {
    const width = async (xs: number[]) => bars(await draw(chart(bar(ser(0, 'S', xs.map(() => 5), { cats: ranged(xs, 'd-mmm-yy') })) + axis('catAx', 1, 2, 'b', AUTO) + value)))[0].w
    const one = await width([46023])
    const part = async (xs: number[]) => Math.round(one / (await width(xs)))
    // as in the report; the last days of January to April; not in order, one twice; a week apart
    expect(await part(STOCK)).toBe(14)
    expect(await part([46053, 46081, 46112, 46142])).toBe(4)
    expect(await part([46112, 46053, 46142, 46053])).toBe(4)
    expect(await part([46027, 46034, 46041])).toBe(15)
    // 1 Jan 2024, 1 Jan 2025, 1 Jan 2027
    expect(await part([45292, 45658, 46388])).toBe(4)
    // no two dates on one spot: the 1st and the 30th of January, the first and the last day of 2028
    expect(await part([46023, 46052, 46082])).toBe(60)
    expect(await part([46753, 47118])).toBe(12)
  })

  test('beside horizontal bars the dates between the points have room for their names', async () => {
    const svg = await draw(chart(bar(S(ranged(STOCK, 'mmm yy')), { dir: 'bar' }) + axis('catAx', 1, 2, 'l', AUTO) + axis('valAx', 2, 1, 'b')))
    const names = texts(svg).map((t) => t.text).filter((t) => /[A-Z]/.test(t))
    expect(names.length).toBeGreaterThan(6)
    expect(names.filter((t) => !/^[A-Z][a-z]{2} 2[67]$/.test(t))).toEqual([])
  })

  test('other categories, and an axis of text, are one step apart', async () => {
    const same = async (cats: string, extra = AUTO) => {
      const [auto, text] = await pair(line, cats, extra)
      return auto === text
    }
    expect(await same(ranged(STOCK, 'General'))).toBe(true)
    expect(await same(ranged([1, 2, 3, 5, 8, 13], '0.0'))).toBe(true)
    // hours alone, a text among the dates, one below zero, saved as text, none at all
    expect(await same(ranged([0.25, 0.3, 0.5, 0.6, 0.7, 0.9], 'h:mm'))).toBe(true)
    expect(await same(ranged([46027, 'later', 46083, 46118, 46391, 46419], 'mmm yy'))).toBe(true)
    expect(await same(ranged([-5, 46055, 46083, 46118, 46391, 46419], 'mmm yy'))).toBe(true)
    expect(await same(ranged(['Jan 26', 'Feb 26', 'Mar 26', 'Apr 26', 'Jan 27', 'Feb 27'], '', 'str'))).toBe(true)
    expect(await same(ranged([null, null, null, null, null, null], 'mmm yy'))).toBe(true)
    expect(await same(ranged(STOCK, 'mmm yy'), '<c:auto val="0"/>')).toBe(true)
    expect(await same(ranged([0.25, 1, 1.5, 2.6, 2.7, 3.9], '[h]:mm'))).toBe(true)
  })

  test('nor is a point put where it could not be seen: each value needs a date, and the dates a span the axis has', async () => {
    const kinds = async (series: string, extra = AUTO, tag = 'catAx') => (await model(chart(line(series) + axis(tag, 1, 2, 'b', extra) + value))).axes[0].kind
    const S = (i: number, xs: (number | null)[], ys: (number | null)[]) => ser(i, 'S', ys as number[], { cats: ranged(xs, 'mmm yy') })
    const three = STOCK.slice(0, 3)
    expect(await kinds(S(0, STOCK, [1, 2, 3, 4, 5, 6]) + S(1, three, [1, 2, 3]))).toBe('date')
    // a plan for six months beside three months of results
    expect(await kinds(S(0, three, [1, 2, 3]) + S(1, STOCK, [1, 2, 3, 4, 5, 6]))).toBe('cat')
    // an empty date with a value, and without one
    const blank = [46027, null, 46083, 46118]
    expect(await kinds(S(0, blank, [1, 2, 3, 4]))).toBe('cat')
    expect(await kinds(S(0, blank, [1, null, 3, 4]))).toBe('date')
    // the year 3011, typed for 2011
    expect(await kinds(S(0, [40798, 40799, 406042], [1, 2, 3]))).toBe('cat')
    // an axis that the file says is one of dates stays one
    expect(await kinds(S(0, blank, [1, 2, 3, 4]), '', 'dateAx')).toBe('date')
  })

  test('it follows the cells', async () => {
    const xml = chart(line(S(ranged(STOCK, 'General'))) + axis('catAx', 1, 2, 'b', AUTO) + value)
    const kind = async (values: (number | string | null)[], format?: string) => (await model(xml, async (f) => (f.includes('$A') ? { values, formats: values.map(() => format), hidden: values.map(() => false), cols: 1 } : null))).axes[0].kind
    expect(await kind(STOCK, 'mmm yy')).toBe('date')
    expect(await kind([...STOCK.slice(1), 'n/a'], 'mmm yy')).toBe('cat')
    expect(await kind([...STOCK.slice(1), '46500'], 'mmm yy')).toBe('cat')
    expect(await kind(STOCK)).toBe('cat')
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

describe('the look of data labels (#1721)', () => {
  const fill = (c: string) => `<a:solidFill><a:srgbClr val="${c}"/></a:solidFill>`
  const BOX = `<c:spPr>${fill('FFFF00')}<a:ln>${fill('FF0000')}</a:ln></c:spPr>`
  const turn = (rot: number, vert = 'horz') => `<c:txPr><a:bodyPr rot="${rot}" vert="${vert}"/><a:p><a:pPr><a:defRPr/></a:pPr></a:p></c:txPr>`
  const labels = (look: string, more = '') => `<c:dLbls>${more}${look}<c:showVal val="1"/></c:dLbls>`
  const col = (l: string, extra = '') => draw(chart(bar(ser(0, 'Units', [14, 36, 29], { before: extra + l })) + AXES))
  const yellow = (svg: string) => [...svg.matchAll(/<rect x="([-\d.]+)" y="([-\d.]+)" width="([-\d.]+)" height="([-\d.]+)" fill="#FFFF00" stroke="#FF0000"/gi)].map((m) => m.slice(1).map(Number))

  test('a box round each, of its fill and outline, turned with the text', async () => {
    const svg = await col(labels(BOX + turn(-5400000)))
    expect(yellow(svg).length).toBe(3)
    expect([...svg.matchAll(/<g transform="rotate\(-90 [-\d. ]+\)"><rect [^>]*\/><text [^>]*>(\d+)<\/text><\/g>/g)].map((m) => m[1])).toEqual(['14', '36', '29'])
    // flat: above its column, as wide as its text and a little more
    const flat = await col(labels(BOX))
    expect(flat).not.toContain('rotate(')
    const tops = bars(flat).map((b) => b.y)
    yellow(flat).forEach(([, y, w, h], k) => {
      expect(y + h).toBeLessThanOrEqual(tops[k])
      expect(w).toBeCloseTo(textWidth(['14', '36', '29'][k], 40 / 3) + 8, 0)
    })
    // turned by the direction of its lines too; a fill alone, a line alone
    expect(await col(labels(turn(0, 'vert270')))).toContain('rotate(-90 ')
    expect(await col(labels(turn(2700000)))).toContain('rotate(45 ')
    expect(await col(labels(`<c:spPr>${fill('FFFF00')}</c:spPr>`))).toMatch(/fill="#FFFF00"\/><text/i)
    expect(await col(labels(`<c:spPr><a:noFill/><a:ln>${fill('FF0000')}</a:ln></c:spPr>`))).toMatch(/<rect [^>]*fill="none" stroke="#FF0000"/i)
  })

  test('nothing said, or no fill and no line: as without a shape', async () => {
    const plain = await col(labels(''))
    expect(await col(labels('<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>' + turn(-60000000)))).toBe(plain)
    expect(await col(labels(turn(0)))).toBe(plain)
  })

  test('a point has its own box or none, and the others the one of the series', async () => {
    const own = (k: number, look: string) => `<c:dLbl><c:idx val="${k}"/>${look}<c:showVal val="1"/></c:dLbl>`
    const svg = await col(labels(BOX, own(0, '<c:spPr><a:noFill/></c:spPr>') + own(1, `<c:spPr>${fill('00B050')}</c:spPr>`)))
    expect([yellow(svg).length, svg.match(/fill="#00B050"\/>/gi)?.length]).toEqual([1, 1])
  })

  test('its text is read on its fill, not on the column behind it', async () => {
    const blue = `<c:spPr>${fill('101040')}</c:spPr>`
    const color = async (box: string) => /fill="([^"]+)"[^>]*>36</.exec(await col(labels(`${box}<c:dLblPos val="ctr"/>`), blue))![1]
    expect([await color(''), await color(`<c:spPr>${fill('FFFF00')}</c:spPr>`), await color(`<c:spPr>${fill('002060')}</c:spPr>`)]).toEqual(['#ffffff', '#595959', '#ffffff'])
  })

  test('a pie writes name and percentage under each other in every place, clear of the pie and in the chart', async () => {
    for (const kind of ['pieChart', 'doughnutChart', 'pie3DChart'])
      for (const pos of ['outEnd', 'bestFit', 'ctr', '']) for (const [w, h] of [[480, 320], [200, 160]]) {
        const s = ser(0, 'Units', [14, 36, 29, 21], { cats: str(['Central', 'North-West', 'South', 'Overseas']), before: `<c:dLbls>${pos ? `<c:dLblPos val="${pos}"/>` : ''}<c:showCatName val="1"/><c:showPercent val="1"/></c:dLbls>` })
        const svg = await draw(chart(`<c:${kind}><c:varyColors val="1"/>${s}</c:${kind}>`), w, h)
        const got = texts(svg)
        expect([kind, pos, got.map((t) => t.text)]).toEqual([kind, pos, ['Central', '14%', 'North-West', '36%', 'South', '29%', 'Overseas', '21%']])
        for (let k = 0; k < 8; k += 2) expect(got[k + 1].x).toBe(got[k].x)
        if (kind === 'pieChart') for (const t of got) expect(t.y > 6 && t.y < h).toBe(true)
      }
    // (a separator the file names is used)
    const named = await draw(chart(`<c:pieChart>${ser(0, 'U', [1, 3], { before: '<c:dLbls><c:dLblPos val="outEnd"/><c:showCatName val="1"/><c:showPercent val="1"/><c:separator>; </c:separator></c:dLbls>' })}</c:pieChart>`))
    expect(texts(named).map((t) => t.text)).toEqual(['Q1; 25%', 'Q2; 75%'])
  })

  /** the corners of each label turned, where they are drawn */
  const corners = (svg: string) =>
    [...svg.matchAll(/<g transform="rotate\(([-\d.]+) ([-\d.]+) ([-\d.]+)\)"><rect x="([-\d.]+)" y="([-\d.]+)" width="([-\d.]+)" height="([-\d.]+)"/g)].map((m) => {
      const [deg, cx, cy, x, y, w, h] = m.slice(1).map(Number)
      const [c, s] = [Math.cos((deg * Math.PI) / 180), Math.sin((deg * Math.PI) / 180)]
      return [[x, y], [x + w, y], [x, y + h], [x + w, y + h]].map(([px, py]) => [cx + (px - cx) * c - (py - cy) * s, cy + (px - cx) * s + (py - cy) * c])
    })

  test('a turned label that would reach over the edge of the chart is moved back into it, with its box', async () => {
    for (const rot of [-5400000, 2700000]) {
      const l = labels(BOX + turn(rot)).replace('<c:showVal', '<c:showCatName val="1"/><c:showVal')
      const s = ser(0, 'Units', [40, 36, -29], { cats: str(['A long name of a part', 'North-West', 'Overseas and more']), before: l })
      for (const group of [bar(s), line(s), `<c:areaChart><c:grouping val="standard"/>${s}${IDS}</c:areaChart>`]) {
        const all = corners(await draw(chart(group + AXES), 480, 320))
        expect(all.length).toBe(3)
        for (const [x, y] of all.flat()) expect(x >= -0.1 && x <= 480.1 && y >= -0.1 && y <= 320.1).toBe(true)
      }
    }
  })

  test('turned labels round a pie leave it half of its size at least', async () => {
    const radius = async (look: string, w: number, h: number) => {
      const s = ser(0, 'Units', [14, 36, 29, 21], { cats: str(['Central', 'A long name of a part', 'South', 'Overseas']), before: `<c:dLbls>${look}<c:dLblPos val="outEnd"/><c:showCatName val="1"/><c:showPercent val="1"/><c:separator> </c:separator></c:dLbls>` })
      return Number(/ A([\d.]+) /.exec(await draw(chart(`<c:pieChart>${s}</c:pieChart>`), w, h))![1])
    }
    for (const [w, h] of [[480, 320], [160, 320], [300, 100]])
      for (const rot of [2700000, -5400000]) expect(await radius(turn(rot), w, h)).toBeGreaterThanOrEqual((await radius('', w, h)) / 2 - 0.01)
    // (at its sides turned labels are no higher than there is room)
    expect(await radius(turn(-5400000), 480, 320)).toBeGreaterThan(50)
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

  test('labels deleted stay away, whatever the group of the series says; a point\'s own label is still shown', async () => {
    const all = '<c:dLbls><c:showVal val="1"/></c:dLbls>'
    const shown = async (labels: string, group: string) => {
      const svg = await draw(chart(bar(north({ after: labels }) + ser(1, 'South', [16, 12, 28]), { extra: group }) + AXES))
      return ['21', '33', '27', '16', '12', '28'].filter((v) => texts(svg).some((t) => t.text === v))
    }
    expect(await shown('', all)).toEqual(['21', '33', '27', '16', '12', '28'])
    expect(await shown('<c:dLbls><c:delete val="1"/></c:dLbls>', all)).toEqual(['16', '12', '28'])
    // (as Excel writes a series whose labels are all taken off)
    expect(await shown('<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>', all)).toEqual(['16', '12', '28'])
    expect(await shown('<c:dLbls><c:dLbl><c:idx val="1"/><c:showVal val="1"/></c:dLbl><c:delete val="1"/></c:dLbls>', all)).toEqual(['33', '16', '12', '28'])
    expect(await shown('<c:dLbls><c:dLbl><c:idx val="1"/><c:delete val="1"/></c:dLbl><c:showVal val="1"/></c:dLbls>', all)).toEqual(['21', '27', '16', '12', '28'])
    expect(await shown(all, '<c:dLbls><c:delete val="1"/></c:dLbls>')).toEqual(['21', '33', '27'])
  })

  describe('texts from cells in a point\'s own label', () => {
    const range = (texts: string[], f = '') => `<c:extLst><c:ext ${C15}><c15:datalabelsRange>${f}<c15:dlblRangeCache>${pts(texts)}</c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>`
    const field = (type: string, text = `[${type}]`) => `<a:fld id="{00000000-0000-4000-8000-000000000001}" type="${type}"><a:rPr/><a:pPr/><a:t>${text}</a:t></a:fld>`
    /** a label for each point, as Excel writes them: a text of fields, and the switch for the range */
    const own = (body: string, more = '<c15:showDataLabelsRange val="1"/>') =>
      dl([0, 1, 2].map((i) => `<c:dLbl><c:idx val="${i}"/><c:tx><c:rich><a:bodyPr/><a:p>${body}</a:p></c:rich></c:tx><c:showVal val="1"/><c:extLst><c:ext ${C15}>${more}</c:ext></c:extLst></c:dLbl>`).join(''))
    const plain = (svg: string) => [...svg.matchAll(/<text[^>]*>(.*?)<\/text>/g)].map((m) => m[1].replace(/<[^>]*>/g, ''))

    test('the field is the text of the cell, beside other fields and texts', async () => {
      const svg = await draw(chart(bar(north({ after: own(field('CELLRANGE') + '<a:r><a:t>: </a:t></a:r>' + field('VALUE')) + range(['low', 'top', 'mid']) })) + AXES))
      expect(plain(svg)).toEqual(expect.arrayContaining(['low: 21', 'top: 33', 'mid: 27']))
      expect(svg).not.toContain('CELLRANGE')
    })

    test('a point whose cell is empty, or past the end of the range, has no label', async () => {
      const m = await model(chart(bar(north({ after: own(field('CELLRANGE')) + range(['', 'top']) })) + AXES))
      const svg = renderChart(m, 480, 320)
      expect(plain(svg)).toContain('top')
      expect(plain(svg).filter((t) => t === '' || t.includes('['))).toEqual([])
    })

    test('without a range the field says its kind, as in Excel', async () => {
      expect(await draw(chart(bar(north({ after: own(field('CELLRANGE')) })) + AXES))).toContain('[CELLRANGE]')
    })

    test('the cells are read before the texts saved, and shown in their number format', async () => {
      const cells = { values: [0.25, null, 45000], formats: ['0%', undefined, 'yyyy-mm-dd'], words: { 1: '#N/A' }, hidden: [false, false, false] }
      const m = await model(chart(bar(north({ after: own(field('CELLRANGE')) + range(['a', 'b', 'c'], '<c15:f>S!$C$1:$C$3</c15:f>') })) + AXES), async (ref) => (ref === 'S!$C$1:$C$3' ? cells : null))
      expect(m.groups[0].series[0].labelRange).toEqual(['25%', '#N/A', '2023-03-15'])
    })

    test('a field of one cell is the text of that cell, else the one saved', async () => {
      const table = `<c15:dlblFieldTable><c15:dlblFTEntry><c15:txfldGUID>{00000000-0000-4000-8000-000000000001}</c15:txfldGUID><c15:f>S!$D$1</c15:f><c15:dlblFieldTableCache>${pts(['saved'])}</c15:dlblFieldTableCache></c15:dlblFTEntry></c15:dlblFieldTable>`
      const xml = chart(bar(north({ after: own(field('CELLREF'), table) })) + AXES)
      expect(plain(await draw(xml))).toContain('saved')
      const m = await model(xml, async (ref) => (ref === 'S!$D$1' ? { values: ['now'], formats: [], hidden: [false] } : null))
      expect(plain(renderChart(m, 480, 320))).toContain('now')
    })
  })

  test('a line chart puts labels where the file says: below, right, left', async () => {
    const place = async (pos: string) => at(await draw(chart(line(north({ after: dl(pos) })) + AXES)), '33')
    const [above, below, right, left] = [await place('<c:dLblPos val="t"/>'), await place('<c:dLblPos val="b"/>'), await place('<c:dLblPos val="r"/>'), await place('<c:dLblPos val="l"/>')]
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

  test('an equation has no zeros in the place of digits, and short numbers stay short', async () => {
    const of = (type: string, f: (x: number) => number, extra = '') => equation(columns(trend(type, extra), [1, 2, 3, 4, 5, 6].map(f)))
    expect((await of('linear', (x) => 1234567 * x + 98765432))[0]).toBe('y = 1234567x + 98765432')
    expect((await of('linear', (x) => 0.123456789 * x + 250000.5))[0]).toBe('y = 0.123456789x + 250000.5')
    expect((await of('linear', (x) => 1234567.25 * x, '<c:intercept val="0"/>'))[0]).toBe('y = 1234567.25x')
    expect((await of('poly', (x) => 1234567 * x * x - 7654321 * x + 1))[0]).toBe('y = 1234567x² - 7654321x + 1')
    expect((await of('log', (x) => 1234567 * Math.log(x) + 98765432))[0]).toBe('y = 1234567ln(x) + 98765432')
    expect((await of('exp', (x) => 1234567 * Math.exp(-0.5 * x)))[0]).toBe('y = 1234567e^(-0.5x)')
    expect((await of('power', (x) => 1234567 * x ** 1.5))[0]).toBe('y = 1234567x^1.5')
    // too large to have all its digits, and too small to be written out: as a cell writes it
    expect((await of('linear', (x) => 1.23456e17 * x))[0]).toBe('y = 1.23456E+17x')
    expect((await of('linear', (x) => 1.2345e-7 * x + 3e-7))[0]).toBe('y = 1.2345E-07x + 0.0000003')
    const { coefficient } = await import('../src/core/xlsx/chart-stats')
    expect([coefficient(1234567890123456789, 0.01, 0), coefficient(123456789012345, 1e9, 2000)]).toEqual(['1.23456789012346E+18', '1.2345678901E+14'])
    // what is only the noise of the last digits is no term
    expect((await of('log', (x) => 4 * Math.log(x)))[0]).toBe('y = 4ln(x)')
    expect((await of('poly', (x) => 0.1 * x ** 4 - 2 * x, '<c:order val="4"/>'))[0]).toBe('y = 0.1x⁴ - 2x')
  })

  test('with the numbers of an equation its curve is found again, over dates too', async () => {
    const { coefficient, fitTrend } = await import('../src/core/xlsx/chart-stats')
    const t = { type: 'poly' as const, order: 1, period: 2, forward: 0, backward: 0, equation: true, rSquared: true, line: null }
    for (const from of [1, 45000])
      for (const order of [1, 2, 3]) {
        const x = Array.from({ length: 24 }, (_, i) => from + i * 30)
        const y = x.map((v) => 100 + Math.sin(v) * 7 + ((v - from) / 100) ** order)
        const fit = fitTrend({ ...t, order }, x, y)!
        const terms = fit.equation(coefficient).slice(4).replace(/ ([+-]) /g, ' $1').split(' ')
        const read = (at: number) => terms.reduce((sum, term) => {
          const [, n, px, p] = /^([-+\d.E]+)(x)?([²³])?$/.exec(term)!
          return sum + Number(n) * (px ? at ** (p === '²' ? 2 : p === '³' ? 3 : 1) : 1)
        }, 0)
        const spread = Math.max(...y) - Math.min(...y)
        for (const v of x) expect(Math.abs(read(v) - fit.at(v)) / spread).toBeLessThan(5e-4)
      }
  })

  test('the curves through logarithms are found again over dates too', async () => {
    const { coefficient, fitTrend } = await import('../src/core/xlsx/chart-stats')
    const t = { order: 2, period: 2, forward: 0, backward: 0, equation: true, rSquared: true, line: null }
    for (const from of [1, 45000])
      for (const size of [0.001, 1e6]) {
        const x = Array.from({ length: 24 }, (_, i) => from + i * 30)
        const y = x.map((_, i) => size * (100 + Math.sin(i) * 7 + i * 3))
        for (const type of ['exp', 'log', 'power'] as const) {
          const fit = fitTrend({ ...t, type }, x, y)!
          const js = fit.equation(coefficient).slice(4).replace(/(\d)e\^/, '$1*e^').replace(/(\d)ln/, '$1*ln').replace(/(\d)x/g, '$1*x').replace(/e\^/, 'Math.E**').replace('ln', 'Math.log').replace('^', '**')
          const read = new Function('x', `return ${js}`) as (x: number) => number
          for (const v of x) expect(Math.abs(read(v) - fit.at(v)) / (Math.max(...y) - Math.min(...y))).toBeLessThan(2e-4)
        }
      }
  })

  test('R² reads 1 only where it is 1, and 0 where it is 0', async () => {
    const { shareText } = await import('../src/core/xlsx/chart-stats')
    expect(await equation(columns(trend('linear'), [1, 2.01, 3, 4, 5, 6]))).toEqual(['y = 0.99914x + 0.0046667', 'R² = 0.999996'])
    // (the values of a line with decimals miss it by their last digits)
    expect((await equation(columns(trend('linear'), [1.1, 1.3, 1.5, 1.7, 1.9, 2.1])))[1]).toBe('R² = 1')
    expect((await equation(columns(trend('linear'), [1, 2, 3, 4, 5, 6].map((v) => 1e9 + v / 10))))[1]).toBe('R² = 1')
    expect([0.99996, 0.99995, 0.999999912, 0.999949, 0.9901, 0.5, 1, 0.00003, 0].map(shareText)).toEqual(['0.99996', '0.99995', '0.9999999', '0.9999', '0.9901', '0.5', '1', '0.00003', '0'])
  })

  test('a number format given to the label is followed', async () => {
    const label = (code: string) => `<c:trendline><c:trendlineType val="linear"/><c:dispRSqr val="1"/><c:dispEq val="1"/><c:trendlineLbl><c:numFmt formatCode="${code}" sourceLinked="0"/></c:trendlineLbl></c:trendline>`
    const y = [1, 2, 3, 4, 5, 6].map((v) => 1234567 * v - 98765432)
    expect(await equation(columns(label('#,##0.00'), y))).toEqual(['y = 1,234,567.00x - 98,765,432.00', 'R² = 1.00'])
    expect(await equation(columns(label('0.00E+00'), y))).toEqual(['y = 1.23E+06x - 9.88E+07', 'R² = 1.00E+00'])
    expect(await equation(columns(label('General'), y))).toEqual(['y = 1234567x - 98765432', 'R² = 1'])
  })

  test('an equation wider than the plot goes on in a second line', async () => {
    const poly = columns(trend('poly', '<c:order val="6"/>').replace('<c:dispRSqr val="1"/>', ''), [3, 9, 2, 14, 5, 11, 4, 8].map((v) => v * 1234.567))
    const svg = await draw(poly)
    const lines = texts(svg).filter((t) => /^(y =|[+-] [\d.])/.test(t.text))
    expect(lines.length).toBeGreaterThan(1)
    for (const t of lines) expect(t.x - t.text.length * 4.5).toBeGreaterThan(0)
  })

  test('R² of an exponential and a power line is that of the values, not of their logarithms (#1378)', async () => {
    const y = [2, 5, 7, 13, 28]
    // (the numbers of Excel for Mac 16.118.1; the linear one was right)
    expect(await equation(columns(trend('exp'), y))).toEqual(['y = 1.1724e^(0.62336x)', 'R² = 0.9901'])
    expect(await equation(columns(trend('power'), y))).toEqual(['y = 1.7726x^1.5213', 'R² = 0.9062'])
    expect(await equation(columns(trend('linear'), y))).toEqual(['y = 6x - 7', 'R² = 0.8451'])
    // the squared correlation with the values of the curve, also where it is held at 1 for x = 0, and for values whose
    // squares no number can hold
    const { fitTrend } = await import('../src/core/xlsx/chart-stats')
    const mean = (v: number[]) => v.reduce((a, b) => a + b, 0) / v.length
    const correlation = (a: number[], b: number[]) => {
      const sum = (f: (k: number) => number) => a.reduce((s, _, k) => s + f(k), 0)
      const [ma, mb] = [mean(a), mean(b)]
      return sum((k) => (a[k] - ma) * (b[k] - mb)) ** 2 / (sum((k) => (a[k] - ma) ** 2) * sum((k) => (b[k] - mb) ** 2))
    }
    const x = [1, 2, 3, 4, 5]
    for (const t of [{ type: 'exp' }, { type: 'exp', intercept: 1 }, { type: 'power' }]) {
      const fit = fitTrend(t as never, x, y)!
      expect(fit.r2).toBeCloseTo(correlation(y, x.map((v) => fit.at(v))), 12)
      for (const scale of [1e-300, 1e300])
        if (!('intercept' in t)) expect(fitTrend(t as never, x, y.map((v) => v * scale))!.r2).toBeCloseTo(fit.r2, 10)
    }
    // equal values lie on their line, whatever kind it is of
    for (const type of ['exp', 'power', 'linear', 'log']) for (const n of [2, 5, 20, 33]) expect(fitTrend({ type } as never, Array.from({ length: n }, (_, k) => k + 1), Array.from({ length: n }, () => 0.1))!.r2).toBe(1)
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

describe('the color chosen for negative bars (#1612)', () => {
  const chosen = (fill: string) => `<c:extLst><c:ext uri="{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:invertSolidFillFmt><c14:spPr>${fill}</c14:spPr></c14:invertSolidFillFmt></c:ext></c:extLst>`
  const red = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
  const blue = '<c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr>'
  const drawn = async (after: string, before = `${blue}<c:invertIfNegative val="1"/>`, o: Parameters<typeof bar>[1] = {}) => {
    const svg = await draw(chart(bar(ser(0, 'S', [40, -25, 30], { before, after }), o) + (o.dir === 'bar' ? axis('catAx', 1, 2, 'l') + axis('valAx', 2, 1, 'b') : AXES)))
    return { fills: bars(svg).map((b) => b.fill.toLowerCase()), outlines: svg.match(/<rect [^>]*stroke="#4472c4"/gi)?.length ?? 0, svg }
  }

  test('columns, bars and stacked ones have it, without an outline nobody asked for', async () => {
    for (const o of [{}, { dir: 'bar' }, { grouping: 'stacked', extra: '<c:overlap val="100"/>' }]) {
      const { fills, outlines } = await drawn(chosen(red), undefined, o)
      expect([fills, outlines]).toEqual([['#4472c4', '#ff0000', '#4472c4'], 0])
    }
    // a color of the theme; the outline of the series stays
    expect((await drawn(chosen('<a:solidFill><a:schemeClr val="accent2"/></a:solidFill>'))).fills[1]).toBe(`#${DEFAULT_THEME.colors.accent2.replace('#', '')}`.toLowerCase())
    const lined = `<c:spPr>${red.replace('FF0000', '4472C4')}<a:ln w="9525">${red.replace('FF0000', '00B050')}</a:ln></c:spPr><c:invertIfNegative val="1"/>`
    expect((await drawn(chosen(red), lined)).svg).toMatch(/fill="#FF0000" stroke="#00B050"/i)
  })

  test('none chosen, or white: white with an outline; not inverted, or without a fill: as the others', async () => {
    const plain = await drawn('')
    expect([plain.fills, plain.outlines]).toEqual([['#4472c4', '#ffffff', '#4472c4'], 1])
    expect((await drawn(chosen(red.replace('FF0000', 'FFFFFF')))).svg).toBe(plain.svg)
    expect((await drawn(chosen(red), `${blue}<c:invertIfNegative val="0"/>`)).fills).toEqual(['#4472c4', '#4472c4', '#4472c4'])
    expect((await drawn(chosen(red), '<c:spPr><a:noFill/></c:spPr><c:invertIfNegative val="1"/>')).fills).toEqual(['none', 'none', 'none'])
  })

  test('a point has its own word, and its own color', async () => {
    const point = (own: string, ext = '') => `${blue}<c:invertIfNegative val="1"/><c:dPt><c:idx val="1"/>${own}<c:spPr><a:solidFill><a:srgbClr val="00B050"/></a:solidFill></c:spPr>${ext}</c:dPt>`
    const fill = async (before: string, after = chosen(red)) => (await drawn(after, before)).fills[1]
    // (one that says nothing is not inverted, as in Excel)
    expect(await fill(point(''))).toBe('#00b050')
    expect(await fill(point('<c:invertIfNegative val="0"/>'))).toBe('#00b050')
    expect(await fill(point('<c:invertIfNegative val="1"/>', chosen(red.replace('FF0000', 'FFC000'))))).toBe('#ffc000')
    // (the series is not inverted, the point is)
    expect(await fill(point('<c:invertIfNegative val="1"/>').replace('val="1"/><c:dPt>', 'val="0"/><c:dPt>'))).toBe('#ff0000')
  })

  test('columns in 3D have it; without one chosen they are as before', async () => {
    const solid3 = async (after: string, invert = 1) => draw(chart(bar(ser(0, 'S', [40, -25, 30], { before: `${blue}<c:invertIfNegative val="${invert}"/>`, after })).replaceAll('barChart>', 'bar3DChart>') + AXES).replace('<c:plotArea>', '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D><c:plotArea>'))
    expect(await solid3(chosen(red))).toMatch(/fill="#[a-f0-9]{2}0000"/i)
    expect(await solid3(chosen(red), 0)).toBe(await solid3(''))
  })

  test('a label in it is read on that color', async () => {
    const label = '<c:dLbls><c:dLblPos val="ctr"/><c:showVal val="1"/></c:dLbls>'
    const color = async (fill: string) => /fill="([^"]+)"[^>]*>-25</.exec((await drawn(chosen(fill), `${blue}<c:invertIfNegative val="1"/>${label}`)).svg)![1]
    expect([await color(red.replace('FF0000', '400000')), await color(red.replace('FF0000', 'FFFFFF'))]).toEqual(['#ffffff', '#595959'])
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
  })
})

describe('names beside a plot placed by hand (#1725)', () => {
  const NAMES = ['Exhibitors / Vendors', 'Admissions', 'Sales of items and other goods']
  const layout = (x: number, w = 0.95 - x) => `<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="${x}"/><c:y val="0.1"/><c:w val="${w}"/><c:h val="0.8"/></c:manualLayout></c:layout>`
  const title = '<c:title><c:tx><c:rich><a:p><a:r><a:t>Items</a:t></a:r></a:p></c:rich></c:tx></c:title>'
  const names = async (where: string, o: { extra?: string; legend?: string; right?: boolean; cats?: string } = {}) => {
    const right = o.right ? '<c:crosses val="max"/>' : ''
    const svg = await draw(chart(where + bar(ser(0, 'Income', [2300, 820, 750], { cats: o.cats ?? str(NAMES) }), { dir: 'bar' }) + axis('catAx', 1, 2, 'l', (o.extra ?? '') + right) + axis('valAx', 2, 1, 'b'), { legend: o.legend }), 480, 320)
    const all = [...svg.matchAll(/<text x="([-\d.]+)" y="([-\d.]+)"[^>]*font-size="([\d.]+)"[^>]*text-anchor="(end|start)"[^>]*>([^<]*)<\/text>/g)].map((m) => ({ x: Number(m[1]), y: Number(m[2]), text: m[5], wide: textWidth(m[5], Number(m[3])), anchor: m[4] }))
    return all.filter((t) => /[A-Za-z]/.test(t.text) && t.text !== 'Income')
  }
  const lefts = (l: Awaited<ReturnType<typeof names>>) => Math.min(...l.map((t) => t.x - t.wide))

  test('they are wrapped to the room up to the edge of the chart', async () => {
    const got = await names(layout(0.2))
    expect(got.map((t) => t.text)).toEqual(['Exhibitors /', 'Vendors', 'Admissions', 'Sales of items', 'and other', 'goods'])
    expect(lefts(got)).toBeGreaterThanOrEqual(0)
    // more room: fewer lines; hardly any: cut short, and in the chart
    expect((await names(layout(0.5))).map((t) => t.text)).toEqual(NAMES)
    for (const x of [0.05, 0.1, 0.15, 0.3, 0.4]) expect(lefts(await names(layout(x)))).toBeGreaterThanOrEqual(x < 0.1 ? -8 : 0)
  })

  test('the title of the axis, a legend at the left and outer names keep their place', async () => {
    expect(lefts(await names(layout(0.3), { extra: title }))).toBeGreaterThan(24)
    const outer = `<c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val="3"/><c:lvl>${NAMES.map((n, i) => `<c:pt idx="${i}"><c:v>${n}</c:v></c:pt>`).join('')}</c:lvl><c:lvl><c:pt idx="0"><c:v>All</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef>`
    expect(lefts(await names(layout(0.35), { cats: outer }))).toBeGreaterThan(20)
  })

  test('a legend at the left takes room from the names at its height alone', async () => {
    const long = str(['Sales of items and other goods', 'Rent of rooms and other goods', 'Sales of items and other goods'])
    const got = await names(layout(0.5), { legend: 'l', cats: long })
    const at = (from: number, to: number) => lefts(got.filter((t) => t.y > from && t.y < to))
    // (the legend, one line in the middle, ends at about 70)
    expect(at(110, 210)).toBeGreaterThan(70)
    expect([at(0, 110), at(210, 320)].every((x) => x > 0 && x < 70)).toBe(true)
    // a legend that a narrow chart puts over the axis is no end of the room: that is the edge
    const right = await names(layout(0.2, 0.7), { legend: 'r', right: true })
    expect(right.every((t) => t.x + Math.min(t.wide, 24) <= 480)).toBe(true)
  })

  test('at the right too; a plot not placed is as before', async () => {
    const right = await names(layout(0.05, 0.7), { right: true })
    expect(right.every((t) => t.anchor === 'start' && t.x + t.wide <= 480)).toBe(true)
    expect((await names('')).map((t) => t.text)).toEqual(['Exhibitors / Vendors', 'Admissions', 'Sales of items and other', 'goods'])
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

describe('labels of a date axis that need more than a line (#1290)', () => {
  const serial = (y: number, month: number, day = 1) => Date.UTC(y, month, day) / 86_400_000 + 25_569
  const year = Array.from({ length: 12 }, (_, k) => serial(2026, k))
  const dated = (dates: number[], format: string, o: { tag?: string; extra?: string; layout?: string; values?: number[] } = {}) =>
    chart((o.layout ?? '') + line(ser(0, 'Alpha', dates.map((_, k) => o.values?.[k] ?? k + 1), { cats: nums(dates, format) })) + axis(o.tag ?? 'dateAx', 1, 2, 'b', `<c:numFmt formatCode="${format}" sourceLinked="0"/>${o.extra ?? ''}`) + axis('valAx', 2, 1, 'l'))
  /** the labels under the plot, line by line */
  const labels = (svg: string) => [...svg.matchAll(/<text x="([-\d.]+)" y="([-\d.]+)"[^>]* font-size="([\d.]+)"[^>]* text-anchor="middle"[^>]*>([^<]*)</g)].map((m) => ({ x: Number(m[1]), y: Number(m[2]), w: textWidth(m[4], Number(m[3])), text: m[4] }))
  /** by how much two of them in one line are over each other, at the worst place */
  const over = (svg: string) => {
    const l = labels(svg)
    return Math.max(-1, ...l.flatMap((a, k) => l.slice(k + 1).filter((b) => b.y === a.y).map((b) => (a.w + b.w) / 2 - Math.abs(a.x - b.x))))
  }

  test('they take two lines, as those of a text axis do', async () => {
    for (const format of ['mmm yyyy', 'mmm yy']) {
      const dates = labels(await draw(dated(year, format), 560, 280))
      expect(dates.map((t) => t.text).slice(0, 4)).toEqual(['Jan', format === 'mmm yy' ? '26' : '2026', 'Feb', format === 'mmm yy' ? '26' : '2026'])
      expect(over(await draw(dated(year, format), 560, 280))).toBeLessThan(0)
      expect(dates).toEqual(labels(await draw(dated(year, format, { tag: 'catAx' }), 560, 280)))
    }
  })

  test('on an axis of days, and with a major unit, only those that have room are drawn', async () => {
    const days = await draw(dated(year, 'mmm yyyy', { extra: '<c:baseTimeUnit val="days"/>' }), 560, 280)
    expect(over(days)).toBeLessThan(0)
    expect(labels(days).map((t) => t.text).filter((t) => t !== '2026')).toEqual(['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'])
    const weeks = await draw(dated(year, 'd mmm', { extra: '<c:baseTimeUnit val="days"/><c:majorUnit val="7"/><c:majorTimeUnit val="days"/>' }), 560, 280)
    expect(over(weeks)).toBeLessThan(0)
    expect(labels(weeks).length).toBeGreaterThan(5)
  })

  test('where the major unit leaves room for one line they take one, and the plot gets the other', async () => {
    const quarters = await draw(dated(year, 'mmm yyyy', { extra: '<c:majorUnit val="3"/><c:majorTimeUnit val="months"/>' }), 560, 280)
    expect(labels(quarters).map((t) => t.text)).toEqual(['Jan 2026', 'Apr 2026', 'Jul 2026', 'Oct 2026'])
    expect(labels(quarters)[0].y).toBeGreaterThan(labels(await draw(dated(year, 'mmm yyyy'), 560, 280))[0].y)
  })

  test('a date between the points with a longer name than theirs has room too', async () => {
    const svg = await draw(dated([serial(2026, 4), serial(2027, 1)], 'mmmm yyyy'), 520, 280)
    expect(labels(svg).map((t) => t.text)).toEqual(['May 2026', 'August 2026', 'November 2026', 'February 2027'])
    expect(over(svg)).toBeLessThanOrEqual(0)
    // (February is shorter than May is wide, but these two are no neighbors: no label is taken away for them)
    const months = await draw(dated([0, 3, 6, 9, 12].map((k) => serial(2020, k)), 'mmm', { extra: '<c:baseTimeUnit val="days"/>' }), 350, 200)
    expect(labels(months).map((t) => t.text)).toEqual(['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan'])
  })

  test('a major unit shorter than what the axis counts in gives one label for each', async () => {
    const years = Array.from({ length: 8 }, (_, k) => serial(2020 + k, 10))
    for (const format of ['yyyy', 'd mmm yyyy']) {
      const svg = await draw(dated(years, format, { extra: '<c:majorUnit val="1"/><c:majorTimeUnit val="months"/>' }), 760, 280)
      expect(labels(svg).filter((t) => /20/.test(t.text))).toHaveLength(8)
      expect(over(svg)).toBeLessThan(0)
    }
  })

  test('no two are over each other, in 200 charts of any dates, formats and sizes', async () => {
    let state = 1290
    // (mulberry32)
    const random = () => {
      state = (state + 0x6d2b79f5) | 0
      let t = Math.imul(state ^ (state >>> 15), 1 | state)
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
      return ((t ^ (t >>> 14)) >>> 0) / 4_294_967_296
    }
    const pick = <T>(xs: T[]) => xs[Math.floor(random() * xs.length)]
    const [formats, sizes] = [['mmm yyyy', 'mmmm yy', 'd mmm yyyy', 'd. mmmm'], [200, 480, 700]]
    let lines = 0
    for (let k = 0; k < 200; k++) {
      const [from, step, n] = [Math.floor(random() * 12), pick([1, 7, 31, 365]), pick([2, 5, 12, 24])]
      const dates = Array.from({ length: n }, (_, i) => (step === 31 ? serial(2026, from + i) : serial(2026, from, 1 + i * step)))
      const extra = pick(['', '', '<c:baseTimeUnit val="days"/>', '<c:majorUnit val="2"/><c:majorTimeUnit val="months"/>'])
      const layout = pick(['', '', '<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.1"/><c:y val="0.1"/><c:w val="0.4"/><c:h val="0.6"/></c:manualLayout></c:layout>'])
      const svg = await draw(dated(dates, pick(formats), { extra, layout, values: dates.map(() => pick([5, 5e9])) }), pick(sizes), pick([160, 280]))
      expect(over(svg)).toBeLessThanOrEqual(0.55)
      if (new Set(labels(svg).map((t) => t.y)).size > 1) lines++
    }
    expect(lines).toBeGreaterThan(10)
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

describe('"Vary colors by point" (#1379)', () => {
  const VARY = '<c:varyColors val="1"/>'
  const TREND = '<c:trendline><c:name>Trend</c:name><c:trendlineType val="linear"/></c:trendline>'
  const north = ser(0, 'North', [20, 35, 30], { before: TREND })
  const off = (plot: string) => plot.replaceAll(VARY, '')
  const legend = (svg: string) => svg.match(/<text [^>]*>(?:North|South|Trend|Q\d)<\/text>/g)!.map((t) => t.replace(/<[^>]+>/g, ''))

  test('columns beside a line have one color, on the same axes or on others', async () => {
    const target = ser(1, 'South', [25, 26, 27])
    const other = `<c:lineChart><c:grouping val="standard"/>${VARY}${target}<c:axId val="3"/><c:axId val="4"/></c:lineChart>`
    for (const plot of [bar(ser(0, 'North', [20, 35, 30]), { extra: VARY }) + line(target, VARY) + AXES, bar(ser(0, 'North', [20, 35, 30]), { extra: VARY }) + other + AXES + axis('catAx', 3, 4, 'b') + axis('valAx', 4, 3, 'r')]) {
      const svg = await draw(chart(plot, { legend: 'r' }))
      // (the line's markers are squares)
      expect(new Set(bars(svg).filter((b) => b.w > 20).map((b) => b.fill)).size).toBe(1)
      expect(svg).toBe(await draw(chart(off(plot), { legend: 'r' })))
    }
  })

  test('one series alone has a color for each column and bubble, and its points in the legend, then its trend line', async () => {
    const svg = await draw(chart(bar(north, { extra: VARY }) + AXES, { legend: 'r' }))
    expect(new Set(bars(svg).map((b) => b.fill)).size).toBe(3)
    expect(legend(svg).filter((t) => !t.startsWith('Q'))).toEqual(['Trend'])
    expect(legend(svg).filter((t) => t.startsWith('Q'))).toHaveLength(6)
    const bubbles = `<c:bubbleChart>${VARY}<c:ser><c:idx val="0"/><c:order val="0"/><c:xVal>${nums([1, 2, 3])}</c:xVal><c:yVal>${nums([4, 6, 5])}</c:yVal><c:bubbleSize>${nums([1, 1, 1])}</c:bubbleSize></c:ser>${IDS}</c:bubbleChart>`
    const drawn = await draw(chart(bubbles + axis('valAx', 1, 2, 'b') + axis('valAx', 2, 1, 'l')))
    expect(new Set([...drawn.matchAll(/<circle [^>]*fill="([^"]+)"/g)].map((m) => m[1])).size).toBe(3)
  })

  test('what is drawn in one color has its name in the legend, with its trend line: lines, areas, points and radars', async () => {
    const points = `<c:scatterChart><c:scatterStyle val="lineMarker"/>${VARY}<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>North</c:v></c:tx>${TREND}<c:xVal>${nums([1, 2, 3])}</c:xVal><c:yVal>${nums([4, 6, 5])}</c:yVal></c:ser>${IDS}</c:scatterChart>${axis('valAx', 1, 2, 'b')}${axis('valAx', 2, 1, 'l')}`
    const plain = ser(0, 'North', [20, 35, 30])
    for (const [plot, names] of [
      [line(north, VARY) + AXES, ['North', 'Trend']],
      [points, ['North', 'Trend']],
      [`<c:areaChart><c:grouping val="standard"/>${VARY}${plain}${IDS}</c:areaChart>${AXES}`, ['North']],
      [`<c:radarChart><c:radarStyle val="marker"/>${VARY}${plain}${IDS}</c:radarChart>${AXES}`, ['North']],
      [`<c:radarChart><c:radarStyle val="filled"/>${VARY}${plain}${IDS}</c:radarChart>${AXES}`, ['North']],
    ] as [string, string[]][]) {
      const svg = await draw(chart(plot, { legend: 'r' }))
      expect(legend(svg).filter((t) => !t.startsWith('Q'))).toEqual(names)
      expect(svg).toBe(await draw(chart(off(plot), { legend: 'r' })))
    }
  })
})

describe('columns and an axis that ends before their values (#1380)', () => {
  const V = [10, 47, 34, 21, 58, 45]
  const cats = str(['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'])
  /** a value axis from 20 to 45 */
  const ends = (o: { min?: number; max?: number; log?: boolean; reverse?: boolean; pos?: string } = {}) =>
    axis('catAx', 1, 2, 'b') +
    axis('valAx', 2, 1, o.pos ?? 'l', '', o.reverse).replace('</c:scaling>', `${o.log ? '<c:logBase val="10"/>' : ''}<c:max val="${o.max ?? 45}"/><c:min val="${o.min ?? 20}"/></c:scaling>`)
  /** the plot, without the margin its markers have */
  const plotOf = (svg: string) => {
    const tag = /<clipPath id="de-plot">(<rect [^>]*>)/.exec(svg)![1]
    const [x, y, w, h] = ['x', 'y', 'width', 'height'].map((a) => attr(tag, a))
    return { x: x + 6, y: y + 6, right: x + w - 6, bottom: y + h - 6 }
  }
  /** each bar's two ends, from the category axis on: `[from, to]` as parts of the plot */
  const spans = (svg: string, horizontal = false) => {
    const p = plotOf(svg)
    return bars(svg).map((b) => {
      const [at, size] = horizontal ? [b.x, b.w] : [b.y, b.h]
      const parts = horizontal ? [at - p.x, at + size - p.x].map((v) => v / (p.right - p.x)) : [p.bottom - at - size, p.bottom - at].map((v) => v / (p.bottom - p.y))
      return parts.map((v) => Math.round(v * 20) / 20 + 0)
    })
  }
  const one = (o: Ser = {}) => ser(0, 'Sales', V, { cats, ...o })

  test('stop at its end, and there is none for a value before its start', async () => {
    const want = [[0, 1], [0, 0.55], [0, 0.05], [0, 1], [0, 1]]
    expect(spans(await draw(chart(bar(one()) + ends())))).toEqual(want)
    expect(spans(await draw(chart(bar(one(), { dir: 'bar' }) + ends({ pos: 'b' }))), true)).toEqual(want)
    // from the top down
    expect(spans(await draw(chart(bar(one()) + ends({ reverse: true }))))).toEqual([[0, 1], [0.45, 1], [0.95, 1], [0, 1], [0, 1]])
  })

  test('so do the parts of a stack, and columns on a log axis', async () => {
    const parts = ser(0, 'A', [10, 30, 50]) + ser(1, 'B', [20, 30, 10])
    // (20 to 45: 10 + 20 is seen from 20 to 30, 30 + 30 to the end, and of 50 + 10 the first alone)
    expect(spans(await draw(chart(bar(parts, { grouping: 'stacked', extra: '<c:overlap val="100"/>' }) + ends())))).toEqual([[0, 0.4], [0, 0.4], [0.4, 1], [0, 1]])
    // a value so little past a log axis' start that it is nothing beside its end
    expect(spans(await draw(chart(bar(ser(0, 'S', [0.5, 100, 1e12])) + ends({ log: true, min: 1, max: 1e10 }))))).toEqual([[0, 0.2], [0, 1]])
  })

  test('the label of a column that is cut stands at the cut, and one that is not there has none', async () => {
    const svg = await draw(chart(bar(one({ before: '<c:dLbls><c:numFmt formatCode="0.0" sourceLinked="0"/><c:showVal val="1"/></c:dLbls>' })) + ends()))
    expect(texts(svg).map((t) => t.text).filter((t) => t.includes('.'))).toEqual(['47.0', '34.0', '21.0', '58.0', '45.0'])
    expect(at(svg, '58.0').y).toBe(at(svg, '45.0').y)
    expect(at(svg, '47.0').y).toBe(at(svg, '45.0').y)
  })

  test('its error bar stops there too, without a cap', async () => {
    const errors = '<c:errBars><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:val val="4"/><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr></c:errBars>'
    const svg = await draw(chart(bar(one({ before: errors })) + ends()))
    const p = plotOf(svg)
    const lines = [...svg.matchAll(/<line [^>]*stroke="#ff0000"[^>]*>/g)].map((m) => m[0])
    for (const l of lines) for (const y of ['y1', 'y2']) expect(attr(l, y) > p.y - 1 && attr(l, y) < p.bottom + 1).toBe(true)
    // Feb (43 to 51), Mar (30 to 38), Apr (17 to 25) and Jun (41 to 49): five of their eight ends are on the axis
    expect(lines.filter((l) => attr(l, 'x1') === attr(l, 'x2'))).toHaveLength(4)
    expect(lines.filter((l) => attr(l, 'y1') === attr(l, 'y2'))).toHaveLength(5)
  })

  test('up-down bars end with the axis', async () => {
    const pair = ser(0, 'Open', [10, 30, 5]) + ser(1, 'Close', [30, 60, 15])
    const svg = await draw(chart(line(pair, '<c:upDownBars><c:gapWidth val="150"/><c:upBars/><c:downBars/></c:upDownBars>') + ends()))
    // (after them the squares of the series' markers)
    expect(spans(svg).slice(0, 2)).toEqual([[0, 0.4], [0.4, 1]])
    expect(bars(svg)).toHaveLength(2 + 3)
  })

  describe('an area', () => {
    const area = (values: number[], o: Parameters<typeof ends>[0] = {}, h = 320) =>
      draw(chart(`<c:areaChart><c:grouping val="standard"/>${ser(0, 'Sales', values, { cats })}${IDS}</c:areaChart>` + ends(o)), 480, h)
    /** what is seen of it, and the shape itself */
    const cutOf = (svg: string) => {
      const tag = /<clipPath id="de-area0">(<rect [^>]*>)/.exec(svg)![1]
      const [x, y, w, h] = ['x', 'y', 'width', 'height'].map((a) => attr(tag, a))
      const at = [.../<polygon points="([^"]+)"/.exec(svg)![1].matchAll(/([-\d.]+),([-\d.]+)/g)].map((m) => [Number(m[1]), Number(m[2])])
      const [xs, ys] = [at.map((q) => q[0]), at.map((q) => q[1])]
      return { left: Math.min(...xs) - x, right: x + w - Math.max(...xs), top: y, bottom: y + h, floor: at.at(-1)![1], ys }
    }

    test('below the start of the axis is not seen, whatever the height of the chart', async () => {
      for (let h = 300; h < 312; h++) {
        const c = cutOf(await area([5, 10, 8], {}, h))
        expect(Math.min(...c.ys)).toBe(c.floor)
        expect(Math.abs(c.bottom - c.floor)).toBeLessThan(0.02)
      }
    })

    test('is cut at the end it is past alone: its outline has room on the other sides', async () => {
      const high = cutOf(await area([30, 60, 25]))
      expect(high.bottom - high.floor).toBeCloseTo(6, 1)
      expect(Math.min(high.left, high.right)).toBeGreaterThan(5.9)
      // (60 is above 45, the end: 15 of the axis' 25 more)
      expect(high.top - Math.min(...high.ys)).toBeCloseTo(((high.floor - high.top) * 15) / 25, 0)
      const turned = cutOf(await area([30, 60, 25], { reverse: true }))
      expect(turned.floor - turned.top).toBeCloseTo(6, 1)
      expect(Math.max(...turned.ys) - turned.bottom).toBeCloseTo(((turned.bottom - turned.floor) * 15) / 25, 0)
    })

    test('of a second axis is cut at the ends of that one', async () => {
      const group = (i: number, values: number[], ids: string) => `<c:areaChart><c:grouping val="standard"/>${ser(i, `S${i}`, values, { cats })}${ids}</c:areaChart>`
      const second = ends().replaceAll(/<c:(axId|crossAx) val="([12])"/g, (_, n: string, id: string) => `<c:${n} val="${Number(id) + 2}"`)
      const svg = await draw(chart(group(0, [30, 60, 25], IDS) + group(1, [5, 30, 40], IDS.replace('"1"', '"3"').replace('"2"', '"4"')) + ends() + second))
      const cuts = [...svg.matchAll(/<clipPath id="([^"]+)">(<rect [^>]*>)/g)].filter((m) => m[1].startsWith('de-area')).map((m) => ({ id: m[1], y: attr(m[2], 'y'), h: attr(m[2], 'height') }))
      const p = plotOf(svg)
      // (the first is past the end of its axis, the other below the start)
      const near = cuts.map((c) => [c.y - p.y, c.y + c.h - p.bottom].map((v) => Math.round(v / 6) * 6 + 0))
      expect(near).toEqual([[0, 6], [-6, 0]])
      expect(new Set(cuts.map((c) => c.id)).size).toBe(2)
      expect([...svg.matchAll(/url\(#(de-area[^)]*)\)/g)].map((m) => m[1])).toEqual(cuts.map((c) => c.id))
    })

    test('within its axis is drawn as it was', async () => {
      expect(await area(V, { min: 0, max: 60 })).not.toContain('de-area')
    })
  })
})
