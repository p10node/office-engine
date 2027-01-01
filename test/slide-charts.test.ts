import { describe, expect, test } from 'bun:test'
import { textWidth } from '../src/core/diagram/svg'
import { DEFAULT_THEME } from '../src/core/theme'
import { readSavedChart, type ChartModel } from '../src/core/xlsx/chart'
import { renderChart } from '../src/core/xlsx/chart-svg'
import { parseXml } from '../src/core/xml'

const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"'
const pts = (xs: (string | number)[]) => `<c:ptCount val="${xs.length}"/>${xs.map((x, i) => `<c:pt idx="${i}"><c:v>${x}</c:v></c:pt>`).join('')}`
const str = (xs: string[]) => `<c:strLit>${pts(xs)}</c:strLit>`
const nums = (xs: number[]) => `<c:numLit>${pts(xs)}</c:numLit>`
const ser = (i: number, cats: string[], values: number[], inside = '') =>
  `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>S${i}</c:v></c:tx>${inside}<c:cat>${str(cats)}</c:cat><c:val>${nums(values)}</c:val></c:ser>`
const axes = (inside = '') => `<c:catAx><c:axId val="1"/>${inside}<c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx>`
const group = (tag: string, inside: string) => `<c:${tag}>${tag.startsWith('bar') && !inside.includes('barDir') ? '<c:barDir val="col"/>' : ''}${inside}<c:axId val="1"/><c:axId val="2"/></c:${tag}>`
const chart = (plot: string, before = '', after = '', view = '') => `<c:chartSpace ${NS}>${before}<c:chart>${view}<c:autoTitleDeleted val="1"/><c:plotArea>${plot}</c:plotArea></c:chart>${after}</c:chartSpace>`

/** as a slide reads its charts, or (`slides` false) a document; `left`: in a file of a later version than Office 2007 */
const read = async (xml: string, slides = true, left = false): Promise<ChartModel> => (await readSavedChart(parseXml(xml), { theme: DEFAULT_THEME, left, ...(slides ? { slides: true, clear: true } : {}) }))!

interface Text {
  x: number
  y: number
  text: string
  size: number
  /** the angle of the group it is in */
  turn: number
}
/** the texts of a drawing, each line of a wrapped one by itself */
const texts = (svg: string): Text[] =>
  [...svg.matchAll(/(?:<g transform="rotate\(([-\d.]+)[^>]*>)?<text x="([-\d.]+)" y="([-\d.]+)"([^>]*)>([^<]*)<\/text>/g)].map((m) => ({
    turn: Number(m[1] ?? 0), x: Number(m[2]), y: Number(m[3]), size: Number(/font-size="([\d.]+)/.exec(m[4])?.[1] ?? NaN), text: m[5],
  }))
const at = (svg: string, text: string) => {
  const t = texts(svg).find((x) => x.text === text)
  expect(t, `"${text}" is drawn`).toBeDefined()
  return t!
}
const Q = ['Q1', 'Q2', 'Q3']

describe('names of categories', () => {
  const LONG = 'Quality of the service after the sale has been closed'
  const radarOf = async (names: string[]) => renderChart(await read(chart(group('radarChart', `<c:radarStyle val="marker"/>${ser(0, names, names.map(() => 5))}`) + axes())), 590, 330)
  /** the size of the drawing of the values: how wide the widest ring is */
  const ring = (svg: string) => {
    const xs = [...svg.matchAll(/<(?:path d|polygon points|polyline points)="([^"]+)"/g)].flatMap((m) => [...m[1].matchAll(/([-\d.]+)[ ,]([-\d.]+)/g)].map((p) => Number(p[1])))
    return Math.max(...xs) - Math.min(...xs)
  }

  test('a long name of a radar is in lines, and leaves the radar its size (#1651)', async () => {
    const short = await radarOf(['A', 'B', 'C', 'D', 'E'])
    for (const i of [0, 1, 2, 3, 4]) {
      const names = ['A', 'B', 'C', 'D', 'E'].map((n, k) => (k === i ? LONG : n))
      const svg = await radarOf(names)
      expect(ring(svg)).toBeGreaterThan(ring(short) * 0.6)
      const lines = texts(svg).filter((t) => t.text.length > 1 && LONG.includes(t.text))
      expect(lines.map((t) => t.text).join(' ')).toBe(LONG)
      // a quarter of the chart's width at most, as PowerPoint wraps them
      for (const t of lines) expect(textWidth(t.text, t.size)).toBeLessThan(590 / 4 + 1)
    }
  })

  const view = '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D>'
  const NAMES = ['North coast', 'South coast', 'East region', 'West region']
  const solid = async (names: string[], w: number, o: { tag?: string; inside?: string; dir?: string } = {}) =>
    renderChart(await read(chart(group(o.tag ?? 'bar3DChart', `${o.dir ? `<c:barDir val="${o.dir}"/>` : ''}${ser(0, names, names.map((_, i) => 5 + i))}`) + axes(o.inside), '', '', view)), w, 300)

  test('names below a 3D chart are all there: in lines where that is enough, else tilted (#1758)', async () => {
    const wrapped = await solid(NAMES, 330)
    for (const n of ['North', 'South', 'East', 'West']) expect(at(wrapped, n).turn).toBe(0)
    expect(texts(wrapped).filter((t) => t.text === 'coast' || t.text === 'region').length).toBe(4)

    const words = ['Northumberland', 'Southampton', 'Easterhouse', 'Westminster']
    const tilted = await solid(words, 260)
    for (const n of words) expect(at(tilted, n).turn).toBe(-45)

    const wide = await solid(NAMES, 900)
    for (const n of NAMES) expect(at(wide, n).turn).toBe(0)
  })

  test('the same below areas in 3D, and the file\'s own angle and step are followed', async () => {
    const area = await solid(NAMES, 300, { tag: 'area3DChart' })
    expect(texts(area).filter((t) => /North|South|East|West/.test(t.text)).length).toBe(4)
    const turned = await solid(NAMES, 900, { inside: '<c:txPr><a:bodyPr rot="-5400000"/><a:p/></c:txPr>' })
    for (const n of NAMES) expect(at(turned, n).turn).toBe(-90)
    const second = await solid(NAMES, 900, { inside: '<c:tickLblSkip val="2"/>' })
    expect(texts(second).filter((t) => NAMES.includes(t.text)).map((t) => t.text)).toEqual(['North coast', 'East region'])
  })

  test('the plot leaves room at its sides for a turned name, and for one below its corner', async () => {
    const words = ['A very long name', 'Southampton', 'Easterhouse', 'Westminster', 'Northumberland', 'A very long name too']
    for (const tag of ['bar3DChart', 'area3DChart', 'line3DChart'])
      for (const angle of [-45, 45, 0]) {
        // (on tick marks the first and the last name stand below the corners)
        const inside = angle ? `<c:txPr><a:bodyPr rot="${angle * 60000}"/><a:p/></c:txPr>` : ''
        const names = angle ? words : NAMES.slice(0, 3)
        const plot = (group(tag, ser(0, names, names.map((_, i) => 5 + i))) + axes(inside)).replace('<c:crossAx val="1"/>', '<c:crossAx val="1"/><c:crossBetween val="midCat"/>')
        for (const w of [260, 480]) {
          const shown = texts(renderChart(await read(chart(plot, '', '', view)), w, 300)).filter((t) => /[a-z]{4}/.test(t.text))
          expect(shown.length).toBeGreaterThan(2)
          for (const t of shown) {
            const long = textWidth(t.text, t.size) * Math.cos((t.turn * Math.PI) / 180)
            expect(t.x - (t.turn < 0 ? long : t.turn ? 0 : long / 2)).toBeGreaterThan(-1)
            expect(t.x + (t.turn > 0 ? long : t.turn ? 0 : long / 2)).toBeLessThan(w + 1)
          }
        }
      }
  })

  test('none of them reaches out of the chart or into another', async () => {
    for (const w of [200, 260, 330, 480, 900]) {
      const shown = texts(await solid(NAMES, w)).filter((t) => /[a-z]{4}/.test(t.text))
      for (const t of shown) expect(t.y).toBeLessThan(300)
      const flat = shown.filter((t) => !t.turn)
      for (const a of flat) for (const b of flat) if (a !== b && Math.abs(a.y - b.y) < 2 && a.x < b.x) expect(a.x + textWidth(a.text, a.size) / 2).toBeLessThan(b.x - textWidth(b.text, b.size) / 2 + 1)
    }
  })
})

describe('data labels without a position', () => {
  const labels = (pos = '') => `<c:dLbls>${pos && `<c:dLblPos val="${pos}"/>`}<c:showVal val="1"/></c:dLbls>`
  const draw = async (tag: string, inside: string, slides = true) => renderChart(await read(chart(group(tag, inside) + axes()), slides), 480, 320)
  const line = (pos = '') => ser(0, Q, [21, 33, 27], '').replace('<c:cat>', `${labels(pos)}<c:cat>`)
  const scatter = (pos = '') => `<c:ser><c:idx val="0"/><c:order val="0"/>${labels(pos)}<c:xVal>${nums([1, 2, 3])}</c:xVal><c:yVal>${nums([21, 33, 27])}</c:yVal></c:ser>`

  test('are at the right of the points of a line or scatter chart, in every kind of file (#1757)', async () => {
    for (const slides of [true, false])
      for (const [tag, one] of [['lineChart', line], ['scatterChart', scatter]] as const) {
        const [none, right, above] = [await draw(tag, one(), slides), await draw(tag, one('r'), slides), await draw(tag, one('t'), slides)]
        expect(at(none, '33')).toEqual(at(right, '33'))
        expect(at(none, '33').x).toBeGreaterThan(at(above, '33').x + 5)
        expect(at(none, '33').y).toBeGreaterThan(at(above, '33').y + 5)
      }
  })

  test('the last one stays in the chart', async () => {
    const xy = scatter().replace(nums([21, 33, 27]), nums([1234567890, 2234567890, 3234567890]))
    const last = at(await draw('scatterChart', xy), '3234567890')
    expect(last.x + textWidth('3234567890', last.size) / 2).toBeLessThan(481)
  })

  test('with a box and turned they stand at the right too, clear of the point', async () => {
    const boxed = (pos: string) => `<c:dLbls>${pos}<c:spPr><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill></c:spPr><c:txPr><a:bodyPr rot="-5400000"/><a:p/></c:txPr><c:showVal val="1"/></c:dLbls>`
    const of = async (pos: string) => draw('lineChart', ser(0, Q, [21, 33, 27]).replace('<c:cat>', `${boxed(pos)}<c:cat>`))
    const [none, right, above] = [await of(''), await of('<c:dLblPos val="r"/>'), await of('<c:dLblPos val="t"/>')]
    expect(none).toBe(right)
    // (turned by a quarter, the box is as wide as a line is high, and 4 px more)
    const boxOf = (svg: string) => [...svg.matchAll(/rotate\(-90 ([\d.]+) ([\d.]+)\)"><rect [^>]*height="([\d.]+)" fill="#ffff00"/g)].map((m) => m.slice(1).map(Number))[1]
    const point = /polygon points="([\d.]+),/.exec(above.slice(above.indexOf('polygon') + 10))!
    const [x, , w] = boxOf(none)
    expect(x - w / 2).toBeCloseTo(Number(point[1]) + 6, 0)
    expect(boxOf(above)[0]).toBeCloseTo(Number(point[1]), 0)
  })

  test('of a radar are still above its points', async () => {
    const [none, right] = [await draw('radarChart', line()), await draw('radarChart', line('r'))]
    expect(at(none, '33').x).toBeLessThan(at(right, '33').x)
  })
})

describe('what a chart on a slide has where its file says nothing', () => {
  /** in a file of a later version, or (`left` false) of Office 2007 */
  const saved = (xml: string, left = true) => read(xml, true, left)
  const columns = (n: number, inside = '') => chart(group('barChart', Array.from({ length: n }, (_, i) => ser(i, Q, [5, -3, 4], inside)).join('')) + axes())

  test('negative columns are inverted, however many series there are (#1656)', async () => {
    const inverted = async (xml: string, left = true) => (await saved(xml, left)).groups[0].series.map((s) => !!s.invertIfNegative)
    expect(await inverted(columns(3))).toEqual([true, true, true])
    expect(await inverted(columns(3, '<c:invertIfNegative val="0"/>'))).toEqual([false, false, false])
    expect(await inverted(columns(3, '<c:invertIfNegative val="1"/>'), false)).toEqual([true, true, true])
    expect(await inverted(columns(3), false)).toEqual([false, false, false])
    expect(renderChart(await saved(columns(3)), 480, 320).match(/fill="#ffffff" stroke="#000000"/g)?.length).toBe(3)
    // the colors still vary with one series only
    expect((await saved(columns(3))).groups[0].varyColors).toBe(false)
    expect((await saved(columns(1))).groups[0].varyColors).toBe(true)
  })

  test('negative columns of several series have the color chosen for them, flat and in 3D (#1656)', async () => {
    const chosen = '<c:extLst><c:ext uri="{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}"><c14:invertSolidFillFmt><c14:spPr><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></c14:spPr></c14:invertSolidFillFmt></c:ext></c:extLst>'
    const own = '<c:dPt><c:idx val="1"/><c:invertIfNegative val="0"/></c:dPt>'
    const three = (inside = '') => chart(group('barChart', ser(0, Q, [5, -3, 4], inside).replace('</c:ser>', `${chosen}</c:ser>`) + ser(1, Q, [5, -3, 4])) + axes())
    const count = async (xml: string, left = true) => (renderChart(await saved(xml, left), 480, 320).match(/fill="#C00000"/gi) ?? []).length
    expect(await count(three())).toBe(1)
    expect(renderChart(await saved(three()), 480, 320).match(/fill="#ffffff" stroke="#000000"/g)?.length).toBe(1)
    // a point that says so itself, and a file of Office 2007
    expect([await count(three(own)), await count(three(), false)]).toEqual([0, 0])
    const solid = (xml: string) => xml.replaceAll('barChart>', 'bar3DChart>').replace('<c:autoTitleDeleted', '<c:view3D/><c:autoTitleDeleted')
    const [plain, colored] = [solid(columns(2)), solid(three())]
    expect(renderChart(await saved(colored), 480, 320)).not.toBe(renderChart(await saved(plain), 480, 320))
    expect(renderChart(await saved(solid(three(own))), 480, 320)).toBe(renderChart(await saved(plain), 480, 320))
  })

  test('a dark chart style brings its background, black with round corners (#1650)', async () => {
    const styled = (n: number, after = '') => columns(2).replace('<c:chart>', `<c:style val="${n}"/><c:chart>`).replace('</c:chartSpace>', `${after}</c:chartSpace>`)
    for (const n of [41, 42, 48]) {
      const m = await saved(styled(n))
      expect([m.bg, m.textColor, m.rounded]).toEqual(['#000000', '#ffffff', true])
      expect(renderChart(m, 480, 320)).toMatch(/<rect [^>]*rx="[^"]+"[^>]*fill="#000000"|<rect [^>]*fill="#000000"[^>]*rx=/)
    }
    // a light style is as clear as before, and what the file says goes first
    expect((await read(styled(2))).bg).toBeNull()
    expect((await read(styled(42, '<c:spPr><a:noFill/></c:spPr>'))).bg).toBeNull()
    expect((await read(styled(42, '<c:spPr><a:solidFill><a:srgbClr val="123456"/></a:solidFill></c:spPr>'))).bg).toBe('#123456')
    expect((await saved(styled(42).replace('<c:style', '<c:roundedCorners val="0"/><c:style'))).rounded).toBeUndefined()
    expect((await saved(styled(42), false)).rounded).toBeUndefined()
    // a document's: as it was
    expect(await read(styled(42), false)).toMatchObject({ bg: '#262626' })
    expect((await read(styled(42), false)).rounded).toBeUndefined()
  })
})
