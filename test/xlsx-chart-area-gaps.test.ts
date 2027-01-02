/** An empty cell in an area chart: the area ends there, straight down to the axis (#1604) */
import { describe, expect, test } from 'bun:test'
import { renderChart, stretches } from '../src/core/xlsx/chart-svg'
import type { ChartModel } from '../src/core/xlsx/chart'
import type { SheetDrawing } from '../src/core/xlsx/drawings'
import { of2007 } from './office-2007'
import { book, openBook, rows } from './xlsx-builder'

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
const NS = `xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"`
const ANCHOR =
  '<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
  '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>'
type V = number | null
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul']
/** the values of the file of the issue */
const ONE: V[] = [null, 8, 8, null, null, null, null]
const TWO: V[] = [null, null, null, 6, 5, null, null]
const COLORS = ['FF0000', '00AA00']
const ser = (i: number, vs: V[], more = '') =>
  `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:spPr><a:solidFill><a:srgbClr val="${COLORS[i]}"/></a:solidFill>${more}</c:spPr><c:cat><c:strRef><c:f>S!$A$2:$A$8</c:f><c:strCache><c:ptCount val="7"/>${MONTHS.map((m, k) => `<c:pt idx="${k}"><c:v>${m}</c:v></c:pt>`).join('')}</c:strCache></c:strRef></c:cat>` +
  `<c:val><c:numRef><c:f>[1]S!$B$2:$B$8</c:f><c:numCache><c:ptCount val="7"/>${vs.map((v, k) => (v === null ? '' : `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`)).join('')}</c:numCache></c:numRef></c:val></c:ser>`
const chart = (sers: string, grouping = 'standard', kind = 'areaChart', cat = 'cat') =>
  `<c:${kind}><c:grouping val="${grouping}"/>${sers}<c:axId val="1"/><c:axId val="2"/></c:${kind}>` +
  `<c:${cat}Ax><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:${cat}Ax><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`

const draw = async (area: string, blanks?: string, view = '') => {
  const file = await of2007(await book({
    sheets: [{ name: 'S', rows: rows([['Month', 'One'], ...MONTHS.map((m, k) => [m, ONE[k] ?? ''])]), tail: `<drawing xmlns:r="${REL}" r:id="rId1"/>` }],
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `${HEAD}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
      'xl/drawings/_rels/drawing1.xml.rels': `${HEAD}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/chart" Target="../charts/chart1.xml"/></Relationships>`,
      'xl/drawings/drawing1.xml': `${HEAD}<xdr:wsDr ${NS}>${ANCHOR}</xdr:wsDr>`,
      'xl/charts/chart1.xml': `${HEAD}<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="1"/>${view}<c:plotArea><c:layout/>${area}</c:plotArea><c:plotVisOnly val="1"/>${blanks ? `<c:dispBlanksAs val="${blanks}"/>` : ''}</c:chart></c:chartSpace>`,
    },
    types:
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
      '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
  }))
  const model: ChartModel = ((await (await openBook(file)).engine.call('xlsx.drawings', [0])) as SheetDrawing[])[0].model!
  const svg = renderChart(model, 500, 300)
  return svg
}
const PAIR = /-?[\d.]+[ ,]-?[\d.]+/g
/** the outlines of the shapes filled with the color of series `i` */
const areas = (svg: string, i: number) =>
  [...svg.matchAll(/<(?:polygon points|path d)="([^"]*)"([^>]*)>/g)].filter((m) => m[2].toLowerCase().includes(`fill="#${COLORS[i].toLowerCase()}"`)).map((m) => m[1].match(PAIR)!.map((p) => p.split(/[ ,]/).map(Number)))
/** whether the outline stands upright at both its ends */
const upright = (o: number[][]) => {
  const xs = o.map((p) => p[0])
  return [Math.min(...xs), Math.max(...xs)].every((x) => new Set(o.filter((p) => Math.abs(p[0] - x) < 0.1).map((p) => p[1])).size === 2)
}
const right = (o: number[][]) => Math.max(...o.map((p) => p[0]))
const left = (o: number[][]) => Math.min(...o.map((p) => p[0]))

describe('an empty cell in an area chart', () => {
  test('ends the area, straight down to the axis: two that follow each other do not overlap', async () => {
    const svg = await draw(chart(ser(0, ONE) + ser(1, TWO)))
    const [one, two] = [areas(svg, 0), areas(svg, 1)]
    expect([one.length, two.length]).toEqual([1, 1])
    expect([one[0].length, two[0].length]).toEqual([4, 4])
    expect(upright(one[0]) && upright(two[0])).toBe(true)
    expect(right(one[0])).toBeLessThan(left(two[0]))
    expect(await draw(chart(ser(0, ONE) + ser(1, TWO)), 'gap')).toBe(svg)
  })

  test('between two values leaves a gap, its outline round each part', async () => {
    const vs = [4, 5, null, 6, 7, null, 3]
    const svg = await draw(chart(ser(0, vs, '<a:ln w="19050"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>')))
    const all = areas(svg, 0)
    // (the last value stands alone: its outline is a line)
    expect(all.map((o) => o.length)).toEqual([4, 4, 2])
    expect(all.slice(0, 2).every(upright)).toBe(true)
    // without an outline a value alone is a line of the color of the area
    expect(await draw(chart(ser(0, vs)))).toMatch(/<line [^>]*stroke="#ff0000"/i)
  })

  test('is zero or passed over where the chart says so, and in a stack: as before', async () => {
    for (const b of ['zero', 'span']) expect(areas(await draw(chart(ser(0, ONE) + ser(1, TWO)), b), 0).map((o) => o.length)).toEqual([14])
    for (const g of ['stacked', 'percentStacked']) expect(areas(await draw(chart(ser(0, ONE) + ser(1, TWO), g)), 0).map((o) => o.length)).toEqual([14])
    const full = [1, 2, 3, 4, 5, 6, 7]
    expect(areas(await draw(chart(ser(0, full))), 0).map((o) => o.length)).toEqual([14])
    // no value at all: nothing is drawn
    expect(areas(await draw(chart(ser(0, ONE.map(() => null)) + ser(1, full))), 0)).toEqual([])
  })

  test('ends a 3D area too', async () => {
    const view = '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D>'
    const faces = async (vs: V[], blanks?: string) => (await draw(chart(ser(0, vs), 'standard', 'area3DChart'), blanks, view)).match(/<polygon|<path/g)!.length
    // a stretch has fewer faces than the six of the whole axis, and one more end than none
    expect(await faces(ONE)).toBeLessThan(await faces(ONE, 'zero'))
    expect(await faces([1, 2, null, 3, 4, 5, 6])).toBeGreaterThan(await faces([1, 2, null, null, null, null, null]))
    expect(await faces([1, null, 2, null, null, null, null])).toBeGreaterThan(await faces([1, null, null, null, null, null, null]))
  })
})

test('the runs of values between empty cells', () => {
  const vs: [V[], [number, number][]][] = [[[], []], [[null, null], []], [[0], [[0, 0]]], [[1, 2, null, 0, null, null, 3, 4, 5], [[0, 1], [3, 3], [6, 8]]], [[null, 1], [[1, 1]]]]
  for (const [v, want] of vs) expect(stretches(v)).toEqual(want)
})
