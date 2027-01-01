/** A category axis with its position *On tick marks*: the first and the last category at the ends of the plot (#1719) */
import { describe, expect, test } from 'bun:test'
import { textWidth } from '../src/core/diagram/svg'
import { renderChart } from '../src/core/xlsx/chart-svg'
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
const ref = (f: string, vs: (string | number)[]) =>
  `<c:numRef><c:f>S!${f}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${vs.length}"/>${vs.map((v, k) => `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef>`
const YEARS = [2022, 2023, 2024, 2025, 2026]
const VALUES = [10, 25, 40, 38, 60]
const ser = (i: number, n: number, more = '') =>
  `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:spPr><a:solidFill><a:srgbClr val="${i ? '00AA00' : 'FF0000'}"/></a:solidFill></c:spPr>${more}<c:cat>${ref(`$A$2:$A$${n + 1}`, YEARS.slice(0, n))}</c:cat><c:val>${ref(`$B$2:$B$${n + 1}`, VALUES.slice(0, n))}</c:val></c:ser>`
const group = (kind: string, ids: [number, number], s: string, dir = 'col') =>
  `<c:${kind}>${kind.startsWith('bar') ? `<c:barDir val="${dir}"/>` : ''}<c:grouping val="${kind.startsWith('bar') ? 'clustered' : 'standard'}"/>${s}<c:axId val="${ids[0]}"/><c:axId val="${ids[1]}"/></c:${kind}>`
const axes = (a: number, b: number, cross: string, o: { cat?: string; hidden?: boolean; orient?: string; pos?: string } = {}) =>
  `<c:${o.cat ?? 'cat'}Ax><c:axId val="${a}"/><c:scaling><c:orientation val="${o.orient ?? 'minMax'}"/></c:scaling><c:delete val="${o.hidden ? 1 : 0}"/><c:axPos val="b"/><c:crossAx val="${b}"/></c:${o.cat ?? 'cat'}Ax>` +
  `<c:valAx><c:axId val="${b}"/><c:axPos val="${o.pos ?? 'l'}"/><c:majorGridlines/><c:crossAx val="${a}"/>${o.pos === 'r' ? '<c:crosses val="max"/>' : ''}${cross ? `<c:crossBetween val="${cross}"/>` : ''}</c:valAx>`

const draw = async (area: string, view = '') => {
  const file = await of2007(await book({
    sheets: [{ name: 'S', rows: rows([['Year', 'Users'], ...YEARS.map((y, k) => [y, VALUES[k]])]), tail: `<drawing xmlns:r="${REL}" r:id="rId1"/>` }],
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `${HEAD}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
      'xl/drawings/_rels/drawing1.xml.rels': `${HEAD}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/chart" Target="../charts/chart1.xml"/></Relationships>`,
      'xl/drawings/drawing1.xml': `${HEAD}<xdr:wsDr ${NS}>${ANCHOR}</xdr:wsDr>`,
      'xl/charts/chart1.xml': `${HEAD}<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="1"/>${view}<c:plotArea><c:layout/>${area}</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`,
    },
    types:
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
      '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
  }))
  const model: ChartModel = ((await (await openBook(file)).engine.call('xlsx.drawings', [0])) as SheetDrawing[])[0].model!
  const svg = renderChart(model, 500, 300)
  const texts = [...svg.matchAll(/<text x="([\d.-]+)" y="([\d.-]+)"[^>]*>([\s\S]*?)<\/text>/g)].map((t) => ({ x: +t[1], y: +t[2], t: t[3].replace(/<[^>]*>/g, '') }))
  const clip = /<clipPath id="de-plot"><rect x="([\d.-]+)" y="([\d.-]+)" width="([\d.-]+)" height="([\d.-]+)"/.exec(svg)?.slice(1).map(Number)
  // (the clip has a margin of 6 px)
  const plot = clip && { x0: clip[0] + 6, x1: clip[0] + clip[2] - 6, y0: clip[1] + 6, y1: clip[1] + clip[3] - 6 }
  return { svg, plot: plot!, labels: texts.filter((t) => /^20\d\d$/.test(t.t)) }
}
const PAIR = /-?[\d.]+[ ,]-?[\d.]+/g
/** the points of the first shape of the series */
const points = (svg: string) => (/<polygon points="([^"]*)"/.exec(svg)?.[1] ?? /<path d="([^"]*)"/.exec(svg)?.[1] ?? '').match(PAIR)!.map((p) => p.split(/[ ,]/).map(Number))
const near = (a: number, b: number) => expect(Math.abs(a - b)).toBeLessThanOrEqual(1)

describe('a category axis on tick marks', () => {
  test('an area and a line go from one end of the plot to the other, the names under them', async () => {
    for (const kind of ['areaChart', 'lineChart']) {
      const d = await draw(group(kind, [1, 2], ser(0, 5, kind === 'lineChart' ? '<c:marker><c:symbol val="none"/></c:marker>' : '')) + axes(1, 2, 'midCat'))
      const xs = points(d.svg).map((p) => p[0])
      const step = (d.plot.x1 - d.plot.x0) / 4
      for (let k = 0; k < 5; k++) {
        near(xs[k], d.plot.x0 + k * step)
        near(d.labels[k].x, xs[k])
      }
      // the last name is whole in the chart
      expect(d.labels[4].x + 16).toBeLessThanOrEqual(500)
    }
  })

  test('between two, or where nothing is said, half a category stays empty at both ends', async () => {
    const d = await draw(group('areaChart', [1, 2], ser(0, 5)) + axes(1, 2, 'between'))
    near(points(d.svg)[0][0], d.plot.x0 + (d.plot.x1 - d.plot.x0) / 10)
    expect((await draw(group('areaChart', [1, 2], ser(0, 5)) + axes(1, 2, ''))).svg).toBe(d.svg)
  })

  test('reversed, on a date axis, and of one category alone', async () => {
    const back = await draw(group('areaChart', [1, 2], ser(0, 5)) + axes(1, 2, 'midCat', { orient: 'maxMin' }))
    near(points(back.svg)[0][0], back.plot.x1)
    near(points(back.svg)[4][0], back.plot.x0)
    const dates = await draw(group('areaChart', [1, 2], ser(0, 5)) + axes(1, 2, 'midCat', { cat: 'date' }))
    near(points(dates.svg)[0][0], dates.plot.x0)
    near(points(dates.svg)[4][0], dates.plot.x1)
    const one = await draw(group('lineChart', [1, 2], ser(0, 1, '<c:marker><c:symbol val="square"/><c:size val="6"/></c:marker>')) + axes(1, 2, 'midCat'))
    near(one.labels[0].x, (one.plot.x0 + one.plot.x1) / 2)
  })

  test('half of the first and the last column is past the plot, and is not drawn', async () => {
    for (const dir of ['col', 'bar']) {
      const d = await draw(group('barChart', [1, 2], ser(0, 5), dir) + axes(1, 2, 'midCat'))
      const strict = /<clipPath id="de-ticks-0"><rect x="([\d.-]+)" y="([\d.-]+)"/.exec(d.svg)!.slice(1).map(Number)
      near(strict[0], d.plot.x0)
      near(strict[1], d.plot.y0)
      const bars = [...d.svg.matchAll(/<rect x="([\d.-]+)" y="([\d.-]+)" width="([\d.-]+)" height="([\d.-]+)"[^>]*#FF0000/gi)].map((r) => r.slice(1).map(Number))
      expect(bars).toHaveLength(5)
      // (horizontal bars from the bottom up)
      if (dir === 'col') near(bars[0][0] + bars[0][2] / 2, d.plot.x0)
      else near(bars[0][1] + bars[0][3] / 2, d.plot.y1)
    }
  })

  test('a column or bar past the plot has no label, one cut there has it at the part that is seen, and all are whole in the chart', async () => {
    const shown = '<c:dLbls><c:showVal val="1"/></c:dLbls>'
    for (const dir of ['col', 'bar']) {
      const d = await draw(group('barChart', [1, 2], ser(0, 5, shown) + ser(1, 5, shown), dir) + axes(1, 2, 'midCat'))
      // the first bar of the first year and the second of the last are past the plot
      for (const v of [25, 38]) expect(d.svg.match(new RegExp(`>${v}</text>`, 'g'))).toHaveLength(2)
      const last = [...d.svg.matchAll(/<text x="([\d.-]+)" y="([\d.-]+)"[^>]*>60<\/text>/g)].map((t) => [+t[1], +t[2]]).filter(([x, y]) => (dir === 'col' ? x > d.plot.x0 : y < d.plot.y1))
      expect(last).toHaveLength(1)
      if (dir === 'col') expect(last[0][0]).toBeLessThan(d.plot.x1)
      else expect(last[0][1]).toBeGreaterThan(d.plot.y0)
    }
    const long = '<c:dLbls><c:numFmt formatCode="&quot;about &quot;0" sourceLinked="0"/><c:showVal val="1"/></c:dLbls>'
    for (const kind of ['barChart', 'lineChart', 'areaChart']) {
      const { svg } = await draw(group(kind, [1, 2], ser(0, 5, long)) + axes(1, 2, 'midCat'))
      const all = [...svg.matchAll(/<text x="([\d.-]+)"[^>]*? font-size="([\d.]+)"[^>]*>(about \d+)<\/text>/g)].map((t) => ({ x: +t[1], half: textWidth(t[3], +t[2]) / 2 }))
      expect(all).toHaveLength(5)
      for (const t of all) expect([kind, t.x - t.half >= 0, t.x + t.half <= 500]).toEqual([kind, true, true])
    }
  })

  test('the names beside the first and the last bar are whole in the chart, also in two lines', async () => {
    for (const orient of ['minMax', 'maxMin']) {
      const named = axes(1, 2, 'midCat', { orient }).replace('<c:delete val="0"/>', '<c:delete val="0"/><c:numFmt formatCode="&quot;the long name of the year &quot;0" sourceLinked="0"/>')
      const { svg } = await draw(group('barChart', [1, 2], ser(0, 5), 'bar') + named)
      const ys = [...svg.matchAll(/<text x="[\d.-]+" y="([\d.-]+)"[^>]*text-anchor="end"[^>]*>/g)].map((t) => +t[1])
      expect(ys.length).toBeGreaterThan(5)
      expect(Math.min(...ys)).toBeGreaterThan(9)
      expect(Math.max(...ys)).toBeLessThan(299)
    }
  })

  test('each value axis says it for its own series: an area to the ends, the columns of the second axis between', async () => {
    const d = await draw(group('areaChart', [1, 2], ser(0, 5)) + group('barChart', [3, 4], ser(1, 5)) + axes(1, 2, 'midCat') + axes(3, 4, 'between', { hidden: true, pos: 'r' }))
    near(points(d.svg)[0][0], d.plot.x0)
    const green = [...d.svg.matchAll(/<rect x="([\d.-]+)" y="[\d.-]+" width="([\d.-]+)"[^>]*#00AA00/gi)].map((r) => +r[1] + +r[2] / 2)
    near(green[0], d.plot.x0 + (d.plot.x1 - d.plot.x0) / 10)
  })

  test('the values under the plot keep a column for each category', async () => {
    const table = '<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>'
    const plot = (cross: string) => group('areaChart', [1, 2], ser(0, 5)) + axes(1, 2, cross) + table
    expect((await draw(plot('midCat'))).svg).toBe((await draw(plot('between'))).svg)
  })

  test('in 3D an area fills its box from end to end', async () => {
    const view = '<c:view3D><c:rotX val="15"/><c:rotY val="0"/><c:rAngAx val="1"/></c:view3D>'
    // (without names, for which the plot leaves room at its sides)
    const width = async (cross: string) => {
      const { svg } = await draw(group('area3DChart', [1, 2], ser(0, 5)) + axes(1, 2, cross, { hidden: true }), view)
      const xs = [...svg.matchAll(/<polygon points="([^"]*)"[^>]*>/g)].filter((p) => /FF0000/i.test(p[0])).flatMap((p) => p[1].match(PAIR)!.map((q) => +q.split(/[ ,]/)[0]))
      return Math.max(...xs) - Math.min(...xs)
    }
    near((await width('midCat')) * 0.8, await width('between'))
  })
})
