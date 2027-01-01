/** The names of the categories come from the first series of the axis that has any, not only from the first series (#1606) */
import { describe, expect, test } from 'bun:test'
import { renderChart } from '../src/core/xlsx/chart-svg'
import type { ChartModel } from '../src/core/xlsx/chart'
import type { SheetDrawing } from '../src/core/xlsx/drawings'
import { book, openBook, rows, type Opened } from './xlsx-builder'

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
const NS = `xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"`
const ref = (kind: 'num' | 'str', f: string) => `<c:${kind}Ref><c:f>${f}</c:f><c:${kind}Cache><c:ptCount val="1"/><c:pt idx="0"><c:v>9</c:v></c:pt></c:${kind}Cache></c:${kind}Ref>`
/** the series of column `col`; `names`: the reference of its categories, none left out */
const ser = (i: number, col: string, names?: string, more = '') =>
  `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${ref('str', `S!$${col}$1`)}</c:tx>${more}${names ? `<c:cat>${ref('str', `S!${names}`)}</c:cat>` : ''}<c:val>${ref('num', `S!$${col}$2:$${col}$4`)}</c:val></c:ser>`
const group = (kind: string, ax: [number, number] | undefined, ...sers: string[]) =>
  `<c:${kind}>${kind.startsWith('bar') ? '<c:barDir val="col"/>' : ''}${/doughnut|pie/.test(kind) ? '<c:varyColors val="1"/>' : '<c:grouping val="standard"/>'}${sers.join('')}${ax ? ax.map((id) => `<c:axId val="${id}"/>`).join('') : ''}</c:${kind}>`
const axes = (a: number, b: number, kind = 'cat', more = '') => `<c:${kind}Ax><c:axId val="${a}"/><c:axPos val="b"/>${more}<c:crossAx val="${b}"/></c:${kind}Ax><c:valAx><c:axId val="${b}"/><c:axPos val="${b === 2 ? 'l' : 'r'}"/><c:crossAx val="${a}"/></c:valAx>`
const ANCHOR =
  '<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
  '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>'

/** Limit and Cash in B and C; in A three months, in D three dates (serials), in E two years over them */
const open = async (plot: string) =>
  openBook(
    await book({
      sheets: [
        {
          name: 'S',
          rows: rows([['Month', 'Limit', 'Cash', 'Day', 'Year'], ['Jan', 9, 5, 45292, 'old'], ['Feb', 9, 7, 45293, null], ['Mar', 9, 4, 45295, 'new']]),
          tail: `<drawing xmlns:r="${REL}" r:id="rId1"/>`,
        },
      ],
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': `${HEAD}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
        'xl/drawings/_rels/drawing1.xml.rels': `${HEAD}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/chart" Target="../charts/chart1.xml"/></Relationships>`,
        'xl/drawings/drawing1.xml': `${HEAD}<xdr:wsDr ${NS}>${ANCHOR}</xdr:wsDr>`,
        'xl/charts/chart1.xml': `${HEAD}<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>${plot}</c:plotArea><c:legend><c:legendPos val="r"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`,
      },
      types:
        '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
        '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
    }),
  )
const modelOf = async (o: Opened): Promise<ChartModel> => ((await o.engine.call('xlsx.drawings', [0])) as SheetDrawing[])[0].model!
const texts = (m: ChartModel) => [...renderChart(m, 500, 300).matchAll(/<text\b[^>]*>([\s\S]*?)<\/text>/g)].map((x) => x[1].replace(/<[^>]*>/g, ''))
const words = (m: ChartModel) => texts(m).filter((t) => /[a-z]/i.test(t)).sort().join()
const cats = (m: ChartModel) => m.groups.map((g) => g.series.map((s) => s.cats.join()))

const A = '$A$2:$A$4'
const LABEL = '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="1"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'

describe('a first series that names no categories', () => {
  test('has those of the next one that does: on the axis, and in its labels', async () => {
    for (const kind of ['lineChart', 'barChart', 'areaChart', 'line3DChart', 'bar3DChart']) {
      const m = await modelOf(await open(group(kind, [1, 2], ser(0, 'B'), ser(1, 'C', A)) + axes(1, 2)))
      expect([kind, cats(m), words(m)]).toEqual([kind, [['Jan,Feb,Mar', 'Jan,Feb,Mar']], 'Cash,Feb,Jan,Limit,Mar'])
    }
    const labelled = await modelOf(await open(group('lineChart', [1, 2], ser(0, 'B', undefined, LABEL), ser(1, 'C', A)) + axes(1, 2)))
    expect(words(labelled)).toBe('Cash,Feb,Feb,Jan,Jan,Limit,Mar,Mar')
  })

  test('in a chart of columns and a line on one axis; not those of another axis', async () => {
    const one = await modelOf(await open(group('barChart', [1, 2], ser(0, 'B')) + group('lineChart', [1, 2], ser(1, 'C', A)) + axes(1, 2)))
    expect(cats(one)).toEqual([['Jan,Feb,Mar'], ['Jan,Feb,Mar']])
    const two = await modelOf(await open(group('barChart', [1, 2], ser(0, 'B')) + group('lineChart', [3, 4], ser(1, 'C', A)) + axes(1, 2) + axes(3, 4, 'cat', '<c:delete val="1"/>')))
    expect(cats(two)).toEqual([['1,2,3'], ['Jan,Feb,Mar']])
  })

  test('a doughnut names its slices so', async () => {
    const m = await modelOf(await open(group('doughnutChart', undefined, ser(0, 'B'), ser(1, 'C', A))))
    expect(words(m)).toBe('Feb,Jan,Mar')
  })

  test('dates keep their places on a date axis, levels their groups', async () => {
    const dates = (first?: string) => open(group('lineChart', [1, 2], ser(0, 'B', first), ser(1, 'C', '$D$2:$D$4')) + axes(1, 2, 'date', '<c:numFmt formatCode="d/m" sourceLinked="0"/>')).then(modelOf)
    // (the same picture as with the dates given to both)
    expect(renderChart(await dates(), 500, 300)).toBe(renderChart(await dates('$D$2:$D$4'), 500, 300))
    const levels = (first?: string) => open(group('barChart', [1, 2], ser(0, 'B', first), ser(1, 'C', '$D$2:$E$4')) + axes(1, 2)).then(modelOf)
    expect(renderChart(await levels(), 500, 300)).toBe(renderChart(await levels('$D$2:$E$4'), 500, 300))
  })
})

test('as before: every series with names of its own keeps them, and without any they are 1, 2, 3', async () => {
  const own = await modelOf(await open(group('lineChart', [1, 2], ser(0, 'B', '$D$2:$D$4'), ser(1, 'C', A)) + axes(1, 2)))
  expect(cats(own)).toEqual([['45292,45293,45295', 'Jan,Feb,Mar']])
  const later = await modelOf(await open(group('lineChart', [1, 2], ser(0, 'B', A), ser(1, 'C')) + axes(1, 2)))
  expect(words(later)).toBe('Cash,Feb,Jan,Limit,Mar')
  const none = await modelOf(await open(group('lineChart', [1, 2], ser(0, 'B'), ser(1, 'C')) + axes(1, 2)))
  expect(cats(none)).toEqual([['1,2,3', '1,2,3']])
  expect(texts(none).filter((t) => /^[123]$/.test(t)).length).toBeGreaterThanOrEqual(3)
})

test('extra category names past the longest series are not drawn over the edge (#1930)', async () => {
  for (const kind of ['barChart', 'lineChart', 'areaChart']) {
    const m = await modelOf(await open(group(kind, [1, 2], ser(0, 'B', A)) + axes(1, 2)))
    m.groups[0].series[0].cats = ['Jan', 'Feb', 'Mar', 'Apr', 'May']
    const drawn = texts(m)
    expect(drawn).toContain('Jan')
    expect(drawn).toContain('Mar')
    expect(drawn).not.toContain('Apr')
    expect(drawn).not.toContain('May')
  }
})
