/** A chart of visible cells only: a series whose cells are all hidden is not in it (#1607) */
import { describe, expect, test } from 'bun:test'
import { renderChart } from '../src/core/xlsx/chart-svg'
import type { ChartModel } from '../src/core/xlsx/chart'
import type { SheetDrawing } from '../src/core/xlsx/drawings'
import { of2007 } from './office-2007'
import { book, openBook, rows, type Opened } from './xlsx-builder'

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
const NS = `xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"`
const ref = (kind: 'num' | 'str', f: string) => `<c:${kind}Ref><c:f>${f}</c:f><c:${kind}Cache><c:ptCount val="1"/><c:pt idx="0"><c:v>9</c:v></c:pt></c:${kind}Cache></c:${kind}Ref>`
/** the series of column `col`, with the names of column A */
const ser = (i: number, col: string, more = '') =>
  `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${ref('str', `S!$${col}$1`)}</c:tx>${more}<c:cat>${ref('str', 'S!$A$2:$A$4')}</c:cat><c:val>${ref('num', `S!$${col}$2:$${col}$4`)}</c:val></c:ser>`
const TREND = '<c:trendline><c:trendlineType val="linear"/></c:trendline>'
const bars = (...sers: string[]) => `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${sers.join('')}<c:axId val="1"/><c:axId val="2"/></c:barChart>`
const lines = (...sers: string[]) => `<c:lineChart><c:grouping val="standard"/>${sers.join('')}<c:axId val="3"/><c:axId val="4"/></c:lineChart>`
const AXES = '<c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>'
const AXES2 = '<c:catAx><c:axId val="3"/><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="4"/></c:catAx><c:valAx><c:axId val="4"/><c:axPos val="r"/><c:crossAx val="3"/><c:crosses val="max"/></c:valAx>'
const ANCHOR =
  '<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
  '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>'

interface Shown {
  /** letters of the columns hidden */
  hide?: string
  hideRows?: boolean
  /** `c:plotVisOnly` */
  visible?: boolean
  legend?: string
  /** has the title Excel gives a chart that does not say it was deleted */
  title?: boolean
}

/** Plan, Actual and Last in B, C and D, with the names of three months in A */
const open = async (plot: string, o: Shown = {}) => {
  const hide = [...(o.hide ?? '')].map((c) => 'ABCD'.indexOf(c) + 1)
  const cells = rows([['Month', 'Plan', 'Actual', 'Last'], ['Jan', 40, 38, 30], ['Feb', 42, 44, 31], ['Mar', 45, 43, 32]])
  return openBook(
    await of2007(await book({
      sheets: [
        {
          name: 'S',
          head: hide.length ? `<cols>${hide.map((c) => `<col min="${c}" max="${c}" width="9" hidden="1"/>`).join('')}</cols>` : '',
          rows: o.hideRows ? cells.replace(/<row r="[234]"/g, (x) => `${x} hidden="1"`) : cells,
          tail: `<drawing xmlns:r="${REL}" r:id="rId1"/>`,
        },
      ],
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': `${HEAD}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
        'xl/drawings/_rels/drawing1.xml.rels': `${HEAD}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/chart" Target="../charts/chart1.xml"/></Relationships>`,
        'xl/drawings/drawing1.xml': `${HEAD}<xdr:wsDr ${NS}>${ANCHOR}</xdr:wsDr>`,
        'xl/charts/chart1.xml': `${HEAD}<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="${o.title ? 0 : 1}"/><c:plotArea><c:layout/>${plot}</c:plotArea><c:legend><c:legendPos val="r"/>${o.legend ?? ''}</c:legend><c:plotVisOnly val="${o.visible === false ? 0 : 1}"/></c:chart></c:chartSpace>`,
      },
      types:
        '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
        '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
    })),
  )
}
const modelOf = async (o: Opened): Promise<ChartModel> => ((await o.engine.call('xlsx.drawings', [0])) as SheetDrawing[])[0].model!
/** the words the chart shows: names of series, of categories, of trend lines */
const words = (m: ChartModel) =>
  [...renderChart(m, 500, 300).matchAll(/<text\b[^>]*>([\s\S]*?)<\/text>/g)]
    .map((x) => x[1].replace(/<[^>]*>/g, ''))
    .filter((t) => /[a-z]/i.test(t))
    .sort()
    .join()

describe('a series whose cells are all hidden', () => {
  const two = bars(ser(0, 'B'), ser(1, 'C')) + AXES

  test('leaves the names of the categories to the others, and is not in the legend', async () => {
    const m = await modelOf(await open(two, { hide: 'B' }))
    expect(m.groups.map((g) => g.series.map((s) => [s.name, s.cats.join(), s.values.join()]))).toEqual([[['Actual', 'Jan,Feb,Mar', '38,44,43']]])
    expect(words(m)).toBe('Actual,Feb,Jan,Mar')
    // in its own color, that of the second series
    const both = await modelOf(await open(two))
    expect(m.groups[0].series[0].fill).toBe(both.groups[0].series[1].fill)
    expect(words(both)).toBe('Actual,Feb,Jan,Mar,Plan')
  })

  test('hidden and shown again in the editor', async () => {
    const o = await open(two)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'hideCols', a: 1, b: 1, hidden: true }] as never)
    expect(words(await modelOf(o))).toBe('Actual,Feb,Jan,Mar')
    await o.engine.call('xlsx.undo', [])
    expect(words(await modelOf(o))).toBe('Actual,Feb,Jan,Mar,Plan')
  })

  test('stays in a chart that shows hidden cells too', async () => {
    expect(words(await modelOf(await open(two, { hide: 'B', visible: false })))).toBe('Actual,Feb,Jan,Mar,Plan')
  })

  test('its group and axis go with it, and the entries taken out of the legend are still the same ones', async () => {
    const plot = bars(ser(0, 'B', TREND), ser(1, 'C', TREND)) + lines(ser(2, 'D')) + AXES + AXES2
    const out = (i: number) => `<c:legendEntry><c:idx val="${i}"/><c:delete val="1"/></c:legendEntry>`
    const shown = async (hide: string, legend = '') => {
      const m = await modelOf(await open(plot, { hide, legend }))
      return [m.groups.map((g) => g.series.map((s) => s.name).join('+')).join(' | '), words(m).split(',').filter((w) => !/^(Jan|Feb|Mar)$/.test(w)).join()]
    }
    expect(await shown('')).toEqual(['Plan+Actual | Last', 'Actual,Last,Linear (Actual),Linear (Plan),Plan'])
    expect(await shown('D')).toEqual(['Plan+Actual', 'Actual,Linear (Actual),Linear (Plan),Plan'])
    expect(await shown('BC')).toEqual(['Last', 'Last'])
    expect(await shown('B')).toEqual(['Actual | Last', 'Actual,Last,Linear (Actual)'])
    // Plan's entry, which is the hidden one's; Last's; the trend line of Plan (3) and that of Actual (4)
    expect((await shown('B', out(0)))[1]).toBe('Actual,Last,Linear (Actual)')
    expect((await shown('B', out(2)))[1]).toBe('Actual,Linear (Actual)')
    expect((await shown('B', out(3)))[1]).toBe('Actual,Last,Linear (Actual)')
    expect((await shown('B', out(4)))[1]).toBe('Actual,Last')
  })

  test('the one left gives the chart its title, as in Excel; where all are hidden the chart stays, without one', async () => {
    const titled = async (hide: string, plot = two) => (await modelOf(await open(plot, { hide, title: true }))).title?.text
    expect([await titled(''), await titled('B'), await titled('C'), await titled('BC')]).toEqual([undefined, 'Actual', 'Plan', undefined])
    // bars and a line on axes of their own
    expect(await titled('BC', bars(ser(0, 'B'), ser(1, 'C')) + lines(ser(2, 'D')) + AXES + AXES2)).toBe('Last')
    for (const o of [{ hide: 'BC' }, { hideRows: true }]) {
      const none = await modelOf(await open(two, o))
      expect(none.groups[0].series.map((s) => [s.name, s.values.length])).toEqual([['Plan', 0], ['Actual', 0]])
    }
  })
})
