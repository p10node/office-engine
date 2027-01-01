/** Workbooks of one chart: its cells and the inside of its `c:chart` given, everything around them made here. */
import type { ChartModel } from '../src/core/xlsx/chart'
import type { SheetDrawing } from '../src/core/xlsx/drawings'
import { book, openBook, rows, type Opened } from './xlsx-builder'

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS = `xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"`
const rel = (type: string, target: string) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/${type}" Target="${target}"/></Relationships>`

type Cell = string | number | null
interface ChartBook {
  /** the cells of sheet "Data", which the chart stands on, and those of a sheet "Far" */
  data: Cell[][]
  far?: Cell[][]
  /** rows of "Data" that are hidden (1-based) */
  hide?: number[]
  /** `definedName` elements */
  names?: string
  chart: string
}

export async function chartBook(o: ChartBook): Promise<Opened> {
  const hidden = (xml: string) => (o.hide ?? []).reduce((s, r) => s.replace(`<row r="${r}"`, `<row r="${r}" hidden="1"`), xml)
  const file = await book({
    names: o.names,
    sheets: [{ name: 'Data', rows: hidden(rows(o.data)), tail: `<drawing xmlns:r="${REL}" r:id="rId1"/>` }, ...(o.far ? [{ name: 'Far', rows: rows(o.far) }] : [])],
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rel('drawing', '../drawings/drawing1.xml'),
      'xl/drawings/_rels/drawing1.xml.rels': rel('chart', '../charts/chart1.xml'),
      'xl/drawings/drawing1.xml': `${HEAD}<xdr:wsDr ${NS}><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="3000000" cy="2000000"/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`,
      'xl/charts/chart1.xml': `${HEAD}<c:chartSpace ${NS}><c:chart>${o.chart}</c:chart></c:chartSpace>`,
    },
    types:
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
      '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
  })
  return openBook(file)
}
export const chartOf = async (o: Opened): Promise<ChartModel> => ((await o.engine.call('xlsx.drawings', [0])) as SheetDrawing[])[0].model!

export const AXES = '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>'
/** the inside of a `c:chart` of columns, its series given */
export const columns = (series: string, visibleOnly = true) =>
  `<c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${series}<c:axId val="1"/><c:axId val="2"/></c:barChart>${AXES}</c:plotArea><c:plotVisOnly val="${visibleOnly ? 1 : 0}"/>`
