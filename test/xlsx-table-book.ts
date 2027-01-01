/** A workbook with a table for the tests of what follows it: with or without a totals row, names, a chart, rules */
import { at, book, cell } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const DRAW = 'http://schemas.openxmlformats.org/drawingml/2006'

export interface TableSpec {
  /** formulas of cells of the sheet of the table, by cell */
  cells?: Record<string, string>
  /** those of the sheet Other */
  other?: Record<string, string>
  /** rows of data (4; 1: only the first) */
  data?: 1
  /** with a totals row */
  totals?: boolean
  names?: string
  tail?: string
  otherTail?: string
  /** a chart of these cells */
  chart?: string
  /** `<calculatedColumnFormula>` of a third column, its cells filled with it */
  share?: (row: number) => string
  /** a second table beside it, Side in J1:K5 (P, W 10..40), with a totals row where the first has one */
  twin?: boolean
}

/** Data: the table List in A1:B5 (Item, Qty 1..4), or with a totals row in A1:B6; Other: formulas */
export function tableBook({ cells = {}, other = {}, totals = true, data: only, names, tail = '', otherTail = '', chart, share, twin }: TableSpec = {}) {
  const sheet = (all: Record<string, string | number | { f: string; v?: number }>) => {
    const rows = new Map<number, [number, string][]>()
    for (const [ref, v] of Object.entries(all)) {
      const { r, c } = at(ref)
      rows.set(r + 1, [...(rows.get(r + 1) ?? []), [c, cell(ref, v)]])
    }
    return [...rows].sort((a, b) => a[0] - b[0]).map(([r, list]) => `<row r="${r}">${list.sort((a, b) => a[0] - b[0]).map((x) => x[1]).join('')}</row>`).join('')
  }
  const formulas = (x: Record<string, string>) => Object.fromEntries(Object.entries(x).map(([ref, f]) => [ref, { f }]))
  const end = only ? 2 : 5
  const data: Record<string, string | number | { f: string }> = { A1: 'Item', B1: 'Qty', A2: 'Pen', B2: 1, ...(only ? {} : { A3: 'Ink', B3: 2, A4: 'Pad', B4: 3, A5: 'Cap', B5: 4 }) }
  if (twin) Object.assign(data, { J1: 'P', K1: 'W', ...Object.fromEntries([2, 3, 4, 5].flatMap((r) => [[`J${r}`, `p${r}`], [`K${r}`, (r - 1) * 10]])), ...(totals ? { J6: 'Sum', K6: { f: 'SUBTOTAL(109,Side[W])' } } : {}) })
  if (totals) Object.assign(data, { [`A${end + 1}`]: 'Total', [`B${end + 1}`]: { f: 'SUBTOTAL(109,List[Qty])' } })
  if (share) Object.assign(data, { C1: 'Share' }, Object.fromEntries([2, 3, 4, 5].map((r) => [`C${r}`, { f: share(r) }])))
  const last = share ? 'C' : 'B'
  const drawing = `<xdr:wsDr xmlns:xdr="${DRAW}/spreadsheetDrawing" xmlns:a="${DRAW}/main"><xdr:twoCellAnchor><xdr:from><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="C"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${DRAW}/chart"><c:chart xmlns:c="${DRAW}/chart" xmlns:r="${REL}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`
  const rels = (list: string[]) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.join('')}</Relationships>`
  return book({
    names,
    sheets: [
      { name: 'Data', rows: sheet({ ...data, ...formulas(cells) }), tail: `${tail}${chart ? `<drawing xmlns:r="${REL}" r:id="rId2"/>` : ''}<tableParts count="${twin ? 2 : 1}"><tablePart r:id="rId1"/>${twin ? '<tablePart r:id="rId3"/>' : ''}</tableParts>` },
      { name: 'Other', rows: sheet(formulas(other)), tail: otherTail },
    ],
    types:
      '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>' +
      (twin ? '<Override PartName="/xl/tables/table2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>' : '') +
      (chart ? '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' : ''),
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rels([`<Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/>`, ...(chart ? [`<Relationship Id="rId2" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/>`] : []), ...(twin ? [`<Relationship Id="rId3" Type="${REL}/table" Target="../tables/table2.xml"/>`] : [])]),
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="List" displayName="List" ref="A1:${last}${totals ? end + 1 : end}"${totals ? ' totalsRowCount="1"' : ''}><autoFilter ref="A1:${last}${end}"/><tableColumns count="${share ? 3 : 2}"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/>${share ? `<tableColumn id="3" name="Share"><calculatedColumnFormula>${share(2)}</calculatedColumnFormula></tableColumn>` : ''}</tableColumns></table>`,
      ...(twin ? { 'xl/tables/table2.xml': `<table xmlns="${NS}" id="2" name="Side" displayName="Side" ref="J1:K${totals ? 6 : 5}"${totals ? ' totalsRowCount="1"' : ''}><tableColumns count="2"><tableColumn id="1" name="P"/><tableColumn id="2" name="W"/></tableColumns></table>` } : {}),
      ...(chart
        ? {
            'xl/drawings/drawing1.xml': drawing,
            'xl/drawings/_rels/drawing1.xml.rels': rels([`<Relationship Id="rId1" Type="${REL}/chart" Target="../charts/chart1.xml"/>`]),
            'xl/charts/chart1.xml': `<c:chartSpace xmlns:c="${DRAW}/chart" xmlns:a="${DRAW}/main"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Data!$B$1</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>Data!$A$2:$A$5</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>${chart}</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
          }
        : {}),
    },
  })
}
