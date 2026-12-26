/**
 * Workbooks that say how they are printed, for the tests of PDF output (#47): cells with fills, borders, alignment,
 * wrapped / shrunk / turned text, merged cells, and a sheet's page setup, header and footer, breaks, print area and
 * titles; a column chart and a picture beside the cells.
 */
import { book, cell } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const DML = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

/** the cell formats (`s`) of `STYLES` */
export const S = {
  header: 1,
  boxed: 2,
  money: 3,
  wrap: 4,
  shrink: 5,
  up: 6,
  tilt: 7,
  stack: 8,
  right: 9,
  center: 10,
  title: 11,
  double: 12,
  band: 13,
  indent: 14,
  dashed: 15,
  diag: 16,
  thick: 17,
  tiltWrap: 18,
  thinRed: 19,
  bigWrap: 20,
} as const

/** fonts, fills, borders and the cell formats of `S` */
export const STYLES =
  `${HEAD}<styleSheet xmlns="${NS}"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts>` +
  '<fonts count="3"><font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="16"/><color rgb="FF1F3864"/><name val="Calibri"/></font></fonts>' +
  '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF4472C4"/></patternFill></fill></fills>' +
  '<borders count="7"><border/>' +
  '<border><left style="thin"><color rgb="FF000000"/></left><right style="thin"><color rgb="FF000000"/></right><top style="thin"><color rgb="FF000000"/></top><bottom style="thin"><color rgb="FF000000"/></bottom></border>' +
  '<border><bottom style="double"><color rgb="FF000000"/></bottom></border>' +
  '<border><bottom style="mediumDashed"><color rgb="FFC00000"/></bottom></border>' +
  '<border diagonalUp="1"><diagonal style="thin"><color rgb="FF000000"/></diagonal></border>' +
  '<border><left style="thick"><color rgb="FFC00000"/></left><right style="thick"><color rgb="FFC00000"/></right><top style="thick"><color rgb="FFC00000"/></top><bottom style="thick"><color rgb="FFC00000"/></bottom></border>' +
  '<border><left style="thin"><color rgb="FFC00000"/></left><right style="thin"><color rgb="FFC00000"/></right><top style="thin"><color rgb="FFC00000"/></top><bottom style="thin"><color rgb="FFC00000"/></bottom></border></borders>' +
  '<cellXfs count="21"><xf/>' +
  '<xf fontId="1" fillId="3" borderId="1"><alignment horizontal="center"/></xf>' +
  '<xf borderId="1"/>' +
  '<xf numFmtId="164" borderId="1"/>' +
  '<xf><alignment wrapText="1" vertical="top"/></xf>' +
  '<xf><alignment shrinkToFit="1"/></xf>' +
  '<xf><alignment textRotation="90"/></xf>' +
  '<xf><alignment textRotation="45"/></xf>' +
  '<xf><alignment textRotation="255"/></xf>' +
  '<xf><alignment horizontal="right"/></xf>' +
  '<xf><alignment horizontal="center"/></xf>' +
  '<xf fontId="2"><alignment horizontal="center" vertical="center"/></xf>' +
  '<xf borderId="2"/>' +
  '<xf fillId="2"/>' +
  '<xf><alignment indent="2"/></xf>' +
  '<xf borderId="3"/>' +
  '<xf borderId="4"/>' +
  '<xf borderId="5"/>' +
  '<xf><alignment textRotation="45" wrapText="1"/></xf>' +
  '<xf borderId="6"/>' +
  '<xf fontId="2"><alignment wrapText="1"/></xf>' +
  '</cellXfs></styleSheet>'

/** a 2 × 2 RGB PNG (red, green / blue, white) */
export async function tinyPng(): Promise<Uint8Array> {
  const rows = [0, 255, 0, 0, 0, 255, 0, 0, 0, 0, 255, 255, 255, 255]
  const raw = new Uint8Array(await new Response(new Blob([new Uint8Array(rows)]).stream().pipeThrough(new CompressionStream('deflate') as unknown as TransformStream<Uint8Array, Uint8Array>)).arrayBuffer())
  const crcTable = Array.from({ length: 256 }, (_, n) => {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    return c >>> 0
  })
  const crc = (b: number[]) => {
    let c = 0xffffffff
    for (const x of b) c = crcTable[(c ^ x) & 255] ^ (c >>> 8)
    return (c ^ 0xffffffff) >>> 0
  }
  const be = (v: number) => [v >>> 24, (v >> 16) & 255, (v >> 8) & 255, v & 255]
  const chunk = (t: string, d: number[]) => {
    const td = [...[...t].map((c) => c.charCodeAt(0)), ...d]
    return [...be(d.length), ...td, ...be(crc(td))]
  }
  return new Uint8Array([0x89, 0x50, 0x4e, 0x47, 13, 10, 26, 10, ...chunk('IHDR', [...be(2), ...be(2), 8, 2, 0, 0, 0]), ...chunk('IDAT', [...raw]), ...chunk('IEND', [])])
}

export interface PrintSheet {
  name: string
  /** `<row>` elements */
  rows: string
  /** before `<sheetData>` (sheetPr, cols…) */
  head?: string
  /** after it (mergeCells, printOptions, pageMargins, pageSetup, headerFooter, breaks) */
  tail?: string
  /** a column chart of B2:B5 over A2:A5 and a picture, anchored at these cells (from, to: [col, row]) */
  chart?: { from: [number, number]; to: [number, number] }
  picture?: { from: [number, number]; to: [number, number] }
  /** targets outside the file its `<hyperlink>`s name, as `r:id` "rL1", "rL2"… */
  links?: string[]
  state?: string
  /** a chart sheet is listed in the workbook, and is not a worksheet */
  kind?: 'worksheet' | 'chartsheet'
}

export interface PrintBook {
  sheets: PrintSheet[]
  /** `<definedName>` elements */
  names?: string
  view?: string
}

const corner = (tag: string, [c, r]: [number, number]) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`

/** a workbook of these sheets, with the formats of `STYLES` */
export async function printBook(spec: PrintBook): Promise<Blob> {
  const parts: Record<string, string | Uint8Array> = {}
  let types = ''
  let png: Uint8Array | undefined
  spec.sheets.forEach((s, i) => {
    if (!s.chart && !s.picture && !s.links) return
    const n = i + 1
    const links = (s.links ?? []).map((t, k) => `<Relationship Id="rL${k + 1}" Type="${REL}/hyperlink" Target="${t.replace(/&/g, '&amp;')}" TargetMode="External"/>`).join('')
    const drawing = s.chart || s.picture ? `<Relationship Id="rId1" Type="${REL}/drawing" Target="../drawings/drawing${n}.xml"/>` : ''
    parts[`xl/worksheets/_rels/sheet${n}.xml.rels`] = `${HEAD}<Relationships xmlns="${RELS}">${drawing}${links}</Relationships>`
    if (!drawing) return
    let anchors = ''
    let rels = ''
    if (s.chart) {
      rels += `<Relationship Id="rId1" Type="${REL}/chart" Target="../charts/chart${n}.xml"/>`
      anchors += `<xdr:twoCellAnchor>${corner('from', s.chart.from)}${corner('to', s.chart.to)}<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`
      const ref = (f: string) => `'${s.name}'!${f}`
      parts[`xl/charts/chart${n}.xml`] =
        `${HEAD}<c:chartSpace ${DML}><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Units</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:layout/>` +
        `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>${ref('$A$4:$A$7')}</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>${ref('$B$4:$B$7')}</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>` +
        `<c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`
      types += `<Override PartName="/xl/charts/chart${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`
    }
    if (s.picture) {
      rels += `<Relationship Id="rId2" Type="${REL}/image" Target="../media/image1.png"/>`
      anchors += `<xdr:twoCellAnchor>${corner('from', s.picture.from)}${corner('to', s.picture.to)}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="Picture 1" descr="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId2"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`
      png = new Uint8Array(0)
    }
    parts[`xl/drawings/_rels/drawing${n}.xml.rels`] = `${HEAD}<Relationships xmlns="${RELS}">${rels}</Relationships>`
    parts[`xl/drawings/drawing${n}.xml`] = `${HEAD}<xdr:wsDr ${DML}>${anchors}</xdr:wsDr>`
    types += `<Override PartName="/xl/drawings/drawing${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`
  })
  if (png) {
    parts['xl/media/image1.png'] = await tinyPng()
    types += '<Default Extension="png" ContentType="image/png"/>'
  }
  return book({
    sheets: spec.sheets.map((s) => ({ name: s.name, rows: s.rows, head: s.head, tail: s.tail, state: s.state, kind: s.kind })),
    styles: STYLES,
    names: spec.names,
    view: spec.view,
    parts,
    types,
  })
}

/** a row of cells from column A (`null` leaves a place empty) */
export function row(r: number, cells: (Parameters<typeof cell>[1] | null)[], attrs = ''): string {
  const col = (c: number) => {
    let s = ''
    for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s
    return s
  }
  return `<row r="${r}"${attrs}>${cells.map((v, c) => (v === null ? '' : cell(`${col(c)}${r}`, v))).join('')}</row>`
}

/** the report the visual checks and the e2e suite print: a title, a header row, banded data, formats of every kind */
export function reportSheet(n = 40): PrintSheet {
  let rows = row(1, [{ s: S.title, v: 'Quarterly report' }]) + row(3, ['Region', 'Units', 'Price', 'Revenue', 'Note'].map((v) => ({ s: S.header, v })))
  const regions = ['North', 'South', 'East', 'West']
  for (let i = 0; i < n; i++) {
    const s = i % 2 ? S.band : 0
    rows += row(4 + i, [{ s, v: regions[i % 4] }, { s, v: 10 + ((i * 37) % 90) }, { s: S.money, v: 1.5 + i }, { s: S.money, v: (10 + ((i * 37) % 90)) * (1.5 + i) }, i === 0 ? 'A note that runs over the empty cells beside it' : null])
  }
  const end = 4 + n
  rows += row(end + 1, [{ s: S.wrap, v: 'Wrapped text that breaks into lines in its cell' }, { s: S.shrink, v: 'Shrunk to fit its cell' }, { s: S.up, v: 'Up' }, { s: S.tilt, v: 'Tilted' }, { s: S.stack, v: 'ABC' }], ' ht="60" customHeight="1"')
  rows += row(end + 2, [{ s: S.right, v: 'right' }, { s: S.center, v: 'centre' }, { s: S.indent, v: 'indented' }, { s: S.double, v: 'double' }, { s: S.dashed, v: 'dashed' }, { s: S.diag, v: '' }])
  rows += row(end + 3, [{ s: S.boxed, v: 'boxed' }, { s: S.money, v: 123456789.5 }, 1234567.891])
  return {
    name: 'Report',
    rows,
    head: '<cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="4" width="12" customWidth="1"/></cols>',
    tail: '<mergeCells count="1"><mergeCell ref="A1:D1"/></mergeCells>',
  }
}
