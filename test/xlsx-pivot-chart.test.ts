/**
 * PivotCharts: Excel draws one from its PivotTable, not from the ranges and values saved in the chart part. The charts
 * here have ranges that take in the totals, as other programs write them, and saved values of their own ("saved …").
 */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { ChartModel } from '../src/core/xlsx/chart'
import type { SheetDrawing } from '../src/core/xlsx/drawings'
import { prepareOf } from './collab-fuzz-lib'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const D = 'http://schemas.openxmlformats.org/drawingml/2006'
const rels = (...list: [string, string][]) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${R}/${type}" Target="${target}"/>`).join('')}</Relationships>`

type Item = [type: '' | 'default' | 'grand' | 'blank', repeat: number, ...members: number[]]
const items = (tag: string, list: Item[]) => `<${tag}>${list.map(([t, r, ...x]) => `<i${t ? ` t="${t}"` : ''}${r ? ` r="${r}"` : ''}>${x.map((v) => `<x v="${v}"/>`).join('')}</i>`).join('')}</${tag}>`

interface Table {
  /** the cells of the sheet from A1 */
  grid: (CellSpec | null)[][]
  ref: string
  /** the first row and column of values, from the corner of `ref` */
  data: [number, number]
  /** the fields: their members */
  fields: string[][]
  rowFields: number[]
  colFields: number[]
  rowItems: Item[]
  colItems: Item[]
  /** attributes of each `pivotField` */
  forms?: string[]
}

const saved = (ref: string, tag: 'str' | 'num') => `<c:${tag}Ref><c:f>${ref}</c:f><c:${tag}Cache><c:ptCount val="1"/><c:pt idx="0"><c:v>${tag === 'num' ? 1 : 'saved'}</c:v></c:pt></c:${tag}Cache></c:${tag}Ref>`

/** a workbook with the table and a PivotChart of it, whose series are [name, categories, values] */
function pivotBook(t: Table, series: [string, string, string][], o: { name?: string; head?: string; hide?: number[]; source?: string } = {}) {
  const sheet = o.name ?? 'Report'
  let cells = rows(t.grid)
  for (const r of o.hide ?? []) cells = cells.replace(`<row r="${r}">`, `<row r="${r}" hidden="1">`)
  const q = `'${sheet.replace(/'/g, "''")}'!`
  const ser = series.map(([name, cat, val], i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${saved(q + name, 'str')}</c:tx><c:cat>${saved(q + cat, 'str')}</c:cat><c:val>${saved(q + val, 'num')}</c:val></c:ser>`).join('')
  const axis = (fields: number[], tag: string) => (fields.length ? `<${tag}>${fields.map((x) => `<field x="${x}"/>`).join('')}</${tag}>` : '')
  return book({
    sheets: [{ name: sheet, head: o.head, rows: cells, tail: '<drawing r:id="rId1"/>' }],
    types: `<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/><Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>`,
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rels(['drawing', '../drawings/drawing1.xml'], ['pivotTable', '../pivotTables/pivotTable1.xml']),
      'xl/drawings/_rels/drawing1.xml.rels': rels(['chart', '../charts/chart1.xml']),
      'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="${D}/spreadsheetDrawing" xmlns:a="${D}/main"><xdr:twoCellAnchor><xdr:from><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>14</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="${D}/chart"><c:chart xmlns:c="${D}/chart" xmlns:r="${R}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
      'xl/charts/chart1.xml': `<c:chartSpace xmlns:c="${D}/chart" xmlns:a="${D}/main"><c:pivotSource><c:name>${o.source ?? `[Book1.xlsx]${sheet}!PivotTable1`}</c:name><c:fmtId val="0"/></c:pivotSource><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`,
      'xl/pivotTables/_rels/pivotTable1.xml.rels': rels(['pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml']),
      'xl/pivotTables/pivotTable1.xml':
        `<pivotTableDefinition xmlns="${NS}" name="PivotTable1" cacheId="1" dataCaption="Values"><location ref="${t.ref}" firstHeaderRow="1" firstDataRow="${t.data[0]}" firstDataCol="${t.data[1]}"/>` +
        `<pivotFields>${t.fields.map((f, i) => `<pivotField${t.forms?.[i] ?? ''}><items>${f.map((_, x) => `<item x="${x}"/>`).join('')}<item t="default"/></items></pivotField>`).join('')}<pivotField dataField="1"/></pivotFields>` +
        `${axis(t.rowFields, 'rowFields')}${items('rowItems', t.rowItems)}${axis(t.colFields, 'colFields')}${items('colItems', t.colItems)}<dataFields><dataField name="Sum of Sales" fld="${t.fields.length}"/></dataFields></pivotTableDefinition>`,
      'xl/pivotCache/pivotCacheDefinition1.xml': `<pivotCacheDefinition xmlns="${NS}"><cacheSource type="worksheet"/><cacheFields>${t.fields.map((f, i) => `<cacheField name="F${i}"><sharedItems>${f.map((v) => `<s v="${v}"/>`).join('')}</sharedItems></cacheField>`).join('')}<cacheField name="Sales"/></cacheFields></pivotCacheDefinition>`,
    },
  })
}

const modelOf = async (o: Opened, sheet = 0) => ((await o.engine.call('xlsx.drawings', [sheet])) as SheetDrawing[])[0].model!
const seriesOf = (m: ChartModel) => m.groups.flatMap((g) => g.series).map((s) => ({ name: s.name, cats: s.cats, values: s.values, ...(s.catLevels ? { outer: s.catLevels } : {}) }))
const drawn = async (src: Promise<Blob>) => seriesOf(await modelOf(await openBook(await src)))

/** regions by quarter, with totals both ways, in German */
const GERMAN: Table = {
  grid: [
    ['Summe von Umsatz', 'Spaltenbeschriftungen', null, null],
    ['Zeilenbeschriftungen', 'Q1', 'Q2', 'Gesamtergebnis'],
    ['Nord', 1, 2, 3],
    ['Total', 3, 4, 7],
    ['Gesamtergebnis', 4, 6, 10],
  ],
  ref: 'A1:D5',
  data: [2, 1],
  fields: [['Nord', 'Total'], ['Q1', 'Q2']],
  rowFields: [0],
  colFields: [1],
  rowItems: [['', 0, 0], ['', 0, 1], ['grand', 0, 0]],
  colItems: [['', 0, 0], ['', 0, 1], ['grand', 0, 0]],
}
const ALL: [string, string, string][] = [['$B$1:$B$2', '$A$3:$A$5', '$B$3:$B$5'], ['$C$1:$C$2', '$A$3:$A$5', '$C$3:$C$5'], ['$D$1:$D$2', '$A$3:$A$5', '$D$3:$D$5']]
const SHOWN = [{ name: 'Q1', cats: ['Nord', 'Total'], values: [1, 3] }, { name: 'Q2', cats: ['Nord', 'Total'], values: [2, 4] }]

/** two fields on the rows: the members of the first with a subtotal over or under theirs */
const NESTED: Table = {
  grid: [
    ['Row Labels', 'Sum of Sales'],
    ['East', 30],
    ['Ann', 10],
    ['Bob', 20],
    ['West', 5],
    ['Ann', 5],
    ['Grand Total', 35],
  ],
  ref: 'A1:B7',
  data: [1, 1],
  fields: [['East', 'West'], ['Ann', 'Bob']],
  rowFields: [0, 1],
  colFields: [],
  rowItems: [['', 0, 0], ['', 1, 0], ['', 1, 1], ['', 0, 1], ['', 1, 0], ['grand', 0, 0]],
  colItems: [['', 0]],
}
const ONE: [string, string, string][] = [['$B$1', '$A$2:$A$7', '$B$2:$B$7']]

describe('a PivotChart', () => {
  test('leaves out the totals its table says are totals, not what is called so', async () => {
    expect(await drawn(pivotBook(GERMAN, ALL))).toEqual(SHOWN)
  })

  test('shows its table wherever it is hidden: its rows, its columns', async () => {
    expect(await drawn(pivotBook(GERMAN, ALL, { hide: [1, 2, 3, 4, 5] }))).toEqual(SHOWN)
    expect(await drawn(pivotBook(GERMAN, ALL, { head: '<cols><col min="1" max="4" width="9" hidden="1" customWidth="1"/></cols>' }))).toEqual(SHOWN)
  })

  test('has every member where the table shows no totals', async () => {
    const t: Table = { ...GERMAN, grid: GERMAN.grid.slice(0, 4).map((r) => r.slice(0, 3)), ref: 'A1:C4', rowItems: GERMAN.rowItems.slice(0, 2), colItems: GERMAN.colItems.slice(0, 2) }
    expect(await drawn(pivotBook(t, ALL.slice(0, 2)))).toEqual(SHOWN)
  })

  test('of two fields on the rows: a point for each member of the inner one, grouped by the outer; no headings or subtotals', async () => {
    const want = [{ name: 'saved', cats: ['Ann', 'Bob', 'Ann'], values: [10, 20, 5], outer: [['East', '', 'West']] }]
    expect(await drawn(pivotBook(NESTED, ONE))).toEqual(want)
    // in tabular form: a column for each field, the subtotals under the members, a line left empty between the groups
    const tabular: Table = {
      ...NESTED,
      grid: [['F0', 'F1', 'Sum of Sales'], ['East', 'Ann', 10], [null, 'Bob', 20], ['East Total', null, 30], [null, null, null], ['West', 'Ann', 5], ['West Total', null, 5], ['Grand Total', null, 35]],
      ref: 'A1:C8',
      data: [1, 2],
      rowItems: [['', 0, 0, 0], ['', 1, 1], ['default', 0, 0], ['blank', 0, 0], ['', 0, 1, 0], ['default', 0, 1], ['grand', 0, 0]],
      forms: [' compact="0" outline="0"', ' compact="0" outline="0"'],
    }
    expect(await drawn(pivotBook(tabular, [['$C$1', '$A$2:$B$8', '$C$2:$C$8']]))).toEqual(want)
  })

  test('names its points and groups as their cells show them, each in its own format', async () => {
    const o = await openBook(await pivotBook({ ...NESTED, grid: NESTED.grid.map(([a, b]) => [a === 'Bob' ? 45292 : a, b]) }, ONE))
    for (const [r, numFmt] of [[1, '"Region "@'], [2, '@" (1)"'], [3, 'yyyy-mm-dd']] as const) await o.engine.call('xlsx.format', [0, { r0: r, c0: 0, r1: r, c1: 0 }, { numFmt }])
    expect(seriesOf(await modelOf(o))).toEqual([{ name: 'saved', cats: ['Ann (1)', '2024-01-01', 'Ann'], values: [10, 20, 5], outer: [['Region East', '', 'West']] }])
  })

  test('a member that is folded up is a point of its own', async () => {
    const folded: Table = { ...NESTED, grid: [...NESTED.grid.slice(0, 5), ['Grand Total', 35]], ref: 'A1:B6', rowItems: [...NESTED.rowItems.slice(0, 4), ['grand', 0, 0]] }
    expect(await drawn(pivotBook(folded, [['$B$1', '$A$2:$A$6', '$B$2:$B$6']]))).toEqual([{ name: 'saved', cats: ['Ann', 'Bob', ''], values: [10, 20, 5], outer: [['East', '', 'West']] }])
  })

  test('of two fields on the columns: a series for each member of the inner one, named by both', async () => {
    const t: Table = {
      grid: [
        ['Sum of Sales', 'Column Labels'],
        [null, 'Q1', null, 'Q1 Total', 'Q2', 'Q2 Total', 'Grand Total'],
        ['Row Labels', 'Ann', 'Bob', null, 'Ann'],
        ['East', 1, 2, 3, 4, 4, 7],
      ],
      ref: 'A1:G4',
      data: [3, 1],
      fields: [['East'], ['Q1', 'Q2'], ['Ann', 'Bob']],
      rowFields: [0],
      colFields: [1, 2],
      rowItems: [['', 0, 0]],
      colItems: [['', 0, 0, 0], ['', 1, 1], ['default', 0, 0], ['', 0, 1, 0], ['default', 0, 1], ['grand', 0, 0]],
    }
    const cols = ['B', 'C', 'D', 'E', 'F', 'G'].map((c): [string, string, string] => [`$${c}$1:$${c}$3`, '$A$4', `$${c}$4`])
    expect((await drawn(pivotBook(t, cols))).map((s) => [s.name, s.values])).toEqual([['Q1 - Ann', [1]], ['Q1 - Bob', [2]], ['Q2 - Ann', [4]]])
  })

  test('whose table is not in the workbook shows what was saved with it', async () => {
    const elsewhere: [string, string, string][] = [['$H$1', '$H$2:$H$3', '$H$2:$H$3']]
    expect(await drawn(pivotBook(GERMAN, elsewhere))).toEqual([{ name: 'saved', cats: ['saved'], values: [1] }])
  })

  test('keeps its table when rows are put in above it, its sheet is renamed or copied, and after a save', async () => {
    const o = await openBook(await pivotBook(GERMAN, ALL))
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 2 }])
    await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 0, name: "Ann's & new" }])
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    for (const s of [0, 1]) expect(seriesOf(await modelOf(o, s))).toEqual(SHOWN)
    const file = await o.save()
    // (Excel finds the table by this name, which has no quotes)
    expect(await file.text('xl/charts/chart1.xml')).toContain("<c:name>[Book1.xlsx]Ann's &amp; new!PivotTable1</c:name>")
    expect(await file.text('xl/charts/chart2.xml')).toContain("<c:name>[Book1.xlsx]Ann's &amp; new (2)!PivotTable1</c:name>")
    const again = await openBook(file.blob)
    for (const s of [0, 1]) expect(seriesOf(await modelOf(again, s))).toEqual(SHOWN)
  })

  test('a name written with quotes, as it once was here, follows its sheet too', async () => {
    const o = await openBook(await pivotBook(GERMAN, ALL, { name: "Ann's page", source: "[0]'Ann''s page'!PivotTable1" }))
    await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 0, name: 'My page' }])
    expect(await (await o.save()).text('xl/charts/chart1.xml')).toContain('<c:name>[0]My page!PivotTable1</c:name>')
  })

  test('whose sheet was renamed in a room: a copy that joins from the saved file holds the same document', async () => {
    const hub = new CollabHub()
    const file = await pivotBook(GERMAN, ALL)
    const open = async (src: Blob) => {
      const c = await DocumentClient.open(src, { worker: false })
      await prepareOf('xlsx', c)
      return c
    }
    const [a, b] = [await open(file), await open(file)]
    const rooms = [a, b].map((c, i) => startCollab(c, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: ['Ann', 'Bob'][i] }, base: 0 }))
    const settle = async () => {
      for (let i = 0; i < 400; i++) {
        await new Promise((r) => setTimeout(r, 5))
        await Promise.all(rooms.map((r) => r.session.idle()))
        if (rooms.every((r) => r.pending === 0 && r.status === 'live') && rooms[0].session.rev === rooms[1].session.rev) return
      }
      throw new Error('did not settle')
    }
    await settle()
    await a.call('xlsx.bookOp', { op: 'rename', index: 0, name: 'My page' })
    await settle()
    const again = await open(await b.call('save'))
    const digest = await a.direct('collab.digest')
    expect(await b.direct('collab.digest')).toBe(digest)
    expect(await again.direct('collab.digest')).toBe(digest)
    // and goes on with them
    for (const c of [a, again]) await c.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })
    await settle()
    const after = await a.direct('collab.digest')
    expect(after).not.toBe(digest)
    expect(await b.direct('collab.digest')).toBe(after)
    expect(await again.direct('collab.digest')).toBe(after)
    for (const c of [a, b, again]) c.destroy()
  })
})
