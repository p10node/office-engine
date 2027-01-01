/** a table whose grid is real, but is not as wide as the table or its cells say (#1621) */
import { describe, expect, test } from 'bun:test'
import type { DrawItem } from '../src/core/draw/types'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { tableSpec } from '../src/core/docx/spec'
import { columnWidths } from '../src/core/docx/table-fit'
import type { Block, Table } from '../src/core/docx/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { insertCol } from '../src/react/docx/tables'
import { bareDocx, mode, para } from './docx-builder'
import { testFont } from './font-builder'

const dxa = (w: number | string) => `w:w="${w}" w:type="dxa"`
const pct = (w: number | string) => `w:w="${w}" w:type="pct"`
const cell = (w = '', inside = para('x'), more = '') => `<w:tc><w:tcPr>${w && `<w:tcW ${w}/>`}${more}</w:tcPr>${inside}</w:tc>`
const FIXED = '<w:tblLayout w:type="fixed"/>'
const tbl = (grid: number[], rows: string[][], tblW = '', more = '') =>
  `<w:tbl><w:tblPr>${tblW && `<w:tblW ${tblW}/>`}${more}</w:tblPr><w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows.map((r) => `<w:tr>${r.join('')}</w:tr>`).join('')}</w:tbl>`
const half = [[cell(), cell()]]

async function open(src: Blob) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(src, {})
  await engine.call('docx.start', [])
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  return { engine, table: blocks.find((b): b is Table => b.t === 'tbl')! }
}
/** the columns in a text `width` pt wide */
const cols = async (xml: string, width = 468) => columnWidths((await open(await bareDocx(xml + para('end')))).table, width)

describe('the width a table says', () => {
  test('counts before that of its grid, the columns in proportion', async () => {
    expect(await cols(tbl([4680, 4680], half, pct(2500)))).toEqual([117, 117])
    expect(await cols(tbl([4680, 4680], half, pct('50%')))).toEqual([117, 117])
    expect(await cols(tbl([6000, 3000], half, dxa(4500)))).toEqual([150, 75])
    expect(await cols(tbl([1500, 1500], half, dxa(9000)))).toEqual([225, 225])
    // (shares of the cells are shares of the table)
    expect(await cols(tbl([4680, 4680], [[cell(pct(2500)), cell(pct(2500))]], pct(2500)))).toEqual([117, 117])
    // (half of a wider page: the grid has that)
    expect(await cols(tbl([4680, 4680], half, pct(2500)), 936)).toEqual([234, 234])
  })

  test('does not count where it is about the grid, as Word writes it', async () => {
    // (until Word 2013 a table as wide as the text is wider by the margins of its cells)
    expect(await cols(tbl([4788, 4788], half, pct(5000)))).toEqual([239.4, 239.4])
    expect(await cols(tbl([4700, 4700], half, dxa(9360)))).toEqual([235, 235])
    // (and by the room between them: a file of Word 2010)
    expect(await cols(tbl([9681], [[cell()]], pct(5000), '<w:tblCellSpacing w:w="20" w:type="dxa"/>'), 467.75)).toEqual([484.05])
    for (const auto of ['w:w="0" w:type="auto"', '', pct(0), dxa('x')]) expect(await cols(tbl([3000, 1000], half, auto))).toEqual([150, 50])
  })

  test('does not count where the cells add up to the grid: its columns were dragged here', async () => {
    expect(await cols(tbl([3000, 1000], [[cell(dxa(3000)), cell(dxa(1000))]], pct(5000)))).toEqual([150, 50])
    expect(await cols(tbl([3000, 1000], [[cell(dxa(3000)), cell(dxa(1000))]], dxa(9000), FIXED))).toEqual([150, 50])
    expect(await cols(tbl([3000, 3000], [[cell(pct(1600)), cell(pct(1600))]], pct(5000)))).toEqual([150, 150])
  })

  test('does not count where a word would not fit, without a fixed layout: Word made the table wider for it', async () => {
    const long = [[cell('', para('x'.repeat(60))), cell()]]
    expect(await cols(tbl([7000, 2000], long, dxa(5000)))).toEqual([350, 100])
    expect(await cols(tbl([7000, 2000], long, pct(2500)))).toEqual([350, 100])
    expect(await cols(tbl([7000, 2000], long, dxa(4500), FIXED))).toEqual([175, 50])
    // (words that can be broken apart are not one)
    expect(await cols(tbl([6000, 3000], [[cell('', para('many short words '.repeat(9))), cell('', para('報告書'.repeat(40)))]], dxa(4500)))).toEqual([150, 75])
  })
})

describe('with a fixed layout', () => {
  const said = [[cell(dxa(1500)), cell(dxa(6000)), cell(dxa(1500))], [cell(dxa(3000)), cell(dxa(3000)), cell(dxa(3000))]]
  test('a column is as wide as the first cell in it says', async () => {
    expect(await cols(tbl([3000, 3000, 3000], said, dxa(9000), FIXED))).toEqual([75, 300, 75])
    expect(await cols(tbl([3000, 3000, 3000], said, '', FIXED))).toEqual([75, 300, 75])
    expect(await cols(tbl([3000, 3000, 3000], said, dxa(4500), FIXED))).toEqual([37.5, 150, 37.5])
    expect(await cols(tbl([4500, 4500], [[cell(pct(1250)), cell(pct(3750))]], pct(5000), FIXED))).toEqual([117, 351])
    // (a cell over two columns says nothing of one; a column no cell speaks of is as the grid has it)
    expect(await cols(tbl([2000, 2000, 2000], [[cell(dxa(6000), undefined, '<w:gridSpan w:val="2"/>'), cell()], [cell(dxa(3000)), cell(), cell()]], '', FIXED))).toEqual([150, 100, 100])
  })
  test('a table that is about as wide as its grid is as wide as that, whatever its cells say', async () => {
    const cells = [[cell(dxa(1500)), cell(dxa(6000)), cell(dxa(2076))]]
    // (Word until 2013: wider than the text by the margins of its cells)
    for (const w of [pct(5000), dxa(9360)]) expect(await cols(tbl([3192, 3192, 3192], cells, w, FIXED))).toEqual([75, 300, 103.8])
    expect((await cols(tbl([3192, 3192, 3192], cells, pct(2500), FIXED))).reduce((a, b) => a + b, 0)).toBeCloseTo(234, 1)
  })
  test('not without one', async () => {
    expect(await cols(tbl([3000, 3000, 3000], said, dxa(9000)))).toEqual([150, 150, 150])
  })
})

test('the pages of a PDF have these widths, in a cell and in a section of columns too', async () => {
  const two = (a: string, b: string, more = '') => tbl([4680, 4680], [[cell('', para(a) + more), cell('', para(b))]], pct(2500))
  const body = two('A', 'B') + tbl([3000, 3000, 3000], [[cell(dxa(1500), para('C')), cell(dxa(6000), para('D')), cell(dxa(1500), para('E'))]], dxa(9000), FIXED) +
    tbl([9360], [[cell('', two('F', 'G') + para(''))]], dxa(9360)) + '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:pPr></w:p>' + two('H', 'I') + para('end')
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { settings: mode(15), rPrDefault: '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="20"/>', sectPr: '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/><w:cols w:num="2" w:space="720"/>' }))))
  const pages = await docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: new FontBook([{ family: 'Test Em', src: testFont({ family: 'Test Em', advance: 1000, space: 500 }) }]), part: async () => null, onWarning: () => {} })
  const at = new Map<string, number>()
  const walk = (items: DrawItem[]) => items.forEach((x) => (x.t === 'group' ? walk(x.items) : x.t === 'text' && at.set(x.text, x.x * 0.75)))
  pages.forEach((p) => walk(p.items))
  const from = (a: string, b: string) => Math.round(at.get(b)! - at.get(a)!)
  expect([from('A', 'B'), from('C', 'D'), from('D', 'E'), from('F', 'G'), from('H', 'I')]).toEqual([117, 75, 300, Math.round((468 - 10.8) / 4), 54])
})

describe('a change of such a table', () => {
  async function saved(xml: string, change: (t: Table) => Table, width = 468, settings = mode(15), reach?: number[]) {
    const { engine, table } = await open(await bareDocx(xml + para('end'), { settings }))
    // (as the editor starts a change: see `tableAt`)
    const t = change({ ...table, cols: columnWidths(table, width, reach), fit: undefined, tid: 9_100_001 })
    await engine.call('docx.table', [{ tid: t.tid, item: t.item, spec: tableSpec(t) }])
    const blob = (await engine.call('save', [])) as Blob
    const out = await (await ZipArchive.open(new BlobSource(blob))).text('word/document.xml')
    const all = (tag: string) => [...out.matchAll(new RegExp(`<w:${tag} w:w="([^"]*)"(?: w:type="(\\w+)")?`, 'g'))].map((m) => (m[2] ? `${m[1]} ${m[2]}` : m[1]))
    return { tblW: all('tblW'), grid: all('gridCol'), tcW: all('tcW'), shown: columnWidths((await open(blob)).table, width, reach) }
  }
  const shade = (t: Table): Table => ({ ...t, rows: t.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, shd: '#ff0000', set: { ...c.set, shd: true } })) })) as Table['rows'] })

  test('that leaves its width leaves what it says', async () => {
    expect(await saved(tbl([4680, 4680], half, pct(2500)), shade)).toMatchObject({ tblW: ['2500 pct'], grid: ['4680', '4680'], shown: [117, 117] })
    expect(await saved(tbl([4680, 4680], [[cell(pct(2500)), cell(pct(2500))]], pct(2500)), shade)).toMatchObject({ tblW: ['2500 pct'], tcW: ['2500 pct', '2500 pct'], shown: [117, 117] })
    expect(await saved(tbl([3000, 3000, 3000], [[cell(dxa(1500)), cell(dxa(6000)), cell(dxa(1500))]], dxa(9000), FIXED), shade)).toMatchObject({ tblW: ['9000 dxa'], grid: ['3000', '3000', '3000'], tcW: ['1500 dxa', '6000 dxa', '1500 dxa'], shown: [75, 300, 75] })
  })

  test('of its width is said in the file, and shown when it is opened again', async () => {
    const drag = (...w: number[]) => (t: Table) => ({ ...t, cols: w })
    expect(await saved(tbl([4680, 4680], half, pct(2500)), drag(100, 251))).toMatchObject({ tblW: ['3750 pct'], shown: [100, 251] })
    expect(await saved(tbl([4680, 4680], half, pct('100%')), drag(117, 117))).toMatchObject({ tblW: ['50% pct'], shown: [117, 117] })
    expect(await saved(tbl([4680, 4680], half, dxa(9360)), drag(100, 200))).toMatchObject({ tblW: ['6000 dxa'], shown: [100, 200] })
    expect(await saved(tbl([3000, 3000], [[cell(dxa(1500)), cell(dxa(4500))]], dxa(6000), FIXED), drag(75, 100))).toMatchObject({ tblW: ['3500 dxa'], tcW: ['1500 dxa', '2000 dxa'], shown: [75, 100] })
    // (one that leaves it to Word goes on leaving it)
    expect(await saved(tbl([4680, 4680], half, 'w:w="0" w:type="auto"'), drag(100, 200))).toMatchObject({ tblW: ['0 auto'], shown: [100, 200] })
  })

  test('in a document of Word 2010 or earlier: a share is one of the text with the margins of the cells', async () => {
    const old = (xml: string, change: (t: Table) => Table) => saved(xml, change, 468, mode(14), [5.4, 5.4])
    expect(await old(tbl([4680, 4680], half, pct(2500)), shade)).toMatchObject({ tblW: ['2500 pct'], grid: ['4680', '4680'], tcW: [], shown: [119.7, 119.7] })
    expect(await old(tbl([4680, 4680], half, pct(2500)), (t) => ({ ...t, cols: [100, 259.1] }))).toMatchObject({ tblW: ['3750 pct'], shown: [100, 259.1] })
  })

  test('of one column says the widths of the others too, where the cells had another measure', async () => {
    const wider = (t: Table) => ({ ...t, cols: t.cols.map((w, i) => (i === 2 ? w + 30 : w)) })
    const rows = (w: (n: number) => string) => [[cell(w(1000)), cell(w(4000)), cell(w(1000))], [cell(w(2000)), cell(w(2000)), cell(w(2000))]]
    for (const [tblW, more] of [[pct(5000), FIXED], [dxa(9360), FIXED], [pct(2500), '']]) {
      const x = await saved(tbl([3120, 3120, 3120], rows(dxa), tblW, more), wider)
      expect(x.shown.map((w, i) => Math.abs(w - Number(x.grid[i]) / 20)).every((d) => d < 0.6)).toBe(true)
      expect(x.tcW).toEqual([...x.grid, ...x.grid].map((w) => `${w} dxa`))
    }
    // (a row put in, one taken out)
    const [first, second] = [(t: Table): Table => ({ ...t, rows: [t.rows[1]] }), (t: Table): Table => ({ ...t, rows: [{ ...t.rows[1], src: undefined, made: true, cells: t.rows[1].cells.map((c) => ({ ...c, src: undefined, made: true })) } as Table['rows'][number], ...t.rows] })]
    for (const change of [first, second]) expect((await saved(tbl([3120, 3120, 3120], rows(dxa), dxa(9360), FIXED), change)).shown).toEqual([78, 312, 78])
    // (shares of the table stay shares)
    const y = await saved(tbl([3120, 3120, 3120], [[cell(pct(1000)), cell(pct(3000)), cell(pct(1000))]], pct(5000), FIXED), (t) => ({ ...t, cols: [93.6, 140.4, 93.6] }))
    expect(y).toMatchObject({ tblW: ['3500 pct'], tcW: ['1429 pct', '2143 pct', '1429 pct'] })
    expect(y.shown.map(Math.round)).toEqual([94, 140, 94])
  })

  test('to equal columns, which the grid of the file had, is in the file', async () => {
    const x = await saved(tbl([1568, 1568, 1568], [[cell(dxa(1196)), cell(dxa(1987)), cell(dxa(1522))]], dxa(4705), FIXED), (t) => ({ ...t, cols: [78.4, 78.4, 78.4] }))
    expect(x).toMatchObject({ tcW: ['1568 dxa', '1568 dxa', '1568 dxa'], shown: [78.4, 78.4, 78.4] })
  })

  test('back to the widths it is shown with leaves the file as it is', async () => {
    for (const grid of [[100, 100, 100, 100], [2000, 2000, 2000, 2000]]) {
      const row = [cell(), cell(dxa(2200)), cell(dxa(2702), para('x'), '<w:gridSpan w:val="2"/>')]
      const x = await saved(tbl(grid, [row], pct(2991)), (t) => ({ ...t, cols: columnWidths(t, 468).map((w) => Math.round(w * 20) / 20), fit: undefined }))
      expect(x).toMatchObject({ grid: grid.map(String), tblW: ['2991 pct'], tcW: ['2200 dxa', '2702 dxa'] })
    }
  })

  test('that takes out the row the widths came from leaves them', async () => {
    const without = (t: Table): Table => ({ ...t, rows: [t.rows[1]] })
    // (shown by the grid, as the first row does not add up to the table: the second does)
    const some = tbl([2355, 2355, 2355], [[cell(pct(2581)), cell(pct(2002)), cell()], [cell(pct(1666)), cell(pct(1667)), cell(pct(1667))]], pct(2500))
    expect(await cols(some)).toEqual([117.8, 117.8, 117.8].map((w) => w - 0.05))
    expect((await saved(some, without)).shown.map(Math.round)).toEqual([118, 118, 118])
    expect((await saved(tbl([3000, 3000], [[cell(dxa(1500)), cell(dxa(4500))], [cell(dxa(3000)), cell(dxa(3000))]], dxa(6000), FIXED), without)).shown).toEqual([75, 225])
  })

  test('of its columns', async () => {
    const x = await saved(tbl([4680, 4680], half, pct(2500)), (t) => insertCol(t, 0, true, () => ({ t: 'p' as const, ps: {}, runs: [], pid: 9_200_000, edited: true })))
    expect(x.shown.length).toBe(3)
    expect(x.shown.map((w, i) => Math.abs(w - Number(x.grid[i]) / 20)).every((d) => d < 2)).toBe(true)
  })
})
