/** a table whose grid holds only placeholders takes the widths its properties say (#317) */
import { describe, expect, test } from 'bun:test'
import { tableSpec } from '../src/core/docx/spec'
import { columnWidths } from '../src/core/docx/table-fit'
import type { Block, Table } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { insertCol, mergeCells } from '../src/react/docx/tables'
import { bareDocx, mode, para } from './docx-builder'

const cell = (w = '', more = '', inside = para('x')) => `<w:tc><w:tcPr>${w && `<w:tcW ${w}/>`}${more}</w:tcPr>${inside}</w:tc>`
const dxa = (w: number | string) => `w:w="${w}" w:type="dxa"`
const pct = (w: number | string) => `w:w="${w}" w:type="pct"`
const tbl = (grid: (number | string)[], rows: string[][], tblW = '', more = '') =>
  `<w:tbl><w:tblPr>${tblW && `<w:tblW ${tblW}/>`}${more}</w:tblPr><w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows.map((r) => `<w:tr>${r.join('')}</w:tr>`).join('')}</w:tbl>`

async function open(src: Blob) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(src, {})
  await engine.call('docx.start', [])
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  return { engine, table: blocks.find((b): b is Table => b.t === 'tbl')! }
}
const read = async (xml: string) => (await open(await bareDocx(xml + para('end')))).table
/** the columns in a text 468 pt wide */
const cols = async (xml: string) => columnWidths(await read(xml), 468)

describe('the widths of a table with placeholders for a grid', () => {
  test('come from the table and its cells', async () => {
    // (as the issue has it: the whole text, two halves)
    expect(await cols(tbl([100, 100], [[cell(pct(2500)), cell(pct(2500))]], pct(5000)))).toEqual([234, 234])
    expect(await cols(tbl([100, 100], [[cell(pct('25%')), cell(pct('75%'))]], pct('50%')))).toEqual([58.5, 175.5])
    expect(await cols(tbl([100, 100], [[cell(dxa(6000)), cell(dxa(3000))]], dxa(9000)))).toEqual([300, 150])
    // the cells alone; the widest of a column; the table alone
    expect(await cols(tbl([100, 100], [[cell(dxa(1000)), cell(dxa(3000))], [cell(dxa(2000)), cell(dxa(1000))]], 'w:w="0" w:type="auto"'))).toEqual([100, 150])
    expect(await cols(tbl([100, 100], [[cell(pct(1250)), cell(pct(1250))]]))).toEqual([117, 117])
    expect(await cols(tbl([100, 100, 100], [[cell(), cell(), cell()]], dxa(6000)))).toEqual([100, 100, 100])
    // cells that add up to something else: the table is as wide as it says
    expect(await cols(tbl([100, 100], [[cell(dxa(1000)), cell(dxa(3000))]], dxa(8000)))).toEqual([100, 300])
  })

  test('of cells over several columns, of columns nothing speaks of', async () => {
    const over = '<w:gridSpan w:val="2"/>'
    expect(await cols(tbl([100, 100, 100], [[cell(dxa(6000), over), cell(dxa(1000))], [cell(dxa(2000)), cell(), cell()]]))).toEqual([100, 200, 50])
    expect(await cols(tbl([100, 100, 100], [[cell(dxa(2000)), cell(), cell()]], dxa(8000)))).toEqual([100, 150, 150])
    expect(await cols(tbl([100, 100], [[cell(dxa(2000)), cell()]]))).toEqual([100, 100])
  })

  test('of columns a row leaves out before or after its cells', async () => {
    const row = (tr: string, ...cells: string[]) => `<w:tr><w:trPr>${tr}</w:trPr>${cells.join('')}</w:tr>`
    const of = (rows: string, grid = 3) => cols(tbl(Array(grid).fill(100), [], pct(5000)).replace('</w:tbl>', `${rows}</w:tbl>`))
    const half = cell(pct(2000))
    // as wide as the row says
    expect(await of(row('<w:gridAfter w:val="1"/><w:wAfter w:w="1000" w:type="pct"/>', half, half))).toEqual([187.2, 187.2, 93.6])
    expect(await of(row('<w:gridBefore w:val="1"/><w:wBefore w:w="1000" w:type="pct"/>', half, half))).toEqual([93.6, 187.2, 187.2])
    // nothing says it: a cell of another row does; no cell is in it: as narrow as the grid has it
    expect(await of(row('<w:gridAfter w:val="1"/>', half, half) + row('', half, half, cell(pct(1000))))).toEqual([187.2, 187.2, 93.6])
    const [a, b, last] = await of(row('<w:gridAfter w:val="1"/>', cell(pct(2500)), cell(pct(2500))))
    expect([a, a + b + last]).toEqual([b, expect.closeTo(468, 0)])
    expect(last).toBeCloseTo(5, 0)
    expect((await of(row('<w:gridBefore w:val="1"/>', cell(pct(2500)), cell(pct(2500)))))[0]).toBeCloseTo(5, 0)
    // damaged: none
    expect(await of(row('<w:gridAfter w:val="99"/>', cell(pct(2500)), cell(pct(2500))), 2)).toEqual([234, 234])
  })

  test('without a grid, or one of zeros; the text width where Word goes by the content', async () => {
    expect(await cols(tbl([], [[cell(dxa(2000)), cell(dxa(4000))]]))).toEqual([100, 200])
    expect(await cols(tbl([0, 0], [[cell(), cell()]], pct(2500)))).toEqual([117, 117])
    expect(await cols(tbl([100, 100], [[cell(), cell()]], 'w:w="100" w:type="auto"'))).toEqual([234, 234])
    // (nothing says anything: as it was)
    expect((await read(tbl([0, 0], [[cell(), cell()]]))).fit).toBeUndefined()
    expect(await cols(tbl([100, 100], [[cell(), cell()]], '', '<w:tblLayout w:type="fixed"/>'))).toEqual([5, 5])
  })

  test('a table in a cell of such a table, and one in a cell of a table with a grid', async () => {
    const small = tbl([100, 100], [[cell(pct(2500)), cell(pct(2500))]], pct(5000))
    const inner = (await read(tbl([100, 100], [[cell(pct(2500), '', small + para('')), cell(pct(2500))]], pct(5000)))).rows[0].cells[0].blocks[0] as Table
    expect(columnWidths(inner, 200)).toEqual([100, 100])
    // ten columns of 10 pt fill a cell of 100 pt: a grid
    const ten = tbl(Array(10).fill(200), [Array(10).fill(cell(pct(500)))], pct(5000))
    const inTen = (await read(tbl([2000, 7000], [[cell(dxa(2000), '', ten + para('')), cell(dxa(7000))]], pct(5000)))).rows[0].cells[0].blocks[0] as Table
    expect(columnWidths(inTen, 100)).toBe(inTen.cols)
  })
})

test('a grid is gone by where the table and its cells agree with it, or say nothing of use', async () => {
  const cells = (w: string) => [[cell(w), cell(w)]]
  for (const t of [
    tbl([4680, 4680], cells(dxa(4680)), pct(5000)),
    tbl([4680, 4680], cells(pct(1250)), pct(2500)),
    // (thin columns, and many of them, that the table and the cells agree with)
    tbl([100, 100], cells(dxa(100)), dxa(200)),
    tbl(Array(58).fill(160), [Array(58).fill(cell())], pct(5000)),
  ]) {
    const x = await read(t)
    expect(columnWidths(x, 468)).toBe(x.cols)
  }
})

test('damaged widths are not taken', async () => {
  for (const bad of ['-5000', '1e9', 'NaN', '', '99999999999', '0', 'auto', '12,5'])
    for (const as of [dxa, pct]) expect(await cols(tbl([100, 100], [[cell(as(bad)), cell(dxa(2000))]], as(bad)))).toEqual([100, 100])
  // (a cell that says it is a billion columns wide)
  expect((await read(tbl([100], [[cell(dxa(2000), '<w:gridSpan w:val="1000000000"/>')]], dxa(9000)))).fit).toBeUndefined()
})

describe('a change of such a table', () => {
  const src = () => bareDocx(tbl([100, 100], [[cell(pct(1250)), cell(pct(3750))], [cell(pct(1250)), cell(pct(3750))]], pct(5000)) + para('end'), { settings: mode(15) })
  const saved = async (change: (t: Table) => Table) => {
    const { engine, table } = await open(await src())
    // (as the editor starts a change: see `tableAt`)
    const t = change({ ...table, cols: columnWidths(table, 468), fit: undefined, tid: 9_100_001 })
    await engine.call('docx.table', [{ tid: t.tid, item: t.item, spec: tableSpec(t) }])
    const blob = (await engine.call('save', [])) as Blob
    const xml = await (await ZipArchive.open(new BlobSource(blob))).text('word/document.xml')
    return { grid: [...xml.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1])), said: [...xml.matchAll(/<w:tcW w:w="([^"]*)" w:type="(\w+)"/g)].map((m) => `${m[1]} ${m[2]}`), table: (await open(blob)).table }
  }
  const mk = () => ({ t: 'p' as const, ps: {}, runs: [], pid: 5_000_001, edited: true })

  test('writes a grid and the widths of its cells', async () => {
    const a = await saved((t) => insertCol(t, 0, true, mk))
    expect(a.grid.length).toBe(3)
    expect(a.grid.reduce((x, y) => x + y, 0)).toBeCloseTo(9360, -1)
    expect(a.said.slice(0, 3)).toEqual(a.grid.map((w) => `${w} dxa`))
    expect(a.table.fit).toBeUndefined()
    const b = await saved((t) => mergeCells(t, { r0: 0, g0: 0, r1: 0, g1: 1 })!)
    expect(b.grid).toEqual([2340, 7020])
    expect(b.said).toEqual(['9360 dxa', '2340 dxa', '7020 dxa'])
  })

  test('a row that leaves columns out: the grid written has them, and it opens as it was made', async () => {
    const skip = (k: string) => `<w:grid${k} w:val="1"/><w:w${k} w:w="1000" w:type="pct"/>`
    const half = cell(pct(2000))
    const body = tbl([100, 100, 100], [], pct(5000)).replace('</w:tbl>', `<w:tr><w:trPr>${skip('After')}</w:trPr>${half}${half}</w:tr><w:tr><w:trPr>${skip('Before').replace('1000', '500')}</w:trPr>${half}</w:tr></w:tbl>`)
    const { engine, table } = await open(await bareDocx(body + para('end'), { settings: mode(15) }))
    const now = columnWidths(table, 468)
    expect([now.length, now.reduce((a, b) => a + b, 0)]).toEqual([3, expect.closeTo(468, 0)])
    const t = { ...table, cols: now, fit: undefined, tid: 9_100_001 }
    // (left as it is shown, it keeps the grid of the file)
    await engine.call('docx.table', [{ tid: t.tid, item: t.item, spec: tableSpec(t) }])
    expect((await open((await engine.call('save', [])) as Blob)).table.cols).toEqual([5, 5, 5])
    now[0] -= 10
    now[1] += 10
    await engine.call('docx.table', [{ tid: t.tid, item: t.item, spec: tableSpec(t) }])
    const again = (await open((await engine.call('save', [])) as Blob)).table
    expect(again.cols.map((w) => +w.toFixed(1))).toEqual(now.map((w) => +w.toFixed(1)))
    expect([again.fit, again.rows[0].before, again.rows[1].before]).toEqual([undefined, undefined, 1])
  })

  test('no change of it leaves the file as it is', async () => {
    const { engine } = await open(await src())
    const xml = await (await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))).text('word/document.xml')
    expect(xml).toContain('<w:gridCol w:w="100"/><w:gridCol w:w="100"/>')
  })
})
