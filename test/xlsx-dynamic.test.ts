/** Dynamic array formulas in a workbook (spilling, #SPILL!, saving), defined names, tables and 3-D references. */
import { describe, expect, test } from 'bun:test'
import { shiftedClip } from '../src/core/xlsx/clip'
import { writeZip } from '../src/core/zipwrite'
import { at, book, openBook, rows, unzip } from './xlsx-builder'

const SHEET = 'xl/worksheets/sheet1.xml'
type Opened = Awaited<ReturnType<typeof openBook>>
const shown = async (o: Opened, refs: string[], sheet = 0) => Promise.all(refs.map((ref) => o.shown(sheet, at(ref).r, at(ref).c)))
const cellXml = (xml: string, ref: string) => new RegExp(`<c r="${ref}"[^>]*?(?:/>|>.*?</c>)`).exec(xml)?.[0] ?? ''

describe('dynamic array formulas', () => {
  test('a formula that gives several values fills the cells next to it', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[5], [6], [7]]) }] }))
    await o.set(0, 'B1', '=SEQUENCE(3)')
    expect(await shown(o, ['B1', 'B2', 'B3', 'B4'])).toEqual(['1', '2', '3', ''])
    await o.set(0, 'D1', '=A1:A3*2')
    expect(await shown(o, ['D1', 'D2', 'D3'])).toEqual(['10', '12', '14'])
    // what reads the cells filled follows them
    await o.set(0, 'C1', '=SUM(B1:B4)')
    await o.set(0, 'C2', '=SUM(B1#)')
    expect(await shown(o, ['C1', 'C2'])).toEqual(['6', '6'])
    await o.set(0, 'B1', '=SEQUENCE(4)')
    expect(await shown(o, ['B4', 'C1', 'C2'])).toEqual(['4', '10', '10'])
    // fewer values: the cells it filled before are empty again
    await o.set(0, 'B1', '=SEQUENCE(2)')
    expect(await shown(o, ['B1', 'B2', 'B3', 'B4', 'C1', 'C2'])).toEqual(['1', '2', '', '', '3', '3'])
    // one value: no cells filled
    await o.set(0, 'B1', '=SUM(A1:A3)')
    expect(await shown(o, ['B1', 'B2'])).toEqual(['18', ''])
  })

  test('a cell in the way: #SPILL!, until it is cleared', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    await o.set(0, 'B2', 'x')
    await o.set(0, 'B1', '=SEQUENCE(3)')
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['#SPILL!', 'x', ''])
    await o.set(0, 'B2', '')
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['1', '2', '3'])
    // typing over a value it filled blocks it; undoing the typing lets it fill the cells again
    await o.set(0, 'B3', 'y')
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['#SPILL!', '', 'y'])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['1', '2', '3'])
    await o.engine.call('xlsx.redo', [])
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['#SPILL!', '', 'y'])
    await o.engine.call('xlsx.undo', [])
    // a formula in the way blocks it too
    await o.set(0, 'B2', '=1+1')
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['#SPILL!', '2', ''])
    await o.set(0, 'B2', '')
    // the formula removed: its cells are empty
    await o.set(0, 'B1', '')
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['', '', ''])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['1', '2', '3'])
  })

  test('deleting the row or column of a spilling formula empties what it filled', async () => {
    const op = (o: Opened, x: unknown) => o.engine.call('xlsx.sheetOp', [0, x]) as Promise<any>
    const grid = ['C2', 'D2', 'C3', 'D3', 'C4', 'D4', 'C5', 'D5']
    // the row of the formula
    const a = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[]]) }] }))
    await a.set(0, 'C2', '=SEQUENCE(4,2)')
    expect(await shown(a, grid)).toEqual(['1', '2', '3', '4', '5', '6', '7', '8'])
    await op(a, { op: 'deleteRows', at: 1, n: 1 })
    expect(await shown(a, grid)).toEqual(['', '', '', '', '', '', '', ''])
    await a.engine.call('xlsx.undo', [])
    expect(await shown(a, grid)).toEqual(['1', '2', '3', '4', '5', '6', '7', '8'])
    expect(await a.formula(0, 1, 2)).toBe('=SEQUENCE(4,2)')
    // the column of the formula
    const b = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[]]) }] }))
    await b.set(0, 'C2', '=SEQUENCE(4,2)')
    await op(b, { op: 'deleteCols', at: 2, n: 1 })
    expect(await shown(b, ['C2', 'C3', 'C4', 'C5'])).toEqual(['', '', '', ''])
    await b.engine.call('xlsx.undo', [])
    expect(await shown(b, grid)).toEqual(['1', '2', '3', '4', '5', '6', '7', '8'])
  })

  test('a row that a table keeps, and a deletion that is refused, leave the values of a spilling formula', async () => {
    const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    /** a sheet with a table of the columns x and y at each of `refs` */
    const withTables = async (cells: (string | number)[][], refs: string[]) => {
      const n = refs.map((_, i) => i + 1)
      return openBook(
        await book({
          sheets: [{ name: 'S', rows: rows(cells), tail: `<tableParts count="${n.length}">${n.map((i) => `<tablePart xmlns:r="${REL}" r:id="rId${i}"/>`).join('')}</tableParts>` }],
          types: n.map((i) => `<Override PartName="/xl/tables/table${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`).join(''),
          parts: {
            'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${n.map((i) => `<Relationship Id="rId${i}" Type="${REL}/table" Target="../tables/table${i}.xml"/>`).join('')}</Relationships>`,
            ...Object.fromEntries(refs.map((ref, i) => [`xl/tables/table${i + 1}.xml`, `<table xmlns="${NS}" id="${i + 1}" name="T${i + 1}" displayName="T${i + 1}" ref="${ref}"><autoFilter ref="${ref}"/><tableColumns count="2"><tableColumn id="1" name="x"/><tableColumn id="2" name="y"/></tableColumns></table>`])),
          },
        }),
      )
    }
    const del = (o: Opened, at: number, n: number) => o.engine.call('xlsx.sheetOp', [0, { op: 'deleteRows', at, n }]) as Promise<unknown>
    const one = [['x', 'y'], [1, 2], [3, 4]]
    // the last row of a table stays, and the formula beside it with all it fills
    const a = await withTables(one, ['A1:B3'])
    await a.set(0, 'D2', '=SEQUENCE(3)')
    await del(a, 1, 2)
    expect(await a.formula(0, 1, 3)).toBe('=SEQUENCE(3)')
    expect(await shown(a, ['A2', 'D2', 'D3', 'D4', 'D5'])).toEqual(['', '1', '2', '3', ''])
    // the row after it goes, with the formula in it and what that filled
    const b = await withTables(one, ['A1:B3'])
    await b.set(0, 'D3', '=SEQUENCE(3)')
    await del(b, 1, 2)
    expect(await shown(b, ['D2', 'D3', 'D4', 'D5'])).toEqual(['', '', '', ''])
    await b.engine.call('xlsx.undo', [])
    expect(await shown(b, ['D2', 'D3', 'D4', 'D5'])).toEqual(['', '1', '2', '3'])
    // refused (the row kept is the header of another table): nothing is changed
    const c = await withTables([['x', 'y'], [1, 2, '', 'x', 'y'], [3, 4, '', 5, 6], ['', '', '', 7, 8]], ['A1:B3', 'D2:E4'])
    await c.set(0, 'G3', '=SEQUENCE(3)')
    await expect(del(c, 1, 3)).rejects.toThrow()
    expect(await shown(c, ['G3', 'G4', 'G5'])).toEqual(['1', '2', '3'])
  })

  test('the values follow the cells the formula reads', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[5], [1], [7], [2]]) }] }))
    await o.set(0, 'C1', '=FILTER(A1:A4,A1:A4>4)')
    await o.set(0, 'E1', '=SORT(A1:A4)')
    expect(await shown(o, ['C1', 'C2', 'C3'])).toEqual(['5', '7', ''])
    expect(await shown(o, ['E1', 'E2', 'E3', 'E4'])).toEqual(['1', '2', '5', '7'])
    await o.set(0, 'A2', '9')
    expect(await shown(o, ['C1', 'C2', 'C3'])).toEqual(['5', '9', '7'])
    expect(await shown(o, ['E1', 'E2', 'E3', 'E4'])).toEqual(['2', '5', '7', '9'])
    await o.set(0, 'A1', '0')
    expect(await shown(o, ['C1', 'C2', 'C3'])).toEqual(['9', '7', ''])
    await o.set(0, 'A2', '0')
    await o.set(0, 'A3', '0')
    expect(await shown(o, ['C1', 'C2'])).toEqual(['#CALC!', ''])
  })

  test('a formula of the file that reads a range where one value goes still takes the one of its row', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[5, { f: 'A1:A3*2', v: 10 }], [6, { f: 'A1:A3*2', v: 12 }], [7]]) }] }))
    await o.set(0, 'A2', '8')
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['10', '16', ''])
  })

  test('a formula of the file filled down, typed over and put back, stays what it was', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[5, { f: 'A1:A3*2', v: 10 }], [6], [7]]) }] }))
    // filled down: each copy takes the value of its own row, as the formula it is a copy of
    await o.engine.call('xlsx.sheetOp', [0, { op: 'fill', range: { r0: 0, c0: 1, r1: 2, c1: 1 }, dir: 'down' }])
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['10', '12', '14'])
    expect(await o.formula(0, 1, 1)).toBe('=A2:A4*2')
    // typed over and undone: not a dynamic array formula after
    await o.set(0, 'B1', 'x')
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['10', '12', '14'])
    // entered again as it is: nothing changes
    await o.set(0, 'B1', '=A1:A3*2')
    expect(await shown(o, ['B1', 'B2'])).toEqual(['10', '12'])
    // another formula typed: a dynamic array formula, and the cells under it are in its way
    await o.set(0, 'B1', '=A1:A3*3')
    expect(await shown(o, ['B1', 'B2'])).toEqual(['#SPILL!', '12'])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['10', '12', '14'])
    await o.engine.call('xlsx.redo', [])
    expect(await shown(o, ['B1', 'B2'])).toEqual(['#SPILL!', '12'])
  })

  test('copied with the cells it fills, it fills the cells where it is pasted', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[5], [6], [7]]) }] }))
    await o.set(0, 'C1', '=A1:A3*2')
    const clip: any = await o.engine.call('xlsx.copy', [0, { r0: 0, c0: 2, r1: 2, c1: 2 }])
    expect(clip.text).toBe('10\n12\n14')
    await o.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: { r0: 0, c0: 4, r1: 2, c1: 4 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 2 } }])
    expect(await o.formula(0, 0, 4)).toBe('=C1:C3*2')
    expect(await shown(o, ['E1', 'E2', 'E3'])).toEqual(['20', '24', '28'])
    expect(await o.formula(0, 1, 4)).toBeUndefined()
    // one of the values alone is a value
    const one: any = await o.engine.call('xlsx.copy', [0, { r0: 1, c0: 2, r1: 1, c1: 2 }])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: { r0: 5, c0: 0, r1: 5, c1: 0 }, cells: one.cells, from: { sheet: one.sheet, r0: 1, c0: 2 } }])
    expect(await shown(o, ['A6'])).toEqual(['12'])
    // filled to the right: a dynamic array formula too
    await o.engine.call('xlsx.sheetOp', [0, { op: 'fill', range: { r0: 0, c0: 6, r1: 0, c1: 6 }, dir: 'right' }])
    await o.set(0, 'G1', '=SEQUENCE(2)')
    await o.engine.call('xlsx.sheetOp', [0, { op: 'fill', range: { r0: 0, c0: 6, r1: 0, c1: 7 }, dir: 'right' }])
    expect(await shown(o, ['G1', 'G2', 'H1', 'H2'])).toEqual(['1', '2', '1', '2'])
  })

  test('#35: a copied block repeated by the view keeps its formulas dynamic in every copy', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[5], [6], [7]]) }] }))
    await o.set(0, 'C1', '=A1:A3*2')
    const clip: any = await o.engine.call('xlsx.copy', [0, { r0: 0, c0: 2, r1: 0, c1: 2 }])
    const cell = clip.cells[0][0]
    expect(cell[4]).toBe(true)
    // (as the view repeats one copied cell into E1:F1: the worker moves both by the first copy's distance)
    const second = shiftedClip(cell, 0, 1)
    expect(second).toEqual([cell[0], cell[1], cell[2], 'B1:B3*2', true])
    expect(shiftedClip(cell, 0, 0)).toBe(cell)
    expect(shiftedClip(null, 1, 1)).toBeNull()
    await o.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: { r0: 0, c0: 4, r1: 0, c1: 5 }, cells: [[cell, second]], from: { sheet: clip.sheet, r0: 0, c0: 2 } }])
    expect(await o.formula(0, 0, 5)).toBe('=D1:D3*2')
    expect(await shown(o, ['E1', 'E3', 'F1', 'F3'])).toEqual(['20', '28', '0', '0'])
    expect(cellXml(await (await o.save()).text(SHEET), 'F1')).toMatch(/ cm="\d+"/)
  })

  test('nothing spills in a table, over its empty cells neither, nor into it from beside; one value fits', async () => {
    const o = await openBook(
      await book({
        sheets: [{ name: 'S', rows: rows([[null, 'Item', 'Qty'], [null, 'a', 2]]), tail: '<tableParts count="1"><tablePart r:id="t"/></tableParts>' }],
        types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
        parts: {
          'xl/tables/table1.xml': '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Stock" displayName="Stock" ref="B1:C4" totalsRowCount="1"><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/></tableColumns></table>',
          'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="t" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
        },
      }),
    )
    // in the totals row, in the data, from the left into an empty cell; below and beside the table there is room
    await o.set(0, 'B4', '=SEQUENCE(1,2)')
    await o.set(0, 'B3', '=B2:C2')
    await o.set(0, 'A3', '=SEQUENCE(1,2)')
    await o.set(0, 'C3', '=SEQUENCE(1)')
    await o.set(0, 'B5', '=SEQUENCE(1,2)')
    await o.set(0, 'D1', '=SEQUENCE(2)')
    expect(await shown(o, ['B4', 'C4', 'B3', 'A3', 'C3', 'B5', 'C5', 'D1', 'D2'])).toEqual(['#SPILL!', '', '#SPILL!', '#SPILL!', '1', '1', '2', '1', '2'])
    // each is over its own cell in the file, and the same when it is opened again
    const { blob, text } = await o.save()
    expect(cellXml(await text(SHEET), 'B4')).toContain('<f t="array" ref="B4">')
    expect(cellXml(await text(SHEET), 'C4')).toBe('')
    expect(await shown(await openBook(blob), ['B4', 'C4', 'B3', 'A3', 'B5', 'C5'])).toEqual(['#SPILL!', '', '#SPILL!', '#SPILL!', '1', '2'])
    // the table one row on: what fills the row under it goes along
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 2, n: 1 }])
    expect(await shown(o, ['B5', 'B6', 'C6'])).toEqual(['#SPILL!', '1', '2'])
  })

  test('what touches a table by one row or column; a spill in a table that a version before saved', async () => {
    const file = (ref: string, columns: string[], cells: Parameters<typeof rows>[0]) =>
      book({
        sheets: [{ name: 'S', rows: rows(cells), tail: '<tableParts count="1"><tablePart r:id="t"/></tableParts>' }],
        types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
        parts: {
          'xl/tables/table1.xml': `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Stock" displayName="Stock" ref="${ref}" headerRowCount="0"><tableColumns count="${columns.length}">${columns.map((n, i) => `<tableColumn id="${i + 1}" name="${n}"/>`).join('')}</tableColumns></table>`,
          'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="t" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
        },
      })
    const o = await openBook(await file('C3:D4', ['A', 'B'], []))
    // from above, from the left, from its last row and its last column; then each one short of it
    await o.set(0, 'C1', '=SEQUENCE(3)')
    await o.set(0, 'A3', '=SEQUENCE(1,3)')
    await o.set(0, 'C4', '=SEQUENCE(2)')
    await o.set(0, 'D3', '=SEQUENCE(1,2)')
    expect(await shown(o, ['C1', 'A3', 'C4', 'D3'])).toEqual(['#SPILL!', '#SPILL!', '#SPILL!', '#SPILL!'])
    await o.set(0, 'C1', '=SEQUENCE(2)')
    await o.set(0, 'A3', '=SEQUENCE(1,2)')
    expect(await shown(o, ['C1', 'C2', 'A3', 'B3'])).toEqual(['1', '2', '1', '2'])
    // the file of the workbook with the spill beside the table, the table one column wider: over the spill
    const before = await openBook(await file('A1:A3', ['A'], []))
    await before.set(0, 'B1', '=SEQUENCE(3)')
    const { blob } = await before.save()
    const parts = await unzip(blob)
    const all = new Map(await Promise.all(parts.paths.map(async (p) => [p, await parts.text(p)] as [string, string])))
    all.set('xl/tables/table1.xml', all.get('xl/tables/table1.xml')!.replace('A1:A3', 'A1:B3').replace('count="1"', 'count="2"').replace('</tableColumns>', '<tableColumn id="2" name="B"/></tableColumns>'))
    all.set('xl/workbook.xml', all.get('xl/workbook.xml')!.replace(' fullCalcOnLoad="1"', ''))
    const old = await openBook(await writeZip(all, blob.type))
    // (computed with the first thing that is)
    await old.set(0, 'F1', '=1+1')
    expect(await shown(old, ['B1', 'B2', 'B3'])).toEqual(['#SPILL!', '', ''])
  })

  test('#SPILL! of a file read: cleared when the cell in the way is', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    await o.set(0, 'B2', 'x')
    await o.set(0, 'B1', '=SEQUENCE(3)')
    const re = await openBook((await o.save()).blob)
    expect(await shown(re, ['B1', 'B2'])).toEqual(['#SPILL!', 'x'])
    await re.set(0, 'B2', '')
    expect(await shown(re, ['B1', 'B2', 'B3'])).toEqual(['1', '2', '3'])
  })

  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const META =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<metadata xmlns="${NS}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>` +
    '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>'
  /** a workbook as Excel saves dynamic array formulas: no word to compute it when it is read */
  const excel = (sheet: string, calcPr?: string) =>
    book({
      calcPr,
      sheets: [{ name: 'S', rows: sheet }],
      parts: { 'xl/metadata.xml': META },
      rels: '<Relationship Id="rIdM" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>',
      types: '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>',
    })

  test('a file of Excel: its dynamic array formulas, one of them showing #SPILL!', async () => {
    const o = await openBook(
      await excel(
        '<row r="1"><c r="A1"><v>5</v></c><c r="B1" cm="1" t="e"><f t="array" ref="B1">_xlfn.SEQUENCE(3)</f><v>#SPILL!</v></c><c r="D1" cm="1"><f t="array" ref="D1:D2">_xlfn._xlws.FILTER(A1:A3,A1:A3&gt;4)</f><v>5</v></c></row>' +
          '<row r="2"><c r="A2"><v>1</v></c><c r="B2" t="inlineStr"><is><t>x</t></is></c><c r="D2"><v>7</v></c></row><row r="3"><c r="A3"><v>7</v></c></row>',
      ),
    )
    expect(await shown(o, ['B1', 'B2', 'D1', 'D2'])).toEqual(['#SPILL!', 'x', '5', '7'])
    expect(await o.formula(0, 0, 1)).toBe('=SEQUENCE(3)')
    // the cell in the way cleared: the formula fills its cells
    await o.set(0, 'B2', '')
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['1', '2', '3'])
    // the other follows the cells it reads, with the cells it fills
    await o.set(0, 'A2', '6')
    expect(await shown(o, ['D1', 'D2', 'D3'])).toEqual(['5', '6', '7'])
    await o.set(0, 'A1', '0')
    expect(await shown(o, ['D1', 'D2', 'D3'])).toEqual(['6', '7', ''])
    const xml = await (await o.save()).text(SHEET)
    expect(cellXml(xml, 'B1')).toContain('<f t="array" ref="B1:B3">')
    expect(cellXml(xml, 'B1')).toContain('cm="1"')
    expect(cellXml(xml, 'D3')).toBe('')
  })

  test('all matches of REGEXEXTRACT fill the cells to the right, also those a file holds down a column (#1402)', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['a12b34'], ['c5'], ['below']]) }] }))
    await o.set(0, 'B1', '=REGEXEXTRACT(A1,"\\d+",1)')
    await o.set(0, 'B2', 'under')
    expect(await shown(o, ['B1', 'C1', 'D1', 'B2'])).toEqual(['12', '34', '', 'under'])
    await o.set(0, 'A1', 'x1y2z3')
    expect(await shown(o, ['B1', 'C1', 'D1'])).toEqual(['1', '2', '3'])
    const xml = await (await o.save()).text(SHEET)
    expect(cellXml(xml, 'B1')).toContain('<f t="array" ref="B1:D1">')
    // down a column: so it opens, and goes to the row when a cell it reads is changed
    const column =
      '<row r="1"><c r="A1" t="str"><v>a12b34</v></c><c r="B1" cm="1" t="str"><f t="array" ref="B1:B2">_xlfn.REGEXEXTRACT(A1,"\\d+",1)</f><v>12</v></c></row><row r="2"><c r="B2" t="str"><v>34</v></c></row>'
    const old = await openBook(await excel(column))
    expect(await shown(old, ['B1', 'C1', 'B2'])).toEqual(['12', '', '34'])
    await old.set(0, 'A1', 'a56b78')
    expect(await shown(old, ['B1', 'C1', 'B2'])).toEqual(['56', '78', ''])
    // a file that asks for it, as those saved here do, is computed when it opens
    const asked = await openBook(await excel(column, '<calcPr fullCalcOnLoad="1"/>'))
    while (!asked.events.some((e) => e.event === 'xlsx:progress' && e.data.recalc)) await new Promise((r) => setTimeout(r, 5))
    expect(await shown(asked, ['B1', 'C1', 'B2'])).toEqual(['12', '34', ''])
  })

  test('a formula waiting for a cell another formula fills goes on when that one gives it back', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    await o.set(0, 'E1', '=SEQUENCE(2)')
    await o.set(0, 'A2', '=SEQUENCE(1,5)')
    expect(await shown(o, ['A2', 'E2'])).toEqual(['#SPILL!', '2'])
    await o.set(0, 'E1', '=SEQUENCE(1)')
    expect(await shown(o, ['A2', 'B2', 'E2', 'E1'])).toEqual(['1', '2', '5', '1'])
    // the formula put back finds the cell taken: the one that fills it keeps it
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, ['A2', 'E2', 'E1'])).toEqual(['1', '5', '#SPILL!'])
    // and when the formula in the way is replaced by one that fills nothing
    const p = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    await p.set(0, 'E1', '=SEQUENCE(2)')
    await p.set(0, 'A2', '=SEQUENCE(1,5)')
    await p.set(0, 'E1', '=1+1')
    expect(await shown(p, ['A2', 'E2', 'E1'])).toEqual(['1', '5', '2'])
  })

  test('the sheet reaches as far as the cells filled', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    const res: any = await o.set(0, 'B1', '=SEQUENCE(10,3)')
    expect(res.grown).toEqual({ rows: 10, cols: 4 })
    await o.set(0, 'F1', '=SUM(B:B)')
    await o.set(0, 'F12', '=COUNT(2:2)')
    expect(await shown(o, ['F1', 'F12'])).toEqual(['145', '3'])
    const xml = await (await o.save()).text(SHEET)
    expect(cellXml(xml, 'D10')).toContain('<v>30</v>')
  })

  test('a range holding a dynamic array formula is not sorted', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[3], [1], [2]]) }] }))
    await o.set(0, 'B1', '=A1:A3*2')
    await expect(o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 0, c0: 0, r1: 2, c1: 1 }, col: 0 }])).rejects.toThrow(/dynamic array/)
    // the cells it reads are sorted, and it follows
    await o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 0, c0: 0, r1: 2, c1: 0 }, col: 0 }])
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['2', '4', '6'])
  })

  test('saved as an array formula marked dynamic, and read back as one', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[5], [1], [7]]) }] }))
    await o.set(0, 'C1', '=FILTER(A1:A3,A1:A3>4)')
    await o.set(0, 'E1', '=LET(x,A1,x*2)')
    await o.set(0, 'F1', '=UNIQUE(A1:A1)')
    const saved = await o.save()
    const xml = await saved.text(SHEET)
    expect(cellXml(xml, 'C1')).toContain('<f t="array" ref="C1:C2">_xlfn._xlws.FILTER(A1:A3,A1:A3&gt;4)</f>')
    expect(cellXml(xml, 'C1')).toContain('cm="1"')
    expect(cellXml(xml, 'C2')).toContain('<v>7</v>')
    expect(cellXml(xml, 'C2')).not.toContain('<f')
    // a formula of single values is written as any other; the names of LET with their prefix
    expect(cellXml(xml, 'E1')).toContain('<f>_xlfn.LET(_xlpm.x,A1,_xlpm.x*2)</f>')
    expect(cellXml(xml, 'E1')).not.toContain('cm=')
    // one that gives a single value for now is dynamic all the same
    expect(cellXml(xml, 'F1')).toContain('<f t="array" ref="F1">')
    expect(saved.has('xl/metadata.xml')).toBe(true)
    expect(await saved.text('xl/metadata.xml')).toContain('fDynamic="1"')
    expect(await saved.text('[Content_Types].xml')).toContain('/xl/metadata.xml')
    expect(await saved.text('xl/_rels/workbook.xml.rels')).toContain('sheetMetadata')

    const re = await openBook(saved.blob)
    expect(await re.formula(0, 0, 2)).toBe('=FILTER(A1:A3,A1:A3>4)')
    expect(await re.formula(0, 0, 4)).toBe('=LET(x,A1,x*2)')
    expect(await shown(re, ['C1', 'C2', 'C3', 'E1'])).toEqual(['5', '7', '', '10'])
    await re.set(0, 'A2', '6')
    expect(await shown(re, ['C1', 'C2', 'C3'])).toEqual(['5', '6', '7'])
    await re.set(0, 'A1', '1')
    await re.set(0, 'A2', '1')
    expect(await shown(re, ['C1', 'C2', 'C3'])).toEqual(['7', '', ''])
    const again = await (await re.save()).text(SHEET)
    expect(cellXml(again, 'C1')).toContain('<f t="array" ref="C1">')
    expect(cellXml(again, 'C2')).not.toContain('<v>')
  })

  test('a save changes nothing of the workbook: every save writes the record of dynamic arrays again, the same', async () => {
    const edit = async (o: Awaited<ReturnType<typeof openBook>>) => {
      await o.set(0, 'C1', '=FILTER(A1:A3,A1:A3>4)')
    }
    const base = await book({ sheets: [{ name: 'S', rows: rows([[5], [1], [7]]) }] })
    const [o, never] = [await openBook(base), await openBook(base)]
    await edit(o)
    await edit(never)
    const first = await o.save()
    const second = await o.save()
    // (a copy that saved, and one that did not, hold the same workbook)
    await o.set(0, 'A2', '9')
    await never.set(0, 'A2', '9')
    const third = await o.save()
    const other = await never.save()
    for (const s of [first, second, third, other]) {
      expect(await s.text('xl/metadata.xml')).toContain('fDynamic="1"')
      expect((await s.text('xl/metadata.xml')).match(/<bk>/g)?.length).toBe(2)
      expect(cellXml(await s.text(SHEET), 'C1')).toContain('cm="1"')
    }
    for (const p of [SHEET, 'xl/metadata.xml', '[Content_Types].xml', 'xl/_rels/workbook.xml.rels', 'xl/workbook.xml']) {
      expect(await second.text(p)).toBe(await first.text(p))
      expect(await third.text(p)).toBe(await other.text(p))
    }
    // the formula taken away, the next file has no record of them: as one of a workbook that never had any
    await o.set(0, 'C1', '')
    const plain = await o.save()
    expect(plain.has('xl/metadata.xml')).toBe(false)
    expect(await plain.text('[Content_Types].xml')).not.toContain('metadata')
  })

  test('an array formula entered over a range keeps its cells', async () => {
    const sheet = `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="array" ref="B1:B3">A1:A3*2</f><v>2</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><v>4</v></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3"><v>6</v></c></row>`
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: sheet }] }))
    await o.set(0, 'A2', '10')
    expect(await shown(o, ['B1', 'B2', 'B3'])).toEqual(['2', '20', '6'])
    const xml = await (await o.save()).text(SHEET)
    expect(cellXml(xml, 'B1')).toContain('<f t="array" ref="B1:B3">')
    expect(cellXml(xml, 'B1')).not.toContain('cm=')
  })

  test('rows inserted and deleted through the cells it fills', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[5], [6], [7]]) }] }))
    await o.set(0, 'C1', '=A1:A3')
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 1, n: 1 }])
    expect(await shown(o, ['C1', 'C2', 'C3', 'C4', 'C5'])).toEqual(['5', '0', '6', '7', ''])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, ['C1', 'C2', 'C3', 'C4'])).toEqual(['5', '6', '7', ''])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'deleteRows', at: 2, n: 1 }])
    expect(await shown(o, ['C1', 'C2', 'C3'])).toEqual(['5', '6', ''])
  })
})

describe('names, tables, 3-D references', () => {
  const TABLE =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="A1:B4" totalsRowShown="0">' +
    '<autoFilter ref="A1:B4"/><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/></tableColumns></table>'
  const spec = () =>
    book({
      sheets: [
        { name: 'S', rows: rows([['Item', 'Qty'], ['a', 2], ['b', 3], ['c', 5]]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' },
        { name: 'T', rows: rows([[10]]) },
        { name: 'U', rows: rows([[20]]) },
      ],
      names: '<definedName name="Qty">S!$B$2:$B$4</definedName><definedName name="Rate">0.5</definedName><definedName name="Twice">_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)</definedName><definedName name="Local" localSheetId="1">T!$A$1</definedName>',
      parts: {
        'xl/tables/table1.xml': TABLE,
        'xl/worksheets/_rels/sheet1.xml.rels':
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
      },
      types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    })

  test('defined names', async () => {
    const o = await openBook(await spec())
    await o.set(0, 'D1', '=SUM(Qty)')
    await o.set(0, 'D2', '=MAX(Qty)*Rate')
    await o.set(0, 'D3', '=Twice(21)')
    await o.set(0, 'D4', '=Nope+1')
    expect(await shown(o, ['D1', 'D2', 'D3', 'D4'])).toEqual(['10', '2.5', '42', '#NAME?'])
    // in a cell of the table: an optional parameter of LAMBDA is not a column of it
    await o.set(0, 'A3', '=LAMBDA(a,[b],IF(ISOMITTED(b),a,a+b))(5)')
    expect(await shown(o, ['A3'])).toEqual(['5'])
    expect(cellXml(await (await o.save()).text(SHEET), 'A3')).toContain('_xlfn.LAMBDA(_xlpm.a,_xlop.b,')
    await o.set(0, 'A3', 'b')
    // a change in the cells a name stands for computes what uses the name
    await o.set(0, 'B3', '30')
    expect(await shown(o, ['D1', 'D2'])).toEqual(['37', '15'])
    // the name follows the rows
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 2, n: 1 }])
    await o.set(0, 'B3', '100')
    expect(await shown(o, ['D1'])).toEqual(['137'])
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, ['D1'])).toEqual(['37'])
    // a name local to a sheet is known there only
    await o.load(1)
    await o.set(1, 'B1', '=Local*2')
    await o.set(0, 'D5', '=Local*2')
    await o.set(0, 'D6', '=T!Local*2')
    expect(await o.shown(1, 0, 1)).toBe('20')
    expect(await shown(o, ['D5', 'D6'])).toEqual(['#NAME?', '20'])
  })

  test('a defined name of several areas', async () => {
    const o = await openBook(
      await book({
        sheets: [{ name: 'S', rows: rows([[7, 1], [8, 2]]) }],
        names: '<definedName name="Multi">S!$B$1,S!$B$2</definedName>',
      }),
    )
    await o.set(0, 'D1', '=SUM(Multi)')
    expect(await shown(o, ['D1'])).toEqual(['3'])
    // a change in one of the areas computes what uses the name
    await o.set(0, 'B2', '5')
    expect(await shown(o, ['D1'])).toEqual(['6'])
  })

  test('a name local to a sheet, in a workbook that lists a chart sheet before it', async () => {
    const o = await openBook(
      await book({
        sheets: [{ name: 'Chart', kind: 'chartsheet' }, { name: 'S', rows: rows([[1]]) }, { name: 'T', rows: rows([[10]]) }],
        names: '<definedName name="Loc" localSheetId="2">T!$A$1</definedName>',
      }),
    )
    await o.load(1)
    await o.set(1, 'B1', '=Loc*2')
    await o.set(0, 'B1', '=Loc*2')
    expect(await o.shown(1, 0, 1)).toBe('20')
    expect(await o.shown(0, 0, 1)).toBe('#NAME?')
  })

  test('structured references', async () => {
    const o = await openBook(await spec())
    await o.set(0, 'D1', '=SUM(Sales[Qty])')
    await o.set(0, 'D2', '=Sales[@Qty]*10')
    // (without a table name: of the table the formula is in)
    await o.set(0, 'A3', '=[@Qty]*10')
    await o.set(0, 'C3', '=[@Qty]*10')
    await o.set(0, 'D4', '=COUNTA(Sales[#All])')
    await o.set(0, 'E1', '=Sales[[#Headers],[Item]]')
    await o.set(0, 'E2', '=ROWS(Sales)')
    expect(await shown(o, ['D1', 'D2', 'A3', 'C3', 'D4', 'E1', 'E2'])).toEqual(['10', '20', '30', '#REF!', '8', 'Item', '3'])
    await o.set(0, 'B2', '7')
    expect(await shown(o, ['D1', 'D2'])).toEqual(['15', '70'])
    // a file writes the row of the formula out, with the table's name
    const xml = await (await o.save()).text(SHEET)
    expect(cellXml(xml, 'D2')).toContain('Sales[[#This Row],[Qty]]*10')
    expect(cellXml(xml, 'A3')).toContain('Sales[[#This Row],[Qty]]*10')
  })

  test('3-D references', async () => {
    const o = await openBook(await spec())
    await o.load(1)
    await o.load(2)
    await o.set(0, 'D1', '=SUM(T:U!A1)')
    await o.set(0, 'D2', "=COUNT('S:U'!A1:B4)")
    expect(await shown(o, ['D1', 'D2'])).toEqual(['30', '5'])
    await o.set(2, 'A1', '25')
    expect(await shown(o, ['D1'])).toEqual(['35'])
  })

  test('SUBTOTAL leaves out the rows the filter hides', async () => {
    const hidden = `<row r="1"><c r="A1"><v>1</v></c></row><row r="2" hidden="1"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>4</v></c></row>`
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: hidden, tail: '<autoFilter ref="A1:A3"/>' }] }))
    await o.set(0, 'C1', '=SUBTOTAL(9,A1:A3)')
    await o.set(0, 'C2', '=SUBTOTAL(109,A1:A3)')
    await o.set(0, 'C3', '=SUM(A1:A3)')
    await o.set(0, 'C4', '=SUBTOTAL(9,C1:C3)')
    expect(await shown(o, ['C1', 'C2', 'C3', 'C4'])).toEqual(['5', '5', '7', '7'])
  })
})

/** A1:A3 ab cd ef, B1:B3 1.5 2.5 3.5, C1:C3 10 20 30 */
const three = () => rows([['ab', 1.5, 10], ['cd', 2.5, 20], ['ef', 3.5, 30]])
/** whether the saved cell is written as a dynamic array formula, or as a plain one */
const marked = (xml: string, ref: string) => {
  const c = cellXml(xml, ref)
  expect([ref, c]).toEqual([ref, expect.stringContaining('<f')])
  expect([ref, / cm="/.test(c)]).toEqual([ref, / t="array"/.test(c)])
  return / cm="/.test(c)
}
/** types each formula in its own cell of column H and on; what each shows */
const typed = async (o: Opened, formulas: string[], col = 'H') => {
  for (const [i, f] of formulas.entries()) await o.set(0, `${col}${i + 5}`, f)
  return shown(o, formulas.map((_, i) => `${col}${i + 5}`))
}
const column = (n: number, col = 'H') => Array.from({ length: n }, (_, i) => `${col}${i + 5}`)
/** the table Sales (Item, Qty: a 2, b 3, c 5) on A1:B4 */
const tables = () =>
  book({
    sheets: [{ name: 'S', rows: rows([['Item', 'Qty'], ['a', 2], ['b', 3], ['c', 5]]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
    parts: {
      'xl/tables/table1.xml':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="A1:B4" totalsRowShown="0"><autoFilter ref="A1:B4"/><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/></tableColumns></table>',
      'xl/worksheets/_rels/sheet1.xml.rels':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
    },
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
  })

describe('a formula that works on an array is saved as an array formula', () => {
  test('where a range or an array meets a place for one value', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: three() }] }))
    const formulas = [
      '=SUM(LEN(A1:A3))', '=SUM(IF(B1:B3>2,C1:C3))', '=INDEX(C1:C3,MATCH(1,(A1:A3="cd")*(B1:B3=2.5),0))', '=MAX((A1:A3="cd")*C1:C3)',
      '=SUM(COUNTIF(A1:A3,A1:A3))', '=SUM(ROW(A1:A3))', '=SUMPRODUCT(IF(B1:B3>2,C1:C3))', '=AND(B1:B3>0)', '=SUM(IFERROR(C1:C3,0))', '=SUM(A1:A3*{1})',
    ]
    expect(await typed(o, formulas)).toEqual(['6', '50', '20', '20', '3', '6', '50', 'TRUE', '60', '#VALUE!'])
    const xml = await (await o.save()).text(SHEET)
    for (const ref of column(formulas.length)) expect([ref, marked(xml, ref)]).toEqual([ref, true])
    expect(cellXml(xml, 'H5')).toContain('<f t="array" ref="H5">SUM(LEN(A1:A3))</f><v>6</v>')
  })

  test('one that needs no mark is written plain', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: three() }] }))
    const formulas = [
      '=SUM(C1:C3)', '=SUMPRODUCT(B1:B3,C1:C3)', '=INDEX(C1:C3,2)', '=C1+1', '=SUMPRODUCT((A1:A3="cd")*C1:C3)', '=SUMPRODUCT(LEN(A1:A3))',
      '=LOOKUP(2,1/(A1:A3<>""),C1:C3)', '=INDEX(C1:C3,MATCH(1,INDEX((A1:A3="cd")*(B1:B3=2.5),0),0))', '=SUMPRODUCT(LOOKUP(B1:B3,{0,2,3},{1,10,100}))',
      '=AGGREGATE(15,6,C1:C3/(B1:B3>2),1)', '=VLOOKUP("cd",A1:C3,3,0)', '=SUM(LEN({"a","bb"}))', '=IFERROR(SUM(C1:C3),0)', '=IF(C1>0,SUM(C1:C3),0)',
    ]
    expect(await typed(o, formulas)).toEqual(['60', '170', '20', '11', '20', '6', '30', '20', '111', '20', '20', '3', '60', '60'])
    const xml = await (await o.save()).text(SHEET)
    for (const ref of column(formulas.length)) expect([ref, marked(xml, ref)]).toEqual([ref, false])
  })

  test('one that fills its own cell alone is sorted with its row, and keeps its mark', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[2, 'bb'], [1, 'a']]) }] }))
    await o.set(0, 'C1', '=SUM(LEN(A1:B1))')
    await o.set(0, 'C2', '=SUM(LEN(A2:B2))')
    await o.set(0, 'D1', '=SUM(LEN(B1:C1))')
    await o.set(0, 'D2', '=SUM(LEN(B2:C2))')
    const marks = async () => {
      const xml = await (await o.save()).text(SHEET)
      return ['C1', 'D1', 'C2', 'D2'].map((ref) => marked(xml, ref))
    }
    const before = await shown(o, ['D1', 'D2'])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 0, c0: 0, r1: 1, c1: 3 }, col: 0 }])
    expect(await shown(o, ['A1', 'D1', 'D2'])).toEqual(['1', before[1], before[0]])
    expect(await marks()).toEqual([true, true, true, true])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, ['A1', 'D1', 'D2'])).toEqual(['2', ...before])
    expect(await marks()).toEqual([true, true, true, true])
  })

  test('a marked formula is refused a sort by what it fills now, not by what its text could give', async () => {
    const three = () => book({ names: '<definedName name="Rate">S!$H$1</definedName><definedName name="Lookup">S!$F$1:$F$3</definedName>', sheets: [{ name: 'S', rows: rows([[2, 3, null, null, null, 1, 10, 5], [1, 4, null, null, null, 2, 20], [3, 5, null, null, null, 3, 30]]) }] })
    const sort = (o: Opened) => o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 0, c0: 0, r1: 2, c1: 2 }, col: 0 }])
    // one value in each row
    for (const f of ['=IF(AND(A1:B1>0),Rate,0)', '=IF(OR(A1:B1>2),A1*Rate,0)', '=INDEX(Lookup,MATCH(1,(F$1:F$3=A1)*(G$1:G$3>0),0))', '=SUM(LEN(A1:B1))*Rate', '=SUM(LEN(A1:B1))+INDEX(F1:F3,A1)', '=IF(AND(A1:B1>0),$H$1,0)', '=OFFSET($A$1,0,0,1,$F$1)']) {
      const o = await openBook(await three())
      for (let r = 1; r <= 3; r++) await o.set(0, 'C' + r, f.replace(/\b([AB])1\b/g, `$1${r}`))
      await sort(o)
      expect([f, await shown(o, ['A1', 'A2', 'A3'])]).toEqual([f, ['1', '2', '3']])
    }
    // several cells filled, or wanted and blocked
    for (const typed of ['', 'x']) {
      const o = await openBook(await three())
      await o.set(0, 'D1', typed)
      await o.set(0, 'C1', '=OFFSET($A$1,0,0,1,2)')
      await expect(sort(o)).rejects.toThrow(/dynamic array/)
    }
  })

  test('a column of the formula\'s own row of a table is one value', async () => {
    const o = await openBook(await tables())
    await o.set(0, 'D2', '=Sales[@Qty]*10')
    await o.set(0, 'D3', '=[@Qty]+1')
    const xml = await (await o.save()).text(SHEET)
    expect([marked(xml, 'D2'), marked(xml, 'D3')]).toEqual([false, false])
  })

  test('what a file holds comes back as it was, marked or not', async () => {
    const d = (r: number, array: string) => `<c r="D${r}"><f${array}>SUM(LEN(A1:A3))</f><v>6</v></c>`
    const sheet = `<row r="1"><c r="A1" t="inlineStr"><is><t>ab</t></is></c>${d(1, ' t="array" ref="D1"')}</row><row r="2">${d(2, '')}</row>`
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: sheet }] }))
    await o.set(0, 'A1', 'abc')
    const xml = await (await o.save()).text(SHEET)
    expect(cellXml(xml, 'D1')).toBe('<c r="D1"><f t="array" ref="D1">SUM(LEN(A1:A3))</f><v>3</v></c>')
    expect(cellXml(xml, 'D2')).toStartWith('<c r="D2"><f>SUM(LEN(A1:A3))</f>')
  })

  test('a formula of a file without the mark keeps the one value of its row in the functions that work on arrays now', async () => {
    const f = (text: string) => ({ f: text })
    const second = [
      'cd', 2.5, 20, f('SUM(LOOKUP(A1:A3,A1:A3,C1:C3))'), f('SUM(IFS(B1:B3>2,1,TRUE,0))'), f('SUM(INDEX(C1:C3,B1:B3))'), f('SUM(SWITCH(A1:A3,"cd",1,2))'),
      f('SUM(OFFSET(C1,B1:B3,0))'), f('SUMPRODUCT(LOOKUP(B1:B3,{0,2,3},{1,10,100}))'),
      // (a definition is read as an array formula, whoever names it)
      f('SUM(Found)'),
    ]
    const names = '<definedName name="Found">LOOKUP(S!$A$1:$A$3,S!$A$1:$A$3,S!$C$1:$C$3)</definedName>'
    const o = await openBook(await book({ names, sheets: [{ name: 'S', rows: rows([['ab', 1.5, 10], second, ['ef', 3.5, 30]]) }] }))
    // (row 2: LOOKUP of "cd", SWITCH of "cd"; inside SUMPRODUCT the old formula language works on the arrays too.
    // the range IFS compares gives its row's cell too.)
    expect(await shown(o, ['D2', 'E2', 'F2', 'G2', 'H2', 'I2', 'J2'])).toEqual(['20', '1', '20', '1', '30', '111', '60'])
  })
})

describe('IFS, SWITCH, LOOKUP and INDEX over arrays', () => {
  test('each element', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: three() }] }))
    expect(await typed(o, [
      '=SUM(IFS(B1:B3>2,1,TRUE,0))', '=SUMPRODUCT(IFS(B1:B3>2,C1:C3,TRUE,0))', '=SUM(SWITCH(A1:A3,"ab",1,2))', '=SUMPRODUCT(LOOKUP(B1:B3,{0,2,3},{1,10,100}))',
      '=SUM(LOOKUP(A1:A3,A1:A3,C1:C3))', '=SUM(INDEX(B1:C3,0,{1,2}))', '=SUM(INDEX(C1:C3,{1,3}))', '=SUM(INDEX(B1:C3,{1;2},{1,2}))',
      // some elements match no test
      '=SUM(IFERROR(IFS(B1:B3>2,1),100))', '=SUM(SWITCH("cd",A1:A3,C1:C3,0))', '=SUM(IFS(FALSE,1,B1:B3>2,C1:C3,TRUE,B1:B3))',
    ])).toEqual(['2', '50', '5', '111', '60', '11.5', '40', '34', '102', '20', '51.5'])
    await o.set(0, 'E1', '=LOOKUP(A1:A3,A1:A3,C1:C3)')
    expect(await shown(o, ['E1', 'E2', 'E3'])).toEqual(['10', '20', '30'])
    await o.set(0, 'F1', '=INDEX(B1:C3,{3;1},0)')
    // (of the whole row an element is, the first cell, #1705)
    expect(await shown(o, ['F1', 'G1', 'F2', 'G2'])).toEqual(['3.5', '', '1.5', ''])
  })

  test('a branch not taken is not computed where nothing is an array', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: three() }] }))
    expect(await typed(o, ['=IFS(TRUE,1,1/0,2)', '=IFS(FALSE,1/0,TRUE,3)', '=SWITCH(1,1,2,1/0,3)', '=SWITCH(2,1,1/0,2,5,1/0)', '=LET(f,LAMBDA(g,n,IFS(n<1,0,TRUE,g(g,n-1))),f(f,5))'])).toEqual(['1', '3', '2', '5', '0'])
  })
})

describe('OFFSET with arrays of offsets', () => {
  const list = () => book({ sheets: [{ name: 'S', rows: rows([['k', 'n'], ['a', 1], ['b', 2], ['a', 3]]) }] })

  test('one reference for each, which SUBTOTAL, N, COUNTIF, SUMIF and ROWS work on', async () => {
    const o = await openBook(await list())
    expect(await typed(o, [
      '=SUMPRODUCT(SUBTOTAL(109,OFFSET(B2,ROW(B2:B4)-ROW(B2),0))*(A2:A4="a"))', '=SUMPRODUCT(SUBTOTAL(109,OFFSET(B2,ROW(B2:B4)-ROW(B2),0)),B2:B4)',
      '=SUM(N(OFFSET(B2,{0,1,2},0)))', '=SUMPRODUCT(COUNTIF(OFFSET(B2,ROW(B2:B4)-ROW(B2),0),">1"))', '=SUM(SUMIF(OFFSET(B2,{0,1},0,2),">1"))',
      '=SUM(ROWS(OFFSET(B2,0,0,{1,2,3})))', '=SUM(SUBTOTAL(9,OFFSET(B2,0,0,{1,2,3})))', '=SUM(SUM(OFFSET(B2,{0,1,2},0)))',
      // one of them off the sheet
      '=SUM(IFERROR(N(OFFSET(B2,{-5,0},0)),100))',
    ])).toEqual(['4', '14', '6', '2', '7', '6', '10', '6', '101'])
  })

  test('an area stays an area, a reference used as a value is #VALUE!, an error stays itself', async () => {
    const o = await openBook(await list())
    expect(await typed(o, ['=SUM(OFFSET(B2,0,0,3))', '=ROWS(OFFSET(B2,0,0,3))', '=COLUMN(OFFSET(B2,0,1))', '=SUM(B2:OFFSET(B2,2,0))', '=OFFSET(#REF!,1,0)', '=SUM(OFFSET(B2,{0,1},0)*2)', '=SUBTOTAL(9,OFFSET(#REF!,1,0))', '=OFFSET(1,1,0)']))
      // (OFFSET of a value is none of Excel's formulas: it stays the text typed)
      .toEqual(['6', '3', '3', '6', '#REF!', '#VALUE!', '#REF!', '=OFFSET(1,1,0)'])
    await o.set(0, 'B3', '20')
    expect(await shown(o, ['H5', 'H8'])).toEqual(['24', '24'])
  })
})

describe('INDIRECT with arrays of addresses', () => {
  test('INDIRECT of an array of addresses gives a reference for each', async () => {
    // the sheet Sum lists the sheets in E1:E2; each of North and South has x, y, x in A1:A3 and numbers in B1:B3
    const o = await openBook(await book({
      sheets: [
        { name: 'Sum', rows: rows([[null, null, null, null, 'North'], [null, null, null, null, 'South']]) },
        { name: 'North', rows: rows([['x', 10], ['y', 20], ['x', 30]]) },
        { name: 'South', rows: rows([['x', 100], ['y', 200], ['x', 300]]) },
      ],
    }))
    expect(await typed(o, [
      '=SUMPRODUCT(SUMIF(INDIRECT(E1:E2&"!A1:A3"),"x",INDIRECT(E1:E2&"!B1:B3")))',
      '=SUMPRODUCT(COUNTIF(INDIRECT({"North!A1:A3","South!A1:A3"}),"x"))',
      '=SUMPRODUCT(SUBTOTAL(9,INDIRECT({"North!B1:B3","South!B1:B3"})))',
      '=SUMPRODUCT(N(INDIRECT({"North!B1","South!B1"})))',
      // (one address in an array: a reference, as it is alone)
      '=SUM(INDIRECT({"North!B1:B3"}))',
    ])).toEqual(['440', '4', '660', '110', '60'])
  })
})

describe('INDIRECT reads any reference', () => {
  const names = '<definedName name="Fruit">S!$B$1:$B$2</definedName><definedName name="Alias">Fruit</definedName><definedName name="Rate">0.5</definedName>' +
    '<definedName name="Grown">OFFSET(S!$B$1,0,0,2,1)</definedName><definedName name="Own" localSheetId="1">T!$A$1</definedName>'
  const fruit = () => book({
    names,
    sheets: [
      { name: 'S', rows: rows([['Fruit', 'apple'], [null, 'pear']]), tail: '<dataValidations count="1"><dataValidation type="list" sqref="D1"><formula1>INDIRECT($A$1)</formula1></dataValidation></dataValidations>' },
      { name: 'T', rows: rows([[7]]) },
    ],
  })

  test('a name, a name of a sheet, a 3-D reference, R1C1, and what is none', async () => {
    const o = await openBook(await fruit())
    await o.load(1)
    expect(await typed(o, [
      '=ROWS(INDIRECT("Fruit"))', '=INDEX(INDIRECT(A1),2)', '=COUNTA(INDIRECT(A1))', '=COUNTA(INDIRECT("Alias"))', '=COUNTA(INDIRECT("S!Fruit",FALSE))', '=INDIRECT("T!Own")', "=SUM(INDIRECT(\"'S:T'!A1\"))", '=COUNT(INDIRECT("S:T!A1"))',
      '=INDIRECT("R1C2",FALSE)', '=COUNTA(INDIRECT("S!B1:S!B2"))',
      // not references: a constant, a name that computes, a name of another sheet, A1 text read as R1C1, a formula
      '=INDIRECT("Rate")', '=SUM(INDIRECT("Grown"))', '=INDIRECT("Own")', '=INDIRECT("B1",FALSE)', '=INDIRECT("B1+1")', '=INDIRECT("SUM(B1)")', '=INDIRECT("Nope")', '=INDIRECT("Nope!Fruit")', '=INDIRECT("=B1")', '=INDIRECT("A1,B1")',
      // no parentheses, operators or calls
      '=INDIRECT("(A1)")', '=INDIRECT("(Fruit)")', '=INDIRECT("B1:B1 A1:B2")', '=INDIRECT("+A1")', '=INDIRECT("A1#")', '=INDIRECT("A1:Fruit")',
    ])).toEqual(['2', 'pear', '2', '2', '2', '7', '7', '1', 'apple', '2', ...Array(16).fill('#REF!')])
    expect(((await o.engine.call('xlsx.listValues', [0, 0, 3])) as any).values).toEqual(['apple', 'pear'])
  })

  test('a table column', async () => {
    const o = await openBook(await tables())
    expect(await typed(o, ['=SUM(INDIRECT("Sales[Qty]"))', '=ROWS(INDIRECT("Sales"))', '=SUM(INDIRECT("Sales[Nope]"))', '=SUM(INDIRECT("Nope[Qty]"))'])).toEqual(['10', '3', '#REF!', '#REF!'])
    await o.set(0, 'B2', '7')
    expect(await shown(o, ['H5'])).toEqual(['15'])
    await o.set(0, 'B1', 'Count')
    expect(await shown(o, ['H5'])).toEqual(['#REF!'])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, ['H5'])).toEqual(['15'])
  })

  test('follows the cells it reads and the renaming of what it names', async () => {
    const o = await openBook(await fruit())
    await o.load(1)
    await o.set(0, 'E1', '=INDEX(INDIRECT("Fruit"),1)')
    await o.set(0, 'E2', '=INDIRECT("T!A1")')
    await o.set(0, 'B1', 'fig')
    await o.set(1, 'A1', '8')
    expect(await shown(o, ['E1', 'E2'])).toEqual(['fig', '8'])
    await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 1, name: 'U' }])
    expect(await shown(o, ['E1', 'E2'])).toEqual(['fig', '#REF!'])
    await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 1, name: 'T' }])
    expect(await shown(o, ['E2'])).toEqual(['8'])
  })
})
