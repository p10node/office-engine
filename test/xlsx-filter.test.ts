import { describe, expect, test } from 'bun:test'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

/** a table of fruit: header in row 1, six rows under it (one with no color) */
const GRID: (CellSpec | null)[][] = [
  ['Fruit', 'Color', 'Qty'],
  ['Apple', 'Red', 3],
  ['Banana', 'Yellow', 12],
  ['Cherry', 'Red', 40],
  ['Lemon', 'Yellow', 5],
  ['Lime', 'Green', 7],
  ['Plum', null, 2],
]
const ALL = { r0: 0, c0: 0, r1: 6, c1: 2 }

const open = async (tail = '', extra: Partial<Parameters<typeof book>[0]> = {}, grid = GRID) =>
  openBook(await book({ sheets: [{ name: 'Data', rows: rows(grid), tail }], ...extra }))

/** the rows (1-based, as the file numbers them) that are hidden */
const hiddenRows = (xml: string) => [...xml.matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => Number(m[1]))
const layoutHidden = (res: any) => (res.layout.rowSizes as [number, number][]).filter(([, px]) => px === 0).map(([r]) => r).sort((a, b) => a - b)
/** the filter the sheet was read with (in the progress that says it is done) */
const readFilter = (o: Opened) => o.events.filter((e) => e.event === 'xlsx:progress' && e.data.done).pop()!.data.filter
const op = (o: Opened, x: unknown) => o.engine.call('xlsx.sheetOp', [0, x]) as Promise<any>

describe('xlsx filter', () => {
  test('Undo keeps the last 200 filter steps, as it keeps the last 200 edits', async () => {
    const o = await open()
    await op(o, { op: 'filter', range: ALL })
    for (let i = 0; i < 205; i++) await op(o, { op: 'filterBy', col: 1, shown: i % 2 ? null : ['Red'] })
    let undone = 0
    while (undone < 210 && (await o.engine.call('xlsx.undo', []))) undone++
    expect(undone).toBe(200)
  })

  test('a filter put on over a range, the values of a column set: the rows are hidden, the file says so', async () => {
    const o = await open()
    const on = await op(o, { op: 'filter', range: ALL })
    expect(on.layout.filter).toEqual({ range: ALL, cols: [] })
    const res = await op(o, { op: 'filterBy', col: 1, shown: ['Red', ''] })
    expect(res.layout.filter).toEqual({ range: ALL, cols: [1] })
    expect(layoutHidden(res)).toEqual([2, 4, 5])
    expect(res.filtered).toEqual([[2, 2], [4, 5]])
    const saved = await o.save()
    const xml = await saved.text('xl/worksheets/sheet1.xml')
    expect(xml).toContain('<autoFilter ref="A1:C7"><filterColumn colId="1"><filters blank="1"><filter val="Red"/></filters></filterColumn></autoFilter>')
    expect(hiddenRows(xml)).toEqual([3, 5, 6])
    // in the order of the schema: right after the rows
    expect(xml).toMatch(/<\/sheetData><autoFilter /)
    // the name Excel keeps for the sheet's filter
    expect(await saved.text('xl/workbook.xml')).toContain('<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$C$7</definedName>')
    // read again: the same filter
    const again = await openBook(saved.blob)
    expect(readFilter(again)).toEqual({ range: ALL, cols: [1] })
    expect(await again.engine.call('xlsx.filterValues', [0, 1])).toEqual({ values: ['Green', 'Red', 'Yellow', ''], shown: ['Red', ''] })
  })

  test('the values of a second column are those of the rows the first lets through; both criteria hide', async () => {
    const o = await open()
    await op(o, { op: 'filter', range: ALL })
    await op(o, { op: 'filterBy', col: 1, shown: ['red', 'YELLOW'] })
    // letter case apart, as in Excel
    expect(await o.engine.call('xlsx.filterValues', [0, 0])).toEqual({ values: ['Apple', 'Banana', 'Cherry', 'Lemon'], shown: null })
    // numbers by value, not as text
    expect(((await o.engine.call('xlsx.filterValues', [0, 2])) as any).values).toEqual(['3', '5', '12', '40'])
    const res = await op(o, { op: 'filterBy', col: 2, shown: ['3', '40', '7'] })
    expect(layoutHidden(res)).toEqual([2, 4, 5, 6])
    // a column's own list keeps the values its own criterion hides
    expect(((await o.engine.call('xlsx.filterValues', [0, 2])) as any).shown).toEqual(['3', '40', '7'])
    const cleared = await op(o, { op: 'filterBy', col: 1, shown: null })
    expect(cleared.layout.filter.cols).toEqual([2])
    expect(layoutHidden(cleared)).toEqual([2, 4, 6])
  })

  test('undo and redo take a filter step as one: the criterion and the rows together', async () => {
    const o = await open()
    await op(o, { op: 'filter', range: ALL })
    await op(o, { op: 'filterBy', col: 0, shown: ['Lime'] })
    const undone: any = await o.engine.call('xlsx.undo', [])
    expect(undone.layout.filter).toEqual({ range: ALL, cols: [] })
    expect(layoutHidden(undone)).toEqual([])
    const redone: any = await o.engine.call('xlsx.redo', [])
    expect(redone.layout.filter).toEqual({ range: ALL, cols: [0] })
    expect(layoutHidden(redone)).toEqual([1, 2, 3, 4, 6])
    // off: every row it hid shows, in one step; undone, they hide again
    const off = await op(o, { op: 'filter', range: null })
    expect(off.layout.filter).toBeNull()
    expect(layoutHidden(off)).toEqual([])
    const back: any = await o.engine.call('xlsx.undo', [])
    expect(back.layout.filter).toEqual({ range: ALL, cols: [0] })
    expect(layoutHidden(back)).toEqual([1, 2, 3, 4, 6])
    await o.engine.call('xlsx.redo', [])
    const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
    expect(xml).not.toContain('autoFilter')
    expect(hiddenRows(xml)).toEqual([])
  })

  const FILE = `<autoFilter ref="A1:C7" xr:uid="{1}"><filterColumn colId="0"><customFilters><customFilter operator="notEqual" val="Plum"/></customFilters></filterColumn><filterColumn colId="1"><filters><filter val="Red"/><filter val="Green"/></filters></filterColumn><sortState ref="A2:C7"><sortCondition ref="A2:A7"/></sortState></autoFilter>`

  test('a file with a filter: its values are read, a criterion of another kind is kept as it is', async () => {
    const o = await open(FILE)
    expect(readFilter(o)).toEqual({ range: ALL, cols: [0, 1] })
    expect(await o.engine.call('xlsx.filterValues', [0, 1])).toEqual({ values: ['Green', 'Red', 'Yellow', ''], shown: ['Red', 'Green'] })
    expect(((await o.engine.call('xlsx.filterValues', [0, 0])) as any).other).toBe(true)
    // untouched, the sheet is written as it was read
    await o.set(0, 'E1', 'x')
    expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).toContain(FILE)
    // another column's values: the custom filter is written back as read, the sort state stays
    await op(o, { op: 'filterBy', col: 2, shown: ['3'] })
    const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
    expect(xml).toContain(
      '<autoFilter ref="A1:C7" xr:uid="{1}"><filterColumn colId="0"><customFilters><customFilter operator="notEqual" val="Plum"/></customFilters></filterColumn>' +
        '<filterColumn colId="1"><filters><filter val="Red"/><filter val="Green"/></filters></filterColumn><filterColumn colId="2"><filters><filter val="3"/></filters></filterColumn>' +
        '<sortState ref="A2:C7"><sortCondition ref="A2:A7"/></sortState></autoFilter>',
    )
    // values set on the column of the custom filter replace it
    const res = await op(o, { op: 'filterBy', col: 0, shown: ['Apple'] })
    expect(res.layout.filter.cols).toEqual([0, 1, 2])
    expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).not.toContain('customFilters')
  })

  test('a row a criterion that is not evaluated hid stays hidden when the values of a column change', async () => {
    // (as Excel saved it: the custom filter hides Plum, row 7)
    const grid = rows(GRID).replace('<row r="7">', '<row r="7" hidden="1">')
    const o = await openBook(await book({ sheets: [{ name: 'Data', rows: grid, tail: `<autoFilter ref="A1:C7"><filterColumn colId="0"><customFilters><customFilter operator="notEqual" val="Plum"/></customFilters></filterColumn></autoFilter>` }] }))
    // its row is not among the values to choose from
    expect(((await o.engine.call('xlsx.filterValues', [0, 1])) as any).values).toEqual(['Green', 'Red', 'Yellow'])
    const res = await op(o, { op: 'filterBy', col: 1, shown: ['Red', 'Yellow', 'Green', ''] })
    expect(layoutHidden(res)).toEqual([6])
  })

  test('rows and columns inserted and deleted move the filter and its criteria', async () => {
    const o = await open()
    await op(o, { op: 'filter', range: ALL })
    await op(o, { op: 'filterBy', col: 1, shown: ['Red'] })
    // a column before the criterion's, two rows above the header, a row inside
    let res = await op(o, { op: 'insertCols', at: 1, n: 1 })
    expect(res.layout.filter).toEqual({ range: { r0: 0, c0: 0, r1: 6, c1: 3 }, cols: [2] })
    res = await op(o, { op: 'insertRows', at: 0, n: 2 })
    res = await op(o, { op: 'insertRows', at: 5, n: 1 })
    expect(res.layout.filter).toEqual({ range: { r0: 2, c0: 0, r1: 9, c1: 3 }, cols: [2] })
    const saved = await o.save()
    const xml = await saved.text('xl/worksheets/sheet1.xml')
    expect(xml).toContain('<autoFilter ref="A3:D10"><filterColumn colId="2"><filters><filter val="Red"/></filters></filterColumn></autoFilter>')
    expect(await saved.text('xl/workbook.xml')).toContain('>Data!$A$3:$D$10</definedName>')
    // the column of the criterion deleted: the criterion goes with it
    res = await op(o, { op: 'deleteCols', at: 2, n: 1 })
    expect(res.layout.filter).toEqual({ range: { r0: 2, c0: 0, r1: 9, c1: 2 }, cols: [] })
    // undone: it is back
    const undone: any = await o.engine.call('xlsx.undo', [])
    expect(undone.layout.filter).toEqual({ range: { r0: 2, c0: 0, r1: 9, c1: 3 }, cols: [2] })
    // the header row deleted: no filter, the rows it hid show
    res = await op(o, { op: 'deleteRows', at: 2, n: 1 })
    expect(res.layout.filter).toBeNull()
    expect(layoutHidden(res)).toEqual([])
    const gone = await o.save()
    expect(await gone.text('xl/worksheets/sheet1.xml')).not.toContain('autoFilter')
    expect(await gone.text('xl/workbook.xml')).not.toContain('_FilterDatabase')
  })

  test('a filter of the file follows rows inserted above it once, not twice', async () => {
    const o = await open(`<autoFilter ref="A1:C7"><filterColumn colId="1"><filters><filter val="Red"/></filters></filterColumn></autoFilter>`, {
      names: `<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$C$7</definedName>`,
    })
    await op(o, { op: 'insertRows', at: 0, n: 3 })
    const saved = await o.save()
    expect(await saved.text('xl/worksheets/sheet1.xml')).toContain('<autoFilter ref="A4:C10"><filterColumn colId="1"><filters><filter val="Red"/></filters></filterColumn></autoFilter>')
    const names = await saved.text('xl/workbook.xml')
    expect(names).toContain('>Data!$A$4:$C$10</definedName>')
    expect(names.match(/_FilterDatabase/g)).toHaveLength(1)
  })

  test('a protected sheet refuses the filter unless it allows it, and never lets it be put on or off', async () => {
    const tail = (extra: string) => `<sheetProtection sheet="1"${extra}/><autoFilter ref="A1:C7"/>`
    const locked = await open(tail(''))
    await expect(op(locked, { op: 'filterBy', col: 0, shown: ['Lime'] })).rejects.toThrow(/protected: filtering is not allowed/)
    const allowed = await open(tail(' autoFilter="0"'))
    expect(layoutHidden(await op(allowed, { op: 'filterBy', col: 0, shown: ['Lime'] }))).toEqual([1, 2, 3, 4, 6])
    await expect(op(allowed, { op: 'filter', range: null })).rejects.toThrow(/protected/)
    // a sheet with a protection and no filter: the filter goes after the protection, as the schema orders them
    const o = await openBook(await book({ sheets: [{ name: 'Data', rows: rows(GRID), tail: '<mergeCells count="1"><mergeCell ref="E1:F1"/></mergeCells>' }] }))
    await op(o, { op: 'filter', range: ALL })
    expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).toMatch(/<\/sheetData><autoFilter ref="A1:C7"\/><mergeCells/)
  })

  test('the rows given are hidden as they are: the cells are not looked at again', async () => {
    const o = await open()
    await op(o, { op: 'filter', range: ALL })
    const res = await op(o, { op: 'filterBy', col: 0, shown: ['Lime'], hidden: [[1, 1], [3, 4]] })
    expect(layoutHidden(res)).toEqual([1, 3, 4])
    // runs that do not fit the filter are left out: the cells say
    const fit = await op(o, { op: 'filterBy', col: 0, shown: ['Lime'], hidden: [[5, 9]] })
    expect(layoutHidden(fit)).toEqual([1, 2, 3, 4, 6])
  })

  test('a filter is not put over the cells of a table, which has its own', async () => {
    const table =
      '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Fruit" displayName="Fruit" ref="A1:C7"><autoFilter ref="A1:C7"/>' +
      '<tableColumns count="3"><tableColumn id="1" name="Fruit"/><tableColumn id="2" name="Color"/><tableColumn id="3" name="Qty"/></tableColumns></table>'
    const rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>'
    const o = await open('<tableParts count="1"><tablePart r:id="rId1"/></tableParts>', { parts: { 'xl/tables/table1.xml': table, 'xl/worksheets/_rels/sheet1.xml.rels': rels } })
    await expect(op(o, { op: 'filter', range: ALL })).rejects.toThrow(/part of a table/)
    await expect(op(o, { op: 'filter', range: { r0: 6, c0: 2, r1: 9, c1: 5 } })).rejects.toThrow(/part of a table/)
    expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).not.toContain('ref="A1:C7"')
  })

  test('sorting and clearing act on the rows the filter shows; cells that were cut go all', async () => {
    const o = await open()
    const body = { r0: 1, c0: 0, r1: 6, c1: 2 }
    const fruit = () => Promise.all([1, 2, 3, 4, 5, 6].map((r) => o.shown(0, r, 0)))
    await op(o, { op: 'filter', range: ALL })
    await op(o, { op: 'filterBy', col: 1, shown: ['Red', 'Green'] })
    const sorted = await op(o, { op: 'sort', range: body, col: 2, desc: true })
    expect(sorted.sorted).toEqual([2, 1, 4, 3, 0, 5])
    expect(await fruit()).toEqual(['Cherry', 'Banana', 'Lime', 'Lemon', 'Apple', 'Plum'])
    expect(hiddenRows(await (await o.save()).text('xl/worksheets/sheet1.xml'))).toEqual([3, 5, 7])
    await op(o, { op: 'clear', range: body })
    expect(await fruit()).toEqual(['', 'Banana', '', 'Lemon', '', 'Plum'])
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    expect(await fruit()).toEqual(['Apple', 'Banana', 'Cherry', 'Lemon', 'Lime', 'Plum'])
    // an order made where other rows were hidden: the rows go with their cells
    const given = await op(o, { op: 'sort', range: body, col: 0, order: [5, 4, 3, 2, 1, 0] })
    expect(layoutHidden(given)).toEqual([1, 3, 5])
    const undone: any = await o.engine.call('xlsx.undo', [])
    expect(layoutHidden(undone)).toEqual([2, 4, 6])
    await op(o, { op: 'clear', range: body, hidden: true })
    expect(await fruit()).toEqual(['', '', '', '', '', ''])
  })

  test('with a chart sheet before it, the name of the filter is of its own sheet; a value of several lines is found again', async () => {
    const grid = GRID.map((r, i) => (i === 1 ? ['Apple', 'Red\nripe', 3] : r))
    const o = await openBook(await book({ sheets: [{ name: 'Chart', kind: 'chartsheet' }, { name: 'Data', rows: rows(grid) }] }))
    await op(o, { op: 'filter', range: ALL })
    await op(o, { op: 'filterBy', col: 1, shown: ['Red\nripe'] })
    const saved = await o.save()
    expect(await saved.text('xl/workbook.xml')).toContain('<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">Data!$A$1:$C$7</definedName>')
    const again = await openBook(saved.blob)
    expect(((await again.engine.call('xlsx.filterValues', [0, 1])) as any).shown).toEqual(['Red\nripe'])
    await op(o, { op: 'filter', range: null })
    expect(await (await o.save()).text('xl/workbook.xml')).not.toContain('_FilterDatabase')
  })

  test('SUBTOTAL leaves the filtered rows out as soon as they are', async () => {
    const o = await open('', {}, [...GRID, [null, null, { f: 'SUBTOTAL(9,C2:C7)', v: 69 }]])
    await op(o, { op: 'filter', range: ALL })
    const res = await op(o, { op: 'filterBy', col: 1, shown: ['Red'] })
    expect(res.recalc).toEqual([0])
    expect(await o.shown(0, 7, 2)).toBe('43')
    await o.engine.call('xlsx.undo', [])
    expect(await o.shown(0, 7, 2)).toBe('69')
  })
})

describe('xlsx filter: a command on a selection leaves the rows it hides as they are (#355)', () => {
  const STYLES = (xfs: string) => `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>${xfs}</styleSheet>`
  const filtered = async (grid = GRID, tail = '') => {
    const o = await open(tail, { styles: STYLES('<cellXfs count="1"><xf/></cellXfs>') }, grid)
    await op(o, { op: 'filter', range: ALL })
    await op(o, { op: 'filterBy', col: 1, shown: ['Red', ''] })
    return o
  }
  const col = (o: Opened, c: number, n = 6) => Promise.all(Array.from({ length: n }, (_, i) => o.shown(0, i + 1, c)))
  const paste = async (o: Opened, clip: any, r: number, c: number) =>
    op(o, { op: 'paste', range: { r0: r, c0: c, r1: r, c1: c }, cells: clip.cells, from: { sheet: clip.sheet, r0: clip.range.r0, c0: clip.range.c0, rows: clip.rows } })
  const copy = (o: Opened, range: unknown, hidden?: boolean) => o.engine.call('xlsx.copy', [0, range, hidden]) as Promise<any>
  const sheet = async (o: Opened) => (await o.save()).text('xl/worksheets/sheet1.xml')
  const styled = async (o: Opened) => [...(await sheet(o)).matchAll(/<c r="([A-Z]+\d+)" s="[1-9]\d*"/g)].map((m) => m[1])

  test('fill down, from the first row shown, and fill right', async () => {
    const o = await filtered()
    const res = await op(o, { op: 'fill', range: { r0: 1, c0: 2, r1: 6, c1: 2 }, dir: 'down' })
    expect(await col(o, 2)).toEqual(['3', '12', '3', '5', '7', '3'])
    expect(res.skipped).toEqual([[2, 2], [4, 5]])
    await o.engine.call('xlsx.undo', [])
    expect(await col(o, 2)).toEqual(['3', '12', '40', '5', '7', '2'])
    // a range that starts on a hidden row is filled from the first one shown
    await op(o, { op: 'fill', range: { r0: 2, c0: 2, r1: 6, c1: 2 }, dir: 'down' })
    expect(await col(o, 2)).toEqual(['3', '12', '40', '5', '7', '40'])
    await op(o, { op: 'fill', range: { r0: 1, c0: 0, r1: 4, c1: 1 }, dir: 'right' })
    expect(await col(o, 1)).toEqual(['Apple', 'Yellow', 'Cherry', 'Yellow', 'Green', ''])
  })

  test('a series runs over the rows shown, and a double click or a drag leaves the hidden ones', async () => {
    const o = await filtered()
    // the rows 1 and 3 shown hold 3 and 40: the next row shown goes on from them
    await op(o, { op: 'fill', range: { r0: 1, c0: 2, r1: 6, c1: 2 }, dir: 'down', mode: 'auto', src: { r0: 1, c0: 2, r1: 3, c1: 2 } })
    expect(await col(o, 2)).toEqual(['3', '12', '40', '5', '7', '77'])
  })

  test('bold, a border and a whole column formatted: the cells of hidden rows keep their format', async () => {
    const o = await filtered()
    const format = (range: unknown, patch: unknown) => o.engine.call('xlsx.format', [0, range, patch]) as Promise<any>
    await format({ r0: 1, c0: 2, r1: 6, c1: 2 }, { b: true })
    expect(await styled(o)).toEqual(['C2', 'C4', 'C7'])
    await o.engine.call('xlsx.undo', [])
    await format({ r0: 0, c0: 2, r1: 1048575, c1: 2 }, { b: true })
    expect(await styled(o)).toEqual(['C1', 'C2', 'C4', 'C7'])
    await o.engine.call('xlsx.undo', [])
    // an outline goes around the rows formatted: its top is on the first of them (C4, the row of C3 being hidden)
    await format({ r0: 2, c0: 2, r1: 6, c1: 2 }, { border: 'outer' })
    expect(await styled(o)).toEqual(['C4', 'C7'])
    const styleAt = async (r: number) => ((await o.engine.call('xlsx.block', [0, r, r + 1])) as any).rows[0].cells.find((x: any) => x[0] === 2)[2]
    // left and right and top; left and right and bottom
    expect(await styleAt(3)).not.toBe(await styleAt(6))
  })

  test('copy takes the rows shown, with their formulas read from where they were; cells cut go all', async () => {
    const grid = GRID.map((r, i) => (i ? [...r, { f: `C${i + 1}*2` }] : r))
    const o = await filtered(grid)
    const clip = await copy(o, { r0: 1, c0: 0, r1: 4, c1: 3 })
    expect(clip.text).toBe('Apple\tRed\t3\t6\nCherry\tRed\t40\t80')
    expect(clip.rows).toEqual([1, 3])
    // pasted below the list: the second row reads its own row's quantity there, two rows below the first
    await paste(o, clip, 9, 0)
    expect([await o.shown(0, 9, 3), await o.shown(0, 10, 3), await o.shown(0, 10, 0)]).toEqual(['6', '80', 'Cherry'])
    expect(await sheet(o)).toContain('<f>C11*2</f>')
    // cut: the block as it is, the hidden rows with it
    expect((await copy(o, { r0: 1, c0: 0, r1: 4, c1: 0 }, true)).text).toBe('Apple\nBanana\nCherry\nLemon')
  })

  test('a block pasted over the list goes to the rows shown, and on below them', async () => {
    const o = await filtered()
    const clip = await copy(o, { r0: 1, c0: 0, r1: 6, c1: 0 })
    const res = await paste(o, clip, 1, 2)
    expect(await col(o, 2)).toEqual(['Apple', '12', 'Cherry', '5', '7', 'Plum'])
    expect(res.range).toEqual({ r0: 1, c0: 2, r1: 6, c1: 2 })
    // a block of two copied from rows with nothing hidden, one row further down than it would have been
    await paste(o, await copy(o, { r0: 0, c0: 0, r1: 1, c1: 0 }), 3, 2)
    expect(await col(o, 2, 7)).toEqual(['Apple', '12', 'Fruit', '5', '7', 'Apple', ''])
  })

  test('cells cut are one block: a paste that would drop what a hidden row holds is refused, as is a merge', async () => {
    const o = await filtered()
    const clip = await copy(o, { r0: 0, c0: 0, r1: 1, c1: 0 }, true)
    const moved = (r: number, c: number) => op(o, { op: 'paste', range: { r0: r, c0: c, r1: r + 1, c1: c }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true })
    await expect(moved(3, 2)).rejects.toThrow('Rows the filter hides hold data that pasting here would drop')
    expect(await col(o, 2)).toEqual(['3', '12', '40', '5', '7', '2'])
    await expect(op(o, { op: 'merge', range: { r0: 3, c0: 0, r1: 4, c1: 0 } })).rejects.toThrow('that merging would drop')
    await expect(op(o, { op: 'merge', range: { r0: 3, c0: 0, r1: 4, c1: 1 }, mode: 'across' })).rejects.toThrow('that merging would drop')
    // (nothing to drop there: merged down, the hidden row's cell is its column's second)
    await op(o, { op: 'merge', range: { r0: 6, c0: 0, r1: 6, c1: 1 } })
  })

  test('the lines of a pasted text are refused in the one call that enters them, where they would reach what is below the list', async () => {
    const o = await filtered([...GRID, ['total', null, 999]])
    const lines = (rows: number[]) => rows.map((r) => ({ r, c: 2, input: '7' }))
    const set = (rows: number[], opts?: unknown) => o.engine.call('xlsx.set', [0, lines(rows), opts])
    await expect(set([1, 3, 6, 7], { around: true })).rejects.toThrow('cells below the list that hold data')
    expect(await col(o, 2, 7)).toEqual(['3', '12', '40', '5', '7', '2', '999'])
    // (whatever order the cells are given in)
    await expect(set([7, 6, 3, 1], { around: true })).rejects.toThrow('cells below the list that hold data')
    await set([1, 3, 6], { around: true })
    expect(await col(o, 2, 7)).toEqual(['7', '12', '7', '5', '7', '7', '999'])
    // asked for both checks, a list still says what its cells take
    await op(o, { op: 'validate', range: { r0: 1, c0: 2, r1: 1, c1: 2 }, rule: { values: ['a', 'b'] } })
    await expect(set([1, 3], { around: true, validate: true })).rejects.toThrow('list')
    await set([1, 3], { around: true })
    // (cells typed, not the lines of a text)
    await set([7])
    expect(await o.shown(0, 7, 2)).toBe('7')
  })

  test('what a host sends in place of the rows to leave out, or of the rows copied, is left aside', async () => {
    for (const skip of ['abc', 3, {}, [null], [[5, 1]], [[0, 1e300]], [[-1, 2]]]) {
      for (const extra of [{}, { kept: true }, { moved: false }]) {
        const o = await filtered()
        const rows = skip === 'abc' ? [1e300, -5, 'x'] : skip
        const res = await op(o, { op: 'paste', range: { r0: 1, c0: 3, r1: 2, c1: 3 }, cells: [[[0, 7, 0]], [[0, 8, 0]]], from: { sheet: '', r0: 1, c0: 3, rows }, skip, ...extra })
        expect(res).toBeTruthy()
        // (cells cut are one block; the others go around the rows the filter hides here)
        expect(await col(o, 3, 3)).toEqual('kept' in extra ? ['7', '8', ''] : ['7', '', '8'])
      }
    }
  })

  test('a row a pasted formula is said to come from that no sheet has is taken for the row of the block', async () => {
    const o = await filtered()
    await op(o, { op: 'paste', range: { r0: 1, c0: 3, r1: 1, c1: 3 }, cells: [[[0, 0, 0, 'C2']]], from: { sheet: '', r0: 1, c0: 3, rows: [1e300] } })
    expect(await o.formula(0, 1, 3)).toBe('=C2')
  })

  test('one cell pasted high in a long list names the hidden rows about it, not those to the end of the sheet', async () => {
    const grid: (CellSpec | null)[][] = [['Fruit', 'Color', 'Qty']]
    for (let i = 1; i <= 6000; i++) grid.push(['x', i % 2 ? 'Red' : 'Yellow', i])
    const o = await open('', {}, grid)
    await op(o, { op: 'filter', range: { r0: 0, c0: 0, r1: 6000, c1: 2 } })
    await op(o, { op: 'filterBy', col: 1, shown: ['Red'] })
    const res = await op(o, { op: 'paste', range: { r0: 1, c0: 2, r1: 1, c1: 2 }, cells: [[[0, 7, 0]], [[0, 8, 0]], [[0, 9, 0]]], from: { sheet: '', r0: 1, c0: 2 } })
    expect(res.skipped).toEqual([[2, 2], [4, 4]])
  })

  test('a block that goes around the hidden rows is refused where it would reach what is below the list', async () => {
    const grid = [...GRID, ['total', null, 999]]
    const o = await filtered(grid)
    const clip = await copy(await filtered(), { r0: 0, c0: 0, r1: 6, c1: 0 })
    const block = (c0: number, n: number) => ({ op: 'paste', range: { r0: 1, c0, r1: n, c1: c0 }, cells: Array.from({ length: n }, () => [[0, 7, 0]]), from: { sheet: clip.sheet, r0: 1, c0 } })
    // four lines go to the rows 1, 3, 6 and on to the total's
    await expect(op(o, block(2, 4))).rejects.toThrow('cells below the list that hold data')
    expect(await col(o, 2, 7)).toEqual(['3', '12', '40', '5', '7', '2', '999'])
    await expect(o.engine.call('xlsx.vet', [0, [block(2, 4)]])).rejects.toThrow('cells below the list')
    // three fit in the list; beside the total there is nothing to write over
    await op(o, block(2, 3))
    expect(await col(o, 2, 7)).toEqual(['7', '12', '7', '5', '7', '7', '999'])
    await op(o, block(1, 4))
    expect(await col(o, 1, 7)).toEqual(['7', 'Yellow', '7', 'Yellow', 'Green', '7', '7'])
    // a block longer than the list would have written over the total anyway
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    await op(o, block(2, 7))
    expect((await col(o, 2, 10))[6]).toBe('7')
  })

  test('replace passes over the hidden rows', async () => {
    const o = await filtered()
    const replace = (at?: unknown) => o.engine.call('xlsx.replace', [0, 'e', 'E', {}, at]) as Promise<any>
    expect(await replace({ r: 4, c: 0 })).toBeNull()
    await replace()
    expect(await col(o, 0)).toEqual(['ApplE', 'Banana', 'ChErry', 'Lemon', 'Lime', 'Plum'])
    expect(await col(o, 1)).toEqual(['REd', 'Yellow', 'REd', 'Yellow', 'Green', ''])
  })

  test('a protected sheet is not asked about the locked cells of hidden rows', async () => {
    // column C: unlocked in the rows the filter shows (1, 3, 6), locked in the others
    const grid = GRID.map((r, i) => ([1, 3, 6].includes(i) ? [r[0], r[1], { s: 1, v: r[2] as number }] : r))
    const tail = '<sheetProtection sheet="1" autoFilter="0"/><autoFilter ref="A1:C7"/>'
    const styles = STYLES('<cellXfs count="2"><xf/><xf applyProtection="1"><protection locked="0"/></xf></cellXfs>')
    const o = await open(tail, { styles }, grid)
    await op(o, { op: 'filterBy', col: 1, shown: ['Red', ''] })
    await op(o, { op: 'clear', range: { r0: 1, c0: 2, r1: 6, c1: 2 } })
    expect(await col(o, 2)).toEqual(['', '12', '', '5', '7', ''])
  })

  test('rows hidden by hand, with no filter, are filled, copied and formatted like any other', async () => {
    const o = await open()
    await op(o, { op: 'hideRows', a: 2, b: 2, hidden: true })
    expect((await copy(o, { r0: 1, c0: 0, r1: 3, c1: 0 })).text).toBe('Apple\nBanana\nCherry')
    await op(o, { op: 'fill', range: { r0: 1, c0: 2, r1: 3, c1: 2 }, dir: 'down' })
    expect(await col(o, 2)).toEqual(['3', '3', '3', '5', '7', '2'])
  })

  test('a sort leaves the rows hidden by hand where they are (#358)', async () => {
    const o = await open('', {}, [['k', 'n'], ['d', 4], ['z', 99], ['b', 2], ['a', 1]])
    await op(o, { op: 'hideRows', a: 2, b: 2, hidden: true })
    const res = await op(o, { op: 'sort', range: { r0: 1, c0: 0, r1: 4, c1: 1 }, col: 0 })
    expect(await col(o, 0, 4)).toEqual(['a', 'z', 'b', 'd'])
    expect(res.sorted).toEqual([3, 1, 2, 0])
  })
})
