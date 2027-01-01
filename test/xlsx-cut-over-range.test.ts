/** cut cells pasted over cells a formula reads: the cells written over are none of its own any more (#1585) */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { moveRefsInFormula, refsBack } from '../src/core/xlsx/formula'
import type { SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { at, book, openBook, rows, unzip, type BookSpec, type Opened } from './xlsx-builder'

const R = (s: string) => {
  const [a, b = a] = s.split(':').map(at)
  return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
}
/** what the view sends for a cut of `src` pasted with its top left at `to` */
function pasteOf(clip: XlsxClip, to: string): SheetOp {
  const [d, g] = [at(to), clip.range]
  const [h, w] = clip.size ?? [g.r1 - g.r0 + 1, g.c1 - g.c0 + 1]
  return { op: 'paste', range: { r0: d.r, c0: d.c, r1: d.r + h - 1, c1: d.c + w - 1 }, cells: clip.cells, ...(clip.size ? { size: clip.size } : {}), from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true }
}
const cut = async (o: Opened, src: string, to: string, from = 0, sheet = from) => (await o.engine.call('xlsx.sheetOp', [sheet, pasteOf((await o.engine.call('xlsx.copy', [from, R(src), true])) as XlsxClip, to)])) as any
const see = (o: Opened, ...cells: string[]) => Promise.all(cells.map(async (x) => `${await o.formula(0, at(x).r, at(x).c)} ${await o.shown(0, at(x).r, at(x).c)}`))
const undo = (o: Opened) => o.engine.call('xlsx.undo', [])
const redo = (o: Opened) => o.engine.call('xlsx.redo', [])

/** B1:B6 = 1..6, D1 their sum, D2 the last of them */
const six = (more: Partial<BookSpec> = {}, tail = ''): BookSpec => ({
  sheets: [
    { name: 'S', rows: rows([1, 2, 3, 4, 5, 6].map((n) => [null, n, null, n === 1 ? { f: 'SUM(B1:B6)', v: 21 } : n === 2 ? { f: 'B6', v: 6 } : null])), tail },
    { name: 'T', rows: rows([[{ f: 'SUM(S!B1:B6)', v: 21 }, { f: 'S!B6', v: 6 }]]) },
  ],
  ...more,
})

describe('a cut pasted over cells a formula reads', () => {
  test('the filter of a sheet, its print area and its print titles stay where they are, as a link does; a name of the user follows', async () => {
    const names = '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">S!$B$1:$B$6</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">S!$B$1:$B$6</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">S!$1:$2</definedName><definedName name="All">S!$B$1:$B$6</definedName>'
    const said = async (o: Opened) => {
      const zip = await o.save()
      const all = [...(await zip.text('xl/workbook.xml')).matchAll(/<definedName name="(?:_xlnm\.)?([^"]*)"[^>]*>([^<]*)</g)].map((m) => [m[1], m[2]])
      return { ...Object.fromEntries(all), ref: /<autoFilter ref="([^"]*)"/.exec(await zip.text('xl/worksheets/sheet1.xml'))?.[1] }
    }
    const was = { _FilterDatabase: 'S!$B$1:$B$6', Print_Area: 'S!$B$1:$B$6', Print_Titles: 'S!$1:$2', All: 'S!$B$1:$B$6', ref: 'B1:B6' }
    const open = async () => openBook(await book(six({ names }, '<autoFilter ref="B1:B6"/>')))
    // from beside it, and from another sheet over all of it
    const o = await open()
    await cut(o, 'A1:A2', 'B5')
    expect(await said(o)).toEqual({ ...was, All: 'S!$B$1:$B$4' })
    await undo(o)
    expect(await said(o)).toEqual(was)
    await cut(o, 'C1:C6', 'B1', 1, 0)
    expect(await said(o)).toEqual({ ...was, All: 'S!#REF!' })
    // they go along with their own cells, as before
    const p = await open()
    await cut(p, 'B1:B6', 'B3')
    expect(await said(p)).toMatchObject({ _FilterDatabase: 'S!$B$3:$B$8', Print_Area: 'S!$B$3:$B$8', All: 'S!$B$3:$B$8' })
  })

  test('the cases of the report: the range is where its cells are now, and the cell written over is gone', async () => {
    const o = await openBook(await book(six()))
    await cut(o, 'B1:B5', 'B4')
    expect(await see(o, 'D1', 'D2')).toEqual(['=SUM(B4:B8) 15', '=#REF! #REF!'])
    await undo(o)
    expect(await see(o, 'D1', 'D2')).toEqual(['=SUM(B1:B6) 21', '=B6 6'])
    await redo(o)
    expect(await see(o, 'D1', 'D2')).toEqual(['=SUM(B4:B8) 15', '=#REF! #REF!'])
    await undo(o)
    await cut(o, 'A1:A2', 'B5')
    expect(await see(o, 'D1', 'D2')).toEqual(['=SUM(B1:B4) 10', '=#REF! #REF!'])
  })

  test('formulas of another sheet, a name, a rule and a list; a link goes on leading there; and the saved file', async () => {
    const tail =
      '<conditionalFormatting sqref="F1"><cfRule type="expression" priority="1"><formula>SUM($B$1:$B$6)&gt;3</formula></cfRule></conditionalFormatting>' +
      '<dataValidations count="1"><dataValidation type="list" sqref="G1"><formula1>$B$1:$B$6</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="H1" location="S!B6"/></hyperlinks>'
    const spec = six({ names: '<definedName name="All">S!$B$1:$B$6</definedName><definedName name="Last">S!$B$6</definedName>' }, tail)
    spec.sheets[0].rows += rows([[{ f: 'SUM(All)' }, { f: 'Last' }]], 20)
    const o = await openBook(await book(spec))
    await cut(o, 'A1:A2', 'B5')
    expect(await see(o, 'A21', 'B21')).toEqual(['=SUM(All) 10', '=Last #REF!'])
    const zip = await o.save()
    const sheet = await zip.text('xl/worksheets/sheet1.xml')
    expect(sheet).toContain('<formula>SUM($B$1:$B$4)&gt;3</formula>')
    expect(sheet).toContain('<formula1>$B$1:$B$4</formula1>')
    expect(sheet).toContain('location="S!B6"')
    const names = await zip.text('xl/workbook.xml')
    expect(names).toContain('>S!$B$1:$B$4<')
    expect(names).toMatch(/name="Last"[^>]*>S?!?#REF!</)
    const two = await zip.text('xl/worksheets/sheet2.xml')
    expect(two).toContain('SUM(S!B1:B4)')
    expect(two).toContain('S!#REF!')
    const re = await openBook(zip.blob)
    expect(await see(re, 'D1', 'D2')).toEqual(['=SUM(B1:B4) 10', '=#REF! #REF!'])
  })

  test('cut from another sheet, and a formula of the block that reads what the block is put on', async () => {
    const o = await openBook(await book(six()))
    await o.load(1)
    await cut(o, 'E1:E2', 'B1', 1, 0)
    expect(await see(o, 'D1', 'D2')).toEqual(['=SUM(B3:B6) 18', '=B6 6'])
    await undo(o)
    await o.set(0, 'C1', '=B6*2')
    await cut(o, 'B1:C1', 'B6')
    expect(await see(o, 'C6', 'D1')).toEqual(['=#REF!*2 #REF!', '=SUM(B2:B6) 15'])
  })
})

describe('the reference alone', () => {
  const moved = (text: string, src: string, to: string, from = 'S') => {
    const [g, d] = [R(src), at(to)]
    return moveRefsInFormula(text, { from, to: 'S', ...g, dr: d.r - g.r0, dc: d.c - g.c0, over: true }, 'S')
  }
  test.each([
    // written over at one end, across all of it
    ['SUM(B1:B6)', 'E1:E2', 'B1', 'SUM(B3:B6)'],
    ['SUM($B$1:B$6)', 'E1:E9', 'B5', 'SUM($B$1:B$4)'],
    ['SUM(B2:F2)', 'H1:I9', 'E1', 'SUM(B2:D2)'],
    ['SUM(B2:F2)', 'H1:I9', 'B1', 'SUM(D2:F2)'],
    // all of it
    ['SUM(B1:B6)', 'E1:E6', 'B1', 'SUM(#REF!)'],
    ['S!B6+T!B6', 'E1', 'B6', 'S!#REF!+T!B6'],
    // in the middle, a part of the width, whole columns and rows
    ['SUM(B1:B6)', 'E1:E2', 'B3', 'SUM(B1:B6)'],
    ['SUM(B1:C6)', 'E1:E6', 'C1', 'SUM(B1:B6)'],
    ['SUM(B1:C6)', 'E1:E2', 'C5', 'SUM(B1:C6)'],
    ['SUM(B:B)+SUM(2:2)', 'E1:E2', 'B2', 'SUM(B:B)+SUM(2:2)'],
    ['SUM(B:B)', 'E1:E1048576', 'B1', 'SUM(#REF!)'],
    ['SUM(B:C)', 'E1:E1048576', 'B1', 'SUM(C:C)'],
    // cells of its own went over the rest
    ['SUM(B1:B6)', 'B1:B5', 'B4', 'SUM(B4:B8)'],
    ['SUM(B1:B6)', 'B1:B5', 'B2', 'SUM(B2:B6)'],
    ['SUM(B1:B6)', 'B2:B6', 'B1', 'SUM(B1:B5)'],
    ['SUM(B1:B6)', 'B1:B3', 'B5', 'SUM(B4:B7)'],
    ['SUM(B1:B6)', 'B1:B2', 'B5', 'SUM(B3:B6)'],
    ['SUM(B1:B6)', 'B6', 'B1', 'SUM(B1:B5)'],
    ['SUM(B3:B8)', 'B6:B8', 'B2', 'SUM(B2:B5)'],
    ['SUM(B2:G2)', 'B2:D2', 'F2', 'SUM(E2:H2)'],
    // moved over its middle, or further out: as it was before
    ['SUM(B1:B6)', 'B1', 'B3', 'SUM(B1:B6)'],
    ['SUM(B2:B7)', 'B7', 'B9', 'SUM(B2:B9)'],
    ['SUM(S:T!B1:B6)', 'E1:E6', 'B1', 'SUM(S:T!B1:B6)'],
  ])('%s, %s cut to %s: %s', (text, src, to, want) => expect(moved(text, src, to)).toBe(want))

  test('the middle of a range put over its end and past it: the range ends with it, and none of its cells is left out', () => {
    const to = (f: string, src: string, dr: number, dc: number) => moveRefsInFormula(f, { from: 'S', to: 'S', ...R(src), dr, dc, over: true }, 'S')
    expect(to('SUM(B2:B6)', 'B3:B4', 3, 0)).toBe('SUM(B2:B7)')
    expect(to('SUM(B2:B6)', 'B4:B5', -3, 0)).toBe('SUM(B1:B6)')
    expect(to('SUM(B2:F3)', 'C1:D9', 0, 3)).toBe('SUM(B2:G3)')
    expect(to('SUM(C2:F3)', 'D1:E9', 0, -2)).toBe('SUM(B2:F3)')
    // (within it, only a part of its width, or to the side as well: it stays)
    expect(to('SUM(B2:B6)', 'B3:B4', 2, 0)).toBe('SUM(B2:B6)')
    expect(to('SUM(B2:C6)', 'B3:B4', 3, 0)).toBe('SUM(B2:C6)')
    expect(to('SUM(B2:C6)', 'B3:C4', 3, 1)).toBe('SUM(B2:C6)')
  })

  test('cut from another sheet it is written over all the same; a move that wrote nothing over takes nothing', () => {
    expect(moved('SUM(B1:B6)+B6', 'B5:B6', 'B5', 'T')).toBe('SUM(B1:B4)+#REF!')
    expect(moveRefsInFormula('SUM(B1:B6)', { from: 'T', to: 'S', ...R('E1:E2'), dr: 0, dc: -3 }, 'S')).toBe('SUM(B1:B6)')
  })
})

describe('a formula taken back that was rewritten since', () => {
  test.each([
    // now, as the change left it, as it was: what it is then
    ['SUM(B1:B4)-SUM(C3:C6)', 'SUM(B1:B4)-SUM(C1:C6)', 'SUM(B1:B6)-SUM(C1:C6)', 'SUM(B1:B6)-SUM(C3:C6)'],
    ['#REF!+C1', '#REF!+B1', 'A1+B1', 'A1+C1'],
    ['A1+#REF!', '#REF!+#REF!', '#REF!+B1', 'A1+B1'],
    ['=S!$B$1:$B$4,S!$C$3:$C$6', '=S!$B$1:$B$4,S!$C$1:$C$6', '=S!$B$1:$B$6,S!$C$1:$C$6', '=S!$B$1:$B$6,S!$C$3:$C$6'],
    ['SUM(B2:B4)', 'SUM(B1:B4)', 'SUM(B2:B6)', 'SUM(B2:B6)'],
    // (the two ends of one range, and one that went elsewhere as a whole)
    ['SUM(B3:B4)', 'SUM(B1:B4)', 'SUM(B1:B6)', 'SUM(B3:B6)'],
    ['SUM(D11:D13)', 'SUM(D1:D3)', 'SUM(B1:B3)', undefined],
    ['SUM(B12:B14)', 'SUM(B10:B14)', 'SUM(B1:B5)', 'SUM(B3:B5)'],
    // (the same end changed by both, and a formula that is another one by now)
    ['SUM(B1:B3)', 'SUM(B1:B4)', 'SUM(B1:B6)', 'SUM(B1:B3)'],
    ['SUM(B1:B4)*2', 'SUM(B1:B4)', 'SUM(B1:B6)', undefined],
    ['"B4"&B2', '"B4"&B4', '"B4"&B6', '"B4"&B2'],
  ] as const)('%s', (now, left, to, is) => {
    if (is !== undefined) expect(refsBack(now, left, to)).toBe(is)
    else expect(refsBack(now, left, to) ?? now).toBe(now)
  })
})

/** T: `A1:B4` (n, twice), the column twice worked out from n; `share` in its own row, `total` in a row of totals */
const tableOf = async (twice: string, total?: string) => {
  const last = total ? 5 : 4
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const f = (r: number) => ({ f: twice.replace(/\b([AF])2\b/, `$1${r}`), v: 2 * (r - 1) })
  return book({
    sheets: [
      { name: 'S', rows: rows([['n', 'twice', null, 50, 60], [1, f(2)], [2, f(3)], [3, f(4)], ...(total ? [[null, { f: total, v: 0 }]] : [])]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' },
      { name: 'T', rows: rows([[1]]) },
    ],
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="Tbl" displayName="Tbl" ref="A1:B${last}"${total ? ' totalsRowCount="1"' : ''}><autoFilter ref="A1:B4"/><tableColumns count="2"><tableColumn id="1" name="n"/><tableColumn id="2" name="twice"${total ? ' totalsRowFunction="custom"' : ''}><calculatedColumnFormula>${twice}</calculatedColumnFormula>${total ? `<totalsRowFormula>${total}</totalsRowFormula>` : ''}</tableColumn></tableColumns></table>`,
    },
  })
}

describe('the column of a table that is worked out', () => {
  const column = async (o: Opened) => /<calculatedColumnFormula>([^<]*)</.exec(await (await o.save()).text('xl/tables/table1.xml'))?.[1]

  test('a cut put on a cell it reads takes that cell from its own row, not from the rows added later', async () => {
    for (const [src, to, gone] of [['D1', 'A2', 'B2'], ['D1', 'A3', 'B3'], ['D1', 'A4', 'B4']]) {
      const o = await openBook(await tableOf('A2*2'))
      await cut(o, src, to)
      expect(await o.formula(0, at(gone).r, at(gone).c)).toBe('=#REF!*2')
      expect(await column(o)).toBe('A2*2')
      await o.engine.call('xlsx.set', [0, [{ ...at('A5'), input: '7' }], { grow: true }])
      expect(await see(o, 'B5')).toEqual(['=A5*2 14'])
      // (the row, the value, the cut)
      for (let i = 0; i < 3; i++) await undo(o)
      expect(await o.formula(0, at(gone).r, at(gone).c)).toBe(`=A${gone[1]}*2`)
    }
  })

  test('its first cell cut away: the rows added later read their own row', async () => {
    const o = await openBook(await tableOf('A2*2'))
    await cut(o, 'A2', 'F9')
    expect(await see(o, 'B2')).toEqual(['=F9*2 2'])
    expect(await column(o)).toBe('A2*2')
    await o.engine.call('xlsx.set', [0, [{ ...at('A5'), input: '7' }], { grow: true }])
    expect(await see(o, 'B5')).toEqual(['=A5*2 14'])
  })

  test('the table itself cut and put on a cell its column reads: that row loses it, the others and the next one do not', async () => {
    const o = await openBook(await tableOf('F2*2'))
    // (its rows are 5, 6 and 7 then, and read F2, F3 and F4: the last is written over)
    await cut(o, 'A1:B4', 'E4')
    expect([await o.formula(0, 4, 5), await o.formula(0, 5, 5), await o.formula(0, 6, 5)]).toEqual(['=F2*2', '=F3*2', '=#REF!*2'])
    expect(await column(o)).toBe('F2*2')
    await undo(o)
    expect(await o.formula(0, 3, 1)).toBe('=F4*2')
  })

  test('a fixed cell it reads is the same for every row: written over it is gone for all, cut it is followed', async () => {
    const o = await openBook(await tableOf('A2*$D$1'))
    await cut(o, 'E1', 'D1')
    expect(await column(o)).toBe('A2*#REF!')
    await undo(o)
    await cut(o, 'D1', 'D9')
    expect(await column(o)).toBe('A2*$D$9')
  })

  test('the formula of the totals row is of that row alone: it loses the cell as the formula in it does', async () => {
    const o = await openBook(await tableOf('A2*2', 'SUM(A2:A4)'))
    await cut(o, 'D1', 'A4')
    expect(await o.formula(0, 4, 1)).toBe('=SUM(A2:A3)')
    expect(await (await o.save()).text('xl/tables/table1.xml')).toContain('<totalsRowFormula>SUM(A2:A3)</totalsRowFormula>')
    expect(await column(o)).toBe('A2*2')
  })
})

describe('in a room', () => {
  async function room(file: Blob, people: number) {
    const hub = new CollabHub()
    const copies: { client: DocumentClient; collab: Collab }[] = []
    for (let i = 0; i < people; i++) {
      const client = await DocumentClient.open(file, { worker: false })
      for (const s of [0, 1]) await client.call('xlsx.load', s)
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: `p${i}` } })
      while (collab.status !== 'live') await Bun.sleep(2)
      copies.push({ client, collab })
    }
    const settle = async () => {
      for (;;) {
        await Promise.all(copies.map((c) => c.collab.session.idle()))
        if (copies.every((c) => !c.collab.pending) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
        await Bun.sleep(2)
      }
    }
    /** the formulas of the saved files, the same in every copy */
    const same = async () => {
      await settle()
      const digests = await Promise.all(copies.map((c) => c.client.direct('collab.digest')))
      for (const d of digests) expect(d).toEqual(digests[0])
      const all = await Promise.all(copies.map(async (c) => {
        const z = await unzip(await c.client.call('save'))
        return [...((await z.text('xl/worksheets/sheet1.xml')) + (await z.text('xl/worksheets/sheet2.xml'))).matchAll(/<f>([^<]*)</g)].map((m) => m[1])
      }))
      for (const x of all) expect(x).toEqual(all[0])
      return all[0]
    }
    const close = () => copies.forEach((c) => (c.collab.close(), c.client.destroy()))
    return { copies, settle, same, close }
  }
  const cutIn = async (c: DocumentClient, src: string, to: string) => c.call('xlsx.sheetOp', 0, pasteOf((await c.call('xlsx.copy', 0, R(src), true)) as XlsxClip, to))

  test('every copy has it, Undo gives the references back, and a formula typed meanwhile reads what is left', async () => {
    const r = await room(await book(six()), 2)
    const [a, b] = r.copies.map((c) => c.client)
    const first = await r.same()
    await cutIn(a, 'B1:B5', 'B4')
    const over = await r.same()
    expect(over).toEqual(['SUM(B4:B8)', '#REF!', 'SUM(S!B4:B8)', 'S!#REF!'])
    await b.call('xlsx.set', 0, [{ ...at('J9'), input: '1' }])
    await r.settle()
    await a.call('xlsx.undo')
    expect(await r.same()).toEqual(first)
    await a.call('xlsx.redo')
    expect(await r.same()).toEqual(over)
    await a.call('xlsx.undo')
    await r.settle()
    await Promise.all([cutIn(a, 'A1:A2', 'B5'), b.call('xlsx.set', 0, [{ ...at('D4'), input: '=SUM(B1:B6)' }])])
    expect((await r.same()).filter((x) => x === 'SUM(B1:B4)').length).toBe(2)
    r.close()
  })

  /** S: B1:B6, C1:C6 and D1:D6 hold numbers; what `parts` adds reads the first two, in one thing */
  const three = (more: Partial<BookSpec>, tail = '') => six({ sheets: [
    { name: 'S', rows: rows([1, 2, 3, 4, 5, 6].map((n) => [null, n, n * 2, n * 100])), tail },
    { name: 'T', rows: rows([[{ f: 'SUM(S!B1:B6)-SUM(S!C1:C6)', v: -21 }]]) },
  ], ...more })
  const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
  const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
  const KINDS: Record<string, [BookSpec, RegExp]> = {
    'a formula of a cell': [three({}), /<f>([^<]*)</g],
    'a name of two areas': [three({ names: '<definedName name="Both">S!$B$1:$B$6,S!$C$1:$C$6</definedName>' }), /<definedName [^>]*>([^<]*)/g],
    'a rule with two formulas': [three({}, '<conditionalFormatting sqref="B1:B6"><cfRule type="cellIs" priority="1" operator="between"><formula>MIN($C$1:$C$6)</formula><formula>MAX($B$1:$B$6)</formula></cfRule></conditionalFormatting>'), /(?:<formula>|<conditionalFormatting sqref=")([^<"]*)/g],
    'a rule whose first cell is written over': [three({}, '<conditionalFormatting sqref="B5:B9"><cfRule type="expression" priority="1"><formula>AND(B5&gt;MIN($C$1:$C$6),B5&lt;$B$9)</formula></cfRule></conditionalFormatting>'), /(?:<formula>|<conditionalFormatting sqref=")([^<"]*)/g],
    'a validation with two formulas': [three({}, '<dataValidations count="1"><dataValidation type="whole" sqref="F1:F6"><formula1>MIN($C$1:$C$6)</formula1><formula2>SUM($B$1:$B$6)</formula2></dataValidation></dataValidations>'), /(?:<formula\d>|<dataValidation [^>]*sqref=")([^<"]*)/g],
    'sparklines with dates': [three({}, `<extLst><ext xmlns:x14="${X14}" uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups xmlns:xm="${XM}"><x14:sparklineGroup dateAxis="1"><xm:f>S!C1:C6</xm:f><x14:sparklines><x14:sparkline><xm:f>S!B1:B6</xm:f><xm:sqref>K1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`), /(dateAxis="1"|<xm:f>[^<]*|<xm:sqref>[^<]*)/g],
  }
  const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const rels = (type: string, to: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/${type}" Target="${to}"/></Relationships>`
  const ser = (i: number, f: string) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:cat><c:numRef><c:f>S!$B$1:$B$6</c:f></c:numRef></c:cat><c:val><c:numRef><c:f>${f}</c:f></c:numRef></c:val></c:ser>`
  // (two series with the same names, which are the values of the first one)
  KINDS['a chart'] = [three({
    types: '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rels('drawing', '../drawings/drawing1.xml'),
      'xl/drawings/_rels/drawing1.xml.rels': rels('chart', '../charts/chart1.xml'),
      'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>14</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>30</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="C"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" xmlns:r="${REL}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
      'xl/charts/chart1.xml': `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>${ser(0, 'S!$B$1:$B$6')}${ser(1, 'S!$C$1:$C$6')}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
    },
  }, '<drawing r:id="rId1"/>'), /<c:f>([^<]*)/g]
  for (const [kind, [spec, what]] of Object.entries(KINDS))
    test(`${kind}: Undo gives back what the cut changed, also when somebody else's cut has changed the rest of it since`, async () => {
      const file = await book(spec)
      const said = async (r: Awaited<ReturnType<typeof room>>) => {
        await r.settle()
        const digests = await Promise.all(r.copies.map((c) => c.client.direct('collab.digest')))
        expect(digests[1]).toEqual(digests[0])
        const all = await Promise.all(r.copies.map(async ({ client }) => {
          const z = await unzip(await client.call('save'))
          const text = (await Promise.all(['xl/workbook.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', ...(kind === 'a chart' ? ['xl/charts/chart1.xml'] : [])].map((p) => z.text(p)))).join('')
          // (and what the formula on the other sheet gives)
          return [...text.matchAll(what), ...(await z.text('xl/worksheets/sheet2.xml')).matchAll(/<v>([^<]*)/g)].map((m) => m[1])
        }))
        expect(all[1]).toEqual(all[0])
        return all[0]
      }
      // (a cut put over the end of what is read, all of it cut and moved, and the dates of the sparklines gone)
      for (const [mine, theirs] of [[['D5:D6', 'B5'], ['D1:D2', 'C1']], [['B1:B6', 'B10'], ['C1:C6', 'C10']], [['D5:D6', 'B5'], ['D1:D2', 'B1']], [['D5', 'B6'], ['E1:E6', 'C1']]] as [string, string][][]) {
        const alone = await room(file, 2)
        await cutIn(alone.copies[1].client, ...theirs)
        const want = await said(alone)
        expect(want.join()).toMatch(/B\$?1:.*B\$?6|B\$?3:|B\$?5:/)
        alone.close()
        const r = await room(file, 2)
        const [a, b] = r.copies.map((c) => c.client)
        await cutIn(a, ...mine)
        await r.settle()
        await cutIn(b, ...theirs)
        const both = await said(r)
        await a.call('xlsx.undo')
        expect(await said(r)).toEqual(want)
        await a.call('xlsx.redo')
        expect(await said(r)).toEqual(both)
        // (sent at the same time: the same)
        await Promise.all([a.call('xlsx.undo'), b.call('xlsx.undo')])
        await said(r)
        r.close()
      }
      // all of it taken back, in whatever order: it is as it was (two cuts at the two ends of one range, three on one, two
      // ranges moved as a whole)
      const orders: number[][] = [[0, 1], [1, 0], [0, 1, 2], [2, 1, 0], [1, 0, 2], [1, 2, 0], [2, 0, 1], [0, 2, 1]]
      for (const cuts of [[['D1', 'B6'], ['D2', 'B1']], [['D1:D2', 'B5'], ['D3', 'B1']], [['D1', 'B1'], ['D2', 'B6'], ['D3', 'C1']], [['D1:D2', 'B5'], ['D3', 'C6'], ['D4', 'B1']], [['B1:B6', 'I10'], ['C1:C6', 'J10']]] as [string, string][][])
        for (const order of orders.filter((o) => o.length === cuts.length)) {
          const r = await room(file, cuts.length)
          const first = await said(r)
          for (const [i, c] of cuts.entries()) {
            await cutIn(r.copies[i].client, ...c)
            await r.settle()
          }
          for (const i of order) {
            await r.copies[i].client.call('xlsx.undo')
            await r.settle()
          }
          expect([cuts, order, await said(r)]).toEqual([cuts, order, first])
          r.close()
        }
    })

  test('a sparkline whose cell was pasted over comes back with Undo, also when somebody else has changed the others since', async () => {
    const line = (f: string, cell: string) => `<x14:sparkline><xm:f>S!${f}</xm:f><xm:sqref>${cell}</xm:sqref></x14:sparkline>`
    const group = (...lines: string[]) => `<x14:sparklineGroup dateAxis="1"><xm:f>S!C1:C6</xm:f><x14:sparklines>${lines.join('')}</x14:sparklines></x14:sparklineGroup>`
    const ext = (...groups: string[]) => `<extLst><ext xmlns:x14="${X14}" uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups xmlns:xm="${XM}">${groups.join('')}</x14:sparklineGroups></ext></extLst>`
    const file = await book(three({}, ext(group(line('B1:B6', 'K1'), line('D1:D6', 'K2'), line('C1:C6', 'K3')), group(line('B1:B6', 'L2')))))
    const r = await room(file, 2)
    const [a, b] = r.copies.map((c) => c.client)
    const said = async () => {
      await r.settle()
      const all = await Promise.all(r.copies.map(async ({ client }) => [...(await (await unzip(await client.call('save'))).text('xl/worksheets/sheet1.xml')).matchAll(/<xm:(?:f|sqref)>([^<]*)|<\/x14:sparklineGroup>/g)].map((m) => m[1]?.replace('S!', '') ?? '/').join(' ')))
      expect(all[1]).toBe(all[0])
      return all[0]
    }
    // (K2, and L2 with its whole group)
    await cutIn(a, 'E1:F1', 'K2')
    expect(await said()).toBe('C1:C6 B1:B6 K1 C1:C6 K3 /')
    await cutIn(b, 'D1:D2', 'C1')
    const both = 'C3:C6 B1:B6 K1 C3:C6 K3 /'
    expect(await said()).toBe(both)
    await a.call('xlsx.undo')
    // (the group that was gone is as it was before the first cut: it was not there to follow the other one)
    expect(await said()).toBe('C3:C6 B1:B6 K1 D1:D6 K2 C3:C6 K3 / C1:C6 B1:B6 L2 /')
    await a.call('xlsx.redo')
    expect(await said()).toBe(both)
    const digests = await Promise.all(r.copies.map((c) => c.client.direct('collab.digest')))
    expect(digests[1]).toEqual(digests[0])
    r.close()
  })

  test("a table's column that is worked out: the rows added by the other person after the cut, and Undo", async () => {
    const r = await room(await tableOf('A2*2'), 2)
    const [a, b] = r.copies.map((c) => c.client)
    await cutIn(a, 'D1', 'A2')
    await r.settle()
    await b.call('xlsx.set', 0, [{ ...at('A5'), input: '7' }], { grow: true })
    await r.settle()
    const said = async () => Promise.all(r.copies.map(async ({ client }) => {
      const z = await unzip(await client.call('save'))
      const table = await z.text('xl/tables/table1.xml')
      return [...(await z.text('xl/worksheets/sheet1.xml')).matchAll(/<f>([^<]*)/g), ...table.matchAll(/<calculatedColumnFormula>([^<]*)/g), ...table.matchAll(/<table [^>]* ref="([^"]*)/g)].map((m) => m[1])
    }))
    const cutIt = ['#REF!*2', 'A3*2', 'A4*2', 'A5*2', 'A2*2', 'A1:B5']
    expect(await said()).toEqual([cutIt, cutIt])
    await a.call('xlsx.undo')
    await r.settle()
    const back = ['A2*2', ...cutIt.slice(1)]
    expect(await said()).toEqual([back, back])
    const digests = await Promise.all(r.copies.map((c) => c.client.direct('collab.digest')))
    expect(digests[1]).toEqual(digests[0])
    r.close()
  })

  test('random edits of three people at once: every copy ends alike', async () => {
    const rounds = Number(process.env.OE_ROUNDS ?? 6)
    for (let seed = 1; seed <= rounds; seed++) {
      let s = seed * 977
      const pick = (n: number) => {
        s = (s + 0x6d2b79f5) | 0
        let t = Math.imul(s ^ (s >>> 15), 1 | s)
        t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
        return ((t ^ (t >>> 14)) >>> 0) % n
      }
      const r = await room(await book(six({ names: '<definedName name="All">S!$B$1:$B$6</definedName>' })), 3)
      const under: Promise<unknown>[] = []
      for (let i = 0; i < 14; i++) {
        const c = r.copies[pick(3)].client
        const how = pick(9)
        const row = 1 + pick(7)
        const run =
          how < 4 ? cutIn(c, `${'ABB'[pick(3)]}${row}:B${row + pick(3)}`, `${'ABBB'[pick(4)]}${1 + pick(8)}`)
          : how === 4 ? c.call('xlsx.sheetOp', 0, { op: pick(2) ? 'insertRows' : 'deleteRows', at: pick(8), n: 1 })
          : how === 5 ? c.call('xlsx.set', pick(2), [{ r: pick(6), c: 5 + pick(2), input: `=SUM(S!B${1 + pick(3)}:B${4 + pick(4)})+S!B${1 + pick(8)}` }])
          : how === 6 ? c.call('xlsx.redo')
          : c.call('xlsx.undo')
        const done = Promise.resolve(run).catch(() => undefined)
        under.push(done)
        if (pick(3)) await done
        if (!pick(3)) await r.settle()
      }
      try {
        await Promise.all(under)
        await r.same()
      } catch (e) {
        console.log('seed', seed)
        throw e
      }
      r.close()
    }
  }, 600_000)
})
