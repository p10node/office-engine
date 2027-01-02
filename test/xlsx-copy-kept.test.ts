/** cells copied are carried through changes of the workbook (#705), and told on the clipboard by their id (#706) */
import { describe, expect, test } from 'bun:test'
import { book, openBook } from './xlsx-builder'
import { carryCut, copiedBlock, cutEdited, pasteCopy, type CutChange, type PendingCut } from '../src/core/xlsx/clip'
import { moveRefsInFormula, shiftFormula } from '../src/core/xlsx/formula'
import type { ClipCell, Range, XlsxClip, XlsxEditResult } from '../src/core/xlsx/types'
import { copyHtml, copyIdOf, copyMark, holdsCopy } from '../src/react/xlsx/html'

const f = (x: string): ClipCell => [0, 0, 0, x]
/** cells copied from the sheet `S` with their top left at (r0, c0) */
const copied = (formulas: string[][], r0 = 0, c0 = 0, rows?: number[]) =>
  copiedBlock({ text: '', sheet: 's1', range: { r0, c0, r1: r0 + formulas.length - 1, c1: c0 + formulas[0].length - 1 }, cells: formulas.map((row) => row.map(f)), ...(rows ? { rows } : {}) }, 'S')
const names = (path: string) => ({ s1: 'S', s2: 'Other' })[path]
const carry = (c: PendingCut, ...changes: CutChange[]) => changes.reduce((x, ch) => carryCut(x, ch, names), c)
const formulas = (c: PendingCut) => pasteCopy(c).cells.map((row) => row.map((x) => x![3]))
const at = (c: PendingCut) => ({ sheet: c.sheet, rows: c.lines!.rows, cols: c.lines!.cols })
const rowsIn = (at: number, n: number, sheet = 's1'): CutChange => ({ kind: 'shift', sheet, axis: 'row', at, n })
const colsIn = (at: number, n: number): CutChange => ({ kind: 'shift', sheet: 's1', axis: 'col', at, n })
const move = (range: Range, dr: number, dc: number, to = 's1'): CutChange => ({ kind: 'move', from: 's1', to, range, dr, dc })

describe('cells copied, then the sheet changed', () => {
  test('rows put in above, and on another sheet they read', () => {
    const c = carry(copied([['B1/$A$5+Other!A3']], 5), rowsIn(0, 1), rowsIn(0, 2, 's2'))
    expect(at(c)).toEqual({ sheet: 's1', rows: [6], cols: [0] })
    expect(formulas(c)).toEqual([['B2/$A$6+Other!A5']])
  })

  test('rows put in among them: each line where its cells are now', () => {
    const c = carry(copied([['B1*$D$6'], ['B2*$D$6'], ['B3*$D$6']]), rowsIn(1, 1))
    expect(at(c).rows).toEqual([0, 2, 3])
    expect(formulas(c)).toEqual([['B1*$D$7'], ['B3*$D$7'], ['B4*$D$7']])
  })

  test('columns put in among them: pasted, each formula is moved from its own column', () => {
    const c = carry(copied([['A9', 'B9', '$C9']]), colsIn(1, 2))
    expect(at(c).cols).toEqual([0, 3, 4])
    const paste = pasteCopy(c)
    // (a paste moves them from column `c0 + j`: by two more for the columns that did not move away from the first)
    expect(paste.c0).toBe(2)
    expect(paste.cells.map((r) => r.map((x) => x![3]))).toEqual([['C9', 'D9', '$E9']])
  })

  test('copied rows deleted: pasted as they were, the fixed references still following', () => {
    const before = copied([['B2+$A$1+$A$20+A$3'], ['B3+$A$20']], 1)
    const c = carry(before, rowsIn(1, -1))
    expect(at(c).rows).toEqual([1, 1])
    expect([...c.lines!.lostRows!]).toEqual([0])
    expect(formulas(c)).toEqual([['B2+$A$1+$A$19+A$2'], ['B2+$A$19']])
    // and again later: a row deleted then is not moved, a fixed cell deleted is #REF!
    expect(formulas(carry(c, rowsIn(0, 1)))).toEqual([['B2+$A$2+$A$20+A$3'], ['B3+$A$20']])
    expect(formulas(carry(c, rowsIn(18, -1)))[0]).toEqual(['B2+$A$1+#REF!+A$2'])
  })

  test('moved as a whole, to another sheet too: the copy is of the cells where they are', () => {
    const c = carry(copied([['B1+$A$1']]), move({ r0: 0, c0: 0, r1: 0, c1: 0 }, 4, 2, 's2'))
    expect(at(c)).toEqual({ sheet: 's2', rows: [4], cols: [2] })
    expect(formulas(c)).toEqual([['S!B1+$C$5']])
  })

  test('moved in part: the cells that stayed read what they read now, the others are pasted as they were', () => {
    const c = carry(copied([['D1'], ['D2']]), move({ r0: 1, c0: 0, r1: 1, c1: 0 }, 5, 0))
    expect(at(c).rows).toEqual([0, 1])
    // (the cells they read moved: the one that stayed follows)
    expect(formulas(carry(c, move({ r0: 0, c0: 3, r1: 1, c1: 3 }, 0, 1)))[0]).toEqual(['E1'])
    expect(formulas(c)).toEqual([['D1'], ['D2']])
  })

  test('sorted: nothing to carry; a sheet renamed or deleted', () => {
    const c = copied([['A1+S!B2+Other!C3']])
    expect(carry(c, { kind: 'sort', sheet: 's1', range: { r0: 0, c0: 0, r1: 9, c1: 9 } })).toBe(c)
    expect(formulas(carry(c, { kind: 'rename', sheet: 's2', was: 'Other', name: 'Data' }))).toEqual([['A1+S!B2+Data!C3']])
    expect(formulas(carry(c, { kind: 'drop', sheet: 's2' }))).toEqual([['A1+S!B2+#REF!']])
    // (its own sheet: a reference without a sheet goes on reading the one it is pasted on)
    const gone = carry(c, { kind: 'drop', sheet: 's1' })
    expect([gone.sheet, ...formulas(gone)[0]]).toEqual(['', 'A1+#REF!+Other!C3'])
  })

  test('an edit of the cells leaves the copy; Undo of a change gives back what it took', () => {
    const sheets = [{ path: 's1', name: 'S' }]
    const res = (x: Partial<XlsxEditResult>): XlsxEditResult => ({ sheet: 0, range: { r0: 0, c0: 0, r1: 0, c1: 0 }, ...x })
    const c = copied([['A5']])
    expect(formulas(cutEdited(c, res({}), sheets))).toEqual([['A5']])
    // (what the copied cell reads is deleted: the cell reads #REF!, and so does its copy, until the delete is undone)
    const del = cutEdited(c, res({ relocated: { kind: 'shift', sheet: 's1', axis: 'row', at: 4, n: -1 } }), sheets)
    expect(formulas(del)).toEqual([['#REF!']])
    expect(formulas(cutEdited(del, res({ undone: true, relocated: { kind: 'shift', sheet: 's1', axis: 'row', at: 4, n: 1 } }), sheets))).toEqual([['A5']])
  })

  test('rows the filter hid were not copied', () => {
    const c = carry(copied([['B1'], ['B4']], 0, 0, [0, 3]), rowsIn(1, 1))
    expect(pasteCopy(c).rows).toEqual([0, 4])
    expect(formulas(c)).toEqual([['B1'], ['B5']])
  })
})

test('only the fixed rows and columns follow, when asked', () => {
  const del = { axis: 'row', at: 1, delta: -2, fixed: true } as const
  expect(shiftFormula('A2+$A$2+A$2+$A5+$A$5+A1:$A$9+2:3+$2:$3', del)).toBe('A2+#REF!+#REF!+$A5+$A$3+A1:$A$7+2:3+#REF!')
  expect(moveRefsInFormula('A1+$A$1+A$1', { from: 'S', to: 'S', r0: 0, c0: 0, r1: 0, c1: 0, dr: 2, dc: 1, fixed: true }, 'S')).toBe('A1+$B$3+A$3')
})

describe('which copy the clipboard holds', () => {
  const copy = { id: 'a-1', text: '200', marked: true }

  test('by the id; another id is another copy', () => {
    expect(holdsCopy(copy, 'anything', copyHtml('a-1', '200')!)).toBe(true)
    expect(holdsCopy(copy, '200', copyHtml('b-2', '200')!)).toBe(false)
    expect(holdsCopy({ ...copy, text: null }, '', copyMark('a-1'))).toBe(true)
  })

  test('without one: not, where the id was put there and the HTML was looked at', () => {
    expect(holdsCopy(copy, '200', '')).toBe(false)
    expect(holdsCopy(copy, '200', '<b>200</b>')).toBe(false)
  })

  test('else by the text', () => {
    expect(holdsCopy(copy, '200\r\n', undefined)).toBe(true)
    expect(holdsCopy(copy, '201', undefined)).toBe(false)
    expect(holdsCopy({ ...copy, marked: false }, '200', '')).toBe(true)
    expect(holdsCopy({ ...copy, marked: false, text: null }, '', '')).toBe(false)
  })

  const HEAD = '<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta charset="utf-8">'
  test('the HTML: a table of the cells, one cell as words, nothing past what a table is written for', () => {
    expect(copyHtml('x', 'a <b>\t"two\nlines"\n&\t')).toBe(
      `${HEAD}<style>table{mso-displayed-decimal-separator:"\\.";mso-displayed-thousand-separator:"\\,"}</style></head><body><!--StartFragment--><table data-office-engine-copy="x"><tbody><tr><td style="white-space:pre-wrap">a &lt;b&gt;</td><td style="white-space:pre-wrap">two<br style="mso-data-placement:same-cell">lines</td></tr><tr><td style="white-space:pre-wrap">&amp;</td><td style="white-space:pre-wrap"></td></tr></tbody></table><!--EndFragment--></body></html>`,
    )
    expect(copyHtml('x', 'word')).toBe(`${HEAD}</head><body><!--StartFragment--><span data-office-engine-copy="x" style="white-space:pre-wrap;mso-displayed-decimal-separator:&quot;\\.&quot;;mso-displayed-thousand-separator:&quot;\\,&quot;">word</span><!--EndFragment--></body></html>`)
    expect(copyHtml('x', '')).toBeNull()
    expect(copyHtml('x', 'a\n'.repeat(100_001))).toBeNull()
    expect(copyIdOf(copyMark('k9-z'))).toBe('k9-z')
    expect(copyIdOf('<table><td>data</td></table>')).toBeUndefined()
  })
})

test('what a copied cell holds goes through an insert and a rename: a link and its place, rich text, a picture, an array formula of one cell', async () => {
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const RICH = '<r><t xml:space="preserve">Pay </t></r><r><rPr><b/></rPr><t>today</t></r>'
  const o = await openBook(
    await book({
      sheets: [{ name: 'S' }],
      parts: {
        'xl/worksheets/sheet1.xml':
          `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"><sheetData>` +
          `<row r="1"><c r="A1" t="inlineStr"><is><t>out</t></is></c><c r="B1" t="inlineStr"><is>${RICH}</is></c><c r="C1"><f t="array" ref="C1">MAX($F$2:F3*2)</f><v>0</v></c><c r="D1" t="e" vm="1"><v>#VALUE!</v></c><c r="E1" t="inlineStr"><is><t>in</t></is></c></row>` +
          '</sheetData><hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="E1" location="S!G5" display="in"/></hyperlinks></worksheet>',
        'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`,
      },
    }),
  )
  const clip = (await o.engine.call('xlsx.copy', [0, { r0: 0, c0: 0, r1: 0, c1: 4 }])) as XlsxClip
  let copy = copiedBlock(clip, 'S')
  const sheets = [{ path: clip.sheet, name: 'S' }]
  // a row put in above, as the engine does it; then the sheet renamed
  const res = (await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 1 }])) as XlsxEditResult
  copy = cutEdited(copy, res, sheets)
  const renamed = (await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 0, name: 'Data' }])) as XlsxEditResult
  copy = cutEdited(copy, renamed, sheets)
  const pasted = pasteCopy(copy)
  await o.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: { r0: 9, c0: 0, r1: 9, c1: 4 }, cells: pasted.cells, from: { sheet: pasted.sheet, r0: pasted.rows[0], c0: pasted.c0 } }])
  const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
  const cell = (ref: string) => new RegExp(`<c r="${ref}"[^>]*?(?:/>|>.*?</c>)`).exec(xml)![0]
  expect(cell('B10')).toContain(RICH)
  // (from row 2 to row 10: the fixed row followed the insert and stays, the other moved with the cell)
  expect(cell('C10')).toContain('<f t="array" ref="C10">MAX($F$3:F12*2)</f>')
  expect(cell('D10')).toContain('vm="1"')
  expect(xml).toMatch(/<hyperlink ref="A10" r:id="/)
  // the place followed the row and the name, in the copy and in the cell it was copied from
  expect(xml).toMatch(/<hyperlink ref="E10" location="Data!G6"/)
  expect(xml).toMatch(/<hyperlink ref="E2" location="Data!G6"/)
})

test('a copied cell deleted: the place its link names still follows', () => {
  const linked: ClipCell = [0, 0, 0, undefined, undefined, { link: { at: 'S!A20' } }]
  const c = copiedBlock({ text: '', sheet: 's1', range: { r0: 4, c0: 0, r1: 4, c1: 0 }, cells: [[linked]] }, 'S')
  expect(pasteCopy(carry(c, rowsIn(4, -1))).cells[0][0]![5]!.link!.at).toBe('S!A19')
})

test('200,000 rows pasted at once', async () => {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: '<row r="1"><c r="A1"><v>1</v></c></row>' }] }))
  const cells = Array.from({ length: 200_000 }, (_, i): ClipCell[] => [[0, i, 0]])
  const clip = (await o.engine.call('xlsx.copy', [0, { r0: 0, c0: 0, r1: 0, c1: 0 }])) as XlsxClip
  await o.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: { r0: 0, c0: 1, r1: 199_999, c1: 1 }, cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, grow: true }])
  expect((await (await o.save()).text('xl/worksheets/sheet1.xml')).includes('<c r="B200000">')).toBe(true)
}, 60_000)
