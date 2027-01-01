/**
 * A table copied and pasted in one document, whole or in part: it is like the one it was copied from, with its style, its
 * place on the line, its rows (height, repeated at the top of a page, kept whole, short, hidden) and what its cells say.
 * (As Word has it: read from files it saved after the same copies.)
 */
import { describe, expect, test } from 'bun:test'
import { columnWidths } from '../src/core/docx/table-fit'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import type { Sel } from '../src/react/edit/rich'
import { Rng } from './collab-fuzz-lib'
import { bareDocx, para } from './docx-builder'
import { cellRoom } from './docx-cell-paste'
import { caret, load, looks, tableAt, textOf } from './docx-table-harness'

const BLUE = `<w:style w:type="table" w:styleId="Blue"><w:name w:val="Blue Table"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8" w:color="4472C4"/><w:insideH w:val="single" w:sz="4" w:color="4472C4"/></w:tblBorders></w:tblPr><w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="4472C4"/></w:tcPr></w:tblStylePr><w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/></w:tcPr></w:tblStylePr></w:style>`
const LOOK = '<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>'
const STYLED = `<w:tblStyle w:val="Blue"/><w:tblW w:w="4500" w:type="dxa"/><w:jc w:val="center"/>${LOOK}`
const cell = (t: string, pr = '') => `<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/>${pr}</w:tcPr>${para(t)}</w:tc>`
const row = (cells: string[], pr = '') => `<w:tr>${pr ? `<w:trPr>${pr}</w:trPr>` : ''}${cells.join('')}</w:tr>`
const table = (pr: string, rows: string[], cols = 3) => `<w:tbl><w:tblPr>${pr}</w:tblPr><w:tblGrid>${'<w:gridCol w:w="1500"/>'.repeat(cols)}</w:tblGrid>${rows.join('')}</w:tbl>`
const abc = (n: number, pr = '') => row(['a', 'b', 'c'].map((x) => cell(x + n)), pr)
const ROWS = [
  abc(1, '<w:cantSplit/><w:trHeight w:val="700" w:hRule="exact"/><w:tblHeader/>'),
  row([cell('b2'), cell('c2')], '<w:gridBefore w:val="1"/><w:wBefore w:w="1500" w:type="dxa"/><w:trHeight w:val="900"/>'),
  row([cell('a3', '<w:textDirection w:val="btLr"/>'), cell('b3', '<w:tcMar><w:left w:w="400" w:type="dxa"/></w:tcMar><w:noWrap/><w:vAlign w:val="bottom"/>')], '<w:gridAfter w:val="1"/><w:wAfter w:w="1500" w:type="dxa"/>'),
  abc(4, '<w:hidden/>'),
  abc(5),
]
/** a paragraph, the table, paragraphs: what is copied is pasted at the start of `dest` */
const file = (t: string, parts = {}) => bareDocx(`${para('above')}${t}${para('below')}${para('dest')}${para('end')}`, { styles: BLUE, ...parts })

const board = () => {
  const held = new Map<string, string>()
  return { files: [], getData: (k: string) => held.get(k) ?? '', setData: (k: string, v: string) => void held.set(k, v) } as unknown as DataTransfer
}
type Doc = Awaited<ReturnType<typeof load>>
const WHOLE: Sel = { a: { pa: '0', o: 0 }, f: { pa: '2', o: 5 } }
const destOf = (blocks: Block[]) => caret(String(blocks.findIndex((b) => textOf(b).endsWith('dest'))))
const copied = async (d: Doc, sel: Sel = WHOLE, cut = false) => {
  const data = board()
  expect(d.ed.copy(sel, data, cut)).toBe(true)
  await d.settle()
  return async () => {
    d.ed.pasteRich(destOf(d.blocks), data)
    await d.settle()
  }
}
/** all that a page shows of a table, and that decides how it is laid out */
const shown = (t: Table) => ({
  cols: t.cols, align: t.align, indL: t.indL, bidi: t.bidi, fl: t.fl,
  rows: t.rows.map((r) => ({ h: r.h, exact: !!r.exact, header: !!r.header, hidden: !!r.hidden, whole: !!r.cantSplit, before: r.before ?? 0, tc: r.tc?.k, cells: r.cells.map((c) => [c.colSpan, c.rowSpan, c.turn, c.cross, c.tc?.k]) })),
  cells: looks(t),
})
const tables = (blocks: Block[]) => blocks.filter((b): b is Table => b.t === 'tbl')
/** the pages show what the saved file shows */
async function asSaved(d: Doc) {
  const re = await d.reopen()
  expect(tables(re.blocks).map(shown)).toEqual(tables(d.blocks).map(shown))
  expect(re.blocks.map(textOf)).toEqual(d.blocks.map(textOf))
  re.close()
}
const second = (xml: string) => xml.slice(xml.indexOf('<w:tbl>', xml.indexOf('</w:tbl>')), xml.lastIndexOf('</w:tbl>'))

describe('a whole table', () => {
  test('its style, its place, its rows and its cells are those of the one copied', async () => {
    const d = await load(await file(table(STYLED, ROWS)))
    await (await copied(d))()
    const [a, b] = tables(d.blocks)
    expect(shown(b)).toEqual(shown(a))
    await asSaved(d)
    const xml = await d.xml()
    const first = xml.slice(xml.indexOf('<w:tbl>'), xml.indexOf('</w:tbl>'))
    const plain = (x: string) => x.replace(/ xml:space="preserve"/g, '')
    expect(plain(second(xml))).toBe(plain(first))
    d.ed.undo()
    await d.settle()
    expect(tables(d.blocks).length).toBe(1)
    d.ed.redo()
    await d.settle()
    expect(shown(tables(d.blocks)[1])).toEqual(shown(a))
    await asSaved(d)
    d.close()
  })

  test('one without lines gets none', async () => {
    const d = await load(await file(table('<w:tblW w:w="0" w:type="auto"/>', [abc(1), abc(2)])))
    await (await copied(d))()
    expect(second(await d.xml())).not.toMatch(/w:val="single"|w:shd|w:vAlign/)
    expect(tables(d.blocks)[1].rows.flatMap((r) => r.cells.flatMap((c) => Object.values(c.borders)))).toEqual([])
    await asSaved(d)
    d.close()
  })

  test('one the text goes round, a right-to-left one, one as wide as the page', async () => {
    for (const pr of [
      '<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpXSpec="right" w:tblpY="200"/><w:tblW w:w="0" w:type="auto"/>',
      '<w:bidiVisual/><w:tblW w:w="0" w:type="auto"/><w:tblInd w:w="300" w:type="dxa"/>',
      '<w:tblW w:w="5000" w:type="pct"/><w:tblCellSpacing w:w="40" w:type="dxa"/>',
    ]) {
      const d = await load(await file(table(pr, [abc(1), abc(2)])))
      await (await copied(d))()
      const [a, b] = tables(d.blocks)
      expect(shown(b)).toEqual(shown(a))
      expect(second(await d.xml())).toContain(pr)
      await asSaved(d)
      d.close()
    }
  })

  test('with what was changed in it here: a color, lines, a row and a column put in or taken out', async () => {
    const d = await load(await file(table(STYLED, ROWS)))
    const inCell = (pa: string) => ((d.ed as any).input.sel = () => caret(pa))
    inCell('1.1.0.0')
    d.ed.setCellShade('#ffff00')
    await d.settle()
    inCell('1.0.0.0')
    d.ed.tableOp('rowBelow')
    await d.settle()
    inCell('1.0.2.0')
    d.ed.tableOp('colRight')
    await d.settle()
    inCell('1.5.0.0')
    d.ed.tableOp('delRow')
    await d.settle()
    await (await copied(d))()
    const [a, b] = tables(d.blocks)
    expect(a.cols.length).toBe(4)
    expect(shown(b)).toEqual(shown(a))
    expect(b.rows[2].cells[0].shd).toBe('#ffff00')
    await asSaved(d)
    d.close()
  })

  test('a copy of a copy; the first one deleted; cut and pasted twice', async () => {
    const d = await load(await file(table(STYLED, ROWS)))
    const was = shown(tables(d.blocks)[0])
    const again = await copied(d, WHOLE, true)
    expect(tables(d.blocks).length).toBe(0)
    await again()
    await again()
    expect(tables(d.blocks).map(shown)).toEqual([was, was])
    await asSaved(d)
    const at = d.blocks.findIndex((b) => b.t === 'tbl' && b.item === undefined)
    await (await copied(d, { a: { pa: `${at}.0.0.0`, o: 0 }, f: { pa: `${at}.4.2.0`, o: 2 } }))()
    expect(tables(d.blocks).length).toBe(3)
    // (of cells selected as cells, the hidden ones are not in the copy)
    expect(shown(tables(d.blocks)[2]).rows).toEqual(was.rows.filter((r) => !r.hidden))
    await asSaved(d)
    d.close()
  })

  test('the bookmarks, the controls and the tracked changes of the one copied are not in the copy', async () => {
    const by = 'w:author="Ann" w:date="2026-01-01T00:00:00Z"'
    const put = row([cell('a2', `<w:tcPrChange w:id="31" ${by}><w:tcPr/></w:tcPrChange>`), cell('b2'), cell('c2')], `<w:ins w:id="32" ${by}/>`)
    const held = `<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${abc(3)}</w:sdtContent></w:sdt><w:bookmarkStart w:id="7" w:name="here"/><w:bookmarkEnd w:id="7"/>`
    const t = table(`<w:tblW w:w="0" w:type="auto"/><w:tblPrChange w:id="33" ${by}><w:tblPr/></w:tblPrChange>`, [abc(1), put, held]).replace('</w:tblGrid>', `<w:tblGridChange w:id="34"><w:tblGrid/></w:tblGridChange></w:tblGrid>`)
    const d = await load(await file(t))
    await (await copied(d))()
    const xml = second(await d.xml())
    expect(xml).not.toMatch(/Change|bookmark|w:sdt|<w:ins/)
    expect(xml).toContain('a2')
    await asSaved(d)
    d.close()
  })

  test('with Track changes on: its rows are marked as put in, and go on Reject', async () => {
    const d = await load(await file(table(STYLED, ROWS)))
    d.ed.author = () => 'Bob'
    const put = await copied(d)
    d.ed.setTracking(true)
    await put()
    const [a, b] = tables(d.blocks)
    expect(b.rows.map((r) => [r.tc?.k, r.h, r.header])).toEqual(a.rows.map((r) => ['ins', r.h, r.header]))
    await asSaved(d)
    await d.ed.reviewAll(true)
    await d.settle()
    expect(shown(tables(d.blocks)[1])).toEqual(shown(tables(d.blocks)[0]))
    await asSaved(d)
    d.close()
  })

  test('cut and pasted twice with Track changes off: a row that was put in as a change is one still, in both', async () => {
    const by = 'w:author="Ann" w:date="2026-01-01T00:00:00Z"'
    const d = await load(await file(table('<w:tblW w:w="0" w:type="auto"/>', [abc(1), abc(2, `<w:ins w:id="32" ${by}/>`)])))
    const put = await copied(d, WHOLE, true)
    await put()
    await put()
    expect(tables(d.blocks).map((t) => t.rows.map((r) => r.tc?.k))).toEqual([[undefined, 'ins'], [undefined, 'ins']])
    await asSaved(d)
    d.close()
  })

  test('a table in a control that declares its names', async () => {
    const t = table(`<w:tblW w:w="0" w:type="auto"/>`, [`<w:tr x:mark="1">${cell('a1')}${cell('b1')}${cell('c1')}</w:tr>`])
    const d = await load(await file(`<w:sdt xmlns:x="urn:x"><w:sdtPr/><w:sdtContent>${t}</w:sdtContent></w:sdt>`))
    await (await copied(d))()
    // (the copy stands outside the control, and says itself what it uses)
    expect((await d.xml()).split('</w:tbl>')[1]).toContain('<w:tbl xmlns:x="urn:x">')
    await asSaved(d)
    d.close()
  })
})

describe('a part of a table', () => {
  test('its last rows: the first of them looks as a first row, and the heights are theirs', async () => {
    const d = await load(await file(table(STYLED, ROWS)))
    await (await copied(d, { a: { pa: '1.1.0.0', o: 0 }, f: { pa: '2', o: 5 } }))()
    const b = tables(d.blocks)[1]
    expect(b.rows.map((r) => [r.h, r.before ?? 0])).toEqual([[45, 1], [undefined, 0], [undefined, 0]])
    expect(b.rows[0].cells.map((c) => c.shd)).toEqual(['#4472c4', '#4472c4'])
    await asSaved(d)
    d.close()
  })

  test('two of its columns: as wide as they were, the table too; a row that began at the first of them is whole', async () => {
    const d = await load(await file(table(STYLED, ROWS)))
    await (await copied(d, { a: { pa: '1.0.1.0', o: 0 }, f: { pa: '1.1.1.0', o: 2 } }))()
    const b = tables(d.blocks)[1]
    expect(looks(b).map((r) => r.map((c) => c.text))).toEqual([['b1', 'c1'], ['b2', 'c2']])
    expect([b.cols, b.rows[1].before ?? 0, b.rows[0].header]).toEqual([[75, 75], 0, true])
    const xml = second(await d.xml())
    expect(xml).toContain('<w:tblW w:w="3000" w:type="dxa"/>')
    expect(xml).not.toContain('gridBefore')
    await asSaved(d)
    d.close()
  })
})

test('one whose cells say other widths than its columns: the copy is as wide as it, whole or in part, and in the file', async () => {
  const wide = (n: number) => row([3000, 800, 2200].map((w, i) => cell(`${'abc'[i]}${n}`).replace('w:w="1500"', `w:w="${w}"`)))
  for (const pr of ['<w:tblW w:w="0" w:type="auto"/>', '<w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/>', '<w:tblW w:w="5000" w:type="pct"/>'])
    for (const [sel, n] of [[WHOLE, 3], [{ a: { pa: '1.0.0.0', o: 0 }, f: { pa: '1.1.1.0', o: 2 } }, 2]] as const) {
      const d = await load(await file(table(pr, [wide(1), wide(2)])))
      await (await copied(d, sel))()
      const widths = (blocks: Block[]) => tables(blocks).map((t) => columnWidths(t, 468).map(Math.round))
      const [a, b] = widths(d.blocks)
      if (pr.includes('fixed')) expect(a).toEqual([150, 40, 110])
      expect(b).toEqual(a.slice(0, n))
      const re = await d.reopen()
      expect(widths(re.blocks)).toEqual([a, b])
      re.close()
      d.close()
    }
})

describe('cells of a table, pasted as a table', () => {
  const CELLS: Sel = { a: { pa: '1.0.0.0', o: 0 }, f: { pa: '1.1.1.0', o: 2 } }
  test('stand as the table did: indented, at the right, right to left, with text around them', async () => {
    for (const pr of [
      '<w:tblW w:w="0" w:type="auto"/><w:tblInd w:w="600" w:type="dxa"/>',
      '<w:tblW w:w="0" w:type="auto"/><w:jc w:val="right"/>',
      '<w:bidiVisual/><w:tblW w:w="0" w:type="auto"/>',
      '<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpXSpec="right" w:tblpY="200"/><w:tblW w:w="0" w:type="auto"/>',
    ]) {
      const d = await load(await file(table(pr, [abc(1), abc(2)])))
      await (await copied(d, CELLS))()
      const [{ cols: _, rows: _r, cells: _c, ...a }, b] = tables(d.blocks).map(shown)
      expect(b).toMatchObject(a)
      expect(b.cols.length).toBe(2)
      await asSaved(d)
      d.close()
    }
  })

  test('a hidden row that a merged cell beside them keeps on the page is on it in the copy too', async () => {
    const over = (t: string, go = '') => cell(t, `<w:vMerge${go}/>`)
    const d = await load(await file(table('<w:tblW w:w="0" w:type="auto"/>', [row([cell('a1'), cell('b1'), over('c1', ' w:val="restart"')], '<w:hidden/>'), row([cell('a2'), cell('b2'), over('')])])))
    await (await copied(d, CELLS))()
    expect(tables(d.blocks)[1].rows.map((r) => [!!r.hidden, r.cells.length])).toEqual([[false, 2], [false, 2]])
    expect(second(await d.xml())).not.toContain('w:hidden')
    await asSaved(d)
    d.close()
  })
})

test('a column with a row that has no cell there, put over cells: each in the row it was in', async () => {
  const other = table('<w:tblW w:w="0" w:type="auto"/>', [1, 2, 3, 4].map((n) => row(['x', 'y', 'z'].map((x) => cell(x + n)))))
  const d = await load(await file(table(STYLED, [abc(1), ROWS[1], abc(3)]) + para('between') + other))
  const data = board()
  d.ed.copy({ a: { pa: '1.0.0.0', o: 0 }, f: { pa: '1.2.0.0', o: 2 } }, data, false)
  const at = caret('3.0.1.0')
  ;(d.ed as any).input.sel = () => at
  d.ed.pasteRich(at, data)
  for (let i = 0; i < 3; i++) await d.settle().then(() => Bun.sleep(0))
  expect(looks(tables(d.blocks)[1]).map((r) => r.map((c) => c.text))).toEqual([['x1', 'a1', 'z1'], ['x2', 'y2', 'z2'], ['x3', 'a3', 'z3'], ['x4', 'y4', 'z4']])
  await asSaved(d)
  d.close()
})

test('a column of a table with a row that has no cell there: that row is not in the copy', async () => {
  const d = await load(await file(table(STYLED, [abc(1), ROWS[1], abc(3)])))
  await (await copied(d, { a: { pa: '1.0.0.0', o: 0 }, f: { pa: '1.2.0.0', o: 2 } }))()
  expect(looks(tables(d.blocks)[1]).map((r) => r.map((c) => c.text))).toEqual([['a1'], ['a3']])
  expect(await d.xml()).not.toMatch(/<w:tr>(<w:trPr>((?!<w:tc>).)*)?<\/w:tr>/)
  await asSaved(d)
  d.close()
  // (one that a merged cell goes through has one)
  const over = (t: string, go = '') => cell(t, `<w:vMerge${go}/>`)
  const e = await load(await file(table(STYLED, [row([over('a1', ' w:val="restart"'), cell('b1')]), row([over(''), cell('b2')]), row([cell('a3'), cell('b3')])], 2)))
  await (await copied(e, { a: { pa: '1.0.0.0', o: 0 }, f: { pa: '1.2.0.0', o: 2 } }))()
  expect(tables(e.blocks)[1].rows.map((r) => r.cells.map((c) => c.rowSpan))).toEqual([[2], [], [1]])
  await asSaved(e)
  e.close()
})

test('made-up tables, changed here and copied whole or in part: the page shows what is saved', async () => {
  for (let seed = 1; seed <= Number(process.env.SEEDS ?? 25); seed++) {
    const rng = new Rng(seed * 977)
    const pick = <T,>(list: T[]) => list[rng.int(list.length)]
    const rows = Array.from({ length: 2 + rng.int(4) }, (_, i) => {
      const pr = pick(['', '', '<w:tblHeader/>', '<w:trHeight w:val="600"/>', '<w:hidden/>', '<w:cantSplit/>', '<w:gridBefore w:val="1"/>', '<w:gridAfter w:val="1"/>'])
      const short = pr.includes('grid')
      const wide = !short && rng.int(4) === 0
      const own = () => pick(['', '', '<w:shd w:val="clear" w:color="auto" w:fill="FFCC00"/>', '<w:vAlign w:val="center"/>', '<w:tcBorders><w:bottom w:val="double" w:sz="6" w:color="00AA00"/></w:tcBorders>'])
      return row(short ? [cell(`a${i}`, own()), cell(`b${i}`, own())] : wide ? [cell(`a${i}`, `<w:gridSpan w:val="2"/>${own()}`), cell(`c${i}`, own())] : ['a', 'b', 'c'].map((x) => cell(x + i, own())), pr)
    })
    const d = await load(await file(table(pick([STYLED, '<w:tblW w:w="0" w:type="auto"/>', '<w:tblStyle w:val="Blue"/><w:tblW w:w="5000" w:type="pct"/>']), rows)))
    const spot = (bi: number) => {
      const t = d.blocks[bi] as Table
      const ri = rng.int(t.rows.length)
      return `${bi}.${ri}.${rng.int(t.rows[ri].cells.length)}.0`
    }
    for (let n = 0; n < 3; n++) {
      const at = d.blocks.findIndex((b) => b.t === 'tbl')
      const where = caret(spot(at))
      ;(d.ed as any).input.sel = () => where
      const op = rng.int(4)
      if (op === 0) d.ed.tableOp(pick(['rowAbove', 'rowBelow', 'colLeft', 'colRight']))
      else if (op === 1 && (d.blocks[at] as Table).rows.length > 2) d.ed.tableOp('delRow')
      else if (op === 2) d.ed.setCellShade('#00ffff')
      await d.settle()
      const last = tables(d.blocks).length - 1
      const bi = d.blocks.indexOf(tables(d.blocks)[rng.int(last + 1)])
      const [a, f] = [spot(bi), spot(bi)]
      const sel: Sel = pick([{ a: { pa: a, o: 0 }, f: { pa: f, o: 0 } }, { a: { pa: String(bi - 1), o: 0 }, f: { pa: a, o: 0 } }, { a: { pa: String(bi - 1), o: 0 }, f: { pa: String(bi + 1), o: 1 } }])
      const data = board()
      if (a === f || !d.ed.copy(sel, data, false)) continue
      d.ed.pasteRich(destOf(d.blocks), data)
      await d.settle()
    }
    try {
      await asSaved(d)
    } catch (e) {
      throw new Error(`seed ${seed}: ${(e as Error).message}`)
    }
    d.close()
  }
}, 60000)

test('in a room all have it, one who joins from a snapshot too, and go on with it', async () => {
  const room = await cellRoom(['Ann', 'Bob'], file(table(STYLED, ROWS)))
  const [ann, bob] = room.copies
  const data = board()
  ann.ed.copy(WHOLE, data, false)
  ann.ed.pasteRich(destOf(ann.st.blocks), data)
  await room.same()
  const [a, b] = tables(bob.st.blocks)
  expect(shown(b)).toEqual(shown(a))
  // (one puts a row in the copy while the other deletes the one it was copied from)
  const at = bob.st.blocks.indexOf(b)
  bob.ed.input.sel = () => caret(`${at}.0.0.0`)
  bob.ed.tableOp('rowBelow')
  ann.ed.input.sel = () => caret('1.0.0.0')
  ann.ed.tableOp('delTable')
  await room.same()
  await room.enter('Cyd', true)
  await room.same()
  const left = tables(room.copies[2].st.blocks)
  expect(left.length).toBe(1)
  expect(left[0].rows.map((r) => [r.h, !!r.header])).toEqual([[35, true], [35, false], [45, false], [undefined, false], [undefined, false], [undefined, false]])
  const cell = tableAt(room.copies[2].st.blocks).rows[2].cells[0].blocks[0] as Paragraph
  expect(textOf(cell)).toBe('b2')
  room.copies[2].ed.undo()
  await room.same()
  room.close()
})
