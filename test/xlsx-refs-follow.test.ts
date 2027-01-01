/** what reads cells follows them: cut and pasted over, taken into a table, merged, filled, deleted (#1585, #1708, #1531, #1586, #1710, #1712) */
import { describe, expect, test } from 'bun:test'
import type { Range, SheetOp } from '../src/core/xlsx/types'
import { at, book, openBook, rows, type BookSpec, type Opened } from './xlsx-builder'

const open = async (spec: BookSpec) => openBook(await book(spec))
const range = (ref: string): Range => {
  const [a, b = a] = ref.split(':').map(at)
  return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
}
const op = (o: Opened, x: SheetOp, sheet = 0) => o.engine.call('xlsx.sheetOp', [sheet, x])
const undo = (o: Opened) => o.engine.call('xlsx.undo', [])
const redo = (o: Opened) => o.engine.call('xlsx.redo', [])
const shown = (o: Opened, refs: string, sheet = 0) => Promise.all(refs.split(' ').map((x) => o.shown(sheet, at(x).r, at(x).c)))

test('functions of a cell that was deleted show #REF!, and Undo brings their values back', async () => {
  const fs = ['ROW(A9)', 'COLUMN(A9)', 'COUNTBLANK(A9:A9)', 'CELL("row",A9)', 'ROWS(A9:A9)', 'SHEETS(A9)', 'ISFORMULA(A9)']
  const o = await open({ sheets: [{ name: 'S', rows: rows(fs.map((f) => [{ f, v: 0 }])) }] })
  await o.set(0, 'A9', '5')
  await op(o, { op: 'deleteRows', at: 8, n: 1 })
  const refs = fs.map((_, i) => `A${i + 1}`).join(' ')
  expect(await shown(o, refs)).toEqual(fs.map(() => '#REF!'))
  await undo(o)
  expect(await shown(o, refs)).toEqual(['9', '1', '0', '9', '1', '1', 'FALSE'])
})

describe('filled from a cell that shows a result of an array formula', () => {
  const start = async () => {
    const o = await open({ sheets: [{ name: 'S', rows: rows([[10], [20], [30]]) }] })
    await o.set(0, 'C2', '=A1:A3*2')
    expect(await shown(o, 'C2 C3 C4 C5')).toEqual(['20', '40', '60', ''])
    return o
  }

  test('down, right, by the handle: it counts as empty, and the formula stays', async () => {
    const o = await start()
    for (const x of [
      { op: 'fill', range: range('C3:C5'), dir: 'down' },
      { op: 'fill', range: range('C3:C6'), dir: 'down', mode: 'auto', src: range('C3') },
      { op: 'fill', range: range('C3:C6'), dir: 'down', mode: 'series', src: range('C3:C4') },
    ] as SheetOp[]) {
      await op(o, x)
      expect(await shown(o, 'C2 C3 C4 C5 C6')).toEqual(['20', '40', '60', '', ''])
      await undo(o)
      await redo(o)
      expect(await shown(o, 'C2 C3 C4 C5 C6')).toEqual(['20', '40', '60', '', ''])
    }
    await op(o, { op: 'fill', range: range('C3:E3'), dir: 'right' })
    expect(await shown(o, 'C3 D3 E3')).toEqual(['40', '', ''])
    // (across: the results lie in a row)
    await o.set(0, 'G1', '=TRANSPOSE(A1:A3)')
    await op(o, { op: 'fill', range: range('H1:J1'), dir: 'right' })
    await op(o, { op: 'fill', range: range('H1:H3'), dir: 'down' })
    expect(await shown(o, 'G1 H1 I1 J1 H2 H3')).toEqual(['10', '20', '30', '', '', ''])
    // what was in the cells filled goes, as from any empty cell; the format comes
    await o.set(0, 'C6', '7')
    await o.engine.call('xlsx.format', [0, range('C4'), { b: true }])
    await op(o, { op: 'fill', range: range('C4:C6'), dir: 'down' })
    expect(await shown(o, 'C2 C3 C4 C5 C6')).toEqual(['20', '40', '60', '', ''])
    const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
    expect(/<c r="C6" s="[1-9]\d*"\/>/.test(xml)).toBe(true)
  })

  test('the formula with all it fills goes on as itself, one cell of it copied is its value', async () => {
    const o = await start()
    for (let i = 3; i < 6; i++) await o.set(0, `A${i + 1}`, String(10 * (i + 1)))
    await op(o, { op: 'fill', range: range('C2:C7'), dir: 'down', mode: 'auto', src: range('C2:C4') })
    expect([await shown(o, 'C2 C3 C4 C5 C6 C7'), await o.formula(0, 4, 2)]).toEqual([['20', '40', '60', '80', '100', '120'], '=A4:A6*2'])
    // copied without its formula, a result is pasted as the value it is, as before
    const clip = (await o.engine.call('xlsx.copy', [0, range('C3')])) as { cells: unknown[][] }
    expect(clip.cells[0][0]).toEqual([expect.any(Number), 40, 0])
  })
})

describe('cells merged over the results of an array formula', () => {
  const start = async () => {
    const o = await open({ sheets: [{ name: 'S', rows: rows([[10], [20], [30]]) }] })
    await o.set(0, 'C2', '=A1:A3*2')
    await o.set(0, 'E1', '=SUM(C2:C9)')
    expect(await shown(o, 'C2 C3 C4 E1')).toEqual(['20', '40', '60', '120'])
    return o
  }
  const merge = (ref: string): SheetOp => ({ op: 'merge', range: range(ref) })

  test('Undo gives them back, Redo takes them, and what reads them follows', async () => {
    const o = await start()
    // (over the formula, which goes to the first cell; over a result; beside the formula and over a result)
    for (const [ref, now] of [['C1:D2', ['', '', '', '0']], ['C3:D3', ['#SPILL!', '', '', '#SPILL!']], ['B4:C4', ['#SPILL!', '', '', '#SPILL!']]] as const) {
      await op(o, merge(ref))
      expect([ref, await shown(o, 'C2 C3 C4 E1')]).toEqual([ref, [...now]])
      await undo(o)
      expect([ref, await shown(o, 'C2 C3 C4 E1')]).toEqual([ref, ['20', '40', '60', '120']])
      await redo(o)
      expect([ref, await shown(o, 'C2 C3 C4 E1')]).toEqual([ref, [...now]])
      await undo(o)
      expect([ref, await shown(o, 'C2 C3 C4 E1')]).toEqual([ref, ['20', '40', '60', '120']])
    }
  })

  test('Unmerge lets the formula fill again, from the cell it is in now', async () => {
    const o = await start()
    await op(o, merge('C1:D2'))
    expect([await o.formula(0, 0, 2), await shown(o, 'C1')]).toEqual(['=A1:A3*2', ['#SPILL!']])
    const res = (await op(o, { op: 'unmerge', range: range('C1:D2') })) as { recalc?: number[] }
    expect([await shown(o, 'C1 C2 C3 C4 E1'), res.recalc]).toEqual([['20', '40', '60', '', '100'], [0]])
    await undo(o)
    expect(await shown(o, 'C1 C2 C3 E1')).toEqual(['#SPILL!', '', '', '0'])
    await redo(o)
    expect(await shown(o, 'C1 C2 C3 E1')).toEqual(['20', '40', '60', '100'])
    const again = await openBook((await o.save()).blob)
    expect(await shown(again, 'C1 C2 C3 E1')).toEqual(['20', '40', '60', '100'])
    // merged and unmerged in one that was just opened
    await op(again, merge('C2:D2'))
    expect(await shown(again, 'C1 C2 C3 E1')).toEqual(['#SPILL!', '', '', '0'])
    await op(again, { op: 'unmerge', range: range('C2:D2') })
    expect(await shown(again, 'C1 C2 C3 E1')).toEqual(['20', '40', '60', '100'])
  })
})
