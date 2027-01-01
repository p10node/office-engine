/** the formula of a rule (a conditional format, a validation) whose first cells are deleted: see `shiftRuleFormula` (#535) */
import { describe, expect, test } from 'bun:test'
import { originOf } from '../src/core/xlsx/cond-area'
import { deletedBy, lost, outside, shiftRuleFormula, shiftSqref, type Shift } from '../src/core/xlsx/follow'
import { refsIn, shiftFormula, translateRule } from '../src/core/xlsx/formula'
import type { Range } from '../src/core/xlsx/types'
import { parseSqref, shiftValidations, sqrefOf, type DataValidation } from '../src/core/xlsx/validation'
import { Rng } from './collab-fuzz-lib'

const cells = (ref: string): Range[] => parseSqref(ref)
/** the formula of a rule on `list` after rows or columns were inserted or deleted; undefined: no cell of it is left */
function shifted(list: Range[], text: string, s: Shift): string | undefined {
  const gone = deletedBy(s)
  const left = gone ? list.flatMap((g) => outside(g, gone)) : list
  return left.length ? shiftRuleFormula(text, list, left, originOf(parseSqref(shiftSqref(sqrefOf(list), [s], true)!)), s, 'S', 'S') : undefined
}
const after = (sqref: string, text: string, s: Shift) => shifted(cells(sqref), text, s)
const rowsGone = (at: number, n: number): Shift => ({ axis: 'row', at, delta: -n })
const colsGone = (at: number, n: number): Shift => ({ axis: 'col', at, delta: -n })
const rowsIn = (at: number, n = 1): Shift => ({ axis: 'row', at, delta: n })
const colsIn = (at: number, n = 1): Shift => ({ axis: 'col', at, delta: n })

describe('the formula of a rule after its first cells are deleted', () => {
  test('is that of a cell which keeps what it reads', () => {
    expect(after('A2:A6', 'A2<>A1', rowsGone(1, 1))).toBe('A2<>A1')
    expect(after('B1:F1', 'B1<>A1', colsGone(1, 2))).toBe('B1<>A1')
    // a cell of its next range, also in another column
    expect(after('A5 A9:A12', 'A5<>A4', rowsGone(2, 2))).toBe('A3<>A2')
    expect(after('A5 B9:B12', 'A5<>A4', rowsGone(2, 2))).toBe('A3<>A2')
    // one that reads as far from itself as before, not the nearest that reads across the deletion (A3: A3<>A5)
    expect(after('A2:A1000', 'A2<>A5', rowsGone(4, 1))).toBe('A2<>A5')
    expect(after('A2:A4', 'A2<>A5', rowsGone(4, 1))).toBe('A2<>A4')
    // however far: 396 rows
    expect(after('A2:A1000', 'A2<>A10', rowsGone(4, 396))).toBe('A2<>A10')
    // two references, of which the nearest cell that keeps one loses the other
    expect(after('A2:A30', 'AND(A2<>A5,A2<>A9)', rowsGone(4, 3))).toBe('AND(A2<>A5,A2<>A9)')
  })

  test('stays #REF! where every cell loses it', () => {
    expect(after('A2:A6', 'A2>$B$5', rowsGone(4, 1))).toBe('A2>#REF!')
    // one reference of all cells is lost, the other is not that of the first cell any more
    expect(after('A2:A6', 'AND(A2<>A1,A2>$B$5)', rowsGone(4, 1))).toBe('AND(A2<>A1,A2>#REF!)')
  })

  test('is found wherever a search of every cell finds one', () => {
    const rng = new Rng(535)
    const seen = { kept: 0, lost: 0, others: 0 }
    // (what a cell reads round the end of the sheet does not say what the others read: another cell is asked)
    const round = (text: string) => refsIn(text).some((a) => a.r1 > 1000 || a.c1 > 1000)
    for (let k = 0; k < 1500; k++) {
      const rows = rng.chance(0.7)
      const s = (rng.chance(0.7) ? (rows ? rowsGone : colsGone) : rows ? rowsIn : colsIn)(rng.int(8), rng.range(1, 5))
      const ref = () => {
        const one = () => `${rng.chance(0.25) ? '$' : ''}${'ABCDEFGH'[rng.int(8)]}${rng.chance(0.25) ? '$' : ''}${rng.range(1, 12)}`
        return rng.chance(0.2) ? `SUM(${one()}:${one()})` : rng.chance(0.1) ? `Other!${one()}` : one()
      }
      const text = Array.from({ length: rng.range(1, 3) }, ref).join('+')
      const area = () => {
        const [r, c] = [rng.int(12), rng.int(8)]
        return { r0: r, c0: c, r1: r + rng.int(8), c1: c + rng.int(3) }
      }
      const list = Array.from({ length: rng.range(1, 3) }, area)
      const gone = deletedBy(s)
      const left = gone ? list.flatMap((g) => outside(g, gone)) : list
      if (!left.length) continue
      const [origin, first] = [originOf(list), originOf(left)]
      const at = (r: number, c: number) => {
        const was = translateRule(text, r - origin.r0, c - origin.c0)
        return { was, now: shiftFormula(was, { sheet: 'S', formulaSheet: 'S', ...s }) }
      }
      const moved = (i: number, axis: Shift['axis']) => (axis === s.axis && i >= s.at ? i + s.delta : i)
      const all = new Map<string, number>()
      for (const g of left)
        for (let r = g.r0; r <= g.r1; r++)
          for (let c = g.c0; c <= g.c1; c++) {
            const { was, now } = at(r, c)
            const next = translateRule(now, moved(first.r0, 'row') - moved(r, 'row'), moved(first.c0, 'col') - moved(c, 'col'))
            // (the rows put in below this one have its rule in Excel, and count with it)
            const more = s.axis === 'row' && s.delta > 0 && r === s.at - 1 && r < g.r1 ? s.delta : 0
            if (!lost(was, now) && !round(was)) all.set(next, (all.get(next) ?? 0) + 1 + more)
          }
      const got = shifted(list, text, s)!
      const own = at(first.r0, first.c0)
      if (!lost(own.was, own.now) && !round(own.was)) {
        // of rows that of the most cells, and its own where as many have that; of columns always its own
        const most = s.axis === 'row' ? Math.max(...all.values()) : 0
        if (s.axis === 'col') expect(got).toBe(own.now)
        // (an area of two corners that pass each other, as `A$5:B2` and `A$5:B9`, is written in more ways than are counted)
        else if (text.includes(':')) expect([...all.keys()]).toContain(got)
        else if (all.get(own.now)! >= most) expect(got).toBe(own.now)
        else expect(all.get(got)).toBe(most)
        if (got !== own.now) seen.others++
      } else if (all.size) expect([...all.keys()]).toContain(got)
      else if (!round(own.was)) expect(got).toBe(own.now)
      if (lost(own.was, own.now)) seen[all.size ? 'kept' : 'lost']++
    }
    expect(seen.kept).toBeGreaterThan(50)
    expect(seen.lost).toBeGreaterThan(50)
    expect(seen.others).toBeGreaterThan(50)
  })

  // (Excel makes a rule of its own for the few other cells)
  test('is that of most of its rows where the first one reads across the change', () => {
    // a row put in right above the rule: the cells go on reading the row above
    expect(after('A2:A10', 'A2<>A1', rowsIn(1))).toBe('A3<>A2')
    expect(after('A2:A10', 'A2<>A1', rowsIn(1, 3))).toBe('A5<>A4')
    expect(after('G2:G10', 'G2>SUM(G$1:G1)', rowsIn(1))).toBe('G3>SUM(G$1:G2)')
    // one between the first cell and what it reads
    expect(after('B2:B10', 'B2<>B3', rowsIn(2))).toBe('B2<>B3')
    expect(after('C2:C10', 'C2>C5', rowsIn(3, 2))).toBe('C2>C5')
    expect(after('E2:E10', 'SUM(E2:E4)>3', rowsIn(2))).toBe('SUM(E2:E4)>3')
    // or one deleted there
    expect(after('C2:C10', 'C2>C5', rowsGone(2, 1))).toBe('C2>C5')
    expect(after('E2:E10', 'SUM(E2:E4)>3', rowsGone(2, 1))).toBe('SUM(E2:E4)>3')
    expect(after('C2:C10', 'C2>C$5', rowsGone(2, 1))).toBe('C2>C$4')
    // most of them may read across it: B2:B12 look at B16:B26, past the new row, and only B13 is below it
    expect(after('B2:B13', 'B2<B16', rowsIn(12))).toBe('B2<B17')
    expect(after('B2:B13', 'B2<B16', rowsIn(18))).toBe('B2<B17')
    expect(after('B2:B13', 'B2<B16', rowsIn(22))).toBe('B2<B16')
    expect(after('J10:J20', 'J10>J2', rowsIn(9))).toBe('J11>J2')
    // the rows put in go with the one above them: I2 and I3 read past them, and so do the three new ones
    expect(after('I2:I6', 'I2>I12', rowsIn(3, 3))).toBe('I2>I15')
    expect(after('I2:I6', 'I2>I12', rowsIn(3, 1))).toBe('I2>I13')
  })

  test('is its own where that is the one of most, or of as many', () => {
    expect(after('B2', 'B2>B10', rowsIn(4))).toBe('B2>B11')
    expect(after('B2:F2', 'B2>B10', rowsIn(4))).toBe('B2>B11')
    expect(after('B2:F2', 'B2>B10', rowsGone(4, 2))).toBe('B2>B8')
    expect(after('B2:B4', 'B2>B12', rowsIn(6))).toBe('B2>B13')
    expect(after('B2:B5', 'B2>B6', rowsIn(3))).toBe('B2>B7')
    expect(after('A2:A10', 'A2<>A1', rowsIn(4))).toBe('A2<>A1')
    expect(after('A2:A10', 'A2<>A1', rowsIn(0))).toBe('A3<>A2')
    expect(after('D2:D10', 'D2>$D$1', rowsIn(1))).toBe('D3>$D$1')
    expect(after('D2:D10', 'D2>$F2', rowsIn(1))).toBe('D3>$F3')
  })

  test('is its own when columns are put in, as Excel has it', () => {
    expect(after('E2:H20', 'E2>D2', colsIn(4))).toBe('F2>D2')
    expect(after('B2:F2', 'B2<>A2', colsIn(1))).toBe('C2<>A2')
  })

  test('takes no longer where it is lost than where it is not', () => {
    const list = (f1: string): DataValidation[] => Array.from({ length: 2000 }, (_, i) => ({ a: { type: 'custom' }, ranges: [{ r0: 1, c0: i, r1: 1000, c1: i }], f1 }) as unknown as DataValidation)
    const time = (f1: string) => {
      const t = performance.now()
      shiftValidations(list(f1), 'S', rowsGone(4, 1))
      return performance.now() - t
    }
    time('A2>$B$5')
    const [there, gone] = [Math.min(...[1, 2, 3].map(() => time('A2>$B$2'))), Math.min(...[1, 2, 3].map(() => time('A2>$B$5')))]
    expect(gone).toBeLessThan(there * 6 + 20)
  })
})
