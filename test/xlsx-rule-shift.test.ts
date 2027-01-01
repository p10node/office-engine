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
    const seen = { kept: 0, lost: 0 }
    // (what a cell reads round the end of the sheet does not say what the others read: another cell is asked)
    const round = (text: string) => refsIn(text).some((a) => a.r1 > 1000 || a.c1 > 1000)
    for (let k = 0; k < 1500; k++) {
      const s = (rng.chance(0.7) ? rowsGone : colsGone)(rng.int(8), rng.range(1, 5))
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
      const left = list.flatMap((g) => outside(g, deletedBy(s)!))
      if (!left.length) continue
      const [origin, first] = [originOf(list), originOf(left)]
      const at = (r: number, c: number) => {
        const was = translateRule(text, r - origin.r0, c - origin.c0)
        return { was, now: shiftFormula(was, { sheet: 'S', formulaSheet: 'S', ...s }) }
      }
      const moved = (i: number, axis: Shift['axis']) => (axis === s.axis && i >= s.at ? i + s.delta : i)
      const all = new Set<string>()
      for (const g of left)
        for (let r = g.r0; r <= g.r1; r++)
          for (let c = g.c0; c <= g.c1; c++) {
            const { was, now } = at(r, c)
            const next = translateRule(now, moved(first.r0, 'row') - moved(r, 'row'), moved(first.c0, 'col') - moved(c, 'col'))
            if (!lost(was, now) && !round(was)) all.add(next)
          }
      const got = shifted(list, text, s)!
      const own = at(first.r0, first.c0)
      if (!lost(own.was, own.now) && !round(own.was)) expect(got).toBe(own.now)
      else if (all.size) expect([...all]).toContain(got)
      else if (!round(own.was)) expect(got).toBe(own.now)
      if (lost(own.was, own.now)) seen[all.size ? 'kept' : 'lost']++
    }
    expect(seen.kept).toBeGreaterThan(50)
    expect(seen.lost).toBeGreaterThan(50)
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
