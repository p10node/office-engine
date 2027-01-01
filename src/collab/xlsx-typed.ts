/**
 * What is typed in a view and not entered yet (a formula in a cell, the range or the place a dialog asks for) holds
 * addresses too: when an operation of somebody else moves cells or renames what they name, the view rewrites them by
 * what is made here for that operation.
 */
import { columnRenamer, landed, moveRefsInFormula } from '../core/xlsx/formula'
import { MAX_COL } from '../core/xlsx/formula/types'
import type { TextFollows, XlsxEditResult } from '../core/xlsx/types'
import { changeOf, type XOp } from './xlsx-ops'
import { rewriter, shiftIdx } from './xlsx-record'

/** undefined: `op`, applied here with the answer `res`, moved and renamed nothing */
export function textFollows(op: XOp, res: XlsxEditResult, sheets: { path: string; name: string }[]): TextFollows | undefined {
  const change = changeOf(op)
  const moved = res.relocated?.kind === 'move' ? res.relocated : undefined
  const headers = res.renamed
  if (!change && !moved && !headers?.length) return undefined
  const name = (path: string) => sheets.find((s) => s.path === path)?.name ?? ''
  const rewrite = change && rewriter(change)
  return {
    text: (f, home, at) => {
      const key = at && at.r * MAX_COL + at.c
      let g = f
      if (rewrite) g = rewrite(g, home, key)
      if (moved) g = moveRefsInFormula(g, { from: name(moved.from), to: name(moved.to), r0: moved.range.r0, c0: moved.range.c0, r1: moved.range.r1, c1: moved.range.c1, dr: moved.dr, dc: moved.dc, over: moved.over, lost: moved.lost }, name(home))
      if (headers?.length) g = columnRenamer(headers)(g, at && headers.find((x) => x.sheet === home && at.r >= x.area.r0 && at.r <= x.area.r1 && at.c >= x.area.c0 && at.c <= x.area.c1)?.table)
      return g
    },
    cell: (path, r, c) => {
      if (change?.kind === 'drop' && change.path === path) return null
      if (change?.kind === 'shift' && change.path === path) {
        const x = shiftIdx(change.axis === 'row' ? r : c, change.at, change.n)
        return x === null ? null : { path, r: change.axis === 'row' ? x : r, c: change.axis === 'row' ? c : x }
      }
      if (moved && moved.from === path && r >= moved.range.r0 && r <= moved.range.r1 && c >= moved.range.c0 && c <= moved.range.c1) {
        const to = landed({ ...moved.range, dr: moved.dr, dc: moved.dc, lost: moved.lost }, { r0: r, c0: c, r1: r, c1: c })
        return to && { path: moved.to, r: to.r0, c: to.c0 }
      }
      return { path, r, c }
    },
  }
}
