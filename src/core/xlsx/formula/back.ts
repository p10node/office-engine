/**
 * A change taken back in a formula somebody else's change has rewritten since. The two texts are not looked at whole:
 * each reference of the formula goes back by itself, and what the other change made of the rest stays.
 */
import { tokenize } from './lexer'
import { fmtRef, sameSheet, type RefAddr } from './refs'

/** a formula as its references and the text between them (a reference that is gone, `#REF!`, is one still) */
export interface Parts {
  /** the text around the references: two formulas with the same differ in references only */
  between: string[]
  refs: { text: string; ref?: RefAddr; sheetText?: string }[]
}

/** undefined: the text cannot be read */
export function partsOf(text: string): Parts | undefined {
  const out: Parts = { between: [], refs: [] }
  const from = text.startsWith('=') ? 1 : 0
  let pos = 0
  try {
    for (const t of tokenize(text.slice(from))) {
      if (t.t !== 'ref' && !(t.t === 'err' && t.v === '#REF!')) continue
      out.between.push(text.slice(pos, from + t.s))
      pos = from + t.e
      out.refs.push({ text: text.slice(from + t.s, pos), ...(t.t === 'ref' ? { ref: t.ref, sheetText: t.sheetText } : {}) })
    }
  } catch {
    return undefined
  }
  out.between.push(text.slice(pos))
  return out
}

type Ref = Parts['refs'][number]
const ENDS = ['r0', 'c0', 'r1', 'c1'] as const

/**
 * One reference both changes rewrote, `now`: an end that is where the change left it goes back, one somebody else moved
 * stays theirs; a range the change moved as a whole goes back by as much.
 */
function endsBack(now: Ref, left: Ref, to: Ref): string | undefined {
  const [n, l, t] = [now.ref, left.ref, to.ref]
  if (!n || !l || !t || n.kind !== l.kind || t.kind !== l.kind || n.kind === 'cell') return undefined
  const same = (a: RefAddr, b: RefAddr) => (a.sheet === undefined || b.sheet === undefined ? a.sheet === b.sheet : sameSheet(a.sheet, b.sheet))
  if (!same(n, l) || !same(t, l)) return undefined
  if (n.r0 > l.r1 || n.r1 < l.r0 || n.c0 > l.c1 || n.c1 < l.c0) return undefined
  const [dr, dc] = [t.r0 - l.r0, t.c0 - l.c0]
  const out: RefAddr = { ...n }
  if (t.r1 - l.r1 === dr && t.c1 - l.c1 === dc) for (const e of ENDS) out[e] = n[e] + (e[0] === 'r' ? dr : dc)
  else for (const e of ENDS) if (n[e] === l[e]) out[e] = t[e]
  return out.r0 >= 0 && out.c0 >= 0 && out.r0 <= out.r1 && out.c0 <= out.c1 ? fmtRef(out, now.sheetText) : undefined
}

/**
 * The formula `now` with what a change did to it (from `left` to `to`) done, though it does not read as `left` any more:
 * each reference that still reads as in `left` becomes the one of `to`. One that does not is somebody else's and stays,
 * but for its ends that are still those of `left`. Undefined: the three are not one formula with other references.
 */
export function refsBack(now: string, left: string, to: string): string | undefined {
  if (now === left) return to
  if (left === to) return now
  const [n, l, t] = [partsOf(now), partsOf(left), partsOf(to)]
  if (!n || !l || !t) return undefined
  if ([l, t].some((x) => x.between.length !== n.between.length || x.between.some((s, i) => s !== n.between[i]))) return undefined
  return n.between.reduce((out, between, i) => {
    const [a, b, c] = [n.refs[i - 1], l.refs[i - 1], t.refs[i - 1]]
    return out + (b.text === c.text ? a.text : a.text === b.text ? c.text : (endsBack(a, b, c) ?? a.text)) + between
  })
}

/** how much of the references of `left` is as it was in `now`, a formula that differs from it in references only: their ends */
export function sharedEnds(now: string, left: string): number {
  const [n, l] = [partsOf(now), partsOf(left)]
  return n && l ? n.refs.reduce((sum, { ref: a, text }, i) => sum + (text === l.refs[i].text ? 4 : ENDS.filter((e) => a?.[e] === l.refs[i].ref?.[e]).length), 0) : 0
}
