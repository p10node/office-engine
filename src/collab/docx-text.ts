/** Two changes of the text of one DOCX paragraph made at the same time (`DocxCollab.transform`). */

import type { Inline } from '../core/docx/types'
import { normalize, plen, sliceRuns, type RRun } from '../react/edit/rich'

/**
 * `ins` in the place of `del` characters at `at`. `look`: the same text, only its look is another. `kept`: text in the
 * middle of it that another put there and it leaves as it is, in order: `n` characters at `from` of what it takes out,
 * which are those at `to` of `ins`
 */
export interface Splice {
  at: number
  del: number
  ins: Inline[]
  look?: boolean
  kept?: Kept[]
}
export type Kept = [from: number, to: number, n: number]

/** as many of `kept` as an op has: with more, their text is as if it was its own */
const MOST = 1000

const size = (x: Splice) => plen(x.ins as RRun[])
const part = (x: Splice, from: number, to: number) => sliceRuns(x.ins as RRun[], from, to) as Inline[]
const moved = <S extends Splice>(x: S, by: number): S => (by ? { ...x, at: x.at + by } : x)
const looks = (x: Splice) => x.look === true && x.del === size(x)

/** whether `x.kept`, as a peer sent it, is in what `x` takes out and in what it puts */
export function keeps(x: Splice): boolean {
  if (x.kept === undefined) return true
  if (!Array.isArray(x.kept) || !x.kept.length || x.kept.length > MOST) return false
  let [d, i] = [0, 0]
  for (const k of x.kept) {
    if (!Array.isArray(k) || k.length !== 3 || !k.every(Number.isSafeInteger) || k[0] < d || k[1] < i || k[2] < 1) return false
    ;[d, i] = [k[0] + k[2], k[1] + k[2]]
  }
  return d <= x.del && i <= size(x)
}

/** what `x` does around the text it keeps: changes made one after the other, from its start */
export function parts<S extends Splice>(x: S): S[] {
  if (!x.kept) return [x]
  const { kept, ...rest } = x
  let [d, i] = [0, 0]
  return [...kept, [x.del, size(x), 0]].map(([from, to, n]) => {
    const p = { ...rest, at: x.at + i, del: from - d, ins: part(x, i, to) } as S
    ;[d, i] = [from + n, to + n]
    return p
  })
}

/** the longest deletion of `x`, with all that `x` typed: where the text it keeps is not between its parts any more */
export function largest<S extends Splice>(x: S): S {
  let grown = 0
  const all = parts(x).map((p) => {
    const at = p.at - grown
    grown += size(p) - p.del
    return { ...p, at }
  })
  const most = all.reduce((a, p) => (p.del > a.del ? p : a))
  return x.look ? most : { ...most, ins: normalize(all.flatMap((p) => p.ins) as RRun[]) as Inline[] }
}

/**
 * `op` as it is after `prior`, sequenced first, and `prior` as it is after `op`: either way round gives the same text.
 * What one of them typed stays, whatever the other did there; what one of them took out is gone; a look goes to what is
 * left of the text it was given to (the later one's, of two).
 */
export function across<S extends Splice>(op: S, prior: S): [op: S, prior: S] {
  if (prior.at + prior.del <= op.at) return [moved(op, size(prior) - prior.del), prior]
  if (prior.at >= op.at + op.del) return [op, moved(prior, size(op) - op.del)]
  const [a, b] = all(parts(op), parts(prior))
  return [whole(op, a, b), whole(prior, b, a)]
}

/** the same of changes made one after the other */
function all<S extends Splice>(ops: S[], priors: S[]): [ops: S[], priors: S[]] {
  if (ops.length === 1 && priors.length === 1) return pair(ops[0], priors[0])
  const out: S[] = []
  if (ops.length > 1) {
    for (const op of ops) {
      const [a, b] = all([op], priors)
      out.push(...a)
      priors = b
    }
    return [out, priors]
  }
  for (const prior of priors) {
    const [a, b] = all(ops, [prior])
    out.push(...b)
    ops = a
  }
  return [ops, out]
}

/** the same of two that keep nothing: one that is on both sides of what the other put is two after it */
function pair<S extends Splice>(op: S, prior: S): [op: S[], prior: S[]] {
  if (prior.at + prior.del <= op.at) return [[moved(op, size(prior) - prior.del)], [prior]]
  if (prior.at >= op.at + op.del) return [[op], [moved(prior, size(op) - op.del)]]
  if (looks(prior)) return [[op], around(prior, op)]
  if (looks(op)) return [around(op, prior), [prior]]
  return op.at <= prior.at ? [ahead(op, prior), [behind(prior, op)]] : [[behind(op, prior)], ahead(prior, op)]
}

/** the look `x` gave, where `y` is by now: of the text on both sides of what `y` put */
function around<S extends Splice>(x: S, y: Splice): S[] {
  const [a, z] = [Math.max(y.at - x.at, 0), Math.max(x.at + x.del - y.at - y.del, 0)]
  const after = { ...x, at: y.at + size(y), del: z, ins: part(x, x.del - z, x.del) }
  return a ? [{ ...x, del: a, ins: part(x, 0, a) }, ...(z ? [after] : [])] : [after]
}

/** `x` as another change of the text: no longer one of a look */
function text<S extends Splice>(x: S, at: number, del: number, ins = x.ins): S {
  const out = { ...x, at, del, ins }
  delete out.look
  return out
}

/** `x`, whose text goes before that of `y`, which is there by now */
function ahead<S extends Splice>(x: S, y: Splice): S[] {
  const [a, z, n] = [y.at - x.at, Math.max(x.at + x.del - y.at - y.del, 0), size(y)]
  if (!z || !n) return [text(x, x.at, a + z)]
  if (!a && !size(x)) return [text(x, x.at + n, z)]
  return [text(x, x.at, a), text(x, x.at + size(x) + n, z, [])]
}

/** `x`, whose text goes after that of `y` */
function behind<S extends Splice>(x: S, y: Splice): S {
  return text(x, y.at + size(y), Math.max(x.at + x.del - y.at - y.del, 0))
}

/** `did`, what became of `x` once `others` were made after it, as one change again: it keeps what is between them */
function whole<S extends Splice>(x: S, did: S[], others: Splice[]): S {
  const some = did.filter((p) => p.del || p.ins.length)
  const [first, last] = [some[0] ?? did[0], some[some.length - 1] ?? did[0]]
  if (some.length < 2) return first
  // the text from the start of what `x` put to its end, as the others left it
  let [from, runs] = [x.at, x.ins]
  for (const y of others) {
    const [a, z, n] = [y.at - from, y.at + y.del - from, plen(runs as RRun[])]
    if (z < 0) from += size(y) - y.del
    else if (a <= n) {
      runs = [...sliceRuns(runs as RRun[], 0, Math.max(a, 0)), ...(y.ins as RRun[]), ...sliceRuns(runs as RRun[], Math.min(z, n), n)] as Inline[]
      from = Math.min(from, y.at)
    }
  }
  const kept: Kept[] = []
  let [del, end] = [0, first.at]
  for (const p of some) {
    if (p.at > end) kept.push([del, end - first.at, p.at - end])
    del += p.at - end + p.del
    end = p.at + size(p)
  }
  const { look: _l, kept: _k, ...rest } = x
  const ins = normalize(sliceRuns(runs as RRun[], first.at - from, last.at + size(last) - from)) as Inline[]
  return { ...rest, at: first.at, del, ins, ...(some.every((p) => p.look) ? { look: true } : {}), ...(kept.length && kept.length <= MOST ? { kept } : {}) } as unknown as S
}
