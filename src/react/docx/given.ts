/**
 * Two looks given to the same text or the same paragraphs at the same moment: bold by one and italic by the other. What
 * each changed is told by the names of the attributes (`given`), so that both stay; of one attribute, one of the two does.
 */
import type { Inline, Paragraph } from '../../core/docx/types'
import { normalize, plen, stable, type RRun } from '../edit/rich'

type Look = Record<string, unknown>

/** the attributes that are made of attributes themselves */
const DEEP = new Set(['s', 'd', 'pd', 'ps', 'mark', 'set'])
/** before the names of what a paragraph was given, its list, style and spacing */
const PARA = 'p.'
const PARA_LOOK = ['sid', 'pd', 'ps', 'lst', 'ilvl', 'marker', 'markSz', 'markFont', 'code'] as const
/** the attributes of a picture that are one thing, with the mark that it was given that here: see `Inline`, `img` */
const PICTURE = [['w', 'h', 'resized'], ['alt', 'altSet'], ['rid', 'target', 'ck', 'repl']]
/** more names than a change can give */
const MOST = 200

const isLook = (x: unknown): x is Look => !!x && typeof x === 'object' && !Array.isArray(x)

function differ(a: Look, b: Look, at: string, out: Set<string>) {
  for (const k of new Set([...Object.keys(a), ...Object.keys(b)])) {
    const [x, y] = [a[k], b[k]]
    if (x === y) continue
    if (DEEP.has(k) && (x === undefined || isLook(x)) && (y === undefined || isLook(y))) differ(x ?? {}, y ?? {}, `${at}${k}.`, out)
    else if (stable(x) !== stable(y)) out.add(at + k)
  }
}

/** all of a run but its text, and where in the file it comes from */
const lookOf = (r: Inline): Look => {
  const { text: _t, src: _s, rp: _p, ...look } = r as Inline & { text?: string; rp?: string }
  return look
}
const paraLook = (p: Paragraph): Look => Object.fromEntries(PARA_LOOK.map((k) => [k, p[k]]))

/** goes through two lists of runs of the same length, by the stretches in which both have one look: `n` places at `from` of the second's run */
function along(a: Inline[], b: Inline[], fn: (x: Inline, y: Inline, from: number, n: number) => void) {
  const [xs, ys] = [a, b].map((runs) => runs.map((r) => [r, plen([r as RRun])] as const).filter(([, n]) => n))
  for (let i = 0, j = 0, n = 0, m = 0; i < xs.length && j < ys.length; ) {
    const step = Math.min(xs[i][1] - n, ys[j][1] - m)
    fn(xs[i][0], ys[j][0], m, step)
    if ((n += step) === xs[i][1]) [i, n] = [i + 1, 0]
    if ((m += step) === ys[j][1]) [j, m] = [j + 1, 0]
  }
}

/** the names of what `after`, the same text as `before`, was given (or lost) */
export function givenRuns(before: Inline[], after: Inline[], out = new Set<string>()): Set<string> {
  let [last, was]: [Inline | undefined, Inline | undefined] = [undefined, undefined]
  along(before, after, (x, y) => {
    if (x !== last || y !== was) differ(lookOf(x), lookOf(y), '', out)
    ;[last, was] = [x, y]
  })
  return out
}
export function givenPara(before: Paragraph, after: Paragraph, out = new Set<string>()): Set<string> {
  differ(paraLook(before), paraLook(after), PARA, out)
  return out
}

/** whether `x`, as a peer sent it, is a list of names */
export const isGiven = (x: unknown): x is string[] => Array.isArray(x) && x.length <= MOST && x.every((n) => typeof n === 'string' && n.length < 80 && /^[a-zA-Z0-9]+(\.[a-zA-Z0-9]+)*$/.test(n))
/** the names as an op says them; undefined: too many of them */
export const namesOf = (x: Set<string>): string[] | undefined => (x.size <= MOST ? [...x].sort() : undefined)

/** `theirs` with what `mine` has under each of `names` */
function put(theirs: Look, mine: Look, names: string[]): Look {
  const out = { ...theirs }
  const deep = new Map<string, string[]>()
  for (const name of names) {
    const dot = name.indexOf('.')
    const k = dot < 0 ? name : name.slice(0, dot)
    if (dot >= 0) deep.set(k, [...(deep.get(k) ?? []), name.slice(dot + 1)])
    else if (mine[k] === undefined) delete out[k]
    else out[k] = mine[k]
  }
  for (const [k, rest] of deep) {
    const [x, y] = [theirs[k], mine[k]]
    if ((x !== undefined && !isLook(x)) || (y !== undefined && !isLook(y))) continue
    const both = put(x ?? {}, y ?? {}, rest)
    if (Object.keys(both).length || (x && y)) out[k] = both
    else delete out[k]
  }
  return out
}

/** the text of both, with the look of `theirs` and over it what `mine` was given */
export function bothRuns(theirs: Inline[], mine: Inline[], given: string[]): Inline[] {
  const names = given.filter((n) => !n.startsWith(PARA))
  // (a link made in the room is named by its tag as well, which goes with it: the address is read by the tag)
  if (names.includes('lk')) names.push('lck')
  // (a picture's size goes whole, with its mark, and so do its words and the picture it shows: one that had the mark
  // before is given another size without it, and somebody else may have taken the mark off at the same moment)
  for (const one of PICTURE) if (one.some((n) => names.includes(n))) names.push(...one)
  const out: Inline[] = []
  along(theirs, mine, (x, y, from, n) => {
    const text = y.t === 'text' ? { text: y.text.slice(from, from + n) } : {}
    out.push({ ...(x.t === y.t ? put(x as unknown as Look, y as unknown as Look, names) : y), ...text } as Inline)
  })
  return normalize(out as RRun[]) as Inline[]
}
export function bothParas(theirs: Paragraph, mine: Paragraph, given: string[]): Paragraph {
  const names = given.flatMap((n) => (n.startsWith(PARA) ? [n.slice(PARA.length)] : []))
  return { ...mine, ...paraLook(theirs), ...put(paraLook(theirs), paraLook(mine), names) } as Paragraph
}
