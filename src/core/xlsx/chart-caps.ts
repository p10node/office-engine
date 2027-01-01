/** Capitals in a chart's texts: *All caps* and *Small caps* (`cap` of a run or of a default's properties) */

/** `none`: as typed, whatever the text it stands under says */
export type Caps = 'all' | 'small' | 'none'

/** a text as it is shown with `cap`; small capitals are as large as the others here (`capRuns` has them smaller) */
export const cased = (text: string, cap: Caps | undefined) => (cap === 'all' || cap === 'small' ? text.toUpperCase() : text)

/** how large small capitals are beside the others of their text */
const SMALL_CAPS = 0.8

/** a run of text of size `size` as it is shown with `cap`: small capitals are runs of their own */
export function capRuns<T extends { text: string; size?: number }>(run: T, cap: Caps | undefined, size: number): T[] {
  if (cap !== 'small') return [{ ...run, text: cased(run.text, cap) }]
  return run.text.split(/([^\p{Ll}]+)/u).filter(Boolean).map((t) => (/^\p{Ll}/u.test(t) ? { ...run, text: t.toUpperCase(), size: size * SMALL_CAPS } : { ...run, text: t }))
}
