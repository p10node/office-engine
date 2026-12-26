/** What each glyph of a text command stands for: copy, search and the SVG backend's characters. */
import type { DrawItem } from './types'

type Text = Extract<DrawItem, { t: 'text' }>

/**
 * A character of a right-to-left script (their blocks, presentation forms and supplementary planes, and the mark
 * U+200F): text whose characters are not drawn in the order they are written in.
 */
export const RTL = /[\u0590-\u08ff\u200f\ufb1d-\ufdff\ufe70-\ufefc\u{10800}-\u{10fff}\u{1e800}-\u{1efff}]/u

/**
 * For each glyph, the text it stands for: its cluster's characters (to the next cluster's start) for the first glyph
 * of a cluster, nothing for the others. (Worked out each time it is asked for: a command can be changed between two
 * exports.)
 */
export function glyphTexts(it: Text): string[] {
  const starts = [...new Set(it.clusters)].sort((a, b) => a - b)
  const end = new Map(starts.map((c, k) => [c, starts[k + 1] ?? it.text.length]))
  const seen = new Set<number>()
  return it.clusters.map((c) => {
    if (seen.has(c)) return ''
    seen.add(c)
    return it.text.slice(c, end.get(c))
  })
}
