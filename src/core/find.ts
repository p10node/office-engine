/**
 * Find in a document or a sheet: text and query are compared in NFC, lower case unless `matchCase`, so "Việt" typed composed matches "Việt" pasted
 * decomposed (macOS file names, web text). Positions are those of the original text.
 */

/** what is compared of a text, without the positions of `findAll`; one sigma: lower case writes the last one of a word as ς, by what is around it */
export const comparable = (text: string, matchCase = false) => {
  const t = text.normalize('NFC')
  return matchCase ? t : t.toLowerCase().replaceAll('ς', 'σ')
}

/** a base character with the combining marks (and Hangul vowel / final jamo) that follow it: the unit canonical composition works on */
const CLUSTER = /[^\p{M}\u1160-\u11ff\ud7b0-\ud7ff][\p{M}\u1160-\u11ff\ud7b0-\ud7ff]*|[\p{M}\u1160-\u11ff\ud7b0-\ud7ff]+/gu

/** a cluster longer than this is not cut: no writing stacks so many marks (Unicode's Stream-Safe Text stops at 30), and each cut normalizes the rest */
const MAX_CUT = 32

/** a cluster cut wherever composing does not reach across: "e" + U+0301 stays whole, a vowel sign that never composes is a piece of its own */
function pieces(cluster: string): string[] {
  const chars = [...cluster]
  if (chars.length === 1 || cluster.normalize('NFC') === cluster) return chars
  if (chars.length > MAX_CUT) return [cluster]
  const out: string[] = []
  let piece = ''
  let rest = cluster
  for (const c of chars) {
    piece += c
    const after = rest.slice(piece.length)
    if (piece.normalize('NFC') + after.normalize('NFC') !== rest.normalize('NFC')) continue
    out.push(piece)
    piece = ''
    rest = after
  }
  return out
}

/** `text` in NFC, lower case unless `matchCase`; `at[i]`, `end[i]`: where the original text of character i starts / ends */
function fold(text: string, matchCase: boolean): { s: string; at: number[]; end: number[] } {
  let s = ''
  const at: number[] = []
  const end: number[] = []
  for (const m of text.matchAll(CLUSTER)) {
    let from = m.index
    for (const piece of pieces(m[0])) {
      const f = comparable(piece, matchCase)
      for (let i = 0; i < f.length; i++) {
        at.push(from)
        end.push(from + piece.length)
      }
      from += piece.length
      s += f
    }
  }
  return { s, at, end }
}

/** [start, end) of each non-overlapping match of `query` in `text`, at most `max` */
export function findAll(text: string, query: string, max = 5000, matchCase = false): [number, number][] {
  const q = fold(query, matchCase).s
  if (!q) return []
  const t = fold(text, matchCase)
  const out: [number, number][] = []
  for (let i = t.s.indexOf(q); i >= 0 && out.length < max; i = t.s.indexOf(q, i + q.length)) out.push([t.at[i], t.end[i + q.length - 1]])
  return out
}
