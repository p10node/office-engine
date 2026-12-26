/**
 * Reading a text once. A pattern such as `<([^>]*)>` or `\([^)]*\)` looks for its end again from every opening mark,
 * so a text of many of them with no end took the square of its length.
 */

/**
 * Where the first `open` … `close` of a text is from `from` on, with at least `min` characters between them (the
 * first match of `open[^close]{min,}close`): the places of the two marks, or null.
 */
export function enclosed(s: string, open: string, close: string, from = 0, min = 0): [number, number] | null {
  for (let i = s.indexOf(open, from); i >= 0; i = s.indexOf(open, i + 1)) {
    const j = s.indexOf(close, i + 1)
    // (no end here: none after any later mark either)
    if (j < 0) break
    if (j - i > min) return [i, j]
  }
  return null
}

/** `s` without each `open` … `close` in it, as replacing every `open[^close]{min,}close` by nothing does */
export function removeEnclosed(s: string, open: string, close: string, min = 0): string {
  let out = ''
  let at = 0
  for (let m = enclosed(s, open, close, 0, min); m; m = enclosed(s, open, close, at, min)) {
    out += s.slice(at, m[0])
    at = m[1] + 1
  }
  return out + s.slice(at)
}

/**
 * The next match of a global pattern at or after a place, for places that only go forward: the last one found is kept,
 * so the text is searched once.
 */
export function nextMatch(s: string, re: RegExp): (from: number) => RegExpExecArray | null {
  let hit: RegExpExecArray | null | undefined
  return (from) => {
    if (hit === undefined || (hit && hit.index < from)) {
      re.lastIndex = from
      hit = re.exec(s)
    }
    return hit
  }
}
