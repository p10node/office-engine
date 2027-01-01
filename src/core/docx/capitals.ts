/**
 * Text shown in capitals (All caps, w:caps) and in small capitals (w:smallCaps), as Word has it. One rule for the pages
 * of a PDF and for the pages on screen.
 */

/** `ch` has no capital that is one character: it is shown as it is (ß, ŉ, ǰ) */
const keepsForm = (ch: string) => ch.toUpperCase().length !== ch.length

/** `text` in capitals, each character by itself: as long as it was */
export function capitals(text: string): string {
  const all = text.toUpperCase()
  if (all.length === text.length) return all
  return Array.from(text, (ch) => (keepsForm(ch) ? ch : ch.toUpperCase())).join('')
}

/** `text` cut into what is shown as capitals and what keeps its form (with its marks), in order: one part where all of it is alike */
export function formParts(text: string): { text: string; kept: boolean }[] {
  if (text.toUpperCase().length === text.length) return [{ text, kept: false }]
  const out: { text: string; kept: boolean }[] = []
  for (const [t] of text.matchAll(/\P{M}\p{M}*|\p{M}+/gu)) {
    const kept = keepsForm(String.fromCodePoint(t.codePointAt(0)!))
    const last = out[out.length - 1]
    if (last && last.kept === kept) last.text += t
    else out.push({ text: t, kept })
  }
  return out
}

/**
 * What a text in small capitals has in the smaller size: the small letters (with their marks) and the spaces, but for
 * those of a script that has no capitals (Hebrew, Chinese).
 */
const SMALL = /(?:\p{Ll}\p{M}*|(?<!\p{Lo}\p{M}*)[ \u00a0](?!\p{Lo}))+/gu

/** The parts of a text in small capitals, in order: [from, to) and whether it is set as smaller capitals. */
export function smallCapParts(text: string): { from: number; to: number; small: boolean }[] {
  const out: { from: number; to: number; small: boolean }[] = []
  let at = 0
  for (const m of text.matchAll(SMALL)) {
    if (m.index > at) out.push({ from: at, to: m.index, small: false })
    out.push({ from: m.index, to: (at = m.index + m[0].length), small: true })
  }
  if (at < text.length) out.push({ from: at, to: text.length, small: false })
  return out
}

/** the size of those of text of `sz` (pt): 4/5 of it, in half points as every size of the format (9.5 for 12) */
export const smallCapSize = (sz: number) => Math.max(1, Math.round(sz * 1.6)) / 2
