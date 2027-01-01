/**
 * The scripts of a run. A run names a font for Latin text, one for East Asian text and one for complex scripts (Arabic,
 * Hebrew, Thai, …), and for these a size, bold and italic of their own. Which of them a character has goes by the
 * character, and by what the run says of itself (`w:rtl`, `w:cs`, `w:hint`). One rule for the pages of a PDF and for
 * the pages on screen.
 */
import type { RunStyle } from './types'

const EA = '\\u1100-\\u11ff\\u2e80-\\u2fff\\u3001-\\u9fff\\ua000-\\ua4cf\\ua960-\\ua97f\\uac00-\\ud7ff\\uf900-\\ufaff\\ufe30-\\ufe6f\\uff00-\\uffef\\u{20000}-\\u{3ffff}'
const CS = '\\u0590-\\u109f\\u1780-\\u18af\\ufb1d-\\ufdff\\ufe70-\\ufefe'
/** signs that East Asian fonts have too, and Greek and Cyrillic: those of a run that says so (w:hint) */
const HINTED = '\\u00a1\\u00a4\\u00a7\\u00a8\\u00aa\\u00af-\\u00b4\\u00b6-\\u00ba\\u00bc-\\u00bf\\u00d7\\u00f7\\u02b0-\\u02ff\\u0370-\\u04ff\\u2010-\\u2027\\u2030-\\u205e\\u2070-\\u2bff'
/** a character set in the font a run names for East Asian text */
export const eaChar = new RegExp(`[${EA}]`, 'u')
const eaHinted = new RegExp(`[${EA}${HINTED}]`, 'u')
const csChar = new RegExp(`[${CS}]`, 'u')
/** what stays with the character before it: marks, spaces, joiners and direction marks */
export const STAYS = /[\p{M}\s\u200b-\u200f\u2060\ufeff]/u

/** the parts of a style that are for other scripts */
const OWN = ['fontEa', 'fontCs', 'szCs', 'bCs', 'iCs', 'rtl', 'cs', 'hintEa'] as const

/** what `s` says of a run in Latin text: without what is for other scripts */
export function latinLook(s: RunStyle): RunStyle {
  const out = { ...s }
  for (const k of OWN) delete out[k]
  return out
}

/** the font lists of `own` and of the text beside it, one after the other: a character the one has not is looked for in the other */
export function overFont(own: string | undefined, base: string | undefined): string | undefined {
  if (!own || !base || own === base) return own ?? base
  // (each ends with a generic family, which every character is found in: the one of `own` is the last)
  const cut = own.lastIndexOf(',')
  const names = base.slice(0, base.lastIndexOf(',') + 1)
  return cut < 0 || !names ? own : `${own.slice(0, cut)}, ${names}${own.slice(cut + 1)}`
}

interface Looks {
  latin: RunStyle
  ea: RunStyle
  cs: RunStyle
}
const looks = new WeakMap<RunStyle, Looks>()

function looksOf(s: RunStyle): Looks {
  let l = looks.get(s)
  if (!l) {
    const base = latinLook(s)
    // (a run marked as one of a complex script has none of the other's bold and italic)
    const marked = !!(s.rtl || s.cs)
    looks.set(
      s,
      (l = {
        latin: base,
        ea: s.fontEa && s.fontEa !== s.font ? { ...base, font: overFont(s.fontEa, s.font) } : base,
        cs: {
          ...base,
          font: overFont(s.fontCs, s.font),
          sz: s.szCs ?? s.sz,
          b: s.bCs ?? (marked ? false : s.b),
          i: s.iCs ?? (marked ? false : s.i),
        },
      }),
    )
  }
  return l
}

/** the characters [from, to) of a run's text and the look they have */
export interface ScriptPart {
  from: number
  to: number
  s: RunStyle
}

/** The parts of a run's text that look different, in order. Undefined: all of it has the look `s` has for Latin text. */
export function scriptParts(text: string, s: RunStyle | undefined): ScriptPart[] | undefined {
  if (!s || !text || !OWN.some((k) => s[k] !== undefined)) return undefined
  const l = looksOf(s)
  if (s.rtl || s.cs) return [{ from: 0, to: text.length, s: l.cs }]
  const isEa = s.hintEa ? eaHinted : eaChar
  const some = [isEa.test(text) && l.ea !== l.latin, csChar.test(text)]
  if (!some[0] && !some[1]) return undefined
  const out: ScriptPart[] = []
  let at = 0
  for (const ch of text) {
    const last = out[out.length - 1]
    // (the space between East Asian words is that of the Latin font, as in Word)
    const look = STAYS.test(ch) && !(ch === ' ' && last?.s === l.ea) ? last?.s : some[0] && isEa.test(ch) ? l.ea : csChar.test(ch) ? l.cs : l.latin
    if (last && look === last.s) last.to = at + ch.length
    else out.push({ from: at, to: at + ch.length, s: look ?? l.latin })
    at += ch.length
  }
  return out
}

/** the look of a run in one piece: that of a run marked as one of a complex script (`w:rtl`, `w:cs`), else as it is */
export const wholeLook = (s: RunStyle): RunStyle => (s.rtl || s.cs ? looksOf(s).cs : s)

/** what is set on text by hand (a font, a size, bold, italic) is set for every script, as in the file */
export function everyScript(s: Partial<RunStyle>): Partial<RunStyle> {
  const out = { ...s }
  if ('font' in s) out.fontEa = out.fontCs = s.font
  if ('sz' in s) out.szCs = s.sz
  if ('b' in s) out.bCs = s.b
  if ('i' in s) out.iCs = s.i
  return out
}
