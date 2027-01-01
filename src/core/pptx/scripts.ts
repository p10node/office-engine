/** The fonts of a slide's text by script: one for Latin letters, one for East Asian text, one for complex scripts. Which of them a character has is told as in documents. */
import { scriptParts } from '../docx/scripts'
import type { TRun } from './types'

type Fonts = Pick<TRun, 'font' | 'fontEa' | 'fontCs'>

/** the characters [from, to) of a text, and their font where it is not the one of Latin letters */
export interface FontPart {
  from: number
  to: number
  font?: string
}

/** the parts of `text` that are in different fonts, in order; undefined: all of it is in the font of Latin letters */
export function fontParts(text: string, { font, fontEa, fontCs }: Fonts): FontPart[] | undefined {
  if (!fontEa && !fontCs) return undefined
  const out: FontPart[] = []
  for (const { from, to, s } of scriptParts(text, { font, fontEa, fontCs }) ?? []) {
    const own = s.font === font ? undefined : s.font
    const last = out.at(-1)
    if (last && last.font === own) last.to = to
    else out.push({ from, to, font: own })
  }
  return out.some((p) => p.font) ? out : undefined
}

/** a run as it is drawn: one that is all of another script is in that font alone, its line too. (The line of any other is that of its Latin letters' font) */
export function inOneFont<R extends Fonts & Pick<TRun, 'text'>>(r: R): R {
  const parts = fontParts(r.text, r)
  return parts?.length === 1 ? { ...r, font: parts[0].font, fontEa: undefined, fontCs: undefined } : r
}
