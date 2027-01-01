import { gone } from './hidden'
import type { Block, Paragraph, ParaStyle } from './types'

/** what automatic spacing (w:beforeAutospacing, w:afterAutospacing) is, pt: as in HTML */
export const AUTO_SPACE = 14
/** and in a document that adds the spaces up (w:doNotUseHTMLParagraphAutoSpacing) */
const AUTO_ADDED = { before: 5, after: 10 }

/** the space a paragraph or a style says it has above and below it, an automatic one as the number it is between two paragraphs */
export const saidSpace = (ps: ParaStyle) => ({ before: ps.beforeAuto ? AUTO_SPACE : ps.before, after: ps.afterAuto ? AUTO_SPACE : ps.after })

/**
 * The block before (`d` -1) or after (1) block `i` of a body, a cell, a header, a note or a text box. Neither a section's
 * end nor what takes no place (`gone`) is one.
 */
export function beside(blocks: Block[], i: number, d: 1 | -1): Block | undefined {
  let k = i + d
  while (k >= 0 && k < blocks.length && (blocks[k].t === 'sect' || gone(blocks, k))) k += d
  return blocks[k]
}

/** no space between two paragraphs of one style that leave it out (w:contextualSpacing), nor an automatic one between two items of a list */
const oneStyle = (p: Paragraph, other: Block | undefined) => !!p.ps.contextual && other?.t === 'p' && other.sid === p.sid
const oneList = (p: Paragraph, other: Block | undefined) => p.marker?.list !== undefined && other?.t === 'p' && other.marker?.list === p.marker.list

/** `b` is what follows a page break inside the paragraph `a` is of: there is no space above or below the break */
const onePara = (a: Block | undefined, b: Block | undefined) => a?.t === 'p' && b?.t === 'p' && !!b.pb && a.pid === b.pid && (a.pid !== undefined || a.ps === b.ps)

function ownAfter(p: Paragraph, next: Block | undefined, add: boolean, cell: boolean): number {
  if (onePara(p, next) || oneStyle(p, next)) return 0
  if (!p.ps.afterAuto) return p.ps.after ?? 0
  if (oneList(p, next)) return 0
  if (add) return AUTO_ADDED.after
  return cell && !next && !p.marker ? 0 : AUTO_SPACE
}

function ownBefore(p: Paragraph, prev: Block | undefined, add: boolean): number {
  if ((onePara(prev, p) && !p.leads) || oneStyle(p, prev)) return 0
  if (!p.ps.beforeAuto) return p.ps.before ?? 0
  if (oneList(p, prev)) return 0
  if (add) return AUTO_ADDED.before
  return prev ? AUTO_SPACE : 0
}

/**
 * The space above and below a paragraph (pt), as its neighbours leave it. Between two paragraphs is the larger of the
 * space after the first and the space before the second: the second gives up as much of its own as the first has.
 * (At the top of a page there may be none at all, see `dropsSpace`.) The parts a page break cuts a paragraph into leave
 * each other none. `add`: the document has the two added up (w:doNotUseHTMLParagraphAutoSpacing). `cell`: `next`
 * undefined is the end of a table cell, where an automatic space is left out, as at the top of a text.
 */
export function spaceOf(p: Paragraph, prev: Block | undefined, next: Block | undefined, add = false, cell = false): { before: number; after: number } {
  const before = ownBefore(p, prev, add)
  return { before: add || prev?.t !== 'p' ? before : Math.max(0, before - ownAfter(prev, p, add, cell)), after: ownAfter(p, next, add, cell) }
}

/**
 * How the page or column began that a paragraph stands at the top of: with the document or a section, by a break of the
 * paragraph itself ("page break before", or the break its text begins with), or after the text before it, which filled the
 * page or ended with a break
 */
export type Begun = 'section' | 'own' | 'after'

/** the last two of them, for a paragraph (or the part of one behind a break) that begins a page or column */
export const breakOf = (p: Paragraph): Begun => (p.br && !p.leads ? 'after' : 'own')

/**
 * Whether the space above a paragraph is left out at the top of a page or column that began so, as in Word. `modern`: the
 * document is laid out as from Word 2013 on (`DocxMeta.modern`); in one from before, a break of its own keeps the space.
 */
export const dropsSpace = (begun: Begun, modern: boolean | undefined): boolean => begun === 'after' || (begun === 'own' && !!modern)
