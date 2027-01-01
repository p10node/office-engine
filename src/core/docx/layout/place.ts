/**
 * Where a floating object stands on its page: from the page, the margins, the column or its paragraph, at its offsets or
 * aligned in that frame. One rule for the pages of a PDF and for the pages on screen. All lengths are px. `even`: an even
 * one of facing pages, whose inside is on its right.
 */
import { turnedSize } from '../shapes'
import type { Float, Inline, PageSetup, Paragraph } from '../types'
import { belowSolid, lineRoom, type Placed } from '../wrap'

const PX = 96 / 72

export function placeFloat(fl: Float, w: number, h: number, colX: number, colW: number, paraTop: number, s: Pick<PageSetup, 'w' | 'h' | 'ml' | 'mr' | 'mt' | 'mb'>, even = false): { x: number; y: number } {
  const W = s.w * PX
  const H = s.h * PX
  const ml = s.ml * PX
  const mr = s.mr * PX
  const mt = s.mt * PX
  const mb = s.mb * PX
  const across = { page: [0, W], margin: [ml, W - ml - mr], column: [colX, colW], character: [colX, colW], text: [colX, colW], char: [colX, colW], leftMargin: [0, ml], rightMargin: [W - mr, mr], insideMargin: even ? [W - mr, mr] : [0, ml], outsideMargin: even ? [0, ml] : [W - mr, mr] } as Record<string, [number, number]>
  const down = { page: [0, H], margin: [mt, H - mt - mb], paragraph: [paraTop, 0], line: [paraTop, 0], text: [paraTop, 0], topMargin: [0, mt], bottomMargin: [H - mb, mb], insideMargin: [0, mt], outsideMargin: [H - mb, mb] } as Record<string, [number, number]>
  const [hx, hw] = across[fl.hRel] ?? across.column
  const [vy, vh] = down[fl.vRel] ?? down.paragraph
  const al = (a: string | undefined, start: number, size: number, own: number, off: number) =>
    a === 'center' ? start + (size - own) / 2 : a === 'right' || a === 'bottom' || a === 'outside' ? start + size - own : a === 'left' || a === 'top' || a === 'inside' ? start : start + off
  let x = al(even && fl.hAlign === 'inside' ? 'right' : even && fl.hAlign === 'outside' ? 'left' : fl.hAlign, hx, hw, w, fl.xPct === undefined ? fl.x * PX : fl.xPct * hw)
  let y = al(fl.vAlign, vy, vh, h, fl.yPct === undefined ? fl.y * PX : fl.yPct * vh)
  // (a float of a paragraph stays on its page)
  if ((fl.vRel === 'paragraph' || fl.vRel === 'line' || fl.vRel === 'text') && y + h > H) y = Math.max(0, H - h)
  if (x + w > W && fl.hRel !== 'page') x = Math.max(0, W - w)
  return { x, y }
}

/** where a float stands and the size it is drawn in: what a line of a page, its foot or a cell gives it */
type Box = { x: number; y: number; w: number; h: number }

/**
 * `placeFloat`, with what a turned picture adds: an offset says where its unturned frame is, the picture keeps its
 * centre (`lean`: how far the turned frame reaches past the unturned one, left and above)
 */
export function placeObject(fl: Float, w: number, h: number, colX: number, colW: number, paraTop: number, s: Parameters<typeof placeFloat>[6], even = false, lean?: readonly [number, number]): { x: number; y: number } {
  const at = placeFloat(fl, w, h, colX, colW, paraTop, s, even)
  if (!fl.hAlign) at.x -= lean?.[0] ?? 0
  if (!fl.vAlign) at.y -= lean?.[1] ?? 0
  return at
}

/**
 * Where a floating table stands: as a drawing of its size does, and below the floating tables before it that it may not
 * overlap (w:tblOverlap). `out`: what of it is outside of its place, left and right (`floatReach`, pt). Unlike a drawing it is held on the paper: what hangs off it could be neither read nor edited.
 */
export function placeTableFloat(fl: Float, w: number, h: number, colX: number, colW: number, paraTop: number, s: Parameters<typeof placeFloat>[6], even: boolean, floats: readonly Placed[], out: readonly number[] = [0, 0]): { x: number; y: number } {
  const at = placeFloat(fl, w - (out[0] + out[1]) * PX, h, colX, colW, paraTop, s, even)
  const hold = (v: number, size: number, own: number) => Math.max(0, Math.min(v, size * PX - own))
  at.x = hold(at.x - out[0] * PX, s.w, w)
  at.y = hold(at.y, s.h, h)
  if (fl.noOverlap) at.y = hold(belowSolid(floats, at.x, w, at.y, h), s.h, h)
  return at
}

/** what of the page's height a floating table may take, and still leave a line: a higher one is laid out in the flow */
export const floatsTable = (h: number, body: number): boolean => h <= body - 48

/** what a float of a cell is placed by: what is from the column, the text or the margin is from the cell */
const BY_CELL = { across: new Set(['column', 'character', 'char', 'text', 'margin']), down: new Set(['paragraph', 'line', 'text']) }
/** (a frame no float is held inside: a cell has no page of its own) */
const NO_PAGE = { w: 1e7, h: 1e7, ml: 0, mr: 0, mt: 0, mb: 0 }

/** whether a float anchored in a table cell is placed by the cell, not by the page */
export const byCell = (fl: Float): boolean => !fl.outOfCell && BY_CELL.across.has(fl.hRel) && BY_CELL.down.has(fl.vRel)

/** where a float placed by its cell stands: the cell's text is `width` px wide from `colX` */
export function placeInCell(fl: Float, w: number, h: number, colX: number, width: number, paraTop: number, lean?: readonly [number, number]): { x: number; y: number } {
  return placeObject({ ...fl, hRel: 'column' }, w, h, colX, width, paraTop, NO_PAGE, false, lean)
}

/** a float of a cell stays on its page as well (see `placeFloat`): `box` is moved there */
export function holdOnPage(box: Box, fl: Float, s: Pick<PageSetup, 'w' | 'h'>): void {
  const [W, H] = [s.w * PX, s.h * PX]
  if ((fl.vRel === 'paragraph' || fl.vRel === 'line' || fl.vRel === 'text') && box.y + box.h > H) box.y = Math.max(0, H - box.h)
  if (box.x + box.w > W && fl.hRel !== 'page') box.x = Math.max(0, W - box.w)
}

/** how many places each layer of floats has: the `z` of one (see `Float`) is below it, as Word has them */
export const PLACES = 503316480

/**
 * Where a float is drawn, as one number (a `z-index`: it fits one): below zero those behind the text, under its shading
 * too, which has -1 for itself; above zero those over it. In both the higher `z` is on top, whatever paragraph it is
 * of; of those with one `z` the later one. The header and footer have an order of their own: with their text they are
 * under all of the body.
 */
export const levelOf = (fl: Float): number => (fl.z ?? 1) - (fl.behind ? PLACES + 1 : 0)

/** what floats draw, in the order to draw it in; `level`: that of the float each is of (see `levelOf`) */
export const stacked = <T>(items: readonly T[], level: ReadonlyMap<T, number>): T[] => [...items].sort((a, b) => level.get(a)! - level.get(b)!)

/**
 * Which floats of a header (or of a footer) are under its text, over its shading: the text does not go round them here,
 * so one that it goes round in Word would else hide it. With each go those it lies over: what is over what stays as the
 * file says. `all`: in the order of the text; the others not behind the text cover it, as in Word.
 */
export function underText(all: readonly (Box & { fl: Float })[]): boolean[] {
  const under = all.map(({ fl }) => !fl.behind && fl.wrap !== 'none')
  if (!under.includes(true)) return under
  const over = all.flatMap(({ fl }, i) => (fl.behind ? [] : [i])).sort((a, b) => levelOf(all[b].fl) - levelOf(all[a].fl) || b - a)
  over.forEach((i, k) => {
    const a = all[i]
    under[i] ||= over.slice(0, k).some((j) => {
      const b = all[j]
      return under[j] && a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h
    })
  })
  return under
}

type Floating = Extract<Inline, { t: 'img' | 'box' | 'shape' }> & { fl: Float }

/**
 * Whether a floating object takes no room in the line of its character on the page on screen, and is drawn where the
 * file puts it: every one in the body, its cells, a header or a footer. What the PDF draws in the line or not at all
 * stays as it is: a picture that is not in the file, hidden text, a rule.
 */
export function takesNoRoom(x: Inline): x is Floating {
  if ((x.t !== 'img' && x.t !== 'box' && x.t !== 'shape') || !x.fl) return false
  if (x.t === 'img') return x.away === undefined && (!x.hidden || !!x.beside)
  if (x.t === 'box') return !x.hidden
  return !x.rule && !!(x.w || x.h) && !!(x.diagram || x.wm || x.chart || x.label)
}

/** whether text goes round one that takes no room (not in a header or footer, whose text stands over it: see `underText`) */
export const wrapsText = (x: Inline): x is Floating => takesNoRoom(x) && x.fl.wrap !== 'none'

/**
 * Whether a shape wider than the text of its table cell is cut there, as the PDF cuts it (`paraSegs`): one with text
 * round it that is placed across by the text
 */
export const cutByCell = (x: Floating): boolean => x.t === 'shape' && !x.label && x.fl.wrap !== 'none' && ['column', 'character', 'text', 'char'].includes(x.fl.hRel)

/**
 * The size a float is drawn in (px), as the PDF has it: of a turned picture its turned frame, with `lean` past it.
 * `cell`: how wide the text of the table cell is that it is in.
 */
export function floatSize(x: Floating, cell?: number): { w: number; h: number; lean?: [number, number] } {
  const w = x.w * PX
  const h = x.h * PX
  if (x.t !== 'img') return { w: cell !== undefined && cutByCell(x) ? Math.min(w, Math.max(1, cell)) : w, h }
  const room = turnedSize(w, h, x.group ? undefined : x.look?.rot)
  const lean: [number, number] | undefined = room.w !== w || room.h !== h ? [(room.w - w) / 2, (room.h - h) / 2] : undefined
  if (!x.beside) return { ...room, lean }
  const all = [x.beside.before?.box, x.hidden ? undefined : room, x.beside.after?.box].filter((b) => !!b)
  return { w: all.reduce((n, b) => n + b.w, 0), h: Math.max(0, ...all.map((b) => b.h)), lean }
}

/** what a float's height on the page is counted from when it goes with its paragraph */
export const BY_PARAGRAPH = new Set(['paragraph', 'line', 'text'])

/**
 * How far (px) the first line of a paragraph, `lh` high, is taken down by the paragraph's own floats that no text stands
 * beside: what is kept with the paragraph goes to the next page with it where they and that line do not fit. `tall`: how
 * high a text box is with its text in it.
 */
export function takenDown(p: Paragraph, lh: number, colX: number, colW: number, s: Parameters<typeof placeFloat>[6], tall: (x: Floating) => number | undefined): number {
  const floats: Placed[] = []
  for (const x of p.runs) {
    if (!wrapsText(x) || !BY_PARAGRAPH.has(x.fl.vRel)) continue
    const { w, h: own, lean } = floatSize(x)
    const h = tall(x) ?? own
    floats.push({ ...placeObject(x.fl, w, h, colX, colW, 0, s, false, lean), w, h, fl: x.fl })
  }
  return floats.length ? lineRoom(floats, colX, colW, 0, lh).top : 0
}
