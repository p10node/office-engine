/**
 * What is on a sheet, as the elements slides are drawn from, in a box of the size it has there: the screen, a print and a
 * PDF draw the same. Nothing here reads a file (drawings.ts does), so the view carries no reader.
 */
import { geomPaths } from '../pptx/geometry'
import { onSide, throughGroup } from '../pptx/group'
import type { Box, SlideEl } from '../pptx/types'
import type { SheetDrawing } from './drawings'

/**
 * The box an anchored object has before it is turned. Excel anchors a shape turned by 45° to under 135°, or 225° to under
 * 315°, at the box of the unturned shape with its sides exchanged about the same centre (at any other angle: at the
 * unturned box), so the unturned one is that again.
 */
export function unturned(rot: number | undefined, w: number, h: number): { x: number; y: number; w: number; h: number } {
  return onSide(rot) ? { x: (w - h) / 2, y: (h - w) / 2, w: h, h: w } : { x: 0, y: 0, w, h }
}

/** whether a line along a row or a column is on one that is hidden: it goes with it */
export function collapsed(d: Pick<SheetDrawing, 'flat' | 'from' | 'to'>, rowSize: (r: number) => number, colSize: (c: number) => number): boolean {
  const { from, to } = d
  if (!d.flat || !from || !to) return false
  return (from.r === to.r && from.dy === to.dy && !rowSize(from.r)) || (from.c === to.c && from.dx === to.dx && !colSize(from.c))
}

/** A picture with more than its bitmap over its anchor, in a box of the anchor's size */
export function sheetPicture(d: SheetDrawing, w: number, h: number): Extract<SlideEl, { t: 'pic' }> {
  const { rot, flipH, flipV, geom = 'rect', ...look } = d.look ?? {}
  const turn = (((rot ?? 0) % 360) + 360) % 360
  const box: Box = { ...unturned(turn, w, h), ...(turn ? { rot: turn } : {}), ...(flipH ? { flipH } : {}), ...(flipV ? { flipV } : {}) }
  return { t: 'pic', ...look, geom, box, target: d.target, alt: d.title }
}

/** `el` in a space stretched by `ch.sx` and `ch.sy`: its box moves and grows, its text and lines keep their size */
function stretched(el: SlideEl, ch: { x: number; y: number; sx: number; sy: number }): SlideEl {
  const box = throughGroup(el.box, { x: 0, y: 0, w: 0, h: 0 }, ch)
  if (el.t !== 'shape' || el.geom !== 'custom' || !el.frame) return { ...el, box }
  const paths = geomPaths(el.frame, box.w, box.h, el.adj)
  return { ...el, box, ...(el.path !== undefined ? { path: paths.map((p) => p.d).join(' ') } : {}), ...(el.paths ? { paths } : {}) }
}

/**
 * The shapes of a drawing at `w` × `h` px, as one object. They were read at the size the sheet's rows and columns give
 * them; a view may give another (a row grown for its wrapped text, a column being dragged), and a resize of cells
 * stretches the shapes without their text, as Excel does.
 */
export function sheetShapes(d: SheetDrawing, w: number, h: number): Extract<SlideEl, { t: 'diagram' }> {
  const sx = d.w && d.w > 0 ? w / d.w : 1
  const sy = d.h && d.h > 0 ? h / d.h : 1
  const same = Math.abs(sx - 1) < 1e-3 && Math.abs(sy - 1) < 1e-3
  const els = same ? d.els! : d.els!.map((el) => stretched(el, { x: 0, y: 0, sx, sy }))
  return { t: 'diagram', box: { x: 0, y: 0, w, h }, w, h, els }
}
