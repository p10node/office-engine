import { useState, type CSSProperties } from 'react'
import { BLACK_INK, cssPaint, WHITE_INK } from '../../core/color'
import { contrast } from '../../core/xlsx/chart-labels'
import type { CellCss } from '../../core/xlsx/types'
import { useIsoLayoutEffect } from '../common/hooks'

/** a box on the grid, in its pixels */
type Box = { x: number; y: number; w: number; h: number }

/** lines the editor of a cell has at least, when its text needs them: near the lower edge it goes up for them */
const LEAST = 5
/** the width goes by steps: not another layout of the sheet for each letter */
const STEP = 16

/** what of the format of a cell its text has in the editor too */
const OF_TEXT = ['fontFamily', 'fontSize', 'fontWeight', 'fontStyle', 'textDecoration', 'textDecorationStyle', 'color', 'paddingLeft', 'paddingRight'] as const

/**
 * The look of the editor of a cell of the format `css`: that of the cell, so that the text stays as it is, where it is,
 * when an edit begins and ends. (Not in a color its number format gives: that is the color of the number it had.)
 */
export function editorLook(css: CellCss | undefined, base: CellCss) {
  const text: CellCss = { ...base }
  for (const k of OF_TEXT) if (css?.[k] !== undefined) text[k] = css[k]
  const paint = cssPaint(css?.background)
  const fill = paint === 'transparent' ? undefined : paint
  const on = fill ?? WHITE_INK
  // (a text hidden by having the color of its cell is seen while it is edited)
  if (contrast(String(text.color), on) < 1.2) text.color = contrast(WHITE_INK, on) >= 3 ? WHITE_INK : BLACK_INK
  return {
    /** font, color and indent */
    text: text as CSSProperties,
    fill: fill && { background: fill },
    align: css?.textAlign as CSSProperties['textAlign'],
    /** the share of the height the text leaves free that is above it */
    above: css?.alignItems === 'flex-start' ? 0 : css?.alignItems === 'center' ? 0.5 : 1,
    /** the color of a reference in a formula: one that cannot be read on the fill is mixed with the text's */
    reference: (color: string) => (fill && contrast(color, fill) < 3 ? `color-mix(in srgb, ${color} 40%, ${text.color})` : color),
  }
}

/**
 * The place of the editor of a cell: over the cell (`cell`), as wide as its longest line up to the right edge of the
 * grid (`room`), then as high as the lines its text is broken into, down to the lower edge; past that it scrolls. The
 * text is laid out in `ruler`, an element with the editor's look (`look`: measured again when it or a font changes),
 * before anything is painted. `cell` null: no editor.
 */
export function useEditBox(ruler: React.RefObject<HTMLElement | null>, text: string, cell: Box | null, room: { w: number; h: number }, look: string) {
  const [fit, setFit] = useState({ w: 0, h: 0, line: 0 })
  const least = cell ? cell.w + 2 : 0
  const most = cell ? Math.max(least, room.w - cell.x + 1) : 0
  useIsoLayoutEffect(() => {
    const el = ruler.current
    if (!el || !cell) return
    // (a line break at the end begins a line, as in a text field)
    el.textContent = text + '\u200b'
    el.style.width = 'max-content'
    const need = el.offsetWidth + 2
    const w = need <= least ? least : Math.min(most, Math.ceil(need / STEP) * STEP)
    el.style.width = `${w}px`
    const h = el.offsetHeight
    const line = parseFloat(getComputedStyle(el).lineHeight) || 18
    el.textContent = ''
    setFit((f) => (f.w === w && f.h === h && f.line === line ? f : { w, h, line }))
  }, [text, least, most, look, !cell]) // eslint-disable-line react-hooks/exhaustive-deps
  if (!cell) return undefined
  // (one line is in the cell's own box, however closely it fits)
  const h = fit.h - 2 <= cell.h + 2 ? cell.h + 2 : fit.h
  const below = room.h - cell.y + 1
  // (a cell scrolled out below keeps its editor out of view; lines of a large font may be higher than the grid)
  const tall = Math.max(cell.h + 2, Math.min(h, below > 0 ? Math.max(below, Math.min(LEAST * fit.line, room.h)) : h))
  const up = below > 0 ? Math.max(0, tall - Math.max(below, cell.h + 2)) : 0
  // (`wider`: than the cell; `free`: the height the text leaves)
  return { left: cell.x - 1, top: cell.y - 1 - up, width: Math.max(least, Math.min(most, fit.w)), height: tall, scrolls: tall < h, wider: fit.w > least, free: Math.max(0, tall - fit.h) }
}
