import type { ChartModel } from '../xlsx/chart'
/** Geometry in px (96 dpi, EMU/9525); font sizes in pt. */

export type Fill =
  /** `patt`: a pattern fill, `c` its foreground (what a renderer without patterns paints) */
  | { t: 'solid'; c: string; patt?: { prst: string; bg: string } }
  | { t: 'grad'; css: string }
  /** `tiling`: how a tiled picture is laid (`tile` set): offset px, scale 0-1, mirroring, the corner it starts from */
  | { t: 'img'; target: string; tile?: boolean; tiling?: Tiling }
  | { t: 'none' }

export interface Tiling {
  tx: number
  ty: number
  sx: number
  sy: number
  flip?: 'x' | 'y' | 'xy'
  algn?: string
}

/** the size of a line end: sm, med (default) or lg, across (`w`) and along (`len`) the line */
export type EndSize = 'sm' | 'med' | 'lg'

export interface Stroke {
  c: string
  w: number
  dash?: string
  /** line ends: triangle, stealth, diamond, oval, arrow */
  head?: string
  tail?: string
  headW?: EndSize
  headLen?: EndSize
  tailW?: EndSize
  tailLen?: EndSize
}

/** an outer shadow as the file gives it: color (with its alpha), blur radius and offset in px, scale about `algn` */
export interface Shadow {
  c: string
  blur: number
  dx: number
  dy: number
  sx?: number
  sy?: number
  /** the point the shadow is scaled about: tl, t, tr, l, ctr, r, bl, b (default), br */
  algn?: string
}

export interface Box {
  x: number
  y: number
  w: number
  h: number
  rot?: number
  flipH?: boolean
  flipV?: boolean
}

/** a move of a slide show that names no slide: what `ppaction://hlinkshowjump` says */
export type ShowJump = 'next' | 'previous' | 'first' | 'last' | 'lastviewed' | 'end'

/** what a click does in a slide show: one of the three, `show` before `jump` */
export interface ClickAction {
  /** an address as the file has it: open it only through `openHref` */
  href?: string
  /** a slide of this presentation (its index) */
  jump?: number
  show?: ShowJump
}

export interface TRun {
  text: string
  sz: number
  b?: boolean
  i?: boolean
  u?: boolean
  strike?: boolean
  color?: string
  font?: string
  baseline?: number
  caps?: boolean
  href?: string
  hl?: string
  br?: boolean
  /** a link to a slide of this presentation (its index), not an address */
  jump?: number
  /**
   * a link to the next, previous, first, last or last viewed slide, or to the end of the show. A show goes by this one:
   * which slide is next depends on the hidden ones, `jump` is the slide in the order of the file (what a PDF links to)
   */
  show?: ShowJump
  /** slide field (number/date): kept as an object when editing */
  fld?: boolean
  /** [paragraph, run] index in the original shape XML */
  src?: [number, number]
}

export interface TPara {
  algn: 'left' | 'center' | 'right' | 'justify'
  marL: number
  indent: number
  /** line height multiplier or px */
  lnPct?: number
  lnPx?: number
  spcBef: number
  spcAft: number
  bullet?: { text: string; color?: string; font?: string; sz: number }
  /** outline level and bullet kind (editor state) */
  lvl?: number
  buKind?: 'none' | 'bullet' | 'number'
  runs: TRun[]
  endSz: number
  /** template paragraph index in the original shape XML */
  k?: number
}

export interface TextBody {
  anchor: 't' | 'ctr' | 'b'
  ins: [number, number, number, number]
  wrap: boolean
  vert?: string
  paras: TPara[]
  /** placeholder without text (editable, invisible when viewing) */
  empty?: boolean
  /** text columns: how many, and the gap between them (px) */
  cols?: { n: number; spc: number }
  /** `norm`: text shrinks to fit the shape; `shape`: the shape grows to fit its text */
  autofit?: 'norm' | 'shape'
}

/** `top`: id of the slide-level element (selection / move); `sid`: own id of a text shape (text editing); `action`: the shape's own, or its group's */
export type SlideEl = (
  | { t: 'shape'; box: Box; geom: string; adj?: Record<string, number>; fill?: Fill; stroke?: Stroke; text?: TextBody; path?: string; sid?: number; shadow?: Shadow
      /** it draws nothing and is kept for its action: there for a slide show's click only, not for the editor, the view or a picture of the slide */
      unseen?: boolean }
  | { t: 'pic'; box: Box; target?: string; crop?: [number, number, number, number]; stroke?: Stroke; geom?: string; video?: boolean; shadow?: Shadow }
  /** `sid`: id of the graphic frame, on the slide's own tables (cell text editing) */
  | { t: 'table'; box: Box; cols: number[]; rows: { h: number; cells: TCell[] }[]; sid?: number }
  | { t: 'placeholder'; box: Box; label: string }
  /** a chart, drawn from the values saved with it */
  | { t: 'chart'; box: Box; model: ChartModel }
) & { top?: number; action?: ClickAction }

/** 'text', 'line', 'image' or any DrawingML preset geometry name (rect, ellipse, star5, chevron…) */
export type ShapeKind = 'text' | 'line' | 'image' | (string & {})

export type ShapeOp =
  | { op: 'xfrm'; top: number; box: Box }
  | { op: 'delete'; top: number }
  | { op: 'fill'; top: number; color: string | null }
  | { op: 'line'; top: number; color?: string | null; w?: number; dash?: string }
  | { op: 'order'; top: number; to: 'front' | 'back' | 'forward' | 'backward' }
  | { op: 'duplicate'; top: number; dx?: number; dy?: number }
  /** vertical text anchor of a text shape (by shape id) */
  | { op: 'anchor'; sid: number; anchor: 't' | 'ctr' | 'b' }
  /** slide background color (null = follow layout) */
  | { op: 'bg'; color: string | null }
  | { op: 'insert'; kind: ShapeKind; box: Box; text?: string; rid?: string }

export type SlideOp =
  | { op: 'add'; after: number; layout?: 'title' | 'content' | 'blank' }
  | { op: 'duplicate'; index: number }
  | { op: 'delete'; index: number }
  | { op: 'move'; from: number; to: number }
  | { op: 'hide'; index: number; hidden: boolean }

export interface TCell {
  text?: TextBody
  fill?: Fill
  bl?: Stroke
  br?: Stroke
  bt?: Stroke
  bb?: Stroke
  colSpan: number
  rowSpan: number
  hidden: boolean
}

export interface SlideModel {
  index: number
  /** the number the slide shows: its place, counted from the presentation's `firstNumber` */
  number?: number
  w: number
  h: number
  bg?: Fill
  els: SlideEl[]
  /**
   * The frame of each group of the slide, by its id (the `top` of what it holds), with its own rotation and flips:
   * what moving or sizing the group changes. (What it holds is drawn where the group puts it, each element turned.)
   */
  groups?: Record<number, Box>
  notes?: string
  hidden?: boolean
  /** the text of its title placeholder */
  title?: string
}

export interface PresentationMeta {
  w: number
  h: number
  /** the notes pages' size, px (default 720 × 960, portrait letter-ish as PowerPoint's 7.5 × 10 in) */
  notesW?: number
  notesH?: number
  count: number
  /** the number of the first slide, "Number slides from" (1 unless the file says otherwise; may be 0) */
  firstNumber: number
  slides: { index: number; path: string; hidden: boolean }[]
}

export interface PRunSet {
  b?: boolean
  i?: boolean
  u?: boolean
  strike?: boolean
  sz?: number
  color?: string | null
  font?: string
  hl?: string | null
  /** percent of the font size (+30 superscript, -25 subscript), null = normal */
  baseline?: number | null
}

export interface PRunSpec {
  text: string
  src?: [number, number]
  set?: PRunSet
  fld?: boolean
}

export interface PParaSpec {
  k?: number
  algn?: 'left' | 'center' | 'right' | 'justify'
  /** outline level 0-8 */
  lvl?: number
  bullet?: 'none' | 'bullet' | 'number'
  /** line spacing multiplier */
  lnPct?: number
  runs: PRunSpec[]
}
