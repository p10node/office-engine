import type { MNode } from '../math/tex'
import type { ChartModel } from '../xlsx/chart'
import type { TextSize } from './fit'
import type { GeomDef, GeomPath } from './geometry'
/** Geometry in px (96 dpi, EMU/9525); font sizes in pt. */

/**
 * A gradient as the file gives it (`a:gradFill`). What is painted of it is worked out in one place, for the screen and for
 * pages (gradient.ts).
 */
export interface Gradient {
  /** the colors (`#rrggbb` or `rgba()`), each at its place, 0-1, in order */
  stops: { at: number; c: string }[]
  /** a straight one: the way it runs, degrees clockwise from left to right (absent: from left to right) */
  ang?: number
  /**
   * One around a place: the first color is in the rectangle that lies `to` in from the left, top, right and bottom
   * (fractions of the box; it may be a point, and outside), the last is reached at the corners of the box, or of the
   * rectangle `tile` in from its sides. `rect`: along the four sides instead of in circles (`shape` is drawn in circles)
   */
  path?: { kind: 'circle' | 'rect' | 'shape'; to: [number, number, number, number]; tile?: [number, number, number, number] }
}

/**
 * `under`: the fill is the slide's background and spans the slide, not the shape: what of it lies under the shape shows
 * (a shape of *Slide background fill*, `useBgFill`)
 */
export type Fill = FillPaint & { under?: true }

type FillPaint =
  /** `patt`: a pattern fill, `c` its foreground (what a renderer without patterns paints) */
  | { t: 'solid'; c: string; patt?: { prst: string; bg: string } }
  | { t: 'grad'; grad: Gradient }
  /**
   * `tiling`: how a tiled picture is laid (`tile` set): offset px, scale 0-1, mirroring, the corner it starts from;
   * `at`: where a stretched picture lies when not exactly over the box, in fractions of it (see `stretched`);
   * `still`: it is not to turn or flip with its shape
   */
  | { t: 'img'; target: string; tile?: boolean; tiling?: Tiling; at?: [number, number, number, number]; fx?: PicFx; still?: boolean }
  | { t: 'none' }

/** how a picture's colors are changed (the effects of its `a:blip`) */
export interface PicFx {
  /** opacity, 0-1 */
  alpha?: number
  gray?: boolean
  /** the colors its darkest and its lightest become, in gray between them */
  duotone?: [string, string]
  /** black and white: what is lighter than this (0-1) is white */
  biLevel?: number
  /** brightness and contrast, -1 to 1 */
  lum?: { bright: number; contrast: number }
  /** the pixels of one color made another, or see-through ("Set Transparent Color"): `#rrggbb` or `rgba()` */
  change?: { from: string; to: string }
}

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
  /** its color; of a gradient the first: what is drawn where a line can have one color only (the lines of a table) */
  c: string
  grad?: Gradient
  w: number
  /** dash and gap lengths, px, one after the other, as the file says them (with the caps in the dashes: `dashArray`) */
  dash?: string
  /** how its ends and those of its dashes look; absent: flat */
  cap?: 'round' | 'square'
  /** its corners; absent: round */
  join?: 'miter' | 'bevel'
  /** how far a pointed corner reaches, in widths of the line */
  miter?: number
  /** a compound line: dbl, thickThin, thinThick, tri (absent: one line) */
  cmpd?: string
  /** it lies inside the outline, not on it */
  algn?: 'in'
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
  /** slanted: how many degrees its upright lines lean (`kx`), and its level ones (`ky`) */
  kx?: number
  ky?: number
  /**
   * of a shadow scaled or slanted: it does not turn with its shape (`rotWithShape="0"`), and is laid out as the slide is,
   * about the point `algn` names of the box around the turned shape
   */
  still?: true
  /** the point the shadow is scaled and slanted about: tl, t, tr, l, ctr, r, bl, b (default), br */
  algn?: string
}

/** what more than an outer shadow is done to a shape's or a picture's outline, px: glow, soft edges, inner shadow */
export interface Effects {
  /** a halo of `r` px around the outline, in `c` (with its alpha) */
  glow?: { c: string; r: number }
  /** the edges fade out over this far */
  soft?: number
  /** a shadow cast inwards from the outline */
  inner?: { c: string; blur: number; dx: number; dy: number }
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
  /** struck through by two lines (`strike` is true too) */
  dstrike?: boolean
  color?: string
  /** the outline of the characters: its width in px and its color (of a gradient the first) */
  line?: { w: number; c: string; grad?: Gradient }
  /** the characters have no fill (`a:noFill`): their outline, if any, is all that is drawn of them */
  hollow?: true
  /** a gradient over the characters; `color` is its first stop */
  grad?: Gradient
  /** the color of the underline, where it is not the text's */
  uColor?: string
  font?: string
  baseline?: number
  caps?: boolean
  /** small capitals: the text keeps its letters */
  smallCaps?: boolean
  /** the run's language, told only where it has capitals of its own (Turkish i), for Change case */
  lang?: string
  /** an underline other than a single line: the value of `u` in the file (`dbl`, `wavy`, `dottedHeavy`…) */
  uStyle?: string
  /** letter spacing, pt */
  spc?: number
  /** the symbol font the private-use characters are of (`symbolShown`): `text` keeps them as the file has them */
  sym?: string
  /** `sym` is the run's own font: its ordinary characters are that font's too (`symbolTyped`), not only the private-use ones */
  symText?: true
  /** an equation, typeset as MathML; `text` is its linear form */
  math?: MNode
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
  /** what tells its properties in the file from another run's (editor state): none for a run that has none */
  rp?: string
}

export interface Bullet {
  text: string
  color?: string
  font?: string
  sz: number
  /** `sz` is said in points: it stays as the text shrinks to fit */
  pts?: true
  /** what it takes from the first text of its paragraph (see `markLook`) */
  b?: boolean
  i?: boolean
  strike?: boolean
  dstrike?: boolean
  spc?: number
  /** a picture bullet: the picture's part. It is drawn in the text's place, which shows where it cannot be */
  img?: string
}

/** how the text of a run looks */
export type RunLook = Omit<TRun, 'text' | 'br' | 'fld' | 'src' | 'href' | 'jump' | 'show' | 'rp' | 'math'>

export interface TPara {
  /** counts up when the editor draws the paragraph anew (editor state) */
  ver?: number
  /** `dist` (Distributed): every line fills the width, the last one too, with the same space between all its letters */
  algn: 'left' | 'center' | 'right' | 'justify' | 'dist'
  /** the paragraph says how it is aligned itself, not its style or layout (editor state) */
  algnOwn?: true
  /** a right-to-left paragraph (`rtl`): `marL` and `indent` are from the right, where its bullet is */
  rtl?: boolean
  marL: number
  marR?: number
  indent: number
  /** line height multiplier or px */
  lnPct?: number
  lnPx?: number
  spcBef: number
  spcAft: number
  /** the spacing above / below goes by the size of the text (`spcPct`), not by points: it shrinks with it */
  befPct?: true
  aftPct?: true
  bullet?: Bullet
  /** of a paragraph with no text: the bullet it gets once it has some (editor state) */
  emptyBullet?: Bullet
  /** an auto-numbered paragraph: the scheme of its number and where the list starts (editor state) */
  auto?: { type: string; startAt: number }
  /** outline level and bullet kind (editor state) */
  lvl?: number
  buKind?: 'none' | 'bullet' | 'number'
  runs: TRun[]
  endSz: number
  /**
   * How text looks here that says nothing of its own (what the level, the style and the layout give), and how the mark
   * at the end of the paragraph does (`a:endParaRPr` over that): what text typed into an empty paragraph takes. Sizes as
   * those of the runs. Only for a text that can be edited (editor state)
   */
  plain?: RunLook
  end?: RunLook
  /** tab stops by position (px from the text margin), and how far apart they are after the last one (absent: 96) */
  tabs?: SlideTabStop[]
  tabDef?: number
  /** template paragraph index in the original shape XML */
  k?: number
}

export interface SlideTabStop {
  pos: number
  a: 'left' | 'center' | 'right' | 'decimal'
}

export interface TextBody {
  anchor: 't' | 'ctr' | 'b'
  ins: [number, number, number, number]
  wrap: boolean
  /** its direction, one that `flowOf` knows; absent: across */
  vert?: string
  /** the text does not turn with its shape (*Do not rotate text*; see `uprightBox`) */
  upright?: boolean
  /** the block of text, as wide as its widest line, is centred between the sides */
  anchorCtr?: boolean
  /** the text is turned by this many degrees about the box's centre, on top of what the shape is turned by */
  rot?: number
  paras: TPara[]
  /** the space before its first paragraph and after its last one takes room (`spcFirstLastPara`) */
  edgeSpace?: boolean
  /** placeholder without text (editable, invisible when viewing) */
  empty?: boolean
  /** a placeholder of the slide's layout, and what it asks for while it is empty; absent on a shape drawn by hand */
  ph?: 'title' | 'subtitle' | 'text'
  /** text columns: how many, and the gap between them (px) */
  cols?: { n: number; spc: number }
  /** `norm`: text shrinks to fit the shape; `shape`: the shape grows to fit its text */
  autofit?: 'norm' | 'shape'
  /** what becomes of the lines there is no room for in the shape: left out (`clip`), with a … at the end of the last one
   *  shown (`ellipsis`); absent: they run out of it */
  over?: 'clip' | 'ellipsis'
  /** what the file shrinks the text by to fit: the runs' sizes here are already multiplied by it (editor state) */
  fontScale?: number
  /** the share by which the file brings the lines closer to fit (`lnSpcReduction`): in the paragraphs' `lnPct` already */
  lnReduce?: number
}

/** the effects of a group that holds an element (see group-fx.ts) */
export interface GroupFx {
  /** one group's, the same on all it holds */
  key: string
  /** in the group's own space, as a shape's is in the shape's: turned by `rot` with the group */
  shadow?: Shadow
  rot?: number
  /** glow and soft edges (PowerPoint draws no inner shadow of a group) */
  effects?: Effects
}

/** `top`: id of the slide-level element (selection / move); `sid`: own id of a text shape (text editing); `action`: the shape's own, or its group's */
export type SlideEl = (
  /**
   * `path`: a custom geometry's outline (a preset's comes from `geom` and `adj`); `paths`: its paths one by one, where
   * they are not all one plain path: each is painted by itself, filled and outlined as it says
   */
  | { t: 'shape'; box: Box; geom: string; /** the slide's title placeholder */ isTitle?: true; adj?: Record<string, number>; /** a custom geometry's, for its text rectangle (see textframe.ts) */ frame?: GeomDef; fill?: Fill; stroke?: Stroke; text?: TextBody; path?: string; paths?: GeomPath[]; sid?: number; shadow?: Shadow; effects?: Effects
      /** it draws nothing and is kept for its action: there for a slide show's click only, not for the editor, the view or a picture of the slide */
      unseen?: boolean
      /** the frame of a picture that is linked and not embedded, and its address (see `linked.ts`) */
      linked?: string }
  /** `geom`, `adj`, `paths`: the outline the picture is cut to */
  | { t: 'pic'; box: Box; target?: string; crop?: [number, number, number, number]; stroke?: Stroke; geom?: string; adj?: Record<string, number>; path?: string; paths?: GeomPath[]; fx?: PicFx; video?: boolean; shadow?: Shadow; effects?: Effects }
  /**
   * `sid`: id of the graphic frame, on the slide's own tables (cell text editing). The box is as wide as the columns;
   * `frameW`: what the file says of the frame, where that is something else.
   */
  | { t: 'table'; box: Box; frameW?: number; rtl?: boolean; cols: number[]; rows: { h: number; cells: TCell[] }[]; sid?: number; shadow?: Shadow }
  | { t: 'placeholder'; box: Box; label: string }
  /** a chart, drawn from the values saved with it */
  | { t: 'chart'; box: Box; model: ChartModel }
  /**
   * SmartArt, drawn from the drawing saved with it: one object, its frame's. `els` are placed in a space of `w` × `h`
   * px, the size the drawing was laid out for (see `fitDiagram`); none of them is selected or edited by itself.
   */
  | { t: 'diagram'; box: Box; w: number; h: number; els: SlideEl[] }
) & {
  top?: number
  action?: ClickAction
  /** the groups with effects of their own that hold it, the outermost first */
  grpFx?: GroupFx[]
  /** the alternative text the file gives (`descr`) a picture, a chart, a table, a diagram or a group */
  alt?: string
  /** drawn for a graphic frame a group holds (an object's preview): it has no fill or outline of its own, as the frame has none */
  framed?: true
}

/** 'text', 'line', 'image' or any DrawingML preset geometry name (rect, ellipse, star5, chevron…) */
export type ShapeKind = 'text' | 'line' | 'image' | (string & {})

/**
 * What a copied relationship leads to: an address, a part of the clip, or a slide of the deck it was copied from (told by
 * `mark`, so that no slide of another deck is taken for it).
 */
export type ClipRel = { type: string; url: string } | { type: string; part: number } | { type: string; slide: string; mark: string }
export interface ClipPart {
  /** content type */
  type: string
  /** the part it was in the deck it was copied from */
  name: string
  data: Uint8Array
  rels: [string, ClipRel][]
}
/** shapes copied: their XML, the namespaces it is written in, and what it names (see `clip.ts`) */
export interface ShapeClip {
  v: 1
  shapes: string[]
  ns: Record<string, string>
  /** by the relationship id the shapes name */
  rels: Record<string, ClipRel>
  parts: ClipPart[]
  /** the animations of the shapes (a `p:timing` of theirs alone, see `timing.ts`) */
  timing?: string
  /** how many effects of theirs also need another shape, and are not in `timing` */
  effectsLeft?: number
  /** by id, a mark of each shape not copied a click on which starts some of `timing` */
  triggers?: Record<string, string>
  /** a mark of all the slide's animations said of the shapes: a cut pasted back on it takes them all up again */
  said?: string
  /** the definitions (`a:tblStyle`) of the styles the shapes' tables name */
  styles?: string[]
  /** the names of the custom shows the shapes open, by number */
  shows?: Record<string, string>
  /** of the copying deck: the shapes (index in `shapes`, id on the slide) a paste could not bring back whole */
  stays?: [number, number][]
}

/** a layout a slide can have */
export interface LayoutInfo {
  /** its part */
  path: string
  name: string
  /** `p:sldLayout@type` (`title`, `obj`, `blank`…) */
  type: string
}

export type ShapeOp =
  /**
   * `rows`: of a table given another size, how high each row's text is (px) as laid out where it was resized. `size`: of
   * a shape that grows to its text and got another width, what the text takes in it
   */
  | { op: 'xfrm'; top: number; box: Box; rows?: number[]; size?: TextSize }
  /** of a placeholder that holds something an empty one stays, which the next deletion takes */
  | { op: 'delete'; top: number }
  | { op: 'fill'; top: number; color: string | null }
  | { op: 'line'; top: number; color?: string | null; w?: number; dash?: string }
  | { op: 'order'; top: number; to: 'front' | 'back' | 'forward' | 'backward' }
  | { op: 'duplicate'; top: number; dx?: number; dy?: number }
  /** vertical text anchor of a text shape (by shape id), or of the cell [row, column] of table `sid` */
  | { op: 'anchor'; sid: number; anchor: 't' | 'ctr' | 'b'; cell?: [number, number] }
  /** the shapes `tops` become one group, where the frontmost of them was (no table or placeholder goes in) */
  | { op: 'group'; tops: number[] }
  /** the shapes of a group go back to the slide, each where it was seen */
  | { op: 'ungroup'; top: number }
  /** shapes from a clipboard, `dx`, `dy` px from where they were */
  | { op: 'paste'; clip: ShapeClip; dx?: number; dy?: number }
  /** the slide gets another layout: its placeholders are matched with the layout's */
  | { op: 'layout'; layout: string }
  /**
   * Formats all the text of a shape: of a group each it holds, of a table every cell. `set`: what every run and every
   * paragraph mark gets; `step`: one size larger or smaller, each from its own; `para`: what every paragraph gets.
   */
  | { op: 'format'; top: number; set?: PRunSet; step?: 1 | -1; para?: ParaSet }
  /**
   * What texts of a shape take, by the ids of their shapes, after they got another look or their font came: those that
   * grow to their text get that size (laid out where the command was given: every copy of a room gives the same). A call
   * of these alone is no step of its own: it belongs to the last one made on the slide, and does nothing when that is undone
   */
  | { op: 'fit'; top: number; sizes: [sid: number, size: TextSize][] }
  /** slide background color (null = follow layout) */
  | { op: 'bg'; color: string | null }
  | { op: 'insert'; kind: ShapeKind; box: Box; text?: string; rid?: string }

/** a paragraph command on all the text of a shape; `lvlBy`: a level deeper or back */
export interface ParaSet {
  algn?: TPara['algn']
  bullet?: 'none' | 'bullet' | 'number'
  lnPct?: number
  lvlBy?: 1 | -1
}

export type SlideOp =
  /** `layout`: a kind, or the part of a layout; not said: that of the slide before (after a title slide, title and content) */
  | { op: 'add'; after: number; layout?: string }
  /** `after`: the slide the copy goes after (-1: first); beside the one copied when not said */
  | { op: 'duplicate'; index: number; after?: number }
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
  /** the diagonal lines: from the top left corner to the bottom right one, and from the bottom left to the top right */
  tlbr?: Stroke
  bltr?: Stroke
  /**
   * The lines of a side that has more than one along it, as that of a merged cell beside several others can: the side
   * says none itself. `at`: the row or column of those the cell covers, counted from its first.
   */
  pieces?: { side: 'bl' | 'br' | 'bt' | 'bb'; at: number; stroke: Stroke }[]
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
  /** the ids of the groups that are not taken apart: written inside `mc:AlternateContent` */
  wrapped?: number[]
  /** the ids of its graphic frames (tables, charts, diagrams, objects): they are not turned or flipped */
  frames?: number[]
  notes?: string
  hidden?: boolean
  /** the text of its title placeholder */
  title?: string
  /** in the answer to a paste that could not bring all of what was copied */
  pasteLeft?: true
  /** in the answer to a deletion: the empty placeholders that stay of those it took what they held from */
  left?: number[]
  /** of the slide read after a text was written in a room: the text holds what others changed besides */
  merged?: true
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
  /** `name`: the slide's own, where it has one that says more than its number */
  slides: { index: number; path: string; hidden: boolean; name?: string }[]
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
  /** null: the link of the run it was made from is taken off; an address: the run links there */
  link?: string | null
  /** what the run says of its own look is taken off (its language and its link stay); the values beside this go on top */
  clear?: true
}

export interface PRunSpec {
  text: string
  src?: [number, number]
  set?: PRunSet
  fld?: boolean
}

export interface PParaSpec {
  k?: number
  algn?: TPara['algn']
  /** outline level 0-8 */
  lvl?: number
  bullet?: 'none' | 'bullet' | 'number'
  /** with `bullet: 'bullet'`: its character (•) */
  mark?: string
  /** with `bullet: 'number'`: the scheme of the number and where the list starts (1., from 1) */
  auto?: { type: string; startAt: number }
  /** line spacing multiplier */
  lnPct?: number
  runs: PRunSpec[]
  /** of a paragraph without runs: the run its end mark (`a:endParaRPr`) is made from, as a run's `src` and `set` say it */
  end?: Pick<PRunSpec, 'src' | 'set'>
}
