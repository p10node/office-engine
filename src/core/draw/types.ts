/**
 * Pages of drawing commands: what a layout makes of a document (a slide, a sheet's pages, a document's pages), and
 * what a backend paints (PDF, SVG). Lengths are CSS px (1/96 in), y down, as in the document models; a PDF backend
 * scales them to points.
 */
import type { Font } from '../font/font'

/** [a, b, c, d, e, f]: x' = a·x + c·y + e, y' = b·x + d·y + f (as SVG and PDF) */
export type Matrix = [number, number, number, number, number, number]

/** red, green, blue 0-255, alpha 0-1 */
export interface Rgba {
  r: number
  g: number
  b: number
  a: number
}

/** a path: moves, lines, cubic curves and closes, in absolute coordinates */
export type Seg = { k: 'M' | 'L'; x: number; y: number } | { k: 'C'; x1: number; y1: number; x2: number; y2: number; x: number; y: number } | { k: 'Z' }

export interface Stop {
  /** 0-1 */
  at: number
  color: Rgba
}

export type Paint =
  | { t: 'color'; color: Rgba }
  /** from (x0, y0) to (x1, y1), in the coordinates of the item painted */
  | { t: 'linear'; x0: number; y0: number; x1: number; y1: number; stops: Stop[] }
  /**
   * circles from (fx, fy) r `fr` (none: 0) to (cx, cy) r, the last one over a place its color. With `fr` it is the outer
   * circle that comes first, and the stops go from it to the point (cx, cy) outside of it, `r` 0
   */
  | { t: 'radial'; cx: number; cy: number; r: number; fx: number; fy: number; fr?: number; stops: Stop[] }

export interface StrokeStyle {
  paint: Paint
  width: number
  dash?: number[]
  cap?: 'butt' | 'round' | 'square'
  join?: 'miter' | 'round' | 'bevel'
  /** how far a `miter` corner reaches, in widths of the line, before it is cut (none: the backend's own) */
  miter?: number
}

/** the fonts a PDF has without a file: text no declared file serves is set in these (characters of Windows-1252 only) */
export type StdFont = 'Helvetica' | 'Helvetica-Bold' | 'Helvetica-Oblique' | 'Helvetica-BoldOblique'

/**
 * A font of the platform, with no file: text no declared file serves, on pages a browser paints (measured by its
 * canvas). Plain data: the CSS font-family list, the weight and the style.
 */
export interface PlatformFont {
  css: string
  weight: 400 | 700
  italic: boolean
}

export const isPlatformFont = (f: object | string): f is PlatformFont => typeof f === 'object' && 'css' in f

/** channel by channel `v * slope + intercept`, clamped to 0-1 */
export interface Levels {
  slope: [number, number, number]
  intercept: [number, number, number]
}

/** the colors of a picture changed as it is drawn: made gray, then each of `levels` in turn */
export interface Recolor {
  gray: boolean
  levels: Levels[]
}

/** a picture's bytes: JPEG and PNG are drawn; another format is skipped by the backend that cannot draw it */
export interface ImageData {
  bytes: Uint8Array
  /** the MIME type, from the file's first bytes */
  type: string
  /** a key the backend shares the picture by when it is drawn more than once (its part name) */
  key?: string
  /** the colors it is drawn in, where they are not its own: of a JPEG, which is not unpacked to change them */
  recolor?: Recolor
}

/**
 * A node of a page's structure (a paragraph, a list item, a table cell, a picture), for a tagged PDF. The items that
 * are its content name it (`DrawItem.tag`); what names none is decoration (an artifact).
 */
export interface TagNode {
  /** the PDF's standard structure type: P, H1…H6, L, LI, Lbl, LBody, Table, TR, TH, TD, Figure, Link, Span, Note, Document */
  role: string
  /** the node it is in (none: the document) */
  in?: TagNode
  /** the nodes in it that are no part of its own text, in reading order (a list's items, a row's cells) */
  kids?: TagNode[]
  /** in the middle of its parent's own text (a link, a picture): it takes its place where its content is drawn */
  inline?: boolean
  /** a picture's description */
  alt?: string
  /** the language of its text, where that is not the document's */
  lang?: string
  /** the columns and rows a cell spans */
  span?: [number, number]
}

export type DrawItem = Item & { tag?: TagNode }

type Item =
  /** `blend`: the fill gives its hue and saturation to what is under it, which keeps its lightness */
  | { t: 'path'; d: Seg[]; fill?: Paint; rule?: 'nonzero' | 'evenodd'; stroke?: StrokeStyle; blend?: 'color' }
  | {
      t: 'text'
      /** the pen at the start of the baseline */
      x: number
      y: number
      /** px */
      size: number
      /**
       * a font file, a PDF's own font for text no file serves (then `glyphs` are Windows-1252 codes), or a font of
       * the platform (then there is one glyph to a cluster, and `glyphs` is not read)
       */
      font: Font | StdFont | PlatformFont
      glyphs: number[]
      /** how far the pen moves after each glyph, px */
      advances: number[]
      /** glyph offsets, px (right and up); absent when all are 0 */
      dx?: number[]
      dy?: number[]
      /**
       * the text the glyphs stand for (all of it, and nothing more), and for each glyph the index of its first character
       * (copy and search in a PDF)
       */
      text: string
      clusters: number[]
      fill: Rgba
      /** text read from right to left: what shapes it itself (a browser) is told so */
      rtl?: boolean
      /** the spaces are wider than the font's: a justified line */
      stretched?: boolean
      /** a gradient the glyphs are filled with, in place of `fill` (which a painter without gradients takes) */
      paint?: Exclude<Paint, { t: 'color' }>
      /** a line along the glyphs' outlines, over their fill */
      outline?: { color: Rgba; width: number; /** a gradient it is drawn with, in place of `color` */ paint?: Exclude<Paint, { t: 'color' }> }
      /** a regular file stands in for bold or italic text: the backend thickens or slants it */
      synthetic?: { bold?: boolean; italic?: boolean }
      /** the same text drawn again under itself (a shadow): copy and search have it once */
      echo?: boolean
    }
  /** the picture stretched over x, y, w, h */
  | { t: 'image'; image: ImageData; x: number; y: number; w: number; h: number; opacity?: number }
  | { t: 'group'; transform?: Matrix; clip?: Seg[]; clipRule?: 'nonzero' | 'evenodd'; opacity?: number; items: DrawItem[] }
  /**
   * a link over an area (not drawn): to `url`, or with `dest` to a page of the same file (its index among the pages
   * written, `y` px from its top; `url` is then not read)
   */
  | { t: 'link'; x: number; y: number; w: number; h: number; url: string; dest?: { page: number; y?: number } }

export interface Page {
  /** px */
  w: number
  h: number
  items: DrawItem[]
  /** the page's title (a slide's): a PDF's outline */
  title?: string
  /**
   * bookmarks on the page (headings), nested by `level` (0 the top) across pages, at `y` px from its top (default the
   * top): a PDF's outline. A page with a `title` and no `outline` has its title as one bookmark of level 0.
   */
  outline?: { title: string; level: number; y?: number }[]
}
