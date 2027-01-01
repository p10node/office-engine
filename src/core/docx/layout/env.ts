/** What the DOCX layout needs from where it runs: the font files, the pictures, and the values of fields. */
import type { FontBook } from '../../font/book'
import type { DrawItem } from '../../draw/types'
import type { Inline } from '../types'

/** a line grid (w:docGrid), px */
export interface Grid {
  /** between its lines; none: the lines are not on it */
  pitch?: number
  /** how much wider it makes each character */
  chars?: number
  /** the lines in table cells are on it too */
  cells?: boolean
  /** of a cell whose lines are not on it: that of the text boxes in it, which are */
  boxes?: Grid
}

export interface Env {
  fonts: FontBook
  /** the body's default font (a CSS list) and size (pt) */
  font: string
  size: number
  /** the decimal symbol of the document (`DocxMeta.decimal`) */
  decimal?: string
  /** the spaces of two paragraphs are added up (see `DocxMeta`) */
  addSpace?: boolean
  /** a justified line that ends with a line break is not stretched (`DocxMeta.breakShort`) */
  breakShort?: boolean
  /** the lines under and through text go on under the spaces a line ends with (`DocxMeta.ulTrail`) */
  ulTrail?: boolean
  /** the document is laid out as from Word 2013 on (`DocxMeta.modern`): the spaces of a justified line may be made narrower for one more word */
  modern?: boolean
  /** tables stand with the text of their first cell in line with the text around them (`DocxMeta.oldTables`) */
  oldTables?: boolean
  /** in a text box */
  boxed?: boolean
  /** no line starts with a small kana or the sign of a long vowel (`DocxMeta.strict`) */
  strict?: boolean
  /** told of text no font file serves (set in Helvetica); `lost`: characters of it that Helvetica has not either */
  missing(font: string, lost?: string[]): void
  warn(text: string): void
  /** the fill behind the text laid out (a cell's, a text box's, a paragraph's, else the page's): the automatic color goes by it */
  behind?: string
  /** the color of text that says none, where a text box's shape gives one */
  ink?: string
  /** in a table cell: the width (px) it gives its content */
  cell?: number
  /** the height (px) of a page's body, of the section that has the least */
  tall?: number
  /** the language of the document's text (`DocxMeta.lang`) */
  lang?: string
  /** the line grid of the section */
  grid?: Grid
  /** in a cell of an exact height that its text does not go into around its floats: no text goes around them */
  unwrapped?: boolean
  /** the color of a tracked change's author (as the view gives it) */
  authorColor(author: string | undefined): string
  /**
   * A picture, a chart, a text box or WordArt measured: its size (px) and how it draws with its top left at (x, y);
   * null when it draws nothing. A text box's fields show the values `f` of where it is, its text is over `behind` (one that floats is not over its paragraph).
   * `grid`: that of the paragraph it is in, which a text box has too.
   */
  object(x: Extract<Inline, { t: 'img' | 'box' | 'shape' }>, f: FieldValues, behind?: string, room?: number, grid?: Env['grid']): Promise<{ w: number; h: number; lean?: [number, number]; draw(x: number, y: number, out: DrawItem[]): void } | null>
}

const envs = new WeakMap<Env, Map<string, Env>>()

/** `env` for what is laid out over `fill` (none: as it is). The same one each time: what is measured is kept by it. */
export function over(env: Env, fill: string | undefined, ink?: string): Env {
  if ((!fill || fill === env.behind) && (!ink || ink === env.ink)) return env
  let byFill = envs.get(env)
  if (!byFill) envs.set(env, (byFill = new Map()))
  const key = `${fill ?? ''}\n${ink ?? ''}`
  let e = byFill.get(key)
  if (!e) byFill.set(key, (e = { ...env, ...(fill ? { behind: fill } : {}), ...(ink ? { ink } : {}) }))
  return e
}

const cells = new WeakMap<Env, Map<number, Env>>()

/** `env` for what is laid out in a cell that gives `width` px. The same one each time, as `over`. */
export function inCell(env: Env, width: number): Env {
  let byWidth = cells.get(env)
  if (!byWidth) cells.set(env, (byWidth = new Map()))
  let e = byWidth.get(width)
  if (!e) byWidth.set(width, (e = { ...env, cell: width, ...(env.grid && !env.grid.cells ? { grid: { chars: env.grid.chars, boxes: env.grid.boxes ?? env.grid } } : {}) }))
  return e
}

const grids = new WeakMap<Env, Map<string, Env>>()

/** `env` for what is laid out on a line grid (none: as it is). The same one each time, as `over`. */
export function onGrid(env: Env, grid: Grid | undefined): Env {
  if (!grid) return env
  let known = grids.get(env)
  if (!known) grids.set(env, (known = new Map()))
  const key = `${grid.pitch} ${grid.chars} ${grid.cells}`
  let e = known.get(key)
  if (!e) known.set(key, (e = { ...env, grid }))
  return e
}

const boxes = new WeakMap<Env, Env>()

/** `env` for what is laid out in a text box. The same one each time, as `over`. */
export function inBox(env: Env): Env {
  let e = boxes.get(env)
  if (!e) boxes.set(env, (e = { ...env, boxed: true }))
  return e
}

const loose = new WeakMap<Env, Env>()

/** `env` for what no text goes around floats in (see `unwrapped`). The same one each time, as `over`. */
export function unwrapped(env: Env): Env {
  let e = loose.get(env)
  if (!e) loose.set(env, (e = { ...env, unwrapped: true }))
  return e
}

/** the values of the fields where a paragraph is laid out */
export interface FieldValues {
  /** PAGE: the page's number, in the format of its section or of the field's switch */
  page(instr?: string): string
  /** NUMPAGES */
  pages(instr?: string): string
  /** SECTIONPAGES */
  sectionPages(instr?: string): string
  /** a field whose result is worked out again (PAGEREF, DATE, TIME): its text, or undefined to keep `cached` */
  late(instr: string, cached: string): string | undefined
}

/** field values with nothing known: numbers as 1, results as cached */
export const NO_FIELDS: FieldValues = {
  page: () => '1',
  pages: () => '1',
  sectionPages: () => '1',
  late: () => undefined,
}
