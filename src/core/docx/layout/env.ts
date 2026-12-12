/** What the DOCX layout needs from where it runs: the font files, the pictures, and the values of fields. */
import type { FontBook } from '../../font/book'
import type { DrawItem } from '../../draw/types'
import type { Inline } from '../types'

export interface Env {
  fonts: FontBook
  /** the body's default font (a CSS list) and size (pt) */
  font: string
  size: number
  /** told of text no font file serves (set in Helvetica) */
  missing(font: string): void
  warn(text: string): void
  /** the color of a tracked change's author (as the view gives it) */
  authorColor(author: string | undefined): string
  /**
   * A picture, a chart, a text box or WordArt measured: its size (px) and how it draws with its top left at (x, y);
   * null when it draws nothing. A text box's fields show the values `f` of where it is.
   */
  object(x: Extract<Inline, { t: 'img' | 'box' | 'shape' }>, f: FieldValues): Promise<{ w: number; h: number; draw(x: number, y: number, out: DrawItem[]): void } | null>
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
