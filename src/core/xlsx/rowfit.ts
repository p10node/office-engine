/**
 * The rows fitted to their text, for the grid (`XlsxView`) and the printed pages (`draw.ts`) alike. A row the file says
 * no height for is as high as its wrapped or turned cells need, as Excel fits it when it opens the file. Only shown:
 * no height is written. A row with a height of its own (`ht`, custom or measured by Excel, or set here) and a hidden one
 * stay as they are. Which cells then ask for height (`cellAsks`):
 * - wrapped text: not a merged cell (Excel fits no row to one), and none in a sheet whose default row height was set by
 *   hand (`<sheetFormatPr customHeight>`: its rows have that height)
 * - turned text: every cell but one merged over several rows, which has them all to show its text (a heading merged
 *   across columns grows its row)
 * Each of the two views measures the text its own way.
 */
import type { CellCss, Merge, RowAttrs } from './types'

/** the tallest a row grows to show its text (Excel's limit: 409 pt) */
export const MAX_FIT_ROW = 545

/** whether the row's height is the file's (or it is hidden): such a row is not fitted */
export const rowKeepsHeight = (a: RowAttrs | undefined): boolean => a?.ht !== undefined || !!a?.hidden

/** what a cell asks of its row's height: nothing, or the height of its turned or wrapped text (a number never wraps) */
export function cellFit(css: CellCss | undefined, kind: number, text: string): 'turned' | 'wrapped' | undefined {
  if (!text || !css) return undefined
  if (css.textRotate) return 'turned'
  return css.whiteSpace === 'pre-wrap' && kind !== 1 ? 'wrapped' : undefined
}

/** whether a cell of `fit` in the merge `merge` (when in one) asks its row for height; `setRows`: the sheet's rows have a height set by hand */
export const cellAsks = (fit: 'turned' | 'wrapped', merge: Merge | undefined, setRows: boolean): boolean => (fit === 'turned' ? !merge || merge.r0 === merge.r1 : !merge && !setRows)

/** the height of a row of `base` px (the default, or grown for a large font) whose tallest cell needs `need` */
export const fittedHeight = (base: number, need: number): number => Math.max(base, Math.min(MAX_FIT_ROW, need))

/** a text on one line, its line breaks not shown: as Excel shows a cell that does not wrap */
export const oneLine = (text: string): string => text.replace(/[\r\n]+/g, '')

/** a cell's text as the cell shows it */
export const shownText = (text: string, css: CellCss | undefined): string => (css?.whiteSpace === 'pre-wrap' ? text : oneLine(text))

/** where the character at `at` of a text stands in the text on one line */
export const oneLineAt = (text: string, at: number): number => oneLine(text.slice(0, at)).length

/**
 * Height in px a row needs to show a line of text turned by `rot` degrees (255: stacked, a letter per line): the
 * text's `width` px and `chars` characters, in a font of `size` px (the line is 1.2 of it).
 */
export function rotatedRowHeight(width: number, chars: number, size: number, rot: number): number {
  const line = size * 1.2
  if (rot === 255) return Math.ceil(chars * line) + 3
  const a = (Math.min(90, Math.abs(rot)) * Math.PI) / 180
  return Math.ceil(width * Math.sin(a) + line * Math.cos(a)) + 3
}
