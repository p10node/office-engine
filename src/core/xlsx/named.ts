/**
 * The Name box: the place a text typed there names (`B7`, `A1:C9`, `'Sheet 2'!A:A`, a defined name, a table), and the
 * name of the cells selected.
 */
import type { Range } from './types'
import { colIndex, MAX_COL, MAX_ROWS, type XlsxWorkbook } from './workbook'

/** a name that stands for cells written in full, `Sheet!$A$1:$B$9`: those of a formula (OFFSET) or read from another cell are not looked up */
const FIXED = /^(?:'((?:[^']|'')+)'|([^\s'!:,()"]+))!\$([A-Z]{1,3})\$(\d{1,7})(?::\$([A-Z]{1,3})\$(\d{1,7}))?$/i
const COLUMNS = /^(?:'((?:[^']|'')+)'|([^\s'!:,()"]+))!\$([A-Z]{1,3}):\$([A-Z]{1,3})$/i
const ROWS = /^(?:'((?:[^']|'')+)'|([^\s'!:,()"]+))!\$(\d{1,7}):\$(\d{1,7})$/
const keyOf = (g: Range) => `${g.r0}:${g.c0}:${g.r1}:${g.c1}`

/** the cells a name stands for, and their sheet in small letters */
function fixed(text: string): { sheet: string; at: Range } | undefined {
  const m = FIXED.exec(text) ?? COLUMNS.exec(text) ?? ROWS.exec(text)
  if (!m) return undefined
  const sheet = (m[1]?.replace(/''/g, "'") ?? m[2]).toLowerCase()
  const at =
    m.length === 7
      ? { r0: Number(m[4]) - 1, c0: colIndex(m[3]), r1: Number(m[6] ?? m[4]) - 1, c1: colIndex(m[5] ?? m[3]) }
      : /\d/.test(m[3])
        ? { r0: Number(m[3]) - 1, c0: 0, r1: Number(m[4]) - 1, c1: MAX_COL - 1 }
        : { r0: 0, c0: colIndex(m[3]), r1: MAX_ROWS - 1, c1: colIndex(m[4]) }
  return { sheet, at }
}

/** the names by the cells they stand for, of each sheet asked about: found once, until the names are read again */
const found = new WeakMap<object, Map<number, Map<string, string>>>()

/** the first name, by the alphabet, that stands for exactly these cells of a sheet, or the table whose data they are */
export function nameOf(wb: XlsxWorkbook, sheet: number, at: Range): string | undefined {
  const own = wb.sheets[sheet]?.name.toLowerCase()
  if (own === undefined) return undefined
  let sheets = found.get(wb.names)
  if (!sheets) found.set(wb.names, (sheets = new Map()))
  let by = sheets.get(sheet)
  if (!by) {
    sheets.set(sheet, (by = new Map()))
    for (const { name, of } of wb.bookNames(sheet, false)) {
      const x = fixed(of)
      if (x?.sheet === own && !by.has(keyOf(x.at))) by.set(keyOf(x.at), name)
    }
  }
  const t = wb.tables.find((t) => t.sheet.toLowerCase() === own && t.r0 + t.headers === at.r0 && t.r1 - t.totals === at.r1 && t.c0 === at.c0 && t.c1 === at.c1)
  return by.get(keyOf(at)) ?? t?.name
}

/**
 * The cells a text typed in the Name box names, read at the active cell; undefined: none. Of a list of addresses
 * (`A1:B2,D4`) and of a name for several areas, the first is the result and the others are `more`; areas on other
 * sheets than the first one's cannot be selected with it and are left out.
 */
export function placeOfText(wb: XlsxWorkbook, sheet: number, text: string, r: number, c: number): (Range & { sheet: number; more?: Range[] }) | undefined {
  const t = text.trim().replace(/^=/, '')
  // (several areas are a union, which only parses inside parentheses)
  const [head, ...others] = (t && wb.calc.areasOf(sheet, `(${t})`, r, c)) || []
  if (!head) return undefined
  const more = others.filter((o) => o.sheet === head.sheet).map(({ r0, c0, r1, c1 }) => ({ r0, c0, r1, c1 }))
  return { ...head, ...(others.length ? { more } : {}) }
}
