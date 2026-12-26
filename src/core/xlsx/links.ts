/**
 * The links of a cell: the one the file gives it (`<hyperlink>`, to an address outside the file or to a place in the
 * workbook), the HYPERLINK function its formula calls, or the web and mail addresses written in its text.
 */
import { findLinks } from '../url'
import { parseFormula, renameSheetInFormula, shiftFormula, type Ast } from './formula'
import { shiftSqref } from './follow'
import type { CellLink, Merge } from './types'
import { parseRange, type SheetData, type XlsxWorkbook } from './workbook'

/** where the links of the file are now, by sheet: worked out again when rows / columns moved since (`shifts`) */
const placed = new WeakMap<SheetData, { key: string; at: (Merge | null)[] }>()

/** the cells each link of the file is on now (null: they were deleted) */
function linkRanges(d: SheetData): (Merge | null)[] {
  const key = JSON.stringify(d.shifts)
  const had = placed.get(d)
  if (had && had.key === key && had.at.length === d.links.length) return had.at
  const at = d.links.map((l) => {
    const ref = d.shifts.length ? shiftSqref(l.ref, d.shifts) : l.ref
    // (a link is on one range: the first, of a list a file wrote)
    const rg = ref ? parseRange(ref.trim().split(/\s+/)[0]) : undefined
    return rg && rg.r0 >= 0 && rg.c0 >= 0 && rg.r1 >= rg.r0 && rg.c1 >= rg.c0 ? rg : null
  })
  placed.set(d, { key, at })
  return at
}

/** a place of the workbook as written in a link (`'Sheet 2'!B3`, `A1`, a defined name): its sheet and first cell */
function placeOf(wb: XlsxWorkbook, text: string, sheet: number, depth = 0): CellLink['goto'] {
  let ast: Ast
  try {
    ast = parseFormula(text.replace(/^#/, ''))
  } catch {
    return undefined
  }
  if (ast.type === 'name' && depth === 0) {
    // a defined name: the one local to the sheet first, else the workbook's
    const defs = wb.names.get(ast.name.toLowerCase()) ?? []
    const def = defs.find((n) => n.local === sheet) ?? defs.find((n) => n.local === undefined)
    return def ? placeOf(wb, def.text, sheet, 1) : undefined
  }
  if (ast.type !== 'ref') return undefined
  const { ref } = ast
  const at = ref.sheet === undefined ? sheet : wb.sheets.findIndex((s) => s.name.toLowerCase() === ref.sheet!.toLowerCase())
  return at < 0 ? undefined : { sheet: at, r: ref.r0, c: ref.c0 }
}

/** the place a link names, as it is named now: after the sheets renamed and the rows / columns of its own sheet moved */
function locationNow(d: SheetData, sheetName: string, text: string): string {
  for (const [from, to] of d.renames) text = renameSheetInFormula(text, from, to)
  for (const s of d.shifts) text = shiftFormula(text, { sheet: sheetName, formulaSheet: sheetName, ...s })
  return text
}

/** the link the file gives cell (r, c) of a sheet, if any */
async function fileLink(wb: XlsxWorkbook, sheet: number, d: SheetData, r: number, c: number): Promise<CellLink | undefined> {
  if (!d.links.length) return undefined
  const ranges = linkRanges(d)
  // (the last one of the file wins, as in Excel, where two are on a cell)
  let i = ranges.length - 1
  for (; i >= 0; i--) {
    const g = ranges[i]
    if (g && r >= g.r0 && r <= g.r1 && c >= g.c0 && c <= g.c1) break
  }
  return i < 0 ? undefined : resolve(wb, sheet, d, d.links[i])
}

/** where a `<hyperlink>` of a sheet leads; none: undefined */
async function resolve(wb: XlsxWorkbook, sheet: number, d: SheetData, l: SheetData['links'][number]): Promise<CellLink | undefined> {
  const info = wb.sheets[sheet]
  const out: CellLink = { from: 'file' }
  if (l.rid) {
    const rel = (await wb.pkg.rels(info.path).catch(() => undefined))?.get(l.rid)
    // (an address outside the file: a part of the package is none to open)
    if (rel?.external && rel.target) out.href = l.location ? `${rel.target}#${l.location}` : rel.target
  }
  if (!out.href && l.location) {
    out.location = locationNow(d, info.name, l.location)
    out.goto = placeOf(wb, out.location, sheet)
  }
  if (l.tooltip) out.tooltip = l.tooltip
  return out.href || out.location ? out : undefined
}

/** the links the file gives a sheet's cells with the cells each is on now, in the file's order */
export async function fileLinks(wb: XlsxWorkbook, sheet: number, d: SheetData): Promise<{ range: Merge; link: CellLink }[]> {
  const out: { range: Merge; link: CellLink }[] = []
  if (!d.links.length) return out
  for (const [i, range] of linkRanges(d).entries()) {
    const link = range && (await resolve(wb, sheet, d, d.links[i]))
    if (range && link) out.push({ range: { ...range }, link })
  }
  return out
}

/** the link a formula makes calling HYPERLINK with a text: `=HYPERLINK("https://…", "name")`, `=HYPERLINK("#Sheet2!A1")` */
function formulaLink(wb: XlsxWorkbook, sheet: number, formula: string): CellLink | undefined {
  if (!/HYPERLINK\s*\(/i.test(formula)) return undefined
  let ast: Ast
  try {
    ast = parseFormula(formula.replace(/^=/, ''))
  } catch {
    return undefined
  }
  if (ast.type !== 'call' || ast.name.toUpperCase().replace(/^_XLFN\./, '') !== 'HYPERLINK') return undefined
  const to = ast.args[0]
  if (to?.type !== 'str' || !to.value.trim()) return undefined
  const target = to.value.trim()
  if (target.startsWith('#')) {
    const location = target.slice(1)
    return { from: 'formula', location, goto: placeOf(wb, location, sheet) }
  }
  return { from: 'formula', href: target }
}

/**
 * The links of cell (r, c): the file's, else its formula's HYPERLINK, else the addresses its text holds (`text`: its
 * value, when it is a text). None: an empty list.
 */
export async function linksAt(wb: XlsxWorkbook, sheet: number, d: SheetData, r: number, c: number, formula: string | undefined, text: string | undefined): Promise<CellLink[]> {
  const own = await fileLink(wb, sheet, d, r, c)
  if (own) return [own]
  const f = formula ? formulaLink(wb, sheet, formula) : undefined
  if (f) return [f]
  return text ? findLinks(text, 5).map((l) => ({ from: 'text' as const, href: l.href })) : []
}
