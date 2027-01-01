/** What is asked of a formula before it becomes that of a whole table column (`XlsxEditor.givenAnew`) */
import { ANY_NAME, parseFormula, parseStructured, resolveStructured, type Ast, type TableInfo } from './formula'

/** the parts of a formula; undefined: it is none */
function partsOf(formula: string): Ast | undefined {
  try {
    return parseFormula(formula, undefined, ANY_NAME)
  } catch {
    return undefined
  }
}

/** whether two formulas are the same but for spaces and the case of names */
export function sameFormula(a: string, b: string): boolean {
  if (a === b) return true
  // (the case of a text is its own: `"Yes"` is not `"yes"`)
  const plain = (f: string) =>
    JSON.stringify(partsOf(f), function (this: unknown, _, v) {
      return typeof v === 'string' && !Array.isArray(this) && (this as Ast).type !== 'str' ? v.toLowerCase() : v
    })
  const p = plain(a)
  return p !== undefined && p === plain(b)
}

/** whether what a formula in table `t` names of tables is there (`[@Nope]` is not) */
export function namesColumns(formula: string, t: TableInfo, tables: readonly TableInfo[]): boolean {
  const there = (x: unknown): boolean => {
    if (!x || typeof x !== 'object') return true
    const n = x as Ast
    if (n.type !== 'name' || !n.name.includes('[')) return Object.values(x).every(there)
    const s = parseStructured(n.name)
    const of = s?.table === undefined ? t : tables.find((o) => o.name.toLowerCase() === s.table!.toLowerCase())
    return !!s && !!of && resolveStructured(s, of, of.r0 + of.headers) !== null
  }
  const parts = partsOf(formula)
  return !!parts && there(parts)
}
