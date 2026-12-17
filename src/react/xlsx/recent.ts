/**
 * The functions the reader entered last, the most recent first: what a formula that begins offers first. One list for
 * every workbook of the page, kept across sessions. Only names of the catalog are kept, nothing else of a formula.
 */
import { formulaFunctions } from '../../core/xlsx/formula/assist'
import { functionInfo } from '../../core/xlsx/formula/catalog'

const RECENT_KEY = 'office-engine:recent-functions'
const MAX_RECENT = 8
let recent: string[] | null = null

export function recentFunctions(): string[] {
  if (recent) return recent
  recent = []
  try {
    const v: unknown = JSON.parse(localStorage.getItem(RECENT_KEY) ?? '[]')
    if (Array.isArray(v)) recent = v.filter((n): n is string => typeof n === 'string' && !!functionInfo(n)).slice(0, MAX_RECENT)
  } catch {
    // storage unavailable (private mode, sandbox)
  }
  return recent
}

/** a formula was entered: the functions it calls go to the front of the list */
export function noteFunctions(formula: string) {
  const names = formulaFunctions(formula).filter((n) => functionInfo(n))
  if (!names.length) return
  recent = [...new Set([...names, ...recentFunctions()])].slice(0, MAX_RECENT)
  try {
    localStorage.setItem(RECENT_KEY, JSON.stringify(recent))
  } catch {
    // not persisted
  }
}
