/** Markdown text that reads back as itself */
import { cleanAddress } from '../docx/away'
import { findMath } from '../math/scan'
import { namedReference } from './entities'

export const WORD = /[\p{L}\p{N}]/u
export const ENTITY = /^&(#\d+|#[xX][\da-fA-F]+|[A-Za-z][A-Za-z\d]*);/

/**
 * Text that reads back as itself; `dollars`: a `$` of it may open a formula. `html`: it stands in a block of HTML,
 * where a backslash escapes nothing, so what would be a tag or an entity is written as one.
 */
export function escape(s: string, cell: boolean, dollars = findMath(s).length > 0, html = false): string {
  let out = ''
  for (let i = 0; i < s.length; i++) {
    const c = s[i]
    if (html && c === '<') out += '&lt;'
    else if (html && c === '>') out += '&gt;'
    else if (html && c === '&') out += ENTITY.test(s.slice(i, i + 34)) ? '&amp;' : c
    else if ('\\`*[]<>~'.includes(c)) out += '\\' + c
    else if (c === '_') out += WORD.test(s[i - 1] ?? '') && WORD.test(s[i + 1] ?? '') ? c : '\\_'
    else if (c === '&') out += ENTITY.test(s.slice(i, i + 34)) ? '\\&' : c
    else if (c === '$') out += dollars ? '\\$' : c
    else if (c === '|' && cell) out += '\\|'
    else out += c
  }
  return out
}

/** the characters an address names: `&copy;`, `&#169;` */
const NAMED = /&(?:#\d{1,7}|#x[\da-f]{1,6}|([a-z][a-z\d]{1,31}));/gi
const isOne = (name: string | undefined): boolean => !name || namedReference(name) !== undefined

/** whether an address names a character (`&copy;`). Where it stands bare GitHub takes that as it is written, this reader for the character */
export const namesOne = (address: string): boolean => [...address.matchAll(NAMED)].some(([, name]) => isOne(name))

/** An address written bare: it is read as it stands, but for a `|` in a table and for the characters it names in a block of HTML */
export function bareAddress(address: string, cell = false, html = false): string {
  const out = html ? address.replace(NAMED, (m, name?: string) => (isOne(name) ? '&amp;' + m.slice(1) : m)) : address
  return cell ? out.replace(/\|/g, '\\|') : out
}

/**
 * An address as the destination of a link or a picture: it is read back as itself, and nothing of it ends the
 * destination or stands beside it. `cell`: in a table, where a `|` ends a cell. `html`: in a block of HTML, where
 * nothing is read as Markdown and a `<` would start a tag.
 */
export function destination(to: string, cell = false, html = false): string {
  let out = cleanAddress(to)
  if (html) return out.replace(/[\s<>()"'`\\|]/g, (c) => '%' + c.codePointAt(0)!.toString(16).toUpperCase().padStart(2, '0'))
  const angle = /[\s()<>]/.test(out)
  // (a backslash before punctuation escapes it, and `&name;` is the character named: to GitHub with a backslash too, as in a title)
  out = out.replace(/\\(?=[!-/:-@[-`{-~]|$)/g, '\\\\').replace(/&(?=#?[a-z\d]+;)/gi, '&amp;')
  // (`<` and `>` are percent-encoded by now: see `cleanAddress`)
  if (angle) out = `<${out}>`
  return cell ? out.replace(/\|/g, '\\|') : out
}
