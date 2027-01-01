/**
 * Where a link to a place in the document (`#name`) goes: the paragraph a bookmark starts in, else the heading a
 * Markdown or HTML file names by its words (`#getting-started`, as GitHub names them), else nowhere.
 */
import type { Block, Paragraph } from '../../core/docx/types'
import { runsText, type RRun } from '../edit/rich'

/** a paragraph's text without its tracked deletions (word count, outline, heading names) */
export const shownText = (p: Paragraph) => runsText(p.runs.filter((r) => r.t !== 'text' || r.tc?.k !== 'del') as RRun[])

const has = (b: Block, name: string): boolean =>
  b.t === 'p' ? !!b.bm?.some((x) => x.toLowerCase() === name) : b.t === 'tbl' && b.rows.some((r) => r.cells.some((c) => c.blocks.some((x) => has(x, name))))

/** the name GitHub and this viewer give a heading by its words */
export const slug = (text: string) => text.trim().toLowerCase().replace(/[^\p{L}\p{M}\p{N}_ -]/gu, '').replace(/ /g, '-')

/** the headings of `blocks` with the paths of their paragraphs, those in the cells of its tables too */
export const headingsIn = (blocks: Block[], at = ''): { pa: string; p: Paragraph }[] =>
  blocks.flatMap((b, i) => {
    if (b.t === 'p') return b.ps.outline === undefined ? [] : [{ pa: `${at}${i}`, p: b }]
    // (a table in a cell is not written in: no path leads there)
    return b.t === 'tbl' && !at ? b.rows.flatMap((r, y) => r.cells.flatMap((c, x) => headingsIn(c.blocks, `${i}.${y}.${x}.`))) : []
  })

/** the path of the paragraph `name` (without its `#`) leads to, or only of the table a bookmark is in; undefined: nowhere */
export function anchorPlace(blocks: Block[], name: string): string | undefined {
  let decoded = name
  try {
    decoded = decodeURIComponent(name)
  } catch {
    // a % that starts no escape: the name as it is written
  }
  // (Word takes bookmark names without their case; `_top` is its name for the start of the document)
  const want = decoded.toLowerCase()
  if (want === '_top') return blocks.length ? '0' : undefined
  const bm = blocks.findIndex((b) => has(b, want))
  if (bm >= 0) return String(bm)
  const seen = new Map<string, number>()
  return headingsIn(blocks).find(({ p }) => {
    const s = slug(shownText(p))
    const n = seen.get(s) ?? 0
    seen.set(s, n + 1)
    return (n ? `${s}-${n}` : s) === want
  })?.pa
}
