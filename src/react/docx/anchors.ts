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

const slug = (text: string) => text.trim().toLowerCase().replace(/[^\p{L}\p{M}\p{N}_ -]/gu, '').replace(/ /g, '-')

/** index of the block of `blocks` that `name` (without its `#`) is in, or -1 */
export function anchorBlock(blocks: Block[], name: string): number {
  let decoded = name
  try {
    decoded = decodeURIComponent(name)
  } catch {
    // a % that starts no escape: the name as it is written
  }
  // (Word takes bookmark names without their case; `_top` is its name for the start of the document)
  const want = decoded.toLowerCase()
  if (want === '_top') return blocks.length ? 0 : -1
  const bm = blocks.findIndex((b) => has(b, want))
  if (bm >= 0) return bm
  const seen = new Map<string, number>()
  return blocks.findIndex((b) => {
    if (b.t !== 'p' || b.ps.outline === undefined) return false
    const s = slug(shownText(b))
    const n = seen.get(s) ?? 0
    seen.set(s, n + 1)
    return (n ? `${s}-${n}` : s) === want
  })
}
