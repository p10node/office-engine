/**
 * Paragraphs that are not there: the mark is hidden ("Hidden" of the font) and so is every run. They take no line, no
 * number and no space, on screen and in PDF files; a table row with nothing else in it takes none either. They stay in
 * the document and in the saved file. (A hidden mark alone, with text shown before it, is left as it is.)
 */
import type { Block, Inline, Paragraph, Table } from './types'

/** what a run holds that nothing draws: a hidden run is read as such an object */
export const drawsNothing = (x: Inline): boolean =>
  (x.t === 'shape' && !x.w && !x.h && !x.label && !x.chart && !x.diagram && !x.rule) || ((x.t === 'box' || x.t === 'img') && !!x.hidden && !(x.t === 'img' && x.beside))

/** (`gone` is what the file said; a paragraph an edit has put text in is there again) */
export const goneParagraph = (p: Paragraph): boolean => !!p.gone && !p.pb && p.runs.every(drawsNothing)

export const goneBlock = (b: Block | undefined): boolean => (b?.t === 'p' ? goneParagraph(b) : b?.t === 'tbl' && b.rows.length > 0 && b.rows.every((_, r) => goneRow(b, r)))

const merged = new WeakMap<Table, Set<number>>()
/** the rows a vertically merged cell is in: they stay */
function mergedRows(t: Table): Set<number> {
  let rows = merged.get(t)
  if (!rows) {
    merged.set(t, (rows = new Set()))
    t.rows.forEach((r, i) => {
      for (const c of r.cells) for (let k = i; c.rowSpan > 1 && k < Math.min(t.rows.length, i + c.rowSpan); k++) rows!.add(k)
    })
  }
  return rows
}

/** a row whose cells hold nothing but paragraphs and tables that are not there */
export function goneRow(t: Table, r: number): boolean {
  const { cells } = t.rows[r]
  return cells.length > 0 && cells.every((c) => c.blocks.length > 0 && c.blocks.every(goneBlock)) && !mergedRows(t).has(r)
}

/**
 * Whether block `i` of a body or a cell takes no place. One that shows nothing at all keeps the line of its last
 * paragraph, for the caret.
 */
export function gone(list: readonly Block[], i: number): boolean {
  return goneBlock(list[i]) && !(i === list.length - 1 && list[i].t === 'p' && list.every(goneBlock))
}

/** the bookmarks of what is left out stand before what comes next */
function carry(p: Paragraph, names: string[]): Paragraph {
  if (!names.length) return p
  const bm = [...names, ...(p.bm ?? [])]
  const bmAt = p.bm && p.bmAt ? [...names.map(() => 0), ...p.bmAt] : undefined
  return { ...p, bm, ...(bmAt ? { bmAt } : {}) }
}

/**
 * The blocks without what takes no place, at any depth: what a layout of pages lays out. The same array when there is
 * nothing to leave out.
 */
export function shownBlocks(list: Block[]): Block[] {
  const out: Block[] = []
  let changed = false
  let names: string[] = []
  list.forEach((b, i) => {
    if (gone(list, i)) {
      changed = true
      if (b.t === 'p' && b.bm) names.push(...b.bm)
      return
    }
    let now = shownInside(b)
    if (now.t === 'p' && names.length) {
      now = carry(now, names)
      names = []
    }
    if (now !== b) changed = true
    out.push(now)
  })
  return changed ? out : list
}

function shownInside(b: Block): Block {
  if (b.t === 'p') {
    if (!b.runs.some((x) => x.t === 'box')) return b
    const runs = b.runs.map((x) => {
      if (x.t !== 'box') return x
      const blocks = shownBlocks(x.blocks)
      return blocks === x.blocks ? x : { ...x, blocks }
    })
    return runs.some((x, i) => x !== b.runs[i]) ? { ...b, runs } : b
  }
  if (b.t !== 'tbl') return b
  const rows = b.rows.flatMap((r, ri) => {
    if (goneRow(b, ri)) return []
    const cells = r.cells.map((c) => {
      const blocks = shownBlocks(c.blocks)
      return blocks === c.blocks ? c : { ...c, blocks }
    })
    return [cells.some((c, i) => c !== r.cells[i]) ? { ...r, cells } : r]
  })
  return rows.length !== b.rows.length || rows.some((r, i) => r !== b.rows[i]) ? { ...b, rows } : b
}
