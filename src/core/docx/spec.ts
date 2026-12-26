import type { Block, CellSpec, Inline, Paragraph, ParaSpec, SpecRun, Table, TableSpec } from './types'

/**
 * A page number field with more than its name: the name and its switches (`PAGE \* roman`, `NUMPAGES \# "00"`), or
 * SECTIONPAGES (shown as NUMPAGES is). Kept so that an edit of the paragraph writes the field as it was, not as a
 * bare PAGE. Only this shape: what is written back is an instruction Word runs.
 */
export const PAGE_FIELD = /^(PAGE|NUMPAGES|SECTIONPAGES)((?:\s+\\\*\s+[A-Za-z]+|\s+\\#\s+"[^"\\]{0,64}")*)$/i

export function inlineSpec(x: Inline): SpecRun {
  switch (x.t) {
    case 'text':
      return { text: x.text, src: x.src, set: x.d && Object.keys(x.d).length ? x.d : undefined, lk: x.lk, cm: x.cm?.length ? x.cm : undefined, ...(x.tc ? { tc: x.tc } : {}) }
    case 'field':
      return { obj: 'field', kind: x.kind, ...(x.instr ? { instr: x.instr } : {}), ...(x.src ? { src: x.src } : {}) }
    case 'img':
      if (x.src) return { obj: 'copy', src: x.src, size: x.resized ? [x.w, x.h] : undefined, alt: x.altSet ? (x.alt ?? '') : undefined, rid: x.repl ? x.rid : undefined, cm: x.cm?.length ? x.cm : undefined, ...(x.tc ? { tc: x.tc } : {}) }
      return x.rid ? { obj: 'image', rid: x.rid, w: x.w, h: x.h, alt: x.alt, cm: x.cm?.length ? x.cm : undefined } : { text: '' }
    default:
      if (x.src) return { obj: 'copy', src: x.src, ...(x.tc ? { tc: x.tc } : {}) }
      // a pasted formula: made from its TeX
      if (x.t === 'ref' && x.math) return { obj: 'math', math: x.math, ...(x.tc ? { tc: x.tc } : {}) }
      // a pasted symbol character (its source run is another document's): written as a w:sym again, with its font
      return x.t === 'ref' && x.sym ? { obj: 'sym', sym: x.sym, ...(x.tc ? { tc: x.tc } : {}) } : { text: '' }
  }
}

/** the w:id a tracked change the editor made is written with until the save numbers it (see `numberChanges`) */
export const TRACK_SLOT = 'tc:'

/**
 * The section break the paragraph that ends at `blocks[i]` is written with (`ParaSpec.keepSect`): the one shown after it,
 * whichever paragraph of the file has it. (One an older client sent does not say: the paragraph's own.) Over a table:
 * a file has no break right after one, but collaborators' edits made at once can leave that; it is not lost.
 */
export function sectAfter(blocks: Block[], i: number): number | boolean {
  let after = blocks[++i]
  while (after?.t === 'tbl') after = blocks[++i]
  return after?.t === 'sect' && (after.from ?? true)
}

/** Write-back spec for a paragraph (all page-break parts sharing one pid). */
export function paraSpec(parts: Paragraph[]): ParaSpec {
  const p0 = parts[0]
  return {
    pid: p0.pid!,
    from: p0.from ?? p0.pid!,
    orig: p0.orig,
    pd: p0.pd,
    pristine: !parts.some((p) => p.edited) && (p0.from === undefined || p0.from === p0.pid),
    parts: parts.map((p) => p.runs.map(inlineSpec)),
  }
}

/**
 * What a cell holds, for write-back: its paragraphs (the parts a page break splits one into are one paragraph), and
 * where the tables of the file inside it go between them.
 */
function cellContent(blocks: Block[]): Pick<CellSpec, 'paras' | 'tables'> {
  const paras: ParaSpec[] = []
  const tables: NonNullable<CellSpec['tables']> = []
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i]
    if (b.t === 'tbl') {
      if (b.nest) tables.push({ at: paras.length, src: b.nest })
      continue
    }
    if (b.t !== 'p' || b.pid === undefined) continue
    const parts = [b]
    for (let next = blocks[i + 1]; next?.t === 'p' && next.pid === b.pid; next = blocks[i + 1]) {
      parts.push(next)
      i++
    }
    paras.push({ ...paraSpec(parts), keepSect: sectAfter(blocks, i) })
  }
  return tables.length ? { paras, tables } : { paras }
}

/**
 * What names a table of the file (`Table.item`): the number of the body item it is in, for the first table of an item;
 * those after it, where a content control holds several, are told apart by what is added.
 */
export const tableId = (item: number, nth: number): number => item + nth * 2 ** 32
/** the body item a table of the file is in, and which of its tables it is */
export const placeOfTable = (id: number): { item: number; nth: number } => ({ item: id % 2 ** 32, nth: Math.floor(id / 2 ** 32) })

/** Write-back spec for a table regenerated from the editor model (`t.tid` set). */
export function tableSpec(t: Table): TableSpec {
  return {
    tid: t.tid!,
    item: t.item,
    cols: t.cols,
    rows: t.rows.map((r) => ({
      src: r.src,
      cells: r.cells.map((c) => ({
        src: c.src,
        colSpan: c.colSpan,
        rowSpan: c.rowSpan,
        shd: c.set?.shd ? (c.shd ?? 'none') : undefined,
        borders: c.set?.borders ? c.borders : undefined,
        vAlign: c.set?.vAlign ? (c.vAlign ?? 'top') : undefined,
        ...(c.made ? { made: true } : {}),
        ...cellContent(c.blocks),
      })),
    })),
  }
}

/** whether `x` can be the id of a paragraph, or of a table new to the file */
export const isBlockId = (x: unknown): x is number => Number.isSafeInteger(x) && (x as number) > 0

/**
 * What names a table of the file (`Table.item`) where blocks are named by id (see `BlockPlace`): below the ids of
 * paragraphs and new tables.
 */
export const fileTable = (item: number): number => -1 - item
export const tableOf = (id: number): number => -1 - id
