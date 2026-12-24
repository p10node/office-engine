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

/** Write-back spec for a paragraph (all page-break parts sharing one pid). */
/** the w:id a tracked change the editor made is written with until the save numbers it (see `numberChanges`) */
export const TRACK_SLOT = 'tc:'

export function paraSpec(parts: Paragraph[]): ParaSpec {
  const p0 = parts[0]
  return {
    pid: p0.pid!,
    from: p0.from ?? p0.pid!,
    orig: p0.orig,
    pd: p0.pd,
    keepSect: p0.keepSect,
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
    paras.push(paraSpec(parts))
  }
  return tables.length ? { paras, tables } : { paras }
}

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
        ...cellContent(c.blocks),
      })),
    })),
  }
}
