import type { Block, CellSpec, Inline, ParaDirty, Paragraph, ParaSpec, SpecRun, Table, TableCell, TableRow, TableSpec, TrackMark } from './types'

/**
 * A page number field with more than its name: the name and its switches (`PAGE \* roman`, `NUMPAGES \# "00"`), or
 * SECTIONPAGES (shown as NUMPAGES is). Kept so that an edit of the paragraph writes the field as it was, not as a
 * bare PAGE. Only this shape: what is written back is an instruction Word runs.
 */
export const PAGE_FIELD = /^(PAGE|NUMPAGES|SECTIONPAGES)((?:\s+\\\*\s+[A-Za-z]+|\s+\\#\s+"[^"\\]{0,64}")*)$/i

/**
 * What a header / footer field is told apart by in the dialog's text, `{…}`: its instruction (`MERGEFIELD City`,
 * `DATE \@ "d MMM"`, `= 2 + 3`) without the switches about its look; its name where the instruction cannot stand between
 * braces. An instruction that begins with no name of a field (`Total_2`, a bookmark; none at all) is that of a `FIELD`.
 */
export function fieldLabel(instr: string): string {
  const said = instr.replace(/\\\*\s*(MERGEFORMAT|CHARFORMAT)\b/gi, '').replace(/\s+/g, ' ').trim()
  const own = /^(?:=|[A-Za-z]{1,20}(?=[ \\"]|$))/.exec(said)?.[0]
  const name = own?.toUpperCase() ?? 'FIELD'
  const label = `${name} ${said.slice(own?.length ?? 0).trimStart()}`.trimEnd()
  return /[{}]/.test(label) || label.length > 80 ? name : label
}

/** the tokens of the fields of a part, one for each in their order: those that are alike are numbered (`DATE #2`) */
export function fieldTokens(labels: string[]): string[] {
  const seen = new Map<string, number>()
  return labels.map((label) => {
    const n = (seen.get(label) ?? 0) + 1
    seen.set(label, n)
    return n > 1 ? `{${label} #${n}}` : `{${label}}`
  })
}

export function inlineSpec(x: Inline): SpecRun {
  if (x.t === 'text') return { ...(x.in ? { in: x.in } : {}), text: x.text, src: x.src, set: x.d && Object.keys(x.d).length ? x.d : undefined, lk: x.lk, cm: x.cm?.length ? x.cm : undefined, ...(x.tc ? { tc: x.tc } : {}), ...(x.mk ? { mk: x.mk } : {}) }
  // what every kind of object carries: the link it is in, the tracked change it is part of and the comment ranges over it
  const wear = { ...(x.lk ? { lk: x.lk } : {}), ...(x.tc ? { tc: x.tc } : {}), ...(x.cm?.length ? { cm: x.cm } : {}), ...(x.in ? { in: x.in } : {}) }
  // (a field, a note's mark, a symbol, an equation: formatted as text is)
  const set = (x.t === 'field' || x.t === 'ref') && x.d && Object.keys(x.d).length ? { set: x.d } : {}
  switch (x.t) {
    case 'field':
      return { ...set, obj: 'field', kind: x.kind, ...(x.instr ? { instr: x.instr } : {}), ...(x.src ? { src: x.src } : {}), ...(x.other ? { other: x.other } : {}), ...(x.result !== undefined ? { result: x.result } : {}), ...wear }
    case 'img':
      if (x.away !== undefined) return { obj: 'away', at: x.away, ...(x.alt ? { alt: x.alt } : {}), ...(x.href ? { linked: true } : {}), ...(x.mk ? { mk: x.mk } : {}), ...wear }
      if (x.src) return { obj: 'copy', src: x.src, size: x.resized ? [x.w, x.h] : undefined, alt: x.altSet ? (x.alt ?? '') : undefined, rid: x.repl ? x.rid : undefined, ...wear }
      return x.rid ? { obj: 'image', rid: x.rid, w: x.w, h: x.h, alt: x.alt, ...wear } : { text: '' }
    default:
      if (x.src) return { obj: x.t === 'ref' && x.form ? 'form' : 'copy', src: x.src, ...set, ...wear }
      // a pasted formula: made from its TeX
      if (x.t === 'ref' && x.math) return { obj: 'math', math: x.math, ...set, ...wear }
      // a pasted symbol character (its source run is another document's): written as a w:sym again, with its font
      return x.t === 'ref' && x.sym ? { obj: 'sym', sym: x.sym, ...set, ...wear } : { text: '' }
  }
}

/**
 * The w:id a tracked change is written with until the save numbers it (see `numberChanges`), where it cannot have the
 * one its mark says: a change the editor made (it has none), a change of the file written as a second element or in a
 * copy. `tc:<which>`, and `:<the mark's id>` after it where it has one.
 */
export const TRACK_SLOT = 'tc:'
/** the id of the mark a change element with `w:id` `id` gives: a mark written and read back is the same mark */
export const markId = (id: string | undefined): string | undefined => (id?.startsWith(TRACK_SLOT) ? /^tc:\d+:([^]*)$/.exec(id)?.[1] : id)

/** the fill over the cells of a row, or a column, that was put in or deleted */
export const CHANGED_FILL = { ins: 'rgba(26, 115, 232, 0.12)', del: 'rgba(217, 48, 37, 0.13)' }

/** whether what has the tracked mark `tc` goes when changes are accepted (deleted text) or rejected (inserted text) */
// (a deletion of someone's insertion goes either way: accepted, the deletion takes it out; rejected, so does the insertion)
export const goesWith = (tc: TrackMark, accept: boolean): boolean => (accept ? tc.k === 'del' : tc.k === 'ins' || !!tc.ins)

/** the deletion that takes cell `c`, which starts in row `ri`: its own, or that of its row (a merged cell goes with the last of its rows) */
export function goneWith(rows: { tc?: TrackMark | null }[], ri: number, c: { tc?: TrackMark | null; rowSpan: number }): TrackMark | undefined {
  if (c.tc?.k === 'del') return c.tc
  if (rows[ri].tc?.k !== 'del') return undefined
  return rows.slice(ri, ri + Math.max(1, c.rowSpan)).every((r) => r.tc?.k === 'del') ? rows[ri].tc! : undefined
}

/** how long the lines of turned text get where its rows do not say how long (px): the page of the view has the same (`.de-turn`) */
export const TURNED = 600

/**
 * Whether the turned text of a cell is wrapped at the height of its rows, as Word does where each of them gives one. In
 * a row that gives none it is as long as it needs (`TURNED`): there the height comes from what is in it.
 */
export const wrapsTurned = (rows: TableRow[]): boolean => rows.length > 0 && rows.every((r) => !!r.h)

/** what cell `c`, which starts in row `ri` of `rows`, holds as it is shown: a table in a cell that is deleted is not edited, and is deleted with it */
export function shownIn(rows: TableRow[], ri: number, c: TableCell): Block[] {
  const tc = goneWith(rows, ri, c)
  if (!tc || !c.blocks.some((b) => b.t === 'tbl')) return c.blocks
  const gone = (b: Block): Block =>
    b.t === 'p'
      ? { ...b, runs: b.runs.map((x) => (x.tc?.k === 'del' ? x : { ...x, tc })) }
      : b.t === 'tbl'
        ? { ...b, rows: b.rows.map((x) => ({ ...x, tc, cells: x.cells.map((y) => ({ ...y, blocks: y.blocks.map(gone) })) })) }
        : b
  return c.blocks.map((b) => (b.t === 'tbl' ? gone(b) : b))
}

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

/**
 * Write-back spec for a paragraph (all page-break parts sharing one pid).
 *
 * What a copy of a room writes for a paragraph depends on nothing but its model, never on which copy has had it read
 * back from what it wrote: one may write the next edit from the model the edit left, another from the worker's reading
 * of it. So whatever of the model decides what is written must be read back from the written XML as it was (a tracked
 * change keeps its mark, see `TRACK_SLOT`).
 */
export function paraSpec(parts: Paragraph[]): ParaSpec {
  const p0 = parts[0]
  return {
    pid: p0.pid!,
    from: p0.from ?? p0.pid!,
    orig: p0.orig,
    pd: p0.pd,
    pristine: !parts.some((p) => p.edited) && (p0.from === undefined || p0.from === p0.pid),
    parts: parts.map((p) => p.runs.map(inlineSpec)),
    ...(parts.some((p, i) => i && p.br) ? { breaks: parts.slice(1).map((p) => p.br ?? null) } : {}),
    ...(parts[parts.length - 1].end ? { end: parts[parts.length - 1].end } : {}),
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

/**
 * The columns a row leaves out before its first cell, as the file says it (w:gridBefore), in a grid of `cols` columns.
 * Damaged (not a number, or past the grid; Word has 63 columns at most when there is no grid to go by): none.
 */
export function columnsBefore(v: string | undefined, cols: number): number {
  const n = Math.trunc(Number(v))
  return n > 0 && n < (cols || 63) ? n : 0
}

/** Write-back spec for a table regenerated from the editor model (`t.tid` set). */
export function tableSpec(t: Table): TableSpec {
  return {
    tid: t.tid!,
    item: t.item,
    cols: t.cols,
    rows: t.rows.map((r) => ({
      src: r.src,
      ...(r.made ? { made: true } : {}),
      ...(r.before !== undefined ? { before: r.before } : {}),
      ...(r.tc !== undefined ? { tc: r.tc } : {}),
      ...(r.hidden === false ? { hidden: false as const } : {}),
      ...(r.header === false ? { header: false } : {}),
      ...(r.src === undefined ? { ...(r.header ? { header: true } : {}), ...(r.h ? { h: r.h, ...(r.exact ? { exact: true as const } : {}) } : {}) } : {}),
      cells: r.cells.map((c) => ({
        src: c.src,
        colSpan: c.colSpan,
        rowSpan: c.rowSpan,
        shd: c.set?.shd ? (c.shd ?? 'none') : undefined,
        // (the lines the cell says itself: those the table gives it go by where it stands)
        borders: c.set?.borders ? (t.look ? c.own?.borders : c.borders) : undefined,
        vAlign: c.set?.vAlign ? (c.vAlign ?? 'top') : undefined,
        ...(c.made ? { made: true } : {}),
        ...(c.tc !== undefined ? { tc: c.tc } : {}),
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

/** `pd` with this mark: how a paragraph's mark looks goes with its text (an Enter, all of it deleted), and is no look someone gave it */
export const markedAs = (pd: ParaDirty | undefined, mark: ParaDirty['mark']): ParaDirty | undefined => {
  if (pd?.mark === mark) return pd
  const { mark: _, ...rest } = pd ?? {}
  return mark ? { ...rest, mark } : Object.keys(rest).length ? rest : undefined
}

/** `pd` with this for the look before a tracked join (see `ParaDirty.was`) */
export const withPrior = (pd: ParaDirty | undefined, was: ParaDirty['was']): ParaDirty | undefined => {
  if (pd?.was === was) return pd
  const { was: _, ...rest } = pd ?? {}
  return was !== undefined ? { ...rest, was } : Object.keys(rest).length ? rest : undefined
}
