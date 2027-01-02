/**
 * A DOCX room's snapshot, as operations: what makes a copy opened on the uploaded file the room's document at a sequence
 * number. A DOCX operation names paragraphs and runs as the uploaded file has them (ids given in reading order, source
 * runs): a file saved from a snapshot would name them otherwise, and the history after it would land elsewhere. So a
 * DOCX snapshot keeps the upload as its file and brings the document there with `init`, which a copy that joins applies
 * first, then the batches after the snapshot. Every copy, joined before the snapshot or after it, has the same ids.
 *
 * `init` is worked out by a copy that applied the room's history to the upload (`compact`):
 *   - what the history did to the document as a whole and to its parts, in its order: document-level changes (styles,
 *     page, headers and footers), pictures and links, comments. These ops are not transformed by the ones before them
 *     (see `DocxCollab.transform`): as the log has them, they are as every copy applied them;
 *   - the body: the top-level blocks that are not as the upload has them, region by region, each a change of blocks
 *     from the upload's blocks there to the document's. A block is as the upload has it when it is the same object in
 *     the editor's model (an edit, a conversion, a look made again replaces it). A paragraph a page break cuts is one
 *     paragraph: all its parts are in one region;
 *   - the cells of a table of the upload in which only paragraphs were written (typing, formatting, an Enter): in the
 *     file the table is the upload's own, with other paragraphs. So it comes as they were written, as changes of
 *     paragraphs. As a block it did not reach the file of the copy that joins (the editor writes a table whole only once
 *     it was changed as one, see `Table.tid`), and written whole there it would not be the table the others save.
 */
import type { Block, Paragraph, Table } from '../core/docx/types'
import { bkey, type BKey, type DocxOp } from './docx'

/** a paragraph of the upload → those written where it stood (itself alone for one that is left out) */
type Places = Record<number, number[]>

/** the paragraphs of a cell by id, each with all its parts */
function parasOf(blocks: readonly Block[]): Map<number, Paragraph[]> {
  const out = new Map<number, Paragraph[]>()
  for (const b of blocks) if (b.t === 'p' && b.pid !== undefined) out.set(b.pid, [...(out.get(b.pid) ?? []), b])
  return out
}

/** whether a paragraph of the upload is written as the upload has it (converted again at most: every copy does that itself) */
const asRead = (parts: Paragraph[]) => parts.every((p) => !p.edited && (p.from === undefined || p.from === p.pid))

/**
 * The changes that make the paragraphs `was` of a cell `now`: one for each paragraph of the upload, with what stands in
 * its place in the file (`places`). Two paragraphs joined, and split again by undo, are both at the first one's place, out
 * of the content control the second was in: only the worker knows. Null: `places` do not tell of all of them.
 */
function cellOps(was: readonly Block[], now: readonly Block[], places: Places): DocxOp[] | null {
  const had = parasOf(was)
  const has = parasOf(now)
  const ops: DocxOp[] = []
  const done = new Set<number>()
  let put = 0
  const change = (pid: number) => {
    if (done.has(pid)) return
    done.add(pid)
    const here = (places[pid] ?? [pid]).filter((x) => has.has(x))
    put += here.length
    if (here.length === 1 && here[0] === pid && asRead(has.get(pid)!)) return
    // (one that stands elsewhere now is still where it was when what took its place is put there)
    for (const x of here) if (had.has(x)) change(x)
    ops.push({ t: 'paras', before: had.get(pid)!.map(() => pid), next: structuredClone(here.flatMap((x) => has.get(x)!)) })
  }
  for (const pid of had.keys()) change(pid)
  return put === has.size ? ops : null
}

/** the changes of paragraphs that make table `was` of the upload `now`; null: it was changed as a whole */
function tableOps(was: Table, now: Table, places: Places): DocxOp[] | null {
  if (now.tid !== undefined || was.rows.length !== now.rows.length) return null
  const ops: DocxOp[] = []
  for (const [ri, row] of was.rows.entries()) {
    const cells = now.rows[ri].cells
    if (cells.length !== row.cells.length) return null
    for (const [ci, c] of row.cells.entries()) {
      if (c.blocks === cells[ci].blocks) continue
      const cell = cellOps(c.blocks, cells[ci].blocks, places)
      if (!cell) return null
      for (const op of cell) ops.push(op)
    }
  }
  return ops
}

/**
 * `initial`: the top-level blocks of the model as the upload was read; `final`: as they are after `history`, the
 * operations applied since the upload, in order (those of the snapshot the copy started from, then the batches);
 * `places`: what its worker says of the paragraphs of the upload (`collab.docx.places`).
 */
export function docxInit(initial: readonly Block[], final: readonly Block[], history: readonly DocxOp[], places: Places = {}): DocxOp[] {
  const ops: DocxOp[] = []
  for (const op of history) {
    if (!op) continue
    if (op.t === 'call' || op.t === 'image' || op.t === 'link' || op.t === 'comment') ops.push(op)
    else if (op.t === 'review' && op.all && op.key && op.rest !== false) ops.push({ t: 'call', method: 'docx.settle', args: [op.key, op.accept] })
  }
  // the blocks left as they were: in both, in the same order; a table whose cells alone were written in is one, and
  // `typedIn` what was written
  const typedIn: DocxOp[] = []
  const kept = new Set<Block>()
  let last = -1
  const at = new Map(initial.map((b, i) => [b, i]))
  const filed = new Map(initial.flatMap((b, i) => (b.t === 'tbl' && b.item !== undefined ? [[b.item, i] as const] : [])))
  for (const b of final) {
    const table = b.t === 'tbl' && b.item !== undefined && !at.has(b) ? filed.get(b.item) : undefined
    const i = table ?? at.get(b)
    if (i === undefined || i <= last) continue
    if (table !== undefined) {
      const cells = tableOps(initial[table] as Table, b as Table, places)
      if (!cells) continue
      for (const op of cells) typedIn.push(op)
      at.set(b, table)
    }
    kept.add(b)
    last = i
  }
  // (a paragraph is kept whole or not at all: its parts are one paragraph)
  const pidOf = (b: Block) => (b.t === 'p' ? (b as Paragraph).pid : undefined)
  const cut = new Set<number>()
  for (const list of [initial, final])
    for (const b of list) {
      const pid = pidOf(b)
      if (pid !== undefined && !kept.has(b)) cut.add(pid)
    }
  for (const b of [...kept]) {
    const pid = pidOf(b)
    if (pid !== undefined && cut.has(pid)) kept.delete(b)
  }
  let i = 0
  let j = 0
  let prev: BKey | null = null
  const idOf = (b: Block) => (b.t === 'p' ? b.pid : b.t === 'tbl' && b.item !== undefined ? `t${b.item}` : undefined)
  const stood = new Map(initial.map((b, k) => [idOf(b), k]))
  /** the parts of a paragraph of the upload, by its id (a table is one block) */
  const parts = new Map<ReturnType<typeof idOf>, Block[]>()
  for (const b of initial) {
    const id = idOf(b)
    const list = parts.get(id)
    if (list) list.push(b)
    else parts.set(id, [b])
  }
  const moved = new Set<Block>()
  const region = (ii: number, jj: number) => {
    // a block that stands before one it stood after (a table an undo brought back) is taken from its old place first:
    // a block is not put in a second time, and one still there kept it from coming
    for (const b of final.slice(j, jj)) {
      const id = idOf(b)
      const was = initial[id === undefined ? -1 : (stood.get(id) ?? -1)]
      if (!was || stood.get(id)! < ii || moved.has(was)) continue
      ops.push({ t: 'blocks', before: [bkey(was)!], prev: null, next: [] })
      for (const x of parts.get(id)!) moved.add(x)
    }
    const removed = initial.slice(i, ii).filter((b) => !moved.has(b))
    const added = final.slice(j, jj)
    if (!removed.length && !added.length) return
    // (the paragraphs of the region the upload has too come as the document has them: a change of blocks keeps those
    // as the copy that receives it has them, but for the ones it says it wrote, `set`)
    const was = new Set(removed.flatMap((b) => (b.t === 'p' && b.pid !== undefined ? [b.pid] : [])))
    const set = [...new Set(added.flatMap((b) => (b.t === 'p' && b.pid !== undefined && was.has(b.pid) ? [b.pid] : [])))]
    ops.push({ t: 'blocks', before: removed.map(bkey).filter((k): k is BKey => !!k), prev, next: added.map((b) => structuredClone(b)), ...(set.length ? { set } : {}) })
  }
  for (const b of final) {
    if (!kept.has(b)) continue
    const ii = at.get(b)!
    const jj = final.indexOf(b, j)
    region(ii, jj)
    prev = bkey(b)
    i = ii + 1
    j = jj + 1
  }
  region(initial.length, final.length)
  return [...ops, ...typedIn]
}
