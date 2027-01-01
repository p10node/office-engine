/**
 * Tables of the edited document → table:table. A table whose rows, columns and merges are those of the source keeps
 * its XML but for the cells that changed; one that was given or lost rows or columns is put together again from the
 * source's columns, rows and cells; a new one gets styles of its own.
 */
import { escAttr, kidOf, kidsOf, local, type RNode } from '../../raw'
import { children, descendants, isRtl, type ONode, textContent } from './common'
import { cutShort } from './odt-table'
import type { Block } from './odt-write-blocks'
import { CannotSave } from './odt-write-inline'
import { attrsOf, borderAttr, borderPatch, markOf, type Patch, propKey, pts, type StyleWriter } from './odt-write-styles'

export interface TableWriteHost {
  readonly styles: StyleWriter
  readonly nodes: readonly (ONode | undefined)[]
  slice(n: ONode): string
  tag(n: ONode): string
  /** a start tag with other attributes */
  retag(tag: string, attrs: Patch): string
  span(n: ONode): { s: number; open: number; close: number; e: number }
  text(from: number, to: number): string
  copied(xml: string): string
  owns(b: Block): boolean
  /** the table as it was read */
  tableOf(id: number): RNode | undefined
  blocksOf(cell: RNode): Block[]
  /** what blocks say, to compare */
  keyOf(blocks: Block[]): string
  /** the content of a cell (undefined: a new one) with these blocks; `copy`: one more of it */
  flow(cell: ONode | undefined, blocks: Block[], copy: boolean): string
  /** whether there are comments in blocks */
  commented(blocks: Block[]): boolean
  tableName(): string
  warn(text: string): void
}

interface Cell {
  pr?: RNode
  id?: number
  span: number
  /** 'restart': the first of cells merged down; 'continue': one of the others */
  merge?: 'restart' | 'continue'
  /** made in the editor, like the one with its id */
  made: boolean
  blocks: Block[]
}

interface Row {
  pr?: RNode
  id?: number
  header: boolean
  cells: Cell[]
}

interface Grid {
  cols: number[]
  rows: Row[]
}

export const isMade = (tc: RNode) => markOf(kidOf(tc, 'tcPr'), 'oeo:made') === 1

export function gridOf(host: { blocksOf(cell: RNode): Block[] }, tbl: RNode): Grid {
  const cols = kidsOf(kidOf(tbl, 'tblGrid'), 'gridCol').map((c) => Number(attrsOf(c).w) || 0)
  const rows = kidsOf(tbl, 'tr').map((tr): Row => {
    const pr = kidOf(tr, 'trPr')
    return {
      pr,
      id: markOf(pr) || undefined,
      header: !!kidOf(pr, 'tblHeader'),
      cells: kidsOf(tr, 'tc').map((tc): Cell => {
        const tp = kidOf(tc, 'tcPr')
        const vm = kidOf(tp, 'vMerge')
        return {
          pr: tp,
          id: markOf(tp) || undefined,
          span: Math.max(1, Number(attrsOf(kidOf(tp, 'gridSpan')).val) || 1),
          merge: vm ? (attrsOf(vm).val === 'restart' ? 'restart' : 'continue') : undefined,
          made: isMade(tc),
          blocks: host.blocksOf(tc),
        }
      }),
    }
  })
  return { cols, rows }
}

/** how a cell looks, to compare: its borders, shading and alignment */
const LOOK = ['tcBorders', 'shd', 'vAlign'] as const
export const lookKey = (pr: RNode | undefined) => LOOK.map((l) => (l === 'tcBorders' ? ['top', 'left', 'bottom', 'right'].map((s) => borderAttr(kidOf(kidOf(pr, l), s))).join() : kidOf(pr, l) ? propKey(l, kidOf(pr, l)!) : '')).join('|')

const shape = (g: Grid) => `${g.rows.map((r) => r.cells.map((c) => `${c.span}${c.merge ?? ''}#${c.merge === 'continue' ? '' : c.id}`).join() + '/' + r.id).join(';')}`

/** the same columns (the editor's widths are rounded) */
const sameCols = (a: number[], b: number[]) => a.length === b.length && a.every((w, i) => Math.abs(w - b[i]) <= 3)

/** the values a cell's text was worked out from: gone when the text was changed */
const VALUE = ['office:value-type', 'calcext:value-type', 'office:value', 'office:currency', 'office:date-value', 'office:time-value', 'office:boolean-value', 'office:string-value', 'table:formula']

const FORMULA = 'A table cell with a formula whose text was changed was saved as text'

const COLUMNS = new Set(['table:table-column', 'table:table-columns', 'table:table-header-columns', 'table:table-column-group'])
const repeats = (n: ONode | undefined) => ['rows', 'columns'].some((k) => Number(n?.attrs[`table:number-${k}-repeated`] ?? 1) > 1)

/** how many columns a table says it has */
const columnsOf = (n: ONode): number =>
  children(n).reduce((sum, k) => sum + (k.name === 'table:table-column' ? Number(k.attrs['table:number-columns-repeated']) || 1 : COLUMNS.has(k.name) ? columnsOf(k) : 0), 0)

/** what a cell shows, to compare */
const says = (host: TableWriteHost, c: Cell | undefined) => c && `${lookKey(c.pr)} ${host.keyOf(c.blocks)}`

export function writeTable(host: TableWriteHost, b: Block): string {
  const now = gridOf(host, b.node)
  const node = b.id ? host.nodes[b.id] : undefined
  const base = b.id ? host.tableOf(b.id) : undefined
  if (!node || !base) return newTable(host, b, now)
  const was = gridOf(host, base)
  const owns = host.owns(b)
  // (cells the file does not have: those that fill up a short row, as they were made, are no change)
  const strays = now.rows.some((r, i) => r.cells.some((c, k) => c.id === undefined && c.merge !== 'continue' && says(host, c) !== says(host, was.rows[i]?.cells[k])))
  const cells = owns && !strays && sameCols(now.cols, was.cols) && shape(now) === shape(was) ? changedCells(host, node, was, now) : undefined
  if (cells !== undefined) return cells
  if (cutShort(node)) throw new CannotSave('A table with more rows or columns than are shown was changed: that cannot be saved in the OpenDocument file')
  return rebuilt(host, node, was, now, owns)
}

/** the style of a cell with the look it has now */
function cellStyle(host: TableWriteHost, name: string | undefined, was: RNode | undefined, now: RNode | undefined): string | undefined {
  if (lookKey(was) === lookKey(now)) return name
  const patch: Patch = { ...borderPatch(kidOf(was, 'tcBorders'), kidOf(now, 'tcBorders')) }
  const [s0, s1] = [kidOf(was, 'shd'), kidOf(now, 'shd')]
  if ((s0 && propKey('shd', s0)) !== (s1 && propKey('shd', s1))) {
    const fill = attrsOf(s1).fill ?? ''
    patch['fo:background-color'] = /^[0-9a-f]{6}$/i.test(fill) ? '#' + fill.toLowerCase() : 'transparent'
  }
  const [v0, v1] = [attrsOf(kidOf(was, 'vAlign')).val, attrsOf(kidOf(now, 'vAlign')).val]
  if (v0 !== v1) patch['style:vertical-align'] = v1 === 'center' ? 'middle' : v1 === 'bottom' ? 'bottom' : v1 === 'top' ? 'top' : undefined
  return host.styles.like('table-cell', name, { groups: { 'style:table-cell-properties': patch } })
}

/** a cell's start tag and content; `base`: the cell of the source it is, or (`copy`) is one more of (`copy` alone: a new one, made like `node`) */
function writeCell(host: TableWriteHost, cell: Cell, node: ONode | undefined, base: Cell | undefined, attrs: Patch = {}, copy = false): string {
  const look = cellStyle(host, node?.attrs['table:style-name'], base?.pr, cell.pr)
  const kept = !!node && !!base && !lists(cell) && host.keyOf(cell.blocks) === host.keyOf(base.blocks) && !(copy && host.commented(cell.blocks)) && cell.blocks.every((b) => copy || b.id === 0 || b.id === undefined || host.owns(b))
  // (a covered cell nothing covers is shown as one of its own)
  let tag = node ? host.tag(node).replace(/^<table:covered-table-cell/, '<table:table-cell') : '<table:table-cell>'
  if (copy) tag = host.copied(tag)
  if (look !== node?.attrs['table:style-name']) attrs = { 'table:style-name': look, ...attrs }
  if (node && (base ? textOf(cell) !== textOf(base) : copy)) {
    if (base && node.attrs['table:formula'] !== undefined) host.warn(FORMULA)
    const string = !!base && node.attrs['office:value-type'] === 'string'
    for (const k of VALUE) if (node.attrs[k] !== undefined && !(string && k.endsWith('value-type'))) attrs[k] = undefined
  }
  if (Object.keys(attrs).length) tag = host.retag(tag, attrs)
  const same = kept ? host.text(host.span(node).open, host.span(node).close) : undefined
  const inner = same === undefined ? host.flow(copy && !base ? undefined : node, cell.blocks, copy) || '<text:p/>' : copy ? host.copied(same) : same
  return `${tag}${inner}</table:table-cell>`
}

/** (the numbers of lists in cells go on from one to the next: such a cell is not only copied) */
const lists = (c: Cell) => c.blocks.some((b) => b.num)
const drawnIn = (n: RNode): number => (local(n.q) === 'drawing' ? 1 : kidsOf(n).reduce((a, k) => a + drawnIn(k), 0))
const drawings = (c: Cell) => c.blocks.reduce((a, b) => a + drawnIn(b.node), 0)
const textOf = (c: Cell) => c.blocks.map((b) => plain(b.node)).join('\n').trim()
const plain = (n: RNode): string => (local(n.q) === 't' ? n.c.join('') : local(n.q) === 'tab' ? '\t' : kidsOf(n).map(plain).join(''))

/** the table with the cells that changed (undefined: one that repeats did, or is counted in a list) */
function changedCells(host: TableWriteHost, table: ONode, was: Grid, now: Grid): string | undefined {
  const changed: { cell: Cell; base: Cell; node: ONode }[] = []
  for (const [r, row] of now.rows.entries()) {
    for (const [c, cell] of row.cells.entries()) {
      const base = was.rows[r].cells[c]
      const node = cell.id ? host.nodes[cell.id] : undefined
      if (cell.merge === 'continue' || !node) continue
      if (!lists(cell) && lookKey(cell.pr) === lookKey(base.pr) && host.keyOf(cell.blocks) === host.keyOf(base.blocks)) continue
      if (repeats(node) || repeats(row.id ? host.nodes[row.id] : undefined)) return undefined
      if (node.name === 'table:covered-table-cell' && columnsOf(table) < now.cols.length) return undefined
      changed.push({ cell, base, node })
    }
  }
  const at = host.span(table)
  let out = ''
  let pos = at.s
  for (const { cell, base, node } of changed) {
    const p = host.span(node)
    out += host.text(pos, p.s) + writeCell(host, cell, node, base)
    pos = p.e
  }
  return out + host.text(pos, at.e)
}

function rebuilt(host: TableWriteHost, table: ONode, was: Grid, now: Grid, owns: boolean): string {
  const kids = children(table)
  const columns = kids.filter((k) => COLUMNS.has(k.name))
  /**
   * Rows with more cells than the table has columns: covered ones nothing covers (LibreOffice writes some for merged
   * cells) stand in them, and the other rows are filled up. LibreOffice passes over such cells, and shows none past
   * the last column. So they are left as they were while nothing is in them; else the table gets all the columns.
   */
  const said = columnsOf(table)
  const covered = (c: Cell) => !!c.id && host.nodes[c.id]?.name === 'table:covered-table-cell'
  const blank = new Set(was.rows.flatMap((r) => r.cells.filter((c) => !c.id || covered(c)).map((c) => `${c.id ?? ''} ${says(host, c)}`)))
  const empty = (c: Cell) => !c.merge && c.span === 1 && blank.has(`${c.id ?? ''} ${says(host, c)}`)
  const extra = new Set<Cell>()
  if (said && said < now.cols.length && sameCols(was.cols, now.cols)) {
    const width = (l: Cell[]) => l.reduce((a, c) => a + c.span, 0)
    for (const { cells } of now.rows) {
      for (const c of cells) if (covered(c) && empty(c)) extra.add(c)
      for (let i = cells.length - 1; i >= 0 && !cells[i].id && empty(cells[i]) && width(cells.slice(0, i)) >= said; i--) extra.add(cells[i])
    }
    const widest = Math.max(...now.rows.map((r) => width(r.cells.filter((c) => c.id || !extra.has(c)))))
    if (widest < now.cols.length || now.rows.some((r) => width(r.cells.filter((c) => !extra.has(c))) > said)) extra.clear()
  }
  const kept = columns.length > 0 && sameCols(was.cols, now.cols) && (extra.size > 0 || said >= now.cols.length)
  const [w0, w1] = [was.cols, now.cols].map((l) => l.reduce((a, b) => a + b, 0))
  let tag = host.tag(table)
  if (Math.abs(w0 - w1) > 20) {
    const tp = host.styles.table(table.attrs['table:style-name'])
    const align = tp['table:align']
    const style = host.styles.like('table', table.attrs['table:style-name'], {
      groups: { 'style:table-properties': { 'style:width': pts(w1), 'style:rel-width': undefined, 'table:align': align === undefined || align === 'margins' ? (isRtl(tp) ? 'right' : 'left') : align } },
    })
    tag = host.retag(tag, { 'table:style-name': style })
  }
  const copied = (xml: string, copy = !owns) => (copy ? host.copied(xml) : xml)
  tag = copied(tag)
  // what a table holds before its columns (a title, a description)
  const first = kids.findIndex((k) => COLUMNS.has(k.name) || /^table:(table-row|table-rows|table-header-rows|table-row-group)$/.test(k.name))
  const head = kids.slice(0, Math.max(0, first)).map((k) => copied(host.slice(k))).join('')
  const cols = kept ? columns.map((k) => copied(host.slice(k))).join('') : now.cols.map((w) => column(host, w)).join('')
  if (descendants(table, 'table:covered-table-cell').some((c) => textContent(c).trim())) host.warn('Text hidden under merged cells of a table was not saved')

  // the source's cells: the ones that are still where they were first, copies after them
  const shown = (g: Grid) => {
    const out = new Map<number, Cell[]>()
    for (const row of g.rows) for (const c of row.cells) if (c.id && c.merge !== 'continue') out.set(c.id, [...(out.get(c.id) ?? []), c])
    return out
  }
  const cells = shown(was)
  /** (a new cell is made like one of the table's, mark and all: the source's is the one with its paragraphs, or in its row) */
  const own = new Map<number, Cell>()
  const mine = (c: Cell) => c.blocks.some((b) => b.id && host.owns(b))
  for (const test of [(c: Cell, _: Row) => !c.made && mine(c), (c: Cell, r: Row) => !c.made && was.rows.some((x) => x.id === r.id && x.cells.some((y) => y.id === c.id)), (c: Cell, _: Row) => !c.made, mine]) {
    for (const r of now.rows) for (const c of r.cells) if (c.id && c.merge !== 'continue' && !own.has(c.id) && test(c, r)) own.set(c.id, c)
  }
  /** the cells that are not the file's: those made in the editor, and of others those there are more of than the file shows */
  const fresh = new Set<Cell>()
  for (const [id, list] of shown(now)) {
    const base = cells.get(id) ?? []
    const formula = host.nodes[id]?.attrs['table:formula'] !== undefined
    for (const c of list) if (c.made) fresh.add(c)
    const kept = list.filter((c) => !c.made)
    // (the cell is gone, but not what it showed: merged into a new one)
    if (formula && !kept.length && base[0] && textOf(base[0]) && list.some((c) => textOf(c).includes(textOf(base[0])))) host.warn(FORMULA)
    if (kept.length <= base.length) continue
    if (formula) host.warn('A table cell with a formula is there more than once: the formula was saved in one of them')
    const rank = (c: Cell) => (own.get(id) === c ? 0 : !base[0] ? 4 : host.keyOf(c.blocks) === host.keyOf(base[0].blocks) ? 1 : drawings(c) !== drawings(base[0]) ? 4 : textOf(c) === textOf(base[0]) ? 2 : 3)
    for (const c of kept.sort((a, b) => rank(a) - rank(b)).slice(base.length)) fresh.add(c)
  }
  const rowsTaken = new Set<number>()
  const rows = writeRows(now, (row) => {
    const node = row.id ? host.nodes[row.id] : undefined
    let open = node ? host.tag(node) : '<table:table-row>'
    if (node?.attrs['table:number-rows-repeated'] !== undefined) open = host.retag(open, { 'table:number-rows-repeated': undefined })
    open = copied(open, !owns || (!!row.id && rowsTaken.has(row.id)))
    if (row.id) rowsTaken.add(row.id)
    const cell = (x: Cell, attrs: Patch) => {
      const src = x.id ? host.nodes[x.id] : undefined
      if (extra.has(x)) return src ? host.retag(host.copied(host.tag(src)), { 'table:number-columns-repeated': undefined }) .replace(/>$/, '/>') : ''
      return writeCell(host, x, src, x.id && !fresh.has(x) ? cells.get(x.id)?.[0] : undefined, { 'table:number-columns-repeated': undefined, ...attrs }, !!x.id && (!owns || own.get(x.id) !== x || x.made))
    }
    return { open, cell }
  })
  return `${tag}${head}${cols}${rows}</table:table>`
}

/** the rows of a table: header rows in their element, the cells under merged ones covered */
function writeRows(g: Grid, rowOf: (row: Row, r: number) => { open: string; cell: (c: Cell, attrs: Patch) => string }): string {
  let out = ''
  let header = false
  g.rows.forEach((row, r) => {
    if (row.header && (r === 0 || header) && !header) {
      out += '<table:table-header-rows>'
      header = true
    } else if (!row.header && header) {
      out += '</table:table-header-rows>'
      header = false
    }
    const { open, cell } = rowOf(row, r)
    out += open
    let c = 0
    for (const x of row.cells) {
      const span = Math.min(x.span, Math.max(1, g.cols.length - c))
      if (x.merge === 'continue') out += '<table:covered-table-cell/>'.repeat(span)
      else {
        let rows = 1
        if (x.merge === 'restart') while (r + rows < g.rows.length && under(g.rows[r + rows], c)) rows++
        out += cell(x, { 'table:number-columns-spanned': span > 1 || rows > 1 ? String(span) : undefined, 'table:number-rows-spanned': span > 1 || rows > 1 ? String(rows) : undefined })
        out += '<table:covered-table-cell/>'.repeat(span - 1)
      }
      c += span
    }
    // (a row all of whose cells are merged into others: the editor keeps none)
    if (!row.cells.length) out += '<table:table-cell/>'.repeat(Math.max(1, g.cols.length))
    out += '</table:table-row>'
  })
  return header ? out + '</table:table-header-rows>' : out
}

/** whether a row goes on with a cell merged down at a column */
function under(row: Row, col: number): boolean {
  let c = 0
  for (const x of row.cells) {
    if (c === col) return x.merge === 'continue'
    c += x.span
  }
  return false
}

function column(host: TableWriteHost, width: number): string {
  const name = host.styles.add('table-column', (n) => `<style:style style:name="${n}" style:family="table-column"><style:table-column-properties style:column-width="${pts(width)}"/></style:style>`)
  return `<table:table-column table:style-name="${escAttr(name)}"/>`
}

function newTable(host: TableWriteHost, b: Block, g: Grid): string {
  const width = g.cols.reduce((a, w) => a + w, 0)
  const pr = kidOf(b.node, 'tblPr')
  const lines = kidOf(pr, 'tblBorders')
  const rtl = !!kidOf(pr, 'bidiVisual')
  const style = host.styles.add('table', (n) => `<style:style style:name="${n}" style:family="table"><style:table-properties style:width="${pts(width)}" table:align="${rtl ? 'right' : 'left'}"${rtl ? ' style:writing-mode="rl-tb"' : ''} table:border-model="collapsing"/></style:style>`)
  const rows = writeRows(g, (row, r) => ({
      open: '<table:table-row>',
      cell: (cell, attrs) => {
        const col = row.cells.slice(0, row.cells.indexOf(cell)).reduce((a, x) => a + x.span, 0)
        const own = kidOf(cell.pr, 'tcBorders')
        const span = cell.span
        const line = (side: 'top' | 'left' | 'bottom' | 'right') => {
          const edge = side === 'top' ? r === 0 : side === 'bottom' ? r === g.rows.length - 1 : side === 'left' ? col === 0 : col + span >= g.cols.length
          return borderAttr(kidOf(own, side) ?? kidOf(lines, edge ? side : side === 'top' || side === 'bottom' ? 'insideH' : 'insideV'))
        }
        const fill = attrsOf(kidOf(cell.pr, 'shd')).fill ?? ''
        const align = attrsOf(kidOf(cell.pr, 'vAlign')).val
        const props =
          ` fo:padding-left="5.4pt" fo:padding-right="5.4pt" fo:padding-top="0pt" fo:padding-bottom="0pt"` +
          (['left', 'right', 'top', 'bottom'] as const).map((s) => ` fo:border-${s}="${line(s)}"`).join('') +
          (/^[0-9a-f]{6}$/i.test(fill) ? ` fo:background-color="#${fill.toLowerCase()}"` : '') +
          (align === 'center' || align === 'bottom' ? ` style:vertical-align="${align === 'center' ? 'middle' : 'bottom'}"` : '')
        const name = host.styles.add('table-cell', (n) => `<style:style style:name="${n}" style:family="table-cell"><style:table-cell-properties${props}/></style:style>`)
        return writeCell(host, { ...cell, pr: undefined }, undefined, undefined, { 'table:style-name': name, ...attrs })
      },
    }))
  return `<table:table table:name="${escAttr(host.tableName())}" table:style-name="${escAttr(style)}">${g.cols.map((w) => column(host, w)).join('')}${rows}</table:table>`
}
