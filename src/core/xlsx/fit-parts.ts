/**
 * Parts of a workbook that say again what other parts say, brought to agree with them: the fields of a query table with
 * the columns of its table, as the workbook is opened and changed, and the caches of slicers and timelines with the
 * pivot tables and tables there are, as a file is written. Excel offers to repair a workbook where they do not. Every
 * change goes through here, whatever made it.
 */
import { relsOfType, type OpcPackage, type Rel } from '../opc'
import { el, escText, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, rootEl, serialize, setAttr, setOrdered, textContent, type RChild, type RNode } from '../raw'
import { patchSheetTail } from './comments'
import { dropParts, type PartEdit } from './follow'
import { quoteSheet } from './formula/refs'
import type { TableInfo } from './formula/types'
import type { SheetInfo } from './types'
import { colName, parseRange } from './workbook'

/** the order of what a workbook part holds */
export const WB_ORDER = [
  'fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection', 'bookViews', 'sheets', 'functionGroups', 'externalReferences',
  'definedNames', 'calcPr', 'oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing',
  'fileRecoveryPr', 'webPublishObjects', 'extLst',
]

const relsOf = async (pkg: OpcPackage, path: string): Promise<Rel[]> => [...(await pkg.rels(path)).values()].filter((r) => !r.external && pkg.has(r.target))

const readRoot = async (pkg: OpcPackage, path: string) => {
  const nodes = parseRaw(await pkg.text(path))
  return { nodes, root: rootEl(nodes) }
}

/** `n` and all it holds, each with what holds it */
function walk(n: RNode, fn: (n: RNode, parent: RNode) => void) {
  for (const k of n.c)
    if (isNode(k)) {
      fn(k, n)
      walk(k, fn)
    }
}

const drop = (parent: RNode, child: RChild) => void parent.c.splice(parent.c.indexOf(child), 1)

/**
 * A table filled from outside (by a query, from XML) has a name of its own for each column (`uniqueName`), and Excel
 * does not open one with a column that lacks it: one made here gets its number, as Excel names it. True: some did.
 */
function nameColumns(columns: RNode[]): boolean {
  const lacking = columns.filter((c) => getAttr(c, 'uniqueName') === undefined)
  // (a table of the sheet's own cells names none)
  if (!lacking.length || lacking.length === columns.length) return false
  const taken = new Set(columns.map((c) => getAttr(c, 'uniqueName')?.toLowerCase()))
  for (const c of lacking) {
    let n = Number(getAttr(c, 'id')) || 1
    while (taken.has(String(n))) n++
    taken.add(String(n))
    setAttr(c, 'uniqueName', String(n))
  }
  return true
}

/** a table with none of the columns left that were filled from outside: it is one of the sheet's own cells, as Excel has it then */
function plainTable(nodes: RChild[]): string {
  const table = rootEl(nodes)!
  for (const attr of ['tableType', 'connectionId']) setAttr(table, attr, undefined)
  for (const c of kidsOf(kidOf(table, 'tableColumns'), 'tableColumn')) for (const attr of ['uniqueName', 'queryTableFieldId']) setAttr(c, attr, undefined)
  return serialize(nodes)
}

/** the order of what a `queryTableRefresh` holds */
const REFRESH_ORDER = ['queryTableFields', 'queryTableDeletedFields', 'sortState', 'extLst']

/** whether a field of a query table gets its data from the query: that of a column added beside the data does not */
const bound = (field: RNode | undefined) => !!field && !/^(?:0|false)$/.test(getAttr(field, 'dataBound') ?? '1')

/**
 * A query table has a field for each column of its table, named by it (`queryTableFieldId`): a column made here gets
 * one bound to no data, as Excel gives it, and the field of a column that is gone goes with it, into the list of the
 * deleted ones where the query fills it. The columns before the first that has data and after the last are counted, and
 * the name of the query's cells (`ExternalData_1`) is that of the rest, without a totals row. Excel opens no file where
 * one of these is not so.
 *
 * Done as the file is opened and by every operation that changes a table or what its cells are called, never as it is
 * written: a copy that opens the file (one that joins a room from its snapshot) has then the tables and the names the
 * others have. A second time changes nothing. Returns the parts it changed.
 *
 * `before`: the tables as they were before the operation, and the parts it changed so far. They say which name of the
 * workbook was a query's, whatever the query is called now (see `nameData`).
 */
export async function fitQueryTables(pkg: OpcPackage, mainPath: string, sheets: SheetInfo[], before?: { tables: TableInfo[]; parts: PartEdit[] }): Promise<PartEdit[]> {
  const edits: PartEdit[] = []
  const record = (e: PartEdit) => {
    const had = edits.find((x) => x.path === e.path)
    if (had) had.next = e.next
    else edits.push(e)
  }
  const put = async (path: string, next: string) => {
    record({ path, prev: await pkg.text(path), next })
    pkg.setPart(path, next)
  }
  // (read once for all of them, and written once)
  let book: Awaited<ReturnType<typeof readRoot>> | undefined
  let renamed = false
  const nameOf = async (path: string, sheet: SheetInfo, part: string, query: string, table: RNode, left: number, right: number) => {
    book ??= await readRoot(pkg, mainPath)
    const on = before?.tables.find((t) => t.part === path)?.sheet
    const had = before?.parts.find((p) => p.path === part)?.prev
    const was = on === undefined ? undefined : { sheet: on, query: had ? (getAttr(rootEl(parseRaw(had))!, 'name') ?? '') : query }
    const { called, changed } = await nameData(pkg, mainPath, book.root, path, sheet, query, table, left, right, was)
    if (changed) renamed = true
    return called
  }
  for (const s of sheets) {
    for (const t of await relsOf(pkg, s.path)) {
      if (!t.type.endsWith('/table')) continue
      // (a part that does not read is left as it is: the workbook opens without it)
      await fitTable(pkg, t.target, put, (...of) => nameOf(t.target, s, ...of), record).catch((e: Error) => console.warn('[office-engine] table not read:', e.message))
    }
  }
  if (book && renamed) await put(mainPath, serialize(book.nodes))
  return edits
}

/** `fitQueryTables` for the table of the part at `path` */
async function fitTable(pkg: OpcPackage, path: string, put: (path: string, next: string) => Promise<void>, name: (part: string, query: string, table: RNode, left: number, right: number) => Promise<string>, record: (e: PartEdit) => void): Promise<void> {
  const table = await readRoot(pkg, path)
  const columns = kidsOf(kidOf(table.root, 'tableColumns'), 'tableColumn')
  if (!table.root || (getAttr(table.root, 'tableType') ?? 'worksheet') === 'worksheet') return
  const query = (await relsOf(pkg, path)).find((r) => r.type.endsWith('/queryTable'))
  if (getAttr(table.root, 'tableType') === 'xml' && !columns.some((c) => kidOf(c, 'xmlColumnPr'))) return put(path, plainTable(table.nodes))
  if (nameColumns(columns)) await put(path, serialize(table.nodes))
  if (!query) return
  const read = await readRoot(pkg, query.target)
  const refresh = kidOf(read.root, 'queryTableRefresh')
  const list = kidOf(refresh, 'queryTableFields')
  const fields = kidsOf(list, 'queryTableField')
  const named = new Set(columns.map((c) => getAttr(c, 'queryTableFieldId')).filter((id) => id !== undefined))
  // (a table whose columns name no field says nothing to go by)
  if (!refresh || !list || !named.size) return
  const ofQuery = fields.filter(bound).map((f) => getAttr(f, 'id')!)
  if (ofQuery.length && !ofQuery.some((id) => named.has(id))) {
    await put(path, plainTable(table.nodes))
    for (const e of await dropParts(pkg, [query.target])) record(e)
    return
  }
  const ids = new Set(fields.map((f) => getAttr(f, 'id')!))
  const lacking = columns.filter((c) => !ids.has(getAttr(c, 'queryTableFieldId') ?? ''))
  // (a field that shows in no column, as one filled down by the query, has no `tableColumnId`)
  const gone = fields.filter((f) => getAttr(f, 'tableColumnId') !== undefined && !named.has(getAttr(f, 'id')!))
  for (const f of gone) drop(list, f)
  // (Excel keeps the names of the query's columns that were deleted, to tell them from new ones when it refreshes)
  const names = gone.filter(bound).flatMap((f) => getAttr(f, 'name') ?? [])
  if (names.length) {
    const p = prefixOf(list.q)
    const had = kidsOf(kidOf(refresh, 'queryTableDeletedFields'), 'deletedField')
    const all = [...had, ...names.filter((n) => !had.some((d) => getAttr(d, 'name') === n)).map((name) => el(p + 'deletedField', { name }))]
    setOrdered(refresh, el(p + 'queryTableDeletedFields', { count: String(all.length) }, all), 'queryTableDeletedFields', REFRESH_ORDER)
  }
  let next = Math.max(Number(getAttr(refresh, 'nextId') ?? 1) || 1, ...fields.map((f) => (Number(getAttr(f, 'id')) || 0) + 1))
  for (const c of lacking) {
    const id = String(next++)
    setAttr(c, 'queryTableFieldId', id)
    const field = el(prefixOf(list.q) + 'queryTableField', { id, dataBound: '0', tableColumnId: getAttr(c, 'id') })
    // (the fields are in the order of their columns)
    const before = columns.slice(0, columns.indexOf(c)).reverse()
    const after = before.map((b) => kidsOf(list, 'queryTableField').find((f) => getAttr(f, 'id') === getAttr(b, 'queryTableFieldId'))).find((f) => f)
    list.c.splice(after ? list.c.indexOf(after) + 1 : 0, 0, field)
    list.self = false
  }
  const byId = new Map(kidsOf(list, 'queryTableField').map((f) => [getAttr(f, 'id'), f]))
  const filled = columns.map((c) => bound(byId.get(getAttr(c, 'queryTableFieldId'))))
  const left = filled.indexOf(true)
  const right = filled.length - 1 - filled.lastIndexOf(true)
  let changed = lacking.length > 0 || gone.length > 0
  if (left >= 0) {
    for (const [attr, n] of [['unboundColumnsLeft', left], ['unboundColumnsRight', right]] as const) {
      if ((Number(getAttr(refresh, attr)) || 0) === n) continue
      setAttr(refresh, attr, n ? String(n) : undefined)
      changed = true
    }
    const said = getAttr(read.root!, 'name') ?? ''
    const called = await name(query.target, said, table.root, left, right)
    if (called !== said) {
      setAttr(read.root!, 'name', called)
      changed = true
    }
  }
  if (!changed) return
  setAttr(list, 'count', String(kidsOf(list, 'queryTableField').length))
  setAttr(refresh, 'nextId', String(next))
  await put(query.target, serialize(read.nodes))
  if (lacking.length) await put(path, serialize(table.nodes))
}

/**
 * The name of the cells the query `query` fills says them: those of its table (the part at `path`) less the columns
 * beside them and the totals row. It is a name of the sheet the table is on, and goes there with a table cut to another
 * one: Excel takes a file for damaged where it is another sheet's, or where there is none. `was`: the sheet the table
 * was on before the operation and what its query was called: the name of that is the one, however many sheets were put in,
 * moved or copied since the step that is taken back. `called`: the name of the query after that; where the sheet has the
 * name already, the one that came is called as Excel calls it, by the first `ExternalData_` free.
 */
async function nameData(pkg: OpcPackage, mainPath: string, book: RNode | undefined, path: string, sheet: SheetInfo, query: string, table: RNode, left: number, right: number, was?: { sheet: string; query: string }): Promise<{ called: string; changed: boolean }> {
  const at = parseRange((getAttr(table, 'ref') ?? '').replace(/\$/g, ''))
  const as = { called: query, changed: false }
  // (a query with no name at all is no file Excel opens, whatever the cells are called)
  if (!at || !book || !query) return as
  const sheets = kidsOf(kidOf(book, 'sheets'), 'sheet')
  const idOf = (name: string) => String(sheets.findIndex((x) => getAttr(x, 'name') === name))
  const on = idOf(sheet.name)
  const all = kidsOf(kidOf(book, 'definedNames'), 'definedName').filter((n) => getAttr(n, 'localSheetId') !== undefined)
  const spelled = (n: RNode) => (getAttr(n, 'name') ?? '').toLowerCase()
  const isLocal = (n: RNode) => getAttr(n, 'localSheetId') === on
  const area = { r0: at.r0, c0: at.c0 + left, r1: at.r1 - (Number(getAttr(table, 'totalsRowCount')) || 0), c1: at.c1 - right }
  const isOf = (n: RNode) => {
    const [, of, cells] = /^(.*)!([^!]*)$/s.exec(textContent(n)) ?? []
    const was = cells ? parseRange(cells) : undefined
    const here = of?.replace(/^'(.*)'$/s, '$1').replace(/''/g, "'").toLowerCase() === sheet.name.toLowerCase()
    return here && !!was && was.r0 === area.r0 && was.r1 === area.r1 && was.c0 === area.c0 && was.c1 === area.c1
  }
  // (one that cannot begin with what the query's does has a `_` before it)
  const says = (of: string) => (n: RNode) => [plainName(of), '_' + plainName(of)].includes(spelled(n))
  const named = all.filter(says(query))
  let own = was && all.find((n) => says(was.query)(n) && getAttr(n, 'localSheetId') === idOf(was.sheet))
  // (as a file is opened: one of its sheet, or of another, that no other query there has)
  for (const n of [...named.filter(isLocal), ...named.filter((x) => !isLocal(x))]) own ??= (await hasQuery(pkg, mainPath, sheets[Number(getAttr(n, 'localSheetId'))], query, path)) ? undefined : n
  const taken = new Set(all.filter((n) => n !== own && isLocal(n)).map(spelled))
  let name = own && says(query)(own) ? getAttr(own, 'name')! : newName(query)
  if (taken.has(name.toLowerCase())) {
    let n = 1
    while (taken.has(`externaldata_${n}`)) n++
    as.called = name = `ExternalData_${n}`
  }
  if (own && isLocal(own) && getAttr(own, 'name') === name && isOf(own)) return as
  if (!own) {
    let list = kidOf(book, 'definedNames')
    if (!list) setOrdered(book, (list = el(prefixOf(book.q) + 'definedNames')), 'definedNames', WB_ORDER)
    list.c.push((own = el(prefixOf(book.q) + 'definedName', { name, localSheetId: on, hidden: '1' })))
    list.self = false
  }
  setAttr(own, 'name', name)
  setAttr(own, 'localSheetId', on)
  own.c = [escText(`${quoteSheet(sheet.name)}!$${colName(area.c0)}$${area.r0 + 1}:$${colName(area.c1)}$${area.r1 + 1}`)]
  own.self = false
  return { ...as, changed: true }
}

/** a query's name as a defined name is spelled: a sign one cannot have is a `_` in it */
const plainName = (query: string) => query.toLowerCase().replace(/[^\p{L}\p{N}_.\\?]/gu, '_')

/** the defined name for a query that has none: with a `_` before what no name begins with, or what is a cell */
const newName = (query: string) => query.replace(/[^\p{L}\p{N}_.\\?]/gu, '_').replace(/^(?=[^\p{L}_\\]|[a-z]{1,3}\d+$|[rc]\d*$)/iu, '_')

/** whether a table of the sheet that `entry` of the workbook lists, other than the part at `but`, is of a query named as `query` is (see `plainName`) */
async function hasQuery(pkg: OpcPackage, mainPath: string, entry: RNode | undefined, query: string, but: string): Promise<boolean> {
  const path = entry && (await pkg.rels(mainPath)).get(getAttr(entry, 'id', true) ?? '')?.target
  if (!path) return false
  for (const t of await relsOf(pkg, path)) {
    if (!t.type.endsWith('/table') || t.target === but) continue
    const other = (await relsOf(pkg, t.target)).find((r) => r.type.endsWith('/queryTable'))
    const root = other && (await readRoot(pkg, other.target).catch(() => undefined))?.root
    if (root && plainName(getAttr(root, 'name') ?? '') === plainName(query)) return true
  }
  return false
}

/** the parts a slicer and a timeline are of: the relationship of the workbook to a cache, of a sheet to the part with its views */
const KINDS = [
  { cache: 'slicerCache', view: 'slicer' },
  { cache: 'timelineCache', view: 'timeline' },
]

/**
 * The caches of slicers and timelines are parts of the workbook: one whose pivot tables, or table, are all gone (their
 * sheet was deleted) goes, with its entry in the workbook, its name, and the slicers on other sheets that show it.
 */
export async function dropOrphanSlicers(pkg: OpcPackage, mainPath: string, sheets: SheetInfo[]): Promise<void> {
  const main = await pkg.rels(mainPath)
  const caches = KINDS.flatMap((k) => relsOfType(main, k.cache).map((r) => ({ ...r, ...k }))).filter((r) => !r.external && pkg.has(r.target))
  if (!caches.length) return
  const book = await readRoot(pkg, mainPath)
  if (!book.root) return
  const sheetIds = new Map<string, string>()
  for (const s of kidsOf(kidOf(book.root, 'sheets'), 'sheet')) {
    const target = main.get(getAttr(s, 'id', true) ?? '')?.target
    if (target) sheetIds.set(getAttr(s, 'sheetId') ?? '', target)
  }
  /** the pivot tables there are, as a cache names one: by its sheet and its name */
  const pivots = new Set<string>()
  const tables = new Set<string>()
  for (const [id, path] of sheetIds) {
    if (!pkg.has(path)) continue
    for (const r of await relsOf(pkg, path)) {
      const of = r.type.endsWith('/pivotTable') ? pivots : r.type.endsWith('/table') ? tables : undefined
      if (!of) continue
      const { root } = await readRoot(pkg, r.target)
      if (root) of.add(of === pivots ? `${id}\n${getAttr(root, 'name')}` : getAttr(root, 'id')!)
    }
  }
  const gone: { rel: Rel; view: string; name: string }[] = []
  for (const c of caches) {
    const { nodes, root } = await readRoot(pkg, c.target)
    if (!root) continue
    const list = kidOf(root, 'pivotTables')
    const named = kidsOf(list, 'pivotTable')
    const lost = named.filter((p) => !pivots.has(`${getAttr(p, 'tabId')}\n${getAttr(p, 'name')}`))
    let table: string | undefined
    walk(root, (n) => {
      if (local(n.q) === 'tableSlicerCache') table = getAttr(n, 'tableId')
    })
    if ((named.length && lost.length === named.length) || (table !== undefined && !tables.has(table))) gone.push({ rel: c, view: c.view, name: getAttr(root, 'name') ?? '' })
    else if (lost.length) {
      for (const p of lost) drop(list!, p)
      pkg.setPart(c.target, serialize(nodes))
    }
  }
  if (!gone.length) return
  const rids = new Set(gone.map((g) => g.rel.id))
  const names = new Set(gone.map((g) => g.name))
  // out of the workbook's extension list, with the lists left empty, and their names out of the defined names
  const prune = (n: RNode) => {
    n.c = n.c.filter((k) => {
      if (!isNode(k)) return true
      if (/Cache(Ref)?$/.test(local(k.q)) && rids.has(getAttr(k, 'id', true) ?? '')) return false
      if (local(k.q) === 'definedName') return !names.has(getAttr(k, 'name') ?? '')
      const held = k.c.some(isNode)
      prune(k)
      return !held || k.c.some(isNode) || !['slicerCaches', 'timelineCacheRefs', 'ext', 'extLst', 'definedNames'].includes(local(k.q))
    })
  }
  prune(book.root)
  pkg.setPart(mainPath, serialize(book.nodes))
  await pkg.removeParts(gone.map((g) => g.rel.target))
  for (const s of sheets) await dropViews(pkg, s.path, new Set(gone.map((g) => `${g.view}\n${g.name}`)))
}

/** the slicers and timelines of the sheet at `path` whose cache is gone (`lost`: kind and name of it) go: their part, their frames */
async function dropViews(pkg: OpcPackage, path: string, lost: Set<string>): Promise<void> {
  const rels = await relsOf(pkg, path)
  const shown = new Set<string>()
  const emptied: Rel[] = []
  for (const r of rels) {
    const kind = KINDS.find((k) => r.type.endsWith('/' + k.view))
    if (!kind) continue
    const { nodes, root } = await readRoot(pkg, r.target)
    if (!root) continue
    const out = kidsOf(root, kind.view).filter((v) => lost.has(`${kind.view}\n${getAttr(v, 'cache')}`))
    if (!out.length) continue
    for (const v of out) {
      shown.add(getAttr(v, 'name') ?? '')
      drop(root, v)
    }
    if (kidsOf(root, kind.view).length) pkg.setPart(r.target, serialize(nodes))
    else emptied.push(r)
  }
  if (!shown.size) return
  for (const d of rels.filter((r) => r.type.endsWith('/drawing'))) {
    const { nodes, root } = await readRoot(pkg, d.target)
    if (!root) continue
    const holds = (n: RNode): boolean => n.c.some((k) => isNode(k) && ((/^(time)?slicer$/.test(local(k.q)) && shown.has(getAttr(k, 'name') ?? '')) || holds(k)))
    const before = root.c.length
    root.c = root.c.filter((a) => !(isNode(a) && /Anchor$|AlternateContent$/.test(local(a.q)) && holds(a)))
    if (root.c.length !== before) pkg.setPart(d.target, serialize(nodes))
  }
  if (!emptied.length) return
  const ids = new Set(emptied.map((r) => r.id))
  await pkg.removeParts(emptied.map((r) => r.target))
  // what follows the rows names each part: that entry goes, and the lists left empty
  patchSheetTail(pkg, path, (tail) => {
    let out = tail
    for (const id of ids) out = out.replace(new RegExp(`<([\\w.-]+:)?(?:slicer|timelineRef)\\b[^>]*\\sr:id="${id}"[^>]*?/>`, 'g'), '')
    for (const list of ['slicerList', 'timelineRefs', 'ext', 'extLst']) out = out.replace(new RegExp(`<((?:[\\w.-]+:)?)${list}\\b[^>]*>\\s*</\\1${list}>`, 'g'), '')
    return out
  })
}
