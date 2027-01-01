/**
 * Whether a saved workbook agrees with itself, as far as an edit can make it not: what Excel answers with "We found a
 * problem with some content". Names of XML, relationships and content types; shared formulas, tables and their query
 * tables, sparklines, list validations, number formats, slicers; ids that have to be unique. Each problem is said in
 * words; none: an empty list.
 */
import { BlobSource } from '../src/core/source'
import { decodeEntities } from '../src/core/xml'
import { isNode, local, parseRaw, type RNode } from '../src/core/raw'
import { parseFormula, parseStructured, type Ast } from '../src/core/xlsx/formula'
import { ZipArchive } from '../src/core/zip'

/** parts past this many bytes are not read (the tests of large sheets) */
const MAX_PART = 1_000_000

const attrs = (n: RNode): Record<string, string> => Object.fromEntries([...n.a.matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map((m) => [m[1], decodeEntities(m[2] ?? m[3])]))
const kids = (n: RNode | undefined, name?: string): RNode[] => (n?.c.filter(isNode) ?? []).filter((k) => !name || local(k.q) === name)
const kid = (n: RNode | undefined, name: string) => kids(n, name)[0]
const text = (n: RNode | undefined): string => n?.c.map((c) => (isNode(c) ? text(c) : c.startsWith('<![CDATA[') ? c.slice(9, -3) : c.startsWith('<') ? '' : decodeEntities(c))).join('') ?? ''
const all = (n: RNode | undefined, name: string, out: RNode[] = []): RNode[] => {
  for (const k of kids(n)) {
    if (local(k.q) === name) out.push(k)
    all(k, name, out)
  }
  return out
}
const decodeColumn = (s: string) => s.replace(/_x([0-9A-Fa-f]{4})_/g, (_m, h: string) => String.fromCharCode(parseInt(h, 16)))

const cellAt = (ref: string): [number, number] => {
  const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(ref)!
  let c = 0
  for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64
  return [Number(m[2]) - 1, c - 1]
}
type Box = { r0: number; c0: number; r1: number; c1: number }
const box = (ref: string): Box | undefined => {
  if (!/^\$?[A-Z]+\$?\d+(:\$?[A-Z]+\$?\d+)?$/.test(ref)) return undefined
  const [a, b = a] = ref.split(':')
  const [r0, c0] = cellAt(a)
  const [r1, c1] = cellAt(b)
  return { r0, c0, r1, c1 }
}
const meets = (a: Box, b: Box) => a.r0 <= b.r1 && b.r0 <= a.r1 && a.c0 <= b.c1 && b.c0 <= a.c1

/** the letters of a format code that Excel would not take as they stand */
export function badFormat(code: string): boolean {
  const bare = code.replace(/"[^"]*"|\\./g, '')
  if (bare.includes('"')) return true
  if (code === 'e' || code === 'b') return false
  return bare.split(';').some((section) => {
    const s = section.replace(/[_*]./g, '').replace(/\[[^\]]*\]/g, '')
    const number = /[0#?@]|general/i.test(section.replace(/[_*]./g, '').replace(/(s\]?)\.0+/gi, '$1').replace(/\[[^\]]*\]/g, ''))
    const words = s.replace(/general|am\/pm|a\/p|上午\/下午|午前\/午後|e[+-]/gi, ' ').match(/[\p{L}\p{M}]+/gu) ?? []
    return words.some((w) => number || !/^(?:[ymdhsbge]|a{3,})+$/i.test(w))
  })
}

export async function problems(blob: Blob): Promise<string[]> {
  const out: string[] = []
  const zip = await ZipArchive.open(new BlobSource(blob))
  const paths = zip.list().map((e) => e.name).filter((p) => !p.endsWith('/'))
  const has = new Set(paths.map((p) => p.toLowerCase()))
  const roots = new Map<string, RNode>()
  const skipped = new Set<string>()
  for (const e of zip.list()) {
    if (!/\.(xml|rels|vml)$/i.test(e.name)) continue
    if (((e as { size?: number }).size ?? 0) > MAX_PART) {
      skipped.add(e.name)
      continue
    }
    const xml = await zip.text(e.name)
    if (xml.length > MAX_PART) {
      skipped.add(e.name)
      continue
    }
    const root = parseRaw(xml).find(isNode)
    if (root) roots.set(e.name, root)
  }

  // ---- names, and what a part says by relationship
  const rels = new Map<string, Map<string, { type: string; target: string; external: boolean }>>()
  for (const [path, root] of roots) {
    if (!path.endsWith('.rels')) continue
    const of = path.replace(/_rels\/([^/]*)\.rels$/, '$1')
    const dir = of.slice(0, of.lastIndexOf('/') + 1)
    const map = new Map<string, { type: string; target: string; external: boolean }>()
    for (const r of kids(root)) {
      const a = attrs(r)
      const external = a.TargetMode === 'External'
      const parts: string[] = []
      for (const p of (a.Target?.startsWith('/') ? a.Target.slice(1) : dir + a.Target).split('/')) p === '..' ? parts.pop() : p !== '.' && parts.push(p)
      const target = parts.join('/')
      if (map.has(a.Id)) out.push(`${path}: relationship ${a.Id} twice`)
      map.set(a.Id, { type: a.Type ?? '', target, external })
      if (!external && !has.has(decodeURIComponent(target).toLowerCase()) && !/NULL$/.test(target)) out.push(`${path}: ${a.Id} names ${target}, which is not there`)
    }
    rels.set(of, map)
  }
  for (const [path, root] of roots) {
    const said = new Set<string>()
    const visit = (n: RNode, env: Map<string, string>) => {
      const a = attrs(n)
      const here = new Map(env)
      for (const [k, v] of Object.entries(a)) if (k.startsWith('xmlns:')) here.set(k.slice(6), v)
      const need = (name: string, what: string) => {
        const p = name.includes(':') ? name.slice(0, name.indexOf(':')) : ''
        if (p && p !== 'xml' && p !== 'xmlns' && !here.has(p) && !said.has(p)) {
          said.add(p)
          out.push(`${path}: prefix ${p} of ${what} ${name} is not declared`)
        }
      }
      need(n.q, 'element')
      for (const [k, v] of Object.entries(a)) {
        need(k, 'attribute')
        const [p, name] = k.split(':')
        if (name === 'Ignorable') for (const i of v.split(/\s+/).filter(Boolean)) if (!here.has(i)) out.push(`${path}: mc:Ignorable names ${i}, which is not declared`)
        if (name && here.get(p)?.endsWith('officeDocument/2006/relationships') && v && !rels.get(path)?.has(v)) out.push(`${path}: <${n.q} ${k}="${v}"> names no relationship`)
      }
      for (const k of kids(n)) visit(k, here)
    }
    visit(root, new Map())
  }

  // ---- content types
  const types = roots.get('[Content_Types].xml')
  const defaults = new Set(kids(types, 'Default').map((d) => attrs(d).Extension?.toLowerCase()))
  const overrides = kids(types, 'Override').map((d) => attrs(d).PartName?.slice(1).toLowerCase())
  for (const p of paths) if (p !== '[Content_Types].xml' && !overrides.includes(p.toLowerCase()) && !defaults.has(p.slice(p.lastIndexOf('.') + 1).toLowerCase())) out.push(`${p}: no content type`)
  for (const [i, p] of overrides.entries()) {
    if (!has.has(p)) out.push(`[Content_Types].xml: ${p} is not there`)
    if (overrides.indexOf(p) !== i) out.push(`[Content_Types].xml: ${p} twice`)
  }

  const main = [...(rels.get('')?.values() ?? [])].find((r) => r.type.endsWith('/officeDocument'))?.target ?? 'xl/workbook.xml'
  const book = roots.get(main)
  if (!book) return out
  const bookRels = rels.get(main) ?? new Map()
  const relsBy = (path: string, type: string) => [...(rels.get(path)?.values() ?? [])].filter((r) => r.type.endsWith('/' + type) && !r.external && roots.has(r.target))
  const unique = (what: string, values: (string | undefined)[]) => {
    const seen = new Set<string>()
    for (const v of values) {
      if (v === undefined) continue
      if (seen.has(v.toLowerCase())) out.push(`${what} ${v} twice`)
      seen.add(v.toLowerCase())
    }
  }

  // ---- the workbook
  const sheets = kids(kid(book, 'sheets'), 'sheet').map((s) => {
    const a = attrs(s)
    return { name: a.name, id: a.sheetId, path: bookRels.get(Object.entries(a).find(([k]) => k.endsWith(':id'))?.[1] ?? '')?.target ?? '' }
  })
  unique('sheet name', sheets.map((s) => s.name))
  unique('sheetId', sheets.map((s) => s.id))
  const names = kids(kid(book, 'definedNames'), 'definedName').map(attrs)
  unique('defined name', names.map((n) => `${n.name} of sheet ${n.localSheetId ?? '-'}`))
  for (const n of names) if (n.localSheetId !== undefined && !(Number(n.localSheetId) < sheets.length)) out.push(`defined name ${n.name}: no sheet ${n.localSheetId}`)

  // ---- styles
  const styles = roots.get(relsBy(main, 'styles')[0]?.target ?? '')
  if (styles) {
    const formats = kids(kid(styles, 'numFmts'), 'numFmt').map(attrs)
    unique('numFmtId', formats.map((f) => f.numFmtId))
    for (const f of formats) if (badFormat(f.formatCode ?? '')) out.push(`styles: format code ${JSON.stringify(f.formatCode)} has bare letters`)
    const counts = { fontId: kids(kid(styles, 'fonts')).length, fillId: kids(kid(styles, 'fills')).length, borderId: kids(kid(styles, 'borders')).length }
    for (const x of kids(kid(styles, 'cellXfs'))) for (const [k, n] of Object.entries(counts)) if (Number(attrs(x)[k] ?? 0) >= Math.max(1, n)) out.push(`styles: a format names ${k} ${attrs(x)[k]} of ${n}`)
  }

  // ---- sheets
  const sst = kids(roots.get(relsBy(main, 'sharedStrings')[0]?.target ?? ''), 'si')
  const sharedString = (si: RNode | undefined) => [kid(si, 't'), ...kids(si, 'r').map((r) => kid(r, 't'))].map(text).join('')
  const xfs = kids(kid(styles, 'cellXfs')).length
  const tableIds: string[] = []
  const tableNames: string[] = []
  const pivots = new Set<string>()
  for (const sheet of sheets) {
    const root = roots.get(sheet.path)
    if (!root || local(root.q) !== 'worksheet') continue
    const where = `${sheet.path}`
    const cells = new Map<string, { value: string | undefined; formula: string | undefined; number: boolean }>()
    const groups = new Map<string, Box>()
    let lastRow = -1
    for (const row of kids(kid(root, 'sheetData'), 'row')) {
      const r = attrs(row).r !== undefined ? Number(attrs(row).r) - 1 : lastRow + 1
      if (r <= lastRow) out.push(`${where}: row ${r + 1} is not after row ${lastRow + 1}`)
      lastRow = r
      let lastCol = -1
      for (const c of kids(row, 'c')) {
        const a = attrs(c)
        const [cr, cc] = a.r ? cellAt(a.r) : [r, lastCol + 1]
        if (cr !== r || cc <= lastCol) out.push(`${where}: cell ${a.r} is out of its place`)
        lastCol = cc
        if (a.s !== undefined && styles && Number(a.s) >= Math.max(1, xfs)) out.push(`${where}: ${a.r} has style ${a.s} of ${xfs}`)
        const f = kid(c, 'f')
        const fa = f ? attrs(f) : {}
        if (fa.t === 'shared') {
          if (fa.ref) groups.set(fa.si, box(fa.ref)!)
          else {
            const g = groups.get(fa.si)
            if (!g) out.push(`${where}: ${a.r} is of shared formula ${fa.si}, which has no first cell before it`)
            else if (!meets(g, { r0: cr, c0: cc, r1: cr, c1: cc })) out.push(`${where}: ${a.r} is outside the cells of shared formula ${fa.si}`)
          }
        }
        const v = kid(c, 'v')
        const value = a.t === 's' ? sharedString(sst[Number(text(v))]) : a.t === 'inlineStr' ? sharedString(kid(c, 'is')) : v ? text(v) : undefined
        if (a.t === 's' && !sst[Number(text(v))]) out.push(`${where}: ${a.r} names no shared string`)
        cells.set(`${cr},${cc}`, { value: a.t === 's' || a.t === 'inlineStr' || a.t === 'str' ? value : undefined, formula: f ? text(f) : undefined, number: !f && !/^(?:s|str|inlineStr)$/.test(a.t ?? '') && !!kid(c, 'v') })
      }
    }
    const merges = kids(kid(root, 'mergeCells'), 'mergeCell').map((m) => box(attrs(m).ref)!)
    if (merges.length < 2000) for (const [i, m] of merges.entries()) if (merges.slice(0, i).some((x) => meets(x, m))) out.push(`${where}: merged cells overlap`)
    for (const s of all(root, 'sparklineGroup')) {
      for (const holder of [s, ...all(s, 'sparkline')]) {
        const f = kid(holder, 'f')
        // (a sparkline of a deleted sheet says a bare #REF!, which Excel takes)
        if (f && ((/#REF!/.test(text(f)) && (holder === s || text(f) !== '#REF!')) || !text(f).trim())) out.push(`${where}: a sparkline reads ${JSON.stringify(text(f))}`)
      }
      if (/^(1|true)$/.test(attrs(s).dateAxis ?? '') && !kid(s, 'f')) out.push(`${where}: a date axis without dates`)
    }
    const validations = all(root, 'dataValidation')
    for (const v of validations) {
      if (attrs(v).type !== 'list') continue
      const f1 = kid(v, 'formula1')
      const source = text(kid(f1, 'f') ?? f1).trim()
      if (!source || source.startsWith('"') || source.includes('#REF!')) continue
      const known = (a: Ast): boolean => {
        if (a.type === 'name') return names.some((n) => n.name.toLowerCase() === a.name.toLowerCase()) || !!parseStructured(a.name)?.table
        if (a.type === 'range') return known(a.left) && known(a.right)
        if (a.type === 'call') return a.name !== ' ' || a.args.every(known)
        return a.type === 'ref'
      }
      let ast: Ast | undefined
      try {
        ast = parseFormula(source)
      } catch {
        ast = undefined
      }
      if (ast && !known(ast)) out.push(`${where}: the source of a list, ${JSON.stringify(source)}, names no cells`)
    }
    for (const p of relsBy(sheet.path, 'pivotTable')) pivots.add(`${sheet.id}\n${attrs(roots.get(p.target)!).name}`)

    // ---- tables
    const boxes: Box[] = []
    for (const t of relsBy(sheet.path, 'table')) {
      const table = roots.get(t.target)!
      const a = attrs(table)
      tableIds.push(a.id)
      tableNames.push(a.displayName ?? a.name)
      const at = box(a.ref ?? '')
      const columns = kids(kid(table, 'tableColumns'), 'tableColumn')
      if (!at) {
        out.push(`${t.target}: ref ${a.ref}`)
        continue
      }
      if (boxes.some((b) => meets(b, at))) out.push(`${t.target}: over another table`)
      boxes.push(at)
      if (merges.some((m) => meets(m, at))) out.push(`${t.target}: over merged cells`)
      if (columns.length !== at.c1 - at.c0 + 1) out.push(`${t.target}: ${columns.length} columns in ${a.ref}`)
      unique(`${t.target}: column id`, columns.map((c) => attrs(c).id))
      unique(`${t.target}: column name`, columns.map((c) => attrs(c).name))
      const header = a.headerRowCount !== '0'
      const totals = Number(a.totalsRowCount ?? 0) > 0
      if (at.r1 - at.r0 + 1 < (header ? 1 : 0) + (totals ? 1 : 0)) out.push(`${t.target}: no room for its rows in ${a.ref}`)
      const read = !skipped.has(sheet.path)
      for (const [i, column] of columns.entries()) {
        const c = attrs(column)
        const name = decodeColumn(c.name ?? '')
        const head = cells.get(`${at.r0},${at.c0 + i}`)
        if (read && header && decodeColumn(head?.value ?? '').replace(/\r\n?/g, '\n') !== name.replace(/\r\n?/g, '\n')) out.push(`${t.target}: column ${JSON.stringify(name)} has the header cell ${JSON.stringify(head?.value)}`)
        if (!totals || !read) continue
        const cell = cells.get(`${at.r1},${at.c0 + i}`)
        const own = kid(column, 'totalsRowFormula')
        const fn = c.totalsRowFunction
        // (Excel takes a function it has a name for over a value, and anything over an empty cell)
        if (cell?.number && (!fn || fn === 'none' || own)) out.push(`${t.target}: the total of ${name} is a value and no formula`)
        if (cell?.formula !== undefined && (!fn || fn === 'none')) out.push(`${t.target}: nothing says the total of ${name}, the cell has ${cell.formula}`)
        if (c.totalsRowLabel !== undefined && (cell?.formula !== undefined || (cell?.value !== undefined && decodeColumn(cell.value) !== decodeColumn(c.totalsRowLabel)))) out.push(`${t.target}: the total of ${name} is labelled ${JSON.stringify(c.totalsRowLabel)}, the cell holds ${JSON.stringify(cell.formula ?? cell.value)}`)
        if (fn && fn !== 'none' && fn !== 'custom' && cell?.formula) {
          const code = { average: 101, countNums: 102, count: 103, max: 104, min: 105, stdDev: 107, sum: 109, var: 110 }[fn]
          // (no blank but before it, and the table in its own letters: see `totalFunction`)
          const [, says, of, col] = /^ *SUBTOTAL\((\d+),([^[]+)\[(.*)\]\)$/is.exec(cell.formula) ?? []
          if (Number(says) !== code || of !== a.displayName || col !== col.trim()) out.push(`${t.target}: the total of ${name} is ${fn}, the cell has ${cell.formula}`)
        }
        if (own && cell?.formula !== undefined && cell.formula !== text(own)) out.push(`${t.target}: the total of ${name} is ${text(own)}, the cell has ${cell?.formula}`)
      }
      const own = columns.filter((c) => attrs(c).uniqueName !== undefined)
      if (own.length && own.length < columns.length) out.push(`${t.target}: ${columns.length - own.length} columns without a uniqueName`)
      unique(`${t.target}: uniqueName`, own.map((c) => attrs(c).uniqueName))
      for (const q of relsBy(t.target, 'queryTable')) {
        const list = all(roots.get(q.target)!, 'queryTableFields')[0]
        const fields = kids(list, 'queryTableField').map(attrs)
        unique(`${q.target}: field id`, fields.map((f) => f.id))
        const used = columns.map((c) => attrs(c).queryTableFieldId)
        for (const [i, id] of used.entries()) if (!fields.some((f) => f.id === id)) out.push(`${t.target}: column ${attrs(columns[i]).name} has no query field (${id})`)
        for (const f of fields) if (f.tableColumnId !== undefined && !used.includes(f.id)) out.push(`${q.target}: field ${f.id} has no column`)
        // (the columns beside those with data, and the name of the cells with data)
        const filled = used.map((id) => !/^(?:0|false)$/.test(fields.find((f) => f.id === id)?.dataBound ?? '1'))
        const [left, right] = [filled.indexOf(true), filled.length - 1 - filled.lastIndexOf(true)]
        const refresh = attrs(all(roots.get(q.target)!, 'queryTableRefresh')[0])
        if (left !== Number(refresh.unboundColumnsLeft ?? 0) || right !== Number(refresh.unboundColumnsRight ?? 0)) out.push(`${q.target}: ${left} and ${right} columns beside the data, it says ${refresh.unboundColumnsLeft} and ${refresh.unboundColumnsRight}`)
        // (a name of the sheet the table is on, spelled with `_` for what a name cannot have)
        const spelled = (n: string) => n.toLowerCase().replace(/[^\p{L}\p{N}_.\\?]/gu, '_')
        const called = spelled(attrs(roots.get(q.target)!).name ?? '')
        const names = kids(kid(book, 'definedNames'), 'definedName').filter((n) => [called, `_${called}`].includes(spelled(attrs(n).name ?? '')))
        const here = names.filter((n) => sheets[Number(attrs(n).localSheetId)]?.path === sheet.path)
        const data = here[0]
        if (here.length !== 1) out.push(`${q.target}: its sheet has ${here.length} names for its data (${names.length} in the workbook)`)
        const [, on, cells] = /^(.*)!(.*)$/s.exec(data ? text(data) : '') ?? []
        const cellsOf = data && box((cells ?? '').replace(/\$/g, ''))
        if (data && !(on?.replace(/^'(.*)'$/s, '$1').replace(/''/g, "'") === sheet.name && cellsOf && cellsOf.r0 === at.r0 && cellsOf.r1 === at.r1 - (totals ? 1 : 0) && cellsOf.c0 === at.c0 + left && cellsOf.c1 === at.c1 - right)) out.push(`${q.target}: its data is in ${text(data)}, the table in ${a.ref}`)
        if (list && attrs(list).count !== undefined && Number(attrs(list).count) !== fields.length) out.push(`${q.target}: count ${attrs(list).count} of ${fields.length} fields`)
      }
    }

    // ---- comments
    for (const p of relsBy(sheet.path, 'comments')) {
      const part = roots.get(p.target)!
      const authors = kids(kid(part, 'authors'), 'author').length
      const notes = kids(kid(part, 'commentList'), 'comment').map(attrs)
      unique(`${p.target}: comment on`, notes.map((n) => n.ref))
      for (const n of notes) if (!(Number(n.authorId) < authors)) out.push(`${p.target}: ${n.ref} has author ${n.authorId} of ${authors}`)
    }
  }
  unique('table id', tableIds)
  unique('table name', tableNames)

  // ---- shapes of the drawings of notes
  const shapes: string[] = []
  for (const [path, root] of roots) if (path.endsWith('.vml')) shapes.push(...all(root, 'shape').map((s) => attrs(s).id).filter((id) => /^_x0000_s\d+$/.test(id ?? '')))
  unique('shape id', shapes)

  // ---- slicers and timelines
  const caches: string[] = []
  for (const kind of ['slicerCache', 'timelineCache']) {
    for (const r of relsBy(main, kind)) {
      const root = roots.get(r.target)!
      caches.push(`${kind.replace('Cache', '')}\n${attrs(root).name}`)
      for (const p of all(root, 'pivotTable')) if (!pivots.has(`${attrs(p).tabId}\n${attrs(p).name}`)) out.push(`${r.target}: pivot table ${attrs(p).name} of sheet ${attrs(p).tabId} is not there`)
      for (const t of all(root, 'tableSlicerCache')) if (!tableIds.includes(attrs(t).tableId)) out.push(`${r.target}: table ${attrs(t).tableId} is not there`)
    }
  }
  for (const sheet of sheets)
    for (const kind of ['slicer', 'timeline'])
      for (const r of relsBy(sheet.path, kind)) for (const v of kids(roots.get(r.target), kind)) if (!caches.includes(`${kind}\n${attrs(v).cache}`)) out.push(`${r.target}: no cache ${attrs(v).cache}`)
  return out
}
