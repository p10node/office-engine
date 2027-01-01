/**
 * Random changes of where cells are (rows and columns inserted and deleted, blocks cut and pasted, sorts, Undo, Redo,
 * a duplicated sheet), judged by a small model of its own: every total is what the model says, and every formula has
 * the value a new calculation of the saved and opened file gives. `FOLLOW_SEEDS=2000` for more.
 */
import { expect, test } from 'bun:test'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { Range, SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const col = (c: number) => String.fromCharCode(65 + c)

type Value = number | 'calc' | { head: string } | { from: number }
/** a reference of the model: a rectangle, whole columns or rows of one, or nothing left of it */
type Ref = (Range & { kind: 'area' | 'cell' | 'cols' | 'rows' }) | null
interface Model {
  cells: Map<string, Value>
  refs: Ref[]
  table: Range
  validation: [number, number] | null
}
const WIDE = 1e6
const at = (r: number, c: number) => `${r},${c}`
const pos = (k: string) => k.split(',').map(Number) as [number, number]
const meets = (a: Range, b: Range) => a.r0 <= b.r1 && a.r1 >= b.r0 && a.c0 <= b.c1 && a.c1 >= b.c0
const holds = (a: Range, b: Range) => b.r0 >= a.r0 && b.r1 <= a.r1 && b.c0 >= a.c0 && b.c1 <= a.c1

function span(lo: number, hi: number, i: number, n: number): [number, number] | null {
  if (n > 0) return [lo >= i ? lo + n : lo, hi >= i ? hi + n : hi]
  const end = i - n
  if (hi < i) return [lo, hi]
  if (lo >= end) return [lo + n, hi + n]
  if (lo >= i && hi < end) return null
  return [Math.min(lo, i), hi >= end ? hi + n : i - 1]
}

function shiftRef(g: Ref, rows_: boolean, i: number, n: number): Ref {
  if (!g || (rows_ ? g.kind === 'cols' : g.kind === 'rows')) return g
  const s = rows_ ? span(g.r0, g.r1, i, n) : span(g.c0, g.c1, i, n)
  return s && (rows_ ? { ...g, r0: s[0], r1: s[1] } : { ...g, c0: s[0], c1: s[1] })
}

/**
 * What is left of a reference the block was put on, cell by cell (undefined: no other than before): what is neither
 * written over nor moved, if that is one rectangle; where nothing is, its cells that moved; both together, one
 * rectangle, where the cells that moved went over the other end; and what is around both, where its middle went past an end.
 */
function writtenOver(g: NonNullable<Ref>, b: Range, dr: number, dc: number): Ref | undefined {
  const to = { r0: b.r0 + dr, c0: b.c0 + dc, r1: b.r1 + dr, c1: b.c1 + dc }
  if (g.kind === 'cols' || g.kind === 'rows' || !meets(g, to)) return undefined
  const stays: [number, number][] = []
  const went: [number, number][] = []
  for (let r = g.r0; r <= g.r1; r++)
    for (let c = g.c0; c <= g.c1; c++) {
      const cell = { r0: r, c0: c, r1: r, c1: c }
      if (meets(b, cell)) went.push([r + dr, c + dc])
      else if (!meets(to, cell)) stays.push([r, c])
    }
  const one = (list: [number, number][]): Ref => {
    const [rs, cs] = [list.map(([r]) => r), list.map(([, c]) => c)]
    const box = { r0: Math.min(...rs), c0: Math.min(...cs), r1: Math.max(...rs), c1: Math.max(...cs) }
    return (box.r1 - box.r0 + 1) * (box.c1 - box.c0 + 1) === list.length ? { ...g, ...box } : null
  }
  if (!stays.length) return went.length ? one(went) : null
  if (!went.length) return one(stays) ?? undefined
  // (the block goes straight over the other end, or past it, and holds nothing else before the range)
  const past = (lo: number, hi: number, x0: number, x1: number, d: number) => (d > 0 ? x0 === lo && x1 + d >= hi : x1 === hi && x0 + d <= lo)
  const straight = dr && !dc ? past(g.r0, g.r1, b.r0, b.r1, dr) : dc && !dr ? past(g.c0, g.c1, b.c0, b.c1, dc) : false
  if (straight) return one([...stays, ...went]) ?? undefined
  // (its middle, across all of it, goes straight over one end and past it: every cell of it that is left is in the new one)
  const [lines, across] = dr ? [stays.map(([r]) => r), b.c0 <= g.c0 && b.c1 >= g.c1] : [stays.map(([, c]) => c), b.r0 <= g.r0 && b.r1 >= g.r1]
  if (!(dr && dc) && across && lines.some((x) => x < (dr ? b.r0 : b.c0)) && lines.some((x) => x > (dr ? b.r1 : b.c1))) {
    const all = [...stays, ...went]
    const out = { ...g, r0: Math.min(...all.map(([r]) => r)), c0: Math.min(...all.map(([, c]) => c)), r1: Math.max(...all.map(([r]) => r)), c1: Math.max(...all.map(([, c]) => c)) }
    return holds(g, out) ? undefined : { ...out, r0: Math.min(out.r0, g.r0), c0: Math.min(out.c0, g.c0), r1: Math.max(out.r1, g.r1), c1: Math.max(out.c1, g.c1) }
  }
  return undefined
}

function moveRef(g: Ref, b: Range, dr: number, dc: number): Ref {
  if (!g) return g
  if (holds(b, g)) return { ...g, r0: g.r0 + dr, r1: g.r1 + dr, c0: g.c0 + dc, c1: g.c1 + dc }
  const over = writtenOver(g, b, dr, dc)
  if (over !== undefined) return over
  if (g.kind === 'cell') return g
  const out = { ...g }
  if (dr && !dc && g.kind !== 'cols' && b.c0 <= g.c0 && b.c1 >= g.c1) {
    if (dr > 0 && b.r0 > g.r0 && b.r0 <= g.r1 && b.r1 >= g.r1) out.r1 += dr
    if (dr < 0 && b.r1 < g.r1 && b.r1 >= g.r0 && b.r0 <= g.r0) out.r0 += dr
  }
  if (dc && !dr && g.kind !== 'rows' && b.r0 <= g.r0 && b.r1 >= g.r1) {
    if (dc > 0 && b.c0 > g.c0 && b.c0 <= g.c1 && b.c1 >= g.c1) out.c1 += dc
    if (dc < 0 && b.c1 < g.c1 && b.c1 >= g.c0 && b.c0 <= g.c0) out.c0 += dc
  }
  return out
}

/** the number a cell of the model shows (undefined: none) */
function valueOf(m: Model, r: number, c: number): number | undefined {
  const v = m.cells.get(at(r, c))
  if (typeof v === 'number') return v
  if (typeof v === 'object') return 'from' in v ? v.from : undefined
  if (v === 'calc') return 2 * (valueOf(m, r, c - 1) ?? 0)
  return undefined
}
function within(m: Model, g: Ref): number[] {
  if (!g) return []
  return [...m.cells.keys()].map(pos).filter(([r, c]) => r >= g.r0 && r <= g.r1 && c >= g.c0 && c <= g.c1).map(([r, c]) => valueOf(m, r, c)).filter((v) => v !== undefined)
}

const text = (g: Ref) =>
  !g ? '#REF!' : g.kind === 'cell' ? `$${col(g.c0)}$${g.r0 + 1}` : `$${col(g.c0)}$${g.r0 + 1}:$${col(g.c1)}$${g.r1 + 1}`

/** what `T` asks of the sheet: a formula, the reference of the model it reads, and what it gives of its values */
const sum = (v: number[]) => v.reduce((a, b) => a + b, 0)
const area = (r0: number, c0: number, r1: number, c1: number): Ref => ({ kind: 'area', r0, c0, r1, c1 })
const ASKS: [string, Ref, (v: number[]) => number][] = [
  ['SUM(S!B2:B8)', area(1, 1, 7, 1), sum],
  ['SUM(S!$A$2:$C$8)', area(1, 0, 7, 2), sum],
  ['COUNT(S!C3:C7)', area(2, 2, 6, 2), (v) => v.length],
  ['S!C4', { kind: 'cell', r0: 3, c0: 2, r1: 3, c1: 2 }, sum],
  ['SUM(Nums)', area(1, 2, 7, 2), sum],
  ['SUM(S!B:B)', { kind: 'cols', r0: 0, c0: 1, r1: WIDE, c1: 1 }, sum],
  ['SUM(S!3:4)', { kind: 'rows', r0: 2, c0: 0, r1: 3, c1: WIDE }, sum],
  ['SUM(S!A5:C5)', area(4, 0, 4, 2), sum],
]
/** the last two are the chart's series and the validation's list */
const SERIES = ASKS.length
const LIST = SERIES + 1

function start(): { spec: Parameters<typeof book>[0]; model: Model } {
  const cells = new Map<string, Value>()
  const grid: (CellSpec | null)[][] = Array.from({ length: 8 }, () => [])
  for (let r = 1; r < 8; r++) {
    cells.set(at(r, 0), { from: 1000 + r })
    grid[r][0] = { f: `T!Z${r}`, v: 1000 + r }
    for (let c = 1; c < 3; c++) {
      cells.set(at(r, c), 10 * c + r * 100)
      grid[r][c] = 10 * c + r * 100
    }
  }
  for (const [c, name] of ['Qty', 'Twice'].entries()) {
    cells.set(at(1, 4 + c), { head: name })
    grid[1][4 + c] = name
  }
  for (let r = 2; r < 6; r++) {
    cells.set(at(r, 4), 7 * r + 1)
    cells.set(at(r, 5), 'calc')
    grid[r][4] = 7 * r + 1
    grid[r][5] = { f: 'Tbl[[#This Row],[Qty]]*2', v: 2 * (7 * r + 1) }
  }
  const model: Model = {
    cells,
    refs: [...ASKS.map(([, g]) => g && { ...g }), area(1, 1, 7, 1), area(1, 2, 7, 2)],
    table: { r0: 1, c0: 4, r1: 5, c1: 5 },
    validation: [0, 3],
  }
  const asks: (CellSpec | null)[][] = [...ASKS.map(([f]) => [{ f }]), [{ f: 'SUM(Tbl[Qty])' }], [{ f: 'SUM(Tbl[Twice])' }]]
  const spec = {
    names: '<definedName name="Nums">S!$C$2:$C$8</definedName>',
    sheets: [
      {
        name: 'S',
        rows: rows(grid),
        tail: '<dataValidations count="1"><dataValidation type="list" sqref="D1"><formula1>$C$2:$C$8</formula1></dataValidation></dataValidations><tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
      },
      { name: 'T', rows: rows(asks) + rows(Array.from({ length: 7 }, (_, i) => [1001 + i]), 0).replace(/r="A(\d+)"/g, 'r="Z$1"').replace(/<row r="(\d+)">/g, '<row r="$1">') },
    ],
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="Tbl" displayName="Tbl" ref="E2:F6"><autoFilter ref="E2:F6"/><tableColumns count="2"><tableColumn id="1" name="Qty"/><tableColumn id="2" name="Twice"><calculatedColumnFormula>Tbl[[#This Row],[Qty]]*2</calculatedColumnFormula></tableColumn></tableColumns></table>`,
      'xl/charts/chart1.xml': '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>S!$B$2:$B$8</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>',
    },
  }
  // T holds what its column A asks, and in Z the constants the list reads
  const t = spec.sheets[1]
  const merged = Array.from({ length: asks.length }, (_, i) => `<row r="${i + 1}">${/<c .*<\/c>/.exec(rows([asks[i]], i))![0]}${i < 7 ? `<c r="Z${i + 1}"><v>${1001 + i}</v></c>` : ''}</row>`)
  t.rows = merged.join('')
  // (the fixed reference: no change of S moves a cell of T)
  spec.sheets[0].rows = spec.sheets[0].rows.replace(/T!Z(\d+)/g, (_, r) => `T!$Z$${r}`)
  return { spec, model }
}

/** the saved file opened again, told to work out every formula anew */
async function anew(o: Opened): Promise<Opened> {
  const parts = unzipSync(new Uint8Array(await ((await o.engine.call('save', [])) as Blob).arrayBuffer()))
  const wb = strFromU8(parts['xl/workbook.xml']).replace(/<calcPr[^>]*\/>/, '')
  parts['xl/workbook.xml'] = strToU8(wb.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>'))
  return openBook(new Blob([zipSync(parts)]))
}

async function everyValue(o: Opened, sheets: number): Promise<string[]> {
  const out: string[] = []
  for (let sheet = 0; sheet < sheets; sheet++) {
    await o.load(sheet)
    const b: any = await o.engine.call('xlsx.block', [sheet, 0, 80])
    for (const row of b.rows) for (const [c, v] of row.cells) if (await o.formula(sheet, row.r, c)) out.push(`${sheet}!${row.r},${c}=${v}`)
  }
  return out
}

const clone = (m: Model): Model => ({ cells: new Map(m.cells), refs: m.refs.map((g) => g && { ...g }), table: { ...m.table }, validation: m.validation && [...m.validation] })

async function run(seed: number, sheets: number) {
  let s = seed * 2654435761
  const rand = (n: number) => {
    s = (Math.imul(s ^ (s >>> 15), 2246822519) + 0x9e3779b9) | 0
    return ((s >>> 7) >>> 0) % n
  }
  const { spec, model } = start()
  const o = await openBook(await book(spec))
  await o.load(1)
  let m = model
  const undone: Model[] = []
  const redone: Model[] = []
  const log: string[] = []
  /** whether the change made a step to undo (a sort of what is in order makes none) */
  let stepped = true
  let depth = 0
  const op = async (x: SheetOp) => {
    const res: any = await o.engine.call('xlsx.sheetOp', [0, x])
    stepped = res.history.undo > depth
    depth = res.history.undo
  }

  /** makes one random change to both */
  async function step(): Promise<void> {
    const kind = rand(12)
    const next = clone(m)
    const t = m.table
    if (kind < 4) {
      const rowsOp = kind < 2
      const insert = kind % 2 === 0
      const n = 1 + rand(2)
      const i = rand(rowsOp ? 12 : 7)
      // (columns of the table are left alone, and its header and last data row)
      if (!rowsOp && (insert ? i > t.c0 && i <= t.c1 : i <= t.c1 && i + n > t.c0)) return
      if (rowsOp && !insert && i <= t.r1 && i + n > t.r0 && !(i > t.r0 && i + n - 1 < t.r1)) return
      const by = insert ? n : -n
      log.push(`${insert ? 'insert' : 'delete'}${rowsOp ? 'Rows' : 'Cols'} ${i} ${n}`)
      await op({ op: `${insert ? 'insert' : 'delete'}${rowsOp ? 'Rows' : 'Cols'}` as 'insertRows', at: i, n })
      next.cells = new Map()
      for (const [k, v] of m.cells) {
        const [r, c] = pos(k)
        const p = rowsOp ? r : c
        if (!insert && p >= i && p < i + n) continue
        const q = p >= i ? p + by : p
        next.cells.set(rowsOp ? at(q, c) : at(r, q), v)
      }
      next.refs = m.refs.map((g) => shiftRef(g, rowsOp, i, by))
      const moved = shiftRef({ kind: 'area', ...t }, rowsOp, i, by)!
      next.table = { r0: moved.r0, c0: moved.c0, r1: moved.r1, c1: moved.c1 }
      if (rowsOp && insert && i > t.r0 && i <= t.r1) for (let r = i; r < i + n; r++) next.cells.set(at(r, t.c0 + 1), 'calc')
      if (next.validation) {
        const [r, c] = next.validation
        const p = rowsOp ? r : c
        if (!insert && p >= i && p < i + n) next.validation = null
        else if (p >= i) next.validation = rowsOp ? [r + by, c] : [r, c + by]
        // (a rule goes on over what is inserted right after it, so its cell is one of several: its place stays)
      }
    } else if (kind < 8) {
      // a cut and paste: a block that holds all of the table or none of it, to where it is not on the table
      let b: Range
      if (rand(5) === 0) b = { ...t }
      else {
        const [r0, c0] = [rand(10), rand(5)]
        b = { r0, c0, r1: r0 + rand(5), c1: c0 + rand(3) }
      }
      const straight = rand(4)
      const dr = straight === 0 ? 0 : rand(9) - 4
      const dc = straight === 1 ? 0 : rand(7) - 3
      const to = { r0: b.r0 + dr, c0: b.c0 + dc, r1: b.r1 + dr, c1: b.c1 + dc }
      const whole = holds(b, t)
      if ((!dr && !dc) || to.r0 < 0 || to.c0 < 0 || to.r1 > 40 || to.c1 > 20 || (!whole && (meets(b, t) || meets(to, t)))) return
      log.push(`cut ${col(b.c0)}${b.r0 + 1}:${col(b.c1)}${b.r1 + 1} to ${col(to.c0)}${to.r0 + 1}`)
      const clip = (await o.engine.call('xlsx.copy', [0, b, true])) as XlsxClip
      await op({ op: 'paste', range: to, cells: clip.cells, ...(clip.size ? { size: clip.size } : {}), from: { sheet: clip.sheet, r0: b.r0, c0: b.c0 }, moved: true, clears: true })
      next.cells = new Map()
      for (const [k, v] of m.cells) {
        const [r, c] = pos(k)
        const g = { r0: r, c0: c, r1: r, c1: c }
        if (holds(b, g)) next.cells.set(at(r + dr, c + dc), v)
        else if (!meets(to, g)) next.cells.set(k, v)
      }
      next.refs = m.refs.map((g) => moveRef(g, b, dr, dc))
      if (whole) next.table = { r0: t.r0 + dr, c0: t.c0 + dc, r1: t.r1 + dr, c1: t.c1 + dc }
      if (next.validation) {
        const [r, c] = next.validation
        const g = { r0: r, c0: c, r1: r, c1: c }
        if (holds(b, g)) next.validation = [r + dr, c + dc]
        else if (meets(to, g)) next.validation = null
      }
    } else if (kind === 8) {
      const [r0, c0] = [rand(8), rand(3)]
      const g = { r0, c0, r1: r0 + 1 + rand(5), c1: c0 + rand(3) }
      if (meets(g, t)) return
      const key = c0 + rand(g.c1 - g.c0 + 1)
      log.push(`sort ${col(g.c0)}${g.r0 + 1}:${col(g.c1)}${g.r1 + 1} by ${col(key)}`)
      await op({ op: 'sort', range: g, col: key })
      const order = Array.from({ length: g.r1 - g.r0 + 1 }, (_, i) => g.r0 + i).sort((a, b) => {
        const [x, y] = [valueOf(m, a, key), valueOf(m, b, key)]
        return x === undefined || y === undefined ? Number(x === undefined) - Number(y === undefined) : x - y
      })
      next.cells = new Map([...m.cells].filter(([k]) => !holds(g, { r0: pos(k)[0], c0: pos(k)[1], r1: pos(k)[0], c1: pos(k)[1] })))
      order.forEach((from, i) => {
        for (let c = g.c0; c <= g.c1; c++) if (m.cells.has(at(from, c))) next.cells.set(at(g.r0 + i, c), m.cells.get(at(from, c))!)
      })
      // (the validation of a sorted row goes with it)
      if (next.validation && next.validation[0] >= g.r0 && next.validation[0] <= g.r1 && next.validation[1] >= g.c0 && next.validation[1] <= g.c1)
        next.validation = [g.r0 + order.indexOf(next.validation[0]), next.validation[1]]
    } else if (kind < 11) {
      if (!undone.length) return
      log.push('undo')
      depth = ((await o.engine.call('xlsx.undo', [])) as any).history.undo
      redone.push(m)
      m = undone.pop()!
      return
    } else {
      if (!redone.length) return
      log.push('redo')
      depth = ((await o.engine.call('xlsx.redo', [])) as any).history.undo
      undone.push(m)
      m = redone.pop()!
      return
    }
    if (stepped) {
      undone.push(m)
      redone.length = 0
    }
    m = next
  }

  async function judge() {
    const shown: string[] = []
    for (let i = 0; i < ASKS.length + 2; i++) shown.push(await o.shown(1, i, 0))
    const expected = ASKS.map(([f, , of], i) => {
      const g = m.refs[i]
      if (!g) return f.startsWith('COUNT') ? '0' : '#REF!'
      // (a cell read by itself gives its text)
      const held = f === 'S!C4' ? m.cells.get(at(g.r0, g.c0)) : undefined
      return typeof held === 'object' && 'head' in held ? held.head : String(of(within(m, g)))
    })
    const t = m.table
    const column = (c: number) => String(sum(within(m, area(t.r0, c, t.r1, c))))
    expected.push(column(t.c0), column(t.c0 + 1))
    expect({ log, shown }).toEqual({ log, shown: expected })
    const zip = await o.save()
    const series = /<c:f>([^<]*)</.exec(await zip.text('xl/charts/chart1.xml'))![1]
    expect({ log, series: series.replace(/^S!/, '') }).toEqual({ log, series: text(m.refs[SERIES]) })
    const list = /<formula1>([^<]*)</.exec(await zip.text('xl/worksheets/sheet1.xml'))?.[1]
    if (m.validation) expect({ log, list }).toEqual({ log, list: text(m.refs[LIST]) })
    expect({ log, values: await everyValue(o, 2) }).toEqual({ log, values: await everyValue(await anew(o), 2) })
  }

  await judge()
  for (let i = 0; i < 12; i++) {
    const before = log.length
    await step()
    if (log.length !== before) await judge()
  }
  if (sheets) {
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    log.push('duplicate')
    expect({ log, values: await everyValue(o, 3) }).toEqual({ log, values: await everyValue(await anew(o), 3) })
  }
}

const SEEDS = Number(process.env.FOLLOW_SEEDS ?? 30)
const FIRST = Number(process.env.FOLLOW_FIRST ?? 1)

test(`what follows cells, ${SEEDS} random runs`, async () => {
  for (let seed = FIRST; seed < FIRST + SEEDS; seed++) {
    try {
      await run(seed, seed % 3 === 0 ? 1 : 0)
    } catch (e) {
      console.log('seed', seed)
      throw e
    }
  }
}, 600_000)
