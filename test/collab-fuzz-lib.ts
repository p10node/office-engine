/**
 * Seeded convergence fuzzer for the real-time collaboration of the XLSX and PPTX adapters.
 *
 * One seed fixes everything: the number of replicas (2-3), the actions each replica performs, and the schedule (which
 * message the hub / a client receives next, when a connection drops and when it comes back). Messages do not travel on
 * timers: every replica has a manual transport (`Wire`) with one FIFO queue per direction, and the scheduler decides
 * which queue delivers next. So a run is reproducible bit for bit (no wall clock, no Math.random in the generator), and
 * a failing run is a list of events (`Ev[]`) that can be replayed and shrunk (`shrink`).
 *
 * Differences from `MemoryTransport` (src/collab/transport.ts), on purpose: the same contract (FIFO per direction, a drop
 * loses the messages in flight, the session says `hello` with `have` on reconnect) but the delay of a message is "how
 * many other events happen before it is delivered", chosen by the seeded scheduler, instead of a timer. Per-client
 * `speed` makes some replicas slow (long rebases, many concurrent batches) and others fast. The hub's order is untouched.
 *
 * Invariants (see `check`), in the order of importance:
 *   1. CONVERGENCE  after quiescence every replica saves the same document (parts compared after `normalize`).
 *   2. LOG REPLAY   a fresh replica that joins the hub and replays its whole log, and `compact` of the log from the
 *                   base file, reach that document too.
 *   3. NO SILENT LOSS  what one user did in a place nobody else touches, and did not undo, is in the final document
 *                   ("sentinels": unique values / layout in regions no other generator family writes to).
 *
 * Known bugs: the generator families that trigger them are off unless `known: true` (env FUZZ_KNOWN=1); see
 * `KNOWN_BROKEN` (empty today: every family is on in the default runs). A bug found later that cannot be fixed at once
 * gets an entry there and a gate in its generator, removed again with its fix.
 */
import { DocumentClient } from '../src/core/worker/client'
import { CollabHub, type HubConnection } from '../src/collab/hub'
import { startCollab, type Collab } from '../src/collab'
import { compact } from '../src/collab/compact'
import { decode, encode } from '../src/collab/codec'
import type { ClientMsg, HubMsg, Snapshot } from '../src/collab/protocol'
import type { Transport } from '../src/collab/transport'
import type { DocComment } from '../src/core/comments'
import type { PParaSpec, PRunSet, SlideModel, TextBody } from '../src/core/pptx/types'
import type { Range, SheetOp } from '../src/core/xlsx/types'
import { ZipArchive } from '../src/core/zip'
import { openSource } from '../src/core/source'
import { book, rows } from './xlsx-builder'

export type Format = 'xlsx' | 'pptx' | 'docx'

// ------------------------------------------------------------------------------------------------ known bugs

/**
 * Generator families / schedules that hit bugs known today (audit). They are generated only with `known: true`.
 * Remove a key from here when its fix lands: the default run then covers it.
 */
export const KNOWN_BROKEN = {
  // None today. Each of these was a family of runs that diverged; fixed, and generated in every run since:
  //   xlsx-layout-rollback           rollback or undo of a layout or validation op put back the whole sheet's state
  //   xlsx-cut-footprint             the footprint of a cut and paste was too small to meet the ops it conflicts with
  //   xlsx-typed-during-insert       ops typed while a row insert waited for the hub landed on the wrong row
  //   xlsx-undo-insert-after-delete  undoing one's own row insert after a later delete above deleted the wrong rows
  //   xlsx-filter-extent             a filter's range was clipped to a data extent that a rollback did not lower
  //   xlsx-comment-sort              a comment set in a sorted range ended in different rows on different replicas
  //   xlsx-comment-order             the comments of one cell were saved in an order that depended on the replica
  //   xlsx-undo-sort                 undoing a sort after a concurrent edit in its range diverged
  //   pptx-shape-id                  shape ids counted up on each replica (the largest + 1) collided
  //   pptx-undo-slide                shared undo put back the whole slide
} as const
export type KnownBug = keyof typeof KNOWN_BROKEN | (string & {})

// ------------------------------------------------------------------------------------------------ prng

/** mulberry32: a small seeded generator, the only source of randomness of the fuzzer */
export class Rng {
  private s: number
  constructor(seed: number) {
    this.s = (seed >>> 0) ^ 0x9e3779b9
    this.next()
    this.next()
  }
  /** [0, 1) */
  next(): number {
    let t = (this.s = (this.s + 0x6d2b79f5) >>> 0)
    t = Math.imul(t ^ (t >>> 15), t | 1)
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
  int(n: number): number {
    return Math.floor(this.next() * n)
  }
  range(a: number, b: number): number {
    return a + this.int(b - a + 1)
  }
  chance(p: number): boolean {
    return this.next() < p
  }
  pick<T>(xs: readonly T[]): T {
    return xs[this.int(xs.length)]
  }
  /** index by weights */
  weighted(ws: readonly number[]): number {
    const sum = ws.reduce((a, b) => a + b, 0)
    let x = this.next() * sum
    for (let i = 0; i < ws.length; i++) if ((x -= ws[i]) < 0) return i
    return ws.length - 1
  }
}

// ------------------------------------------------------------------------------------------------ wire

/**
 * A transport whose messages wait in two FIFO queues until the scheduler delivers them. `drop` loses what is in flight
 * (like `MemoryTransport.drop`), `reconnect` connects again (the session then says `hello` with `have`).
 */
export class Wire implements Transport {
  onMessage?: (m: HubMsg) => void
  onStatus?: (s: 'connecting' | 'open' | 'closed') => void
  up: string[] = []
  down: string[] = []
  private conn?: HubConnection
  constructor(private hub: CollabHub) {}
  get connected() {
    return !!this.conn
  }
  connect() {
    if (this.conn) return
    this.onStatus?.('connecting')
    const conn = (this.conn = this.hub.connect((m) => {
      if (this.conn === conn) this.down.push(encode(m))
    }))
    queueMicrotask(() => this.onStatus?.('open'))
  }
  send(msg: ClientMsg) {
    if (this.conn) this.up.push(encode(msg))
  }
  close() {
    this.drop()
  }
  drop() {
    const c = this.conn
    this.conn = undefined
    this.up = []
    this.down = []
    c?.close()
    this.onStatus?.('closed')
  }
  deliverUp(): boolean {
    const m = this.up.shift()
    if (m === undefined || !this.conn) return false
    this.conn.receive(decode<ClientMsg>(m))
    return true
  }
  deliverDown(): boolean {
    const m = this.down.shift()
    if (m === undefined) return false
    this.onMessage?.(decode<HubMsg>(m))
    return true
  }
}

// ------------------------------------------------------------------------------------------------ events and actions

/** one concrete user action: plain data (so a trace replays and shrinks); `fam` names its generator family */
export interface Action {
  fam: string
  [k: string]: unknown
}

export type Ev =
  | { k: 'act'; who: number; a: Action }
  | { k: 'deliver'; who: number; dir: 'up' | 'down' }
  | { k: 'drop'; who: number }
  | { k: 'join'; who: number }
  /**
   * The server takes a snapshot of the room (`compact` of what was published, from the snapshot before), and a new
   * replica, `who`, joins from it: it opens the file a snapshot is joined from (the upload, for one that has `init`).
   */
  | { k: 'snap'; who: number }
  /**
   * A replica saves its document (someone downloads it, an autosave). Nothing of it is used: the file a copy saves
   * later, and the fingerprint it reports, are those of a copy that never saved (a save is the document, not the
   * saves before it).
   */
  | { k: 'save'; who: number }

export interface Replica {
  who: number
  client: DocumentClient
  collab: Collab
  wire: Wire
  /** actions that wait for the hub (structural ones) and have not finished */
  busy: number
  /** every action promise (for the drain) */
  running: Promise<unknown>[]
  /** engine calls started and in flight (see `pump`) */
  engine: { calls: number; inflight: number }
}

export interface Ctx {
  format: Format
  hub: CollabHub
  /** the uploaded file */
  base: Blob
  /** the last snapshot the server took, and the file a replica opens to join from it */
  snap?: { snap: Snapshot; file: Blob }
  reps: Replica[]
  /** the log lines of the run */
  notes: string[]
  /** console.error messages of the collab layer */
  errors: string[]
  /** per-format data of the run (sentinels…) */
  data: Record<string, unknown>
}

/** per-format part of the fuzzer */
export interface Driver {
  /** the file a run starts from (`variant`: another one of the driver's, see `FuzzOptions.base`) */
  base(variant?: string): Promise<Blob>
  /** after DocumentClient.open, before the session starts */
  prepare(client: DocumentClient): Promise<void>
  /** the next action of replica `who` (pure function of `rng` and the generator state `g`) */
  gen(rng: Rng, g: GenState): Action | null
  /** executes it; returns the text for the trace (what it resolved to) */
  run(ctx: Ctx, rep: Replica, a: Action): Promise<string>
  /** parts of the saved file whose differences are not divergences, and how to make them comparable */
  normalize(part: string, text: string): string
  /** the checks of invariant 3 */
  loss(ctx: Ctx, rep: Replica, g: GenLog): Promise<string[]>
  /** is `a` a structural action (it waits for the hub) */
  structural(a: Action): boolean
  /** the actions of the log that make the final document hard to predict, per family */
  describe(a: Action): string
  /**
   * More checks after convergence, on the quiet replicas: what a format holds besides its saved file (DOCX: each copy's
   * worker holds what its model writes, the copies show the document the same, their fingerprints agree)
   */
  extra?(ctx: Ctx): Promise<string[]>
}

/** what the generator knows about the run so far (state of the generator, not of the documents) */
export interface GenState {
  known: ReadonlySet<KnownBug>
  who: number
  /** actions generated so far per replica */
  n: number[]
  /** global counter for unique values */
  uid: number
  /** sentinels made so far (by replica) */
  sentinels: Sentinel[]
  /** a slide was deleted (it may have held a sentinel shape): the sentinels of shapes are not checkable */
  slideStructure: boolean
  seed: number
  /** the file the run started from (`FuzzOptions.base`), and whether an action deleted text */
  variant?: string
  deleted?: number[]
  /** sentinel shapes generated per replica (PPTX) */
  sentMade: number[]
  /** sentinels generated (XLSX: their number places them) */
  sentN: number
  /**
   * A stream of its own for what was added to a family after seeds were pinned on it (PPTX: text edits made from the
   * model): the main stream draws what it drew before.
   */
  more?: Rng
  /** the file is the one with links (`FuzzOptions.base` `links`): links are put in, typed and taken off among the rest */
  links?: Rng
  /** the wider families are on (`FuzzOptions.wide`): their own stream */
  wide?: Rng
}

export interface Sentinel {
  id: number
  who: number
  kind: string
  /** how many undo / redo this author did after it (≠ 0: not checkable) */
  undoneAfter: boolean
  /** free data */
  d: Record<string, unknown>
}

/** what `loss` sees of the generator */
export type GenLog = Pick<GenState, 'sentinels' | 'slideStructure' | 'variant' | 'deleted'>

// ------------------------------------------------------------------------------------------------ XLSX driver

const SHEETS = ['Sales', 'Lists']
const R_MAX = 11
const C_MAX = 5

/**
 * A minimal styles part. Without one the engine creates `xl/styles.xml` when the first format derives a style and a
 * rolled-back op does not remove it again (a harmless leftover part, no real workbook lacks one): the base has one so
 * that the fuzzer does not report it.
 */
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'

/**
 * A number as Excel writes one: 17 significant digits, the zeros at the end left out (`1.1` is `1.1000000000000001`).
 * It reads back as the same number, and is not how this engine writes it (the shortest text that reads back): a cell
 * one replica writes again and another leaves as the file has it then differs in the bytes.
 */
const excelNumber = (x: number): string => {
  const s = x.toPrecision(17)
  return s.includes('e') || !s.includes('.') ? String(x) : s.replace(/0+$/, '').replace(/\.$/, '')
}

/** the cells of a sheet with their numbers written as Excel writes them */
const excelRows = (xml: string) => xml.replace(/<v>(-?\d+(?:\.\d+)?)<\/v>/g, (_, n: string) => `<v>${excelNumber(Number(n))}</v>`)

/**
 * `variant` `excel`: the same workbook as Excel would have saved it, with prices and numbers that are no binary
 * fractions (so their text has 17 digits) and the totals as their formulas give them. Beside the cells the actions
 * edit it has formulas whose value one of the cells they read can hide from another (`MIN`, `MAX`, `IF(OR(…))`): two
 * edits made at once then change such a value and change it back in one copy, and leave it alone in the other.
 */
const xBase = (variant?: string) => {
  const excel = variant === 'excel'
  // (`links`: a cell with a web link, and one link over three cells to a place in the workbook)
  const links =
    variant === 'links'
      ? {
          tail: `<hyperlinks><hyperlink ref="A2" r:id="rId1" tooltip="tip"/><hyperlink ref="E3:E5" location="${SHEETS[1]}!A1"/></hyperlinks>`,
          rels: { 'xl/worksheets/_rels/sheet1.xml.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://file.test/" TargetMode="External"/></Relationships>' },
        }
      : undefined
  const price = excel ? [1.1, 2.2, 0.7, 9.3, 1.9, 0.3, 2.6, 0.1] : [1.5, 2.25, 0.5, 9, 1, 0.75, 2, 0.25]
  const qty = [3, 2, 7, 1, 5, 4, 9, 6]
  const items: [string, string][] = [['apple', 'a'], ['pear', 'b'], ['plum', 'c'], ['fig', 'd'], ['kiwi', 'e'], ['lime', 'f'], ['date', 'g'], ['pea', 'h']]
  const lists = excel ? [1.1, 2.2, 3.3, 4.4] : [1, 2, 3, 4]
  const spelled = excel ? excelRows : (xml: string) => xml
  return book({
    styles: STYLES,
    ...(links ? { parts: links.rels } : {}),
    sheets: [
      {
        name: SHEETS[0],
        tail: links?.tail,
        rows: spelled(
          rows([
            ['Item', 'Qty', 'Price', 'Total', 'Note', 'Flag'],
            ...items.map(([name, note], i): (string | number | { f: string; v: number })[] => {
              const r = i + 2
              const row: (string | number | { f: string; v: number })[] = [name, qty[i], price[i], { f: `B${r}*C${r}`, v: qty[i] * price[i] }, note, (i % 3) + 1]
              if (!excel) return row
              const flag = (k: number) => (k % 3) + 1
              // (the flag of the row or of the next one above 1: the price, else a tenth of the quantity)
              const either = flag(i) > 1 || (i + 1 < items.length && flag(i + 1) > 1)
              return [
                ...row,
                { f: `MIN(B${r},C${r})`, v: Math.min(qty[i], price[i]) },
                { f: `MAX(B${r}:C${r})*1.1`, v: Math.max(qty[i], price[i]) * 1.1 },
                { f: `IF(OR(F${r}>1,F${r + 1}>1),C${r},B${r}/10)`, v: either ? price[i] : qty[i] / 10 },
                // (how many numbers a column holds: one typed over with a text and one typed in an empty cell cancel out)
                { f: `IF(COUNT(${'BCF'[i % 3]}$2:${'BCF'[i % 3]}$12)>=8,1.1,2.2)`, v: 1.1 },
                { f: `IF(COUNTA(${'AE'[i % 2]}$2:${'AE'[i % 2]}$12)>=8,3.3,4.4)`, v: 3.3 },
              ]
            }),
          ]),
        ),
      },
      { name: SHEETS[1], rows: spelled(rows([['x', lists[0], 'p'], ['y', lists[1], 'q'], ['z', lists[2], 'r'], ['w', lists[3], 's']])) },
    ],
  })
}

const cellName = (r: number, c: number) => String.fromCharCode(65 + c) + (r + 1)
const quote = (n: string) => `'${n.replace(/'/g, "''")}'`
const rect = (r0: number, c0: number, r1: number, c1: number): Range => ({ r0, c0, r1, c1 })

/** a random range inside the working area (rows 0..R_MAX, cols 0..C_MAX) */
function area(rng: Rng, maxH = 4, maxW = 3): Range {
  const r0 = rng.int(R_MAX + 1)
  const c0 = rng.int(C_MAX + 1)
  return rect(r0, c0, Math.min(R_MAX, r0 + rng.int(maxH)), Math.min(C_MAX, c0 + rng.int(maxW)))
}

const COLORS = ['#ff0000', '#00ff00', '#0000ff', '#ffff00', '#ff00ff']
const NUMFMTS = ['0.00', '0%', '#,##0', 'yyyy-mm-dd', '"$"#,##0.00']
const ADDRESSES = ['www.site.test', 'ann@mail.test', 'https://b.test/x?a=1&b=2']
const WORDS = ['red', 'green', 'blue', 'x', 'y', 'z', 'q1', 'q2']

/** the worksheet parts: sheet index → saved path (the sheets are never added, removed or moved) */
const sheetPath = (i: number) => `xl/worksheets/sheet${i + 1}.xml`

/** an action of the wider families of a workbook (`FuzzOptions.wide`), drawn from their own stream */
function xlsxWide(r: Rng, g: GenState): Action {
  const fam = (['sheetAdd', 'sheetDup', 'sheetMove', 'sheetDel', 'reply', 'reply', 'fill', 'clear', 'replace', 'gridlines', 'look', 'look', 'sheetHide', 'autofit', 'pasteText'] as const)[r.int(15)]
  const sheet = r.int(2)
  const n = ++g.uid
  switch (fam) {
    case 'sheetAdd':
      return { fam, name: `New${n}`, after: r.int(4) - 1 }
    case 'sheetDup':
    case 'sheetDel':
      return { fam, pick: r.int(8) }
    case 'sheetMove':
      return { fam, from: r.int(8), to: r.int(8) }
    case 'reply':
      // (to a thread that may be there or not, by an id two replicas may take at once; resolving its thread at times)
      return { fam, cid: `cm${r.int(4)}`, rid: `rp${r.int(3)}`, text: r.chance(0.2) ? null : `reply ${n} by ${g.who}`, done: r.chance(0.3) }
    case 'fill':
      return { fam, sheet, range: area(r, 4, 2), dir: r.pick(['down', 'right'] as const), series: r.chance(0.4) }
    case 'clear':
      return { fam, sheet, range: area(r, 2, 2) }
    case 'replace':
      return { fam, sheet, query: r.pick(['a', 'e', '1', 'x']), by: r.pick(['', 'o', 'zz', '7']) }
    case 'gridlines':
      return { fam, sheet, show: r.chance(0.5) }
    case 'look':
      // (a range, whole rows or whole columns)
      return { fam, sheet, range: area(r, 3, 3), whole: r.pick([null, null, 'rows', 'cols'] as const), patch: r.pick(LOOKS) }
    case 'sheetHide':
      return { fam, pick: r.int(8), hidden: r.chance(0.6) }
    case 'autofit':
      return { fam, sheet, r0: r.int(R_MAX + 1), h: r.range(1, 3) }
    case 'pasteText':
      return { fam, sheet, r: r.int(R_MAX), c: r.int(C_MAX), texts: [[`p${n}`, String(r.int(50))], [r.pick(WORDS), r.chance(0.5) ? '' : `${r.int(9)}%`]] }
  }
}

/** formats the usual `fmt` family does not give: borders, wrapped and turned text, protection, sizes, all taken away */
const LOOKS = [{ border: 'all' }, { border: 'bottom', borderStyle: 'thick' }, { wrap: true }, { rotate: 45 }, { locked: false }, { sz: 14 }, { align: 'center' }, { clear: true }] as const

function xlsxGen(rng: Rng, g: GenState): Action | null {
  const who = g.who
  if (g.links?.chance(0.35)) {
    const r = g.links
    const at = { sheet: r.int(2), r: r.int(R_MAX + 1), c: r.int(C_MAX + 1) }
    if (r.chance(0.35)) return { fam: 'typedLink', ...at, input: r.pick(ADDRESSES) }
    return { fam: 'link', sheet: at.sheet, range: r.chance(0.6) ? rect(at.r, at.c, at.r, at.c) : area(r), to: r.int(5), other: 1 - at.sheet }
  }
  if (g.wide?.chance(0.14)) return xlsxWide(g.wide, g)
  const sheet = rng.int(2)
  // weights: [family name, weight]
  const fams: [string, number][] = [
    ['cell', 22],
    ['formula', 8],
    ['fmt', 8],
    ['sentCell', 3],
    ['merge', 4],
    ['unmerge', 2],
    ['colw', 3],
    ['rowh', 2],
    ['hide', 4],
    ['freeze', 2],
    ['valid', 4],
    ['insRows', 3],
    ['delRows', 3],
    ['insCols', 2],
    ['delCols', 2],
    ['rename', 2],
    ['sort', 3],
    ['filter', 2],
    ['filterBy', 2],
    ['copy', 4],
    ['cut', 3],
    ['undo', 6],
    ['redo', 3],
    ['comment', 4],
    ['sentLayout', 3],
  ]
  const allowed = fams
  const fam = allowed[rng.weighted(allowed.map(([, w]) => w))][0]
  switch (fam) {
    case 'cell': {
      const r = rng.int(R_MAX + 1)
      const c = rng.int(C_MAX + 1)
      const kind = rng.int(5)
      const input = kind === 0 ? String(rng.range(-5, 99)) : kind === 1 ? rng.pick(WORDS) : kind === 2 ? String(rng.int(1000) / 8) : kind === 3 ? '' : `${rng.pick(WORDS)}${rng.int(50)}`
      return { fam, sheet, r, c, input }
    }
    case 'formula': {
      const r = rng.int(R_MAX + 1)
      const c = rng.int(C_MAX + 1)
      const kind = rng.int(5)
      // `other` is the index of the other sheet: its name is read when the action runs (it may be renamed by then)
      return { fam, sheet, r, c, kind, a: area(rng, 3, 2), b: area(rng, 1, 1), other: 1 - sheet }
    }
    case 'fmt': {
      const kind = rng.int(4)
      const patch = kind === 0 ? { b: true } : kind === 1 ? { fill: rng.pick(COLORS) } : kind === 2 ? { numFmt: rng.pick(NUMFMTS) } : { i: rng.chance(0.5) }
      return { fam, sheet, range: area(rng), patch }
    }
    case 'sentCell':
      // (rows 500 apart: rows inserted / deleted elsewhere shift a sentinel, never into the place of another)
      const sn = ++g.sentN
      return { fam, sheet, sid: sn, row: 200 + 500 * sn, col: 12 }
    case 'merge':
      return { fam, sheet, range: area(rng, 3, 3), mode: rng.pick(['all', 'across', 'down'] as const) }
    case 'unmerge':
      return { fam, sheet, range: area(rng, 4, 4) }
    case 'colw':
      return { fam, sheet, c0: rng.int(C_MAX + 1), w: rng.range(1, 3), px: rng.range(40, 240) }
    case 'rowh':
      return { fam, sheet, r0: rng.int(R_MAX + 1), h: rng.range(1, 2), px: rng.range(18, 80) }
    case 'hide': {
      const rowsAxis = rng.chance(0.5)
      const a = rng.int((rowsAxis ? R_MAX : C_MAX) + 1)
      return { fam, sheet, rowsAxis, a, b: a + rng.int(2), hidden: rng.chance(0.7) }
    }
    case 'freeze':
      return { fam, sheet, rows: rng.int(3), cols: rng.int(3) }
    case 'valid':
      return { fam, sheet, range: area(rng, 3, 1), rule: rng.chance(0.3) ? null : { values: [rng.pick(WORDS), rng.pick(WORDS), 'ok'] } }
    case 'insRows':
    case 'delRows':
      return { fam, sheet, at: rng.int(R_MAX), n: rng.range(1, 2) }
    case 'insCols':
    case 'delCols':
      return { fam, sheet, at: rng.int(C_MAX), n: rng.range(1, 2) }
    case 'rename':
      return { fam, sheet, name: `${SHEETS[sheet]}${rng.pick(['', '_', '2', '3'])}${rng.chance(0.3) ? who : ''}` }
    case 'sort':
      return { fam, sheet, range: rect(1, 0, rng.range(4, 8), rng.range(1, C_MAX)), col: rng.int(2), desc: rng.chance(0.5) }
    case 'filter':
      return { fam, sheet, range: rng.chance(0.3) ? null : rect(0, 0, rng.range(5, 9), rng.range(1, 3)) }
    case 'filterBy':
      return { fam, sheet, col: rng.int(4), shown: rng.chance(0.2) ? null : [String(rng.range(1, 3)), rng.pick(['a', 'b', 'c'])] }
    case 'copy':
    case 'cut': {
      const src = area(rng, 3, 2)
      return { fam, sheet, src, dstSheet: rng.chance(0.3) ? 1 - sheet : sheet, r: rng.int(R_MAX + 1), c: rng.int(C_MAX + 1) }
    }
    case 'undo':
    case 'redo':
      return { fam }
    case 'comment': {
      const k = rng.int(4)
      const cid = `cm${k}`
      // (two comments may be on one cell: they are saved in one order on every replica)
      return { fam, sheet, cid, r: rng.int(R_MAX + 1), c: rng.int(C_MAX + 1), text: rng.chance(0.3) ? null : `note ${rng.int(100)} by ${who}`, done: rng.chance(0.2) }
    }
    case 'sentLayout': {
      const kind = rng.pick(['merge', 'hide', 'width', 'valid'] as const)
      return { fam, sheet, sid: ++g.sentN, kind }
    }
  }
  return null
}

/** the XML of one worksheet part of a saved file */
async function xmlOf(client: DocumentClient, part: string): Promise<string> {
  const zip = await ZipArchive.open(await openSource(await client.call('save')))
  return new TextDecoder().decode(await zip.bytes(part))
}

async function xlsxRun(ctx: Ctx, rep: Replica, a: Action): Promise<string> {
  const c = rep.client
  const gx = ctx.data as { sent?: Sentinel[] }
  const s = a.sheet as number
  const meta = () => c.info.xlsx!.sheets
  const op = (o: SheetOp, sh = s) => c.call('xlsx.sheetOp', sh, o)
  switch (a.fam) {
    case 'cell':
      await c.call('xlsx.set', s, [{ r: a.r as number, c: a.c as number, input: a.input as string }])
      return `${meta()[s].name}!${cellName(a.r as number, a.c as number)} = ${JSON.stringify(a.input)}`
    case 'typedLink':
      await c.call('xlsx.set', s, [{ r: a.r as number, c: a.c as number, input: a.input as string, link: true }])
      return `${meta()[s].name}!${cellName(a.r as number, a.c as number)} = ${a.input} (typed)`
    case 'link': {
      const to = a.to as number
      const link = to === 0 ? null : to === 1 ? { at: `${quote(meta()[a.other as number].name)}!B2` } : { to: ['https://a.test', 'mailto:bo@mail.test', 'docs/a.pdf'][to - 2] }
      await op({ op: 'link', range: a.range as Range, link })
      return `link ${meta()[s].name} ${JSON.stringify(a.range)} ${JSON.stringify(link)}`
    }
    case 'formula': {
      const o = meta()[a.other as number].name
      const A = a.a as Range
      const B = a.b as Range
      const rangeA = `${cellName(A.r0, A.c0)}:${cellName(A.r1, A.c1)}`
      const f = ['SUM(' + rangeA + ')', `${cellName(B.r0, B.c0)}+1`, `${quote(o)}!${cellName(B.r0, B.c0)}`, `SUM(${quote(o)}!A1:B4)+${cellName(B.r0, B.c0)}`, `COUNTA(${rangeA})`][a.kind as number]
      await c.call('xlsx.set', s, [{ r: a.r as number, c: a.c as number, input: '=' + f }])
      return `${meta()[s].name}!${cellName(a.r as number, a.c as number)} = =${f}`
    }
    case 'fmt':
      await c.call('xlsx.format', s, a.range as Range, a.patch as never)
      return `format ${meta()[s].name} ${JSON.stringify(a.range)} ${JSON.stringify(a.patch)}`
    case 'sentCell': {
      const id = `S${a.sid}w${rep.who}`
      await c.call('xlsx.set', s, [{ r: a.row as number, c: a.col as number, input: id }])
      gx.sent!.push({ id: a.sid as number, who: rep.who, kind: 'cell', undoneAfter: false, d: { sheet: s, value: id } })
      return `sentinel cell ${meta()[s].name}!${cellName(a.row as number, a.col as number)} = ${id}`
    }
    case 'merge':
      await op({ op: 'merge', range: a.range as Range, mode: a.mode as 'all' })
      return `merge ${meta()[s].name} ${JSON.stringify(a.range)} ${a.mode}`
    case 'unmerge':
      await op({ op: 'unmerge', range: a.range as Range })
      return `unmerge ${JSON.stringify(a.range)}`
    case 'colw':
      await op({ op: 'colWidth', c0: a.c0 as number, c1: (a.c0 as number) + (a.w as number) - 1, px: a.px as number })
      return `colWidth ${a.c0}+${a.w} = ${a.px}`
    case 'rowh':
      await op({ op: 'rowHeight', r0: a.r0 as number, r1: (a.r0 as number) + (a.h as number) - 1, px: a.px as number })
      return `rowHeight ${a.r0}+${a.h} = ${a.px}`
    case 'hide':
      await op({ op: a.rowsAxis ? 'hideRows' : 'hideCols', a: a.a as number, b: a.b as number, hidden: a.hidden as boolean })
      return `${a.rowsAxis ? 'hideRows' : 'hideCols'} ${a.a}..${a.b} hidden=${a.hidden}`
    case 'freeze':
      await op({ op: 'freeze', rows: a.rows as number, cols: a.cols as number })
      return `freeze ${a.rows} rows ${a.cols} cols`
    case 'valid':
      await op({ op: 'validate', range: a.range as Range, rule: a.rule as never })
      return `validate ${JSON.stringify(a.range)} ${JSON.stringify(a.rule)}`
    case 'insRows':
    case 'delRows':
    case 'insCols':
    case 'delCols': {
      const o = { insRows: 'insertRows', delRows: 'deleteRows', insCols: 'insertCols', delCols: 'deleteCols' }[a.fam] as 'insertRows'
      await op({ op: o, at: a.at as number, n: a.n as number })
      return `${o} at ${a.at} n ${a.n} (${meta()[s].name})`
    }
    case 'rename': {
      await c.call('xlsx.bookOp', { op: 'rename', index: s, name: a.name as string })
      return `rename sheet ${s} -> ${a.name}`
    }
    case 'sort':
      await op({ op: 'sort', range: a.range as Range, col: a.col as number, desc: a.desc as boolean })
      return `sort ${meta()[s].name} ${JSON.stringify(a.range)} col ${a.col} desc=${a.desc}`
    case 'filter':
      await op({ op: 'filter', range: a.range as Range | null })
      return `filter ${meta()[s].name} ${JSON.stringify(a.range)}`
    case 'filterBy':
      await op({ op: 'filterBy', col: a.col as number, shown: a.shown as string[] | null })
      return `filterBy ${meta()[s].name} col ${a.col} ${JSON.stringify(a.shown)}`
    case 'copy':
    case 'cut': {
      const src = a.src as Range
      const clip = await c.call('xlsx.copy', s, src)
      const d = a.dstSheet as number
      const dst = rect(a.r as number, a.c as number, (a.r as number) + src.r1 - src.r0, (a.c as number) + src.c1 - src.c0)
      await c.call('xlsx.sheetOp', d, { op: 'paste', range: dst, cells: clip.cells, from: { sheet: clip.sheet, r0: src.r0, c0: src.c0 }, ...(a.fam === 'cut' ? { moved: true } : {}) })
      return `${a.fam} ${meta()[s].name}${JSON.stringify(src)} -> ${meta()[d].name}${JSON.stringify(dst)}`
    }
    case 'undo':
      await c.call('xlsx.undo')
      return 'undo'
    case 'redo':
      await c.call('xlsx.redo')
      return 'redo'
    case 'comment': {
      // (the part of the sheet that is at that place now: `sheetPath(s)` while the list of sheets is as the file has it)
      const path = meta()[s].path
      const cm: DocComment | null =
        a.text === null
          ? null
          : { id: a.cid as string, author: { name: `u${rep.who}` }, time: '2026-01-01T00:00:00.000Z', text: a.text as string, ...(a.done ? { done: true } : {}), at: { sheet: path, r: a.r as number, c: a.c as number } }
      await c.call('comments.set', a.cid as string, cm)
      return `comment ${a.cid} ${cm ? JSON.stringify(cm.text) : 'delete'} @${cellName(a.r as number, a.c as number)}`
    }
    case 'sheetAdd': {
      await c.call('xlsx.bookOp', { op: 'add', name: a.name as string, ...((a.after as number) >= 0 ? { after: Math.min(a.after as number, meta().length - 1) } : {}) })
      return `sheet added: ${a.name}`
    }
    case 'sheetDup': {
      const i = (a.pick as number) % meta().length
      const name = meta()[i].name
      // (a copy of a copy has a name past the 31 characters a sheet may have: refused, as it is for a user)
      await c.call('xlsx.bookOp', { op: 'duplicate', index: i }).catch((e: Error) => e.message)
      return `sheet copied: ${name}`
    }
    case 'sheetMove': {
      const n = meta().length
      await c.call('xlsx.bookOp', { op: 'move', from: (a.from as number) % n, to: (a.to as number) % n })
      return `sheet moved ${(a.from as number) % n} -> ${(a.to as number) % n}`
    }
    case 'sheetDel': {
      // (the other families act on the first two sheets: two stay)
      if (meta().length <= 2) return 'sheetDel: two sheets only'
      const i = (a.pick as number) % meta().length
      const name = meta()[i].name
      await c.call('xlsx.bookOp', { op: 'delete', index: i })
      return `sheet deleted: ${name}`
    }
    case 'reply': {
      const cm: DocComment | null =
        a.text === null ? null : { id: a.rid as string, parent: a.cid as string, author: { name: `u${rep.who}` }, time: '2026-01-02T00:00:00.000Z', text: a.text as string, ...(a.done ? { done: true } : {}) }
      await c.call('comments.set', a.rid as string, cm)
      return `reply ${a.rid} to ${a.cid} ${cm ? JSON.stringify(cm.text) : 'delete'}`
    }
    case 'fill': {
      const g = a.range as Range
      const src: Range = a.dir === 'down' ? { ...g, r1: g.r0 } : { ...g, c1: g.c0 }
      await op({ op: 'fill', range: g, dir: a.dir as 'down', ...(a.series ? { mode: 'series' as const, src } : {}) }).catch((e: Error) => e.message)
      return `fill ${meta()[s].name} ${JSON.stringify(g)} ${a.dir}${a.series ? ' series' : ''}`
    }
    case 'clear':
      await op({ op: 'clear', range: a.range as Range })
      return `clear ${meta()[s].name} ${JSON.stringify(a.range)}`
    case 'replace':
      await c.call('xlsx.replace', s, a.query as string, a.by as string)
      return `replace ${JSON.stringify(a.query)} by ${JSON.stringify(a.by)} (${meta()[s].name})`
    case 'gridlines':
      await op({ op: 'gridlines', show: a.show as boolean })
      return `gridlines ${a.show} (${meta()[s].name})`
    case 'look': {
      const g = a.range as Range
      const range = a.whole === 'rows' ? rect(g.r0, 0, g.r1, 16383) : a.whole === 'cols' ? rect(0, g.c0, 1048575, g.c1) : g
      await c.call('xlsx.format', s, range, a.patch as never).catch((e: Error) => e.message)
      return `format ${meta()[s].name} ${a.whole ?? ''} ${JSON.stringify(g)} ${JSON.stringify(a.patch)}`
    }
    case 'sheetHide': {
      const i = (a.pick as number) % meta().length
      await c.call('xlsx.bookOp', { op: 'hide', index: i, hidden: a.hidden as boolean }).catch((e: Error) => e.message)
      return `sheet ${meta()[i].name} hidden=${a.hidden}`
    }
    case 'autofit':
      await op({ op: 'rowHeight', r0: a.r0 as number, r1: (a.r0 as number) + (a.h as number) - 1 })
      return `autofit rows ${a.r0}+${a.h} (${meta()[s].name})`
    case 'pasteText':
      await c.call('xlsx.pasteTable', s, { r: a.r as number, c: a.c as number }, (a.texts as string[][]).map((row) => row.map((text) => ({ text })))).catch((e: Error) => e.message)
      return `pasted text at ${cellName(a.r as number, a.c as number)} of ${meta()[s].name}`
    case 'sentLayout': {
      const k = a.kind as string
      const id = a.sid as number
      const sent = { id, who: rep.who, kind: 'layout-' + k, undoneAfter: false, d: { sheet: s } as Record<string, unknown> }
      if (k === 'merge') await op({ op: 'merge', range: rect(2000 + 500 * id, 14, 2001 + 500 * id, 15) })
      else if (k === 'hide') await op({ op: 'hideRows', a: 10000 + 500 * id, b: 10000 + 500 * id, hidden: true })
      else if (k === 'width') await op({ op: 'colWidth', c0: 100 + 5 * id, c1: 100 + 5 * id, px: 100 + id })
      else await op({ op: 'validate', range: rect(20000 + 500 * id, 13, 20000 + 500 * id, 13), rule: { values: [`s${id}`, 'ok'] } })
      gx.sent!.push(sent)
      return `sentinel ${k} #${id} on ${meta()[s].name}`
    }
  }
  throw new Error('unknown xlsx action ' + a.fam)
}

/** every `<tag ...>` start of a worksheet, as attribute maps */
const attrsOf = (xml: string, tag: string): Record<string, string>[] =>
  [...xml.matchAll(new RegExp(`<${tag}\\b([^>]*?)/?>`, 'g'))].map((m) => Object.fromEntries([...m[1].matchAll(/([\w:]+)="([^"]*)"/g)].map((x) => [x[1], x[2]])))

const refRow = (ref: string) => Number(/\d+/.exec(ref)![0]) - 1

async function xlsxLoss(ctx: Ctx, rep: Replica, g: GenLog): Promise<string[]> {
  const out: string[] = []
  // (the sentinels are counted by the place of their sheet in the list: not after a sheet was added, copied, moved or deleted)
  if (g.slideStructure) return out
  const ok = g.sentinels.filter((s) => !s.undoneAfter)
  const sheetXml = [await xmlOf(rep.client, sheetPath(0)), await xmlOf(rep.client, sheetPath(1))]
  // a sentinel whose author undid something afterwards may or may not be there (the undo may have taken it back): only the
  // others have to be; `count` is their number
  const count = (kind: string, sheet: number) => ok.filter((s) => s.kind === kind && s.d.sheet === sheet).length
  const total = (kind: string, sheet: number) => g.sentinels.filter((s) => s.kind === kind && s.d.sheet === sheet).length
  for (const s of ok.filter((x) => x.kind === 'cell')) {
    const sh = s.d.sheet as number
    const found = await rep.client.call('xlsx.find', sh, s.d.value as string, { whole: true })
    if (!found.length) out.push(`cell sentinel ${s.d.value} (set by replica ${s.who} on sheet ${sh}) is gone`)
    else if (found.length > 1) out.push(`cell sentinel ${s.d.value} is in ${found.length} cells`)
  }
  for (const sh of [0, 1]) {
    const xml = sheetXml[sh]
    // (told apart by their rows, which no other family reaches and columns inserted or deleted do not move: a sentinel made
    // while its author's delete of columns waits for the hub is placed as its author saw the sheet, and goes left with it)
    const merges = attrsOf(xml, 'mergeCell').filter((m) => refRow(m.ref.split(':')[0]) >= 1500)
    if (merges.length < count('layout-merge', sh) || merges.length > total('layout-merge', sh)) out.push(`merge sentinels on sheet ${sh}: expected ${count('layout-merge', sh)}..${total('layout-merge', sh)}, found ${merges.length}`)
    const hidden = attrsOf(xml, 'row').filter((r) => r.hidden === '1' && Number(r.r) > 9000)
    if (hidden.length < count('layout-hide', sh) || hidden.length > total('layout-hide', sh)) out.push(`hidden-row sentinels on sheet ${sh}: expected ${count('layout-hide', sh)}..${total('layout-hide', sh)}, found ${hidden.length}`)
    // (the widths of the other families are on the first columns, moved right by the columns inserted before them; the
    // sentinels from column 105 on, moved left by those deleted: dozens of either in one run to meet)
    const widths = attrsOf(xml, 'col').filter((x) => Number(x.min) >= 60 && x.customWidth !== '0')
    const nCols = widths.reduce((n, x) => n + (Number(x.max) - Number(x.min) + 1), 0)
    if (nCols < count('layout-width', sh)) out.push(`column-width sentinels on sheet ${sh}: expected ${count('layout-width', sh)} columns, found ${nCols}`)
    const dv = attrsOf(xml, 'dataValidation').filter((x) => refRow((x.sqref ?? 'A1').split(/[ :]/)[0]) >= 15000)
    if (dv.length < count('layout-valid', sh)) out.push(`validation sentinels on sheet ${sh}: expected ${count('layout-valid', sh)}, found ${dv.length}`)
  }
  void ctx
  return out
}

/**
 * What may differ between replicas without being a divergence, per part. Each normalization is a decision:
 *  - docProps/*.xml: `dcterms:modified` / `dcterms:created` / `cp:lastModifiedBy` are stamped when the file is written
 *    (wall clock, and the engine's save of each replica) — not document state.
 *  Anything else is compared byte for byte: worksheets, styles, shared strings, workbook.xml, slides, relationships,
 *  and the comment parts with their persons, authors, GUIDs, legacy copies and note shapes (a writer names what it
 *  makes from what it names, and lists comments in their own order: two replicas that hold the same comments write
 *  the same bytes). There used to be more here (comment parts compared as sets with their GUIDs masked, merges
 *  sorted, an empty <numFmts>): each hid a way in which the bytes depended on the order of the edits, not on the
 *  document, and one of them (two threads started on one cell at once) was a real difference in what Excel shows.
 */
export function normalizeCommon(part: string, text: string): string {
  if (part.startsWith('docProps/')) return text.replace(/<dcterms:(modified|created)\b[^>]*>[^<]*<\/dcterms:\1>/g, '').replace(/<cp:lastModifiedBy>[^<]*<\/cp:lastModifiedBy>/g, '').replace(/<TotalTime>[^<]*<\/TotalTime>/g, '')
  return text
}

const xlsxDriver: Driver = {
  base: xBase,
  async prepare(client) {
    for (const s of client.info.xlsx!.sheets) {
      await client.call('xlsx.load', s.index)
    }
    // (loading a sheet is asynchronous in the engine: wait until its cells can be read)
    for (const s of client.info.xlsx!.sheets) await client.call('xlsx.block', s.index, 0, 1)
  },
  gen: xlsxGen,
  run: xlsxRun,
  normalize: (part, text) => normalizeCommon(part, text),
  loss: xlsxLoss,
  structural: (a) => ['insRows', 'delRows', 'insCols', 'delCols', 'rename', 'sheetAdd', 'sheetDup', 'sheetMove', 'sheetDel', 'sheetHide'].includes(a.fam),
  describe: (a) => JSON.stringify(a),
}

// ------------------------------------------------------------------------------------------------ PPTX driver

async function pBase(): Promise<Blob> {
  return Bun.file(`${import.meta.dir}/../playground/public/samples/sample.pptx`) as unknown as Blob
}

/** tiny PNG pictures (one pixel each, of another colour): few, so that two replicas come to send the same one */
const PICTURES = ['iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==']

/** an action of the wider families of a presentation (`FuzzOptions.wide`), drawn from their own stream */
function pptxWide(r: Rng, g: GenState): Action {
  const fam = (['picture', 'picture', 'slideDup', 'slideHide', 'cellText', 'cellText', 'order', 'background', 'reply', 'reply', 'group', 'ungroup', 'layout', 'formatShape', 'line', 'anchor', 'shapePaste'] as const)[r.int(17)]
  const slide = r.int(3)
  const n = ++g.uid
  switch (fam) {
    case 'picture':
      return { fam, slide, pic: r.int(PICTURES.length), x: r.int(800), y: r.int(400) }
    case 'slideDup':
      return { fam, index: r.int(6) }
    case 'slideHide':
      return { fam, index: r.int(6), hidden: r.chance(0.6) }
    case 'cellText':
      return { fam, pick: r.int(1000), row: r.int(4), col: r.int(4), text: `c${n}`, bold: r.chance(0.4) }
    case 'order':
      return { fam, slide, pick: r.int(1000), to: r.pick(['front', 'back', 'forward', 'backward'] as const) }
    case 'background':
      return { fam, slide, color: r.chance(0.2) ? null : r.pick(COLORS) }
    case 'reply':
      return { fam, cid: `cm${r.int(4)}`, rid: `rp${r.int(3)}`, text: r.chance(0.2) ? null : `reply ${n}` }
    case 'group':
      return { fam, slide, pick: r.int(1000), other: r.int(1000) }
    case 'ungroup':
      return { fam, slide, pick: r.int(1000) }
    case 'layout':
      return { fam, slide, pick: r.int(1000) }
    case 'formatShape':
      return { fam, slide, pick: r.int(1000), how: r.pick([{ set: { b: true } }, { step: 1 }, { step: -1 }, { para: { algn: 'center' } }, { para: { bullet: 'number' } }] as const) }
    case 'line':
      return { fam, slide, pick: r.int(1000), color: r.pick(COLORS), w: r.range(1, 6) }
    case 'anchor':
      return { fam, slide, pick: r.int(1000), anchor: r.pick(['t', 'ctr', 'b'] as const) }
    case 'shapePaste':
      return { fam, slide, to: r.int(6), pick: r.int(1000) }
  }
}

function pptxGen(rng: Rng, g: GenState): Action | null {
  if (g.links?.chance(0.35)) return { fam: 'linkText', slide: g.links.int(3), pick: g.links.int(1000), seed: g.links.int(1 << 30) }
  if (g.wide?.chance(0.16)) return pptxWide(g.wide, g)
  const fams: [string, number][] = [
    ['text', 14],
    ['move', 8],
    ['fill', 5],
    ['burst', 8],
    ['sentShape', g.sentMade[g.who] < 2 ? 12 : 3],
    ['sentEdit', g.sentMade[g.who] ? 10 : 0],
    ['delete', 4],
    ['duplicate', 4],
    ['slideAdd', 3],
    ['slideMove', 2],
    ['slideDelete', 1],
    ['undo', 6],
    ['redo', 3],
    ['comment', 4],
  ]
  const allowed = fams
  const fam = allowed[rng.weighted(allowed.map(([, w]) => w))][0]
  const slide = rng.int(3)
  const pick = rng.int(1000)
  const n = ++g.uid
  switch (fam) {
    case 'text': {
      // most text edits are made as a view makes them: from the model of the text, by reference to its runs (`rich`);
      // some from what the view held before others changed the text (`stale`: someone who goes on typing)
      const more = (g.more ??= new Rng(g.seed * 9973 + 17))
      const rich = more.chance(0.6) ? { rich: { seed: more.int(1 << 30), stale: more.chance(0.25) } } : {}
      return { fam, slide, pick, text: `t${n} ${rng.pick(WORDS)}`, ...rich }
    }
    case 'move':
      return { fam, slide, pick, dx: rng.range(-60, 80), dy: rng.range(-40, 60), dw: rng.range(-20, 30), resize: rng.chance(0.4) }
    case 'fill':
      return { fam, slide, pick, color: rng.chance(0.15) ? null : rng.pick(COLORS) }
    case 'burst': {
      // insert a shape, then act on it before anything from the hub is delivered
      const steps = rng.pick([['move'], ['text'], ['delete'], ['text', 'move'], ['move', 'text', 'delete'], ['fill', 'text']])
      return { fam, slide, x: rng.int(900), y: rng.int(500), steps, text: `b${n}` }
    }
    case 'sentShape':
      return { fam, slide, sid: n, x: 20 + rng.int(1000), y: 20 + rng.int(600) }
    case 'sentEdit':
      return { fam, pick, n }
    case 'delete':
      return { fam, slide, pick }
    case 'duplicate':
      return { fam, slide, pick, dx: rng.range(5, 40) }
    case 'slideAdd':
      return { fam, after: rng.range(-1, 2), layout: rng.pick(['title', 'content', 'blank'] as const) }
    case 'slideMove':
      return { fam, from: rng.int(4), to: rng.int(4) }
    case 'slideDelete':
      return { fam, index: rng.int(4) }
    case 'undo':
    case 'redo':
      return { fam }
    case 'comment': {
      const cid = `cm${rng.int(4)}`
      return { fam, slide, cid, text: rng.chance(0.3) ? null : `note ${rng.int(100)}`, x: rng.int(900), y: rng.int(500) }
    }
  }
  return null
}

/** the shapes of a slide a generated action may touch: sentinel shapes (text "SENT…") are left alone */
const touchable = (m: SlideModel) => m.els.filter((e) => e.top !== undefined && e.t !== 'pic' && !(e.t === 'shape' && e.text?.paras.some((p) => p.runs.some((r) => (r.text ?? '').startsWith('SENT'))))) as (SlideModel['els'][number] & { top: number })[]

const para = (text: string) => [{ runs: [{ text }] }] as never

/** the text as a view takes it up to edit: every paragraph and run by reference to what the model says it was made from */
const specOf = (t: TextBody): PParaSpec[] =>
  t.paras.map((p) => ({
    ...(p.k !== undefined ? { k: p.k } : {}),
    runs: p.runs.map((x) => (x.fld && x.src ? { text: '', src: x.src, fld: true } : { text: x.br ? '\n' : x.text, ...(x.src ? { src: x.src } : {}) })),
  }))

const RUN_SETS: PRunSet[] = [{ b: true }, { b: false }, { i: true }, { color: '#ff0000' }, { sz: 20 }, { u: true }, { color: '#00aa00', b: true }, { hl: '#ffff00' }]

/** what someone does to a text they have open: formats a run, types in one, splits one, adds or drops a paragraph, changes one's layout */
function richEdit(from: PParaSpec[], text: string, r: Rng): { spec: PParaSpec[]; log: string } {
  const spec: PParaSpec[] = from.map((p) => ({ ...p, runs: p.runs.map((x) => ({ ...x, ...(x.set ? { set: { ...x.set } } : {}) })) }))
  if (!spec.length) spec.push({ runs: [] })
  const log: string[] = []
  for (let n = 1 + r.int(3); n > 0; n--) {
    const p = spec[r.int(spec.length)]
    const texts = p.runs.filter((x) => !x.fld)
    const run = texts.length ? texts[r.int(texts.length)] : undefined
    switch (r.int(8)) {
      case 0:
      case 1:
        if (!run) break
        run.set = { ...run.set, ...r.pick(RUN_SETS) }
        log.push('format')
        break
      case 2:
        if (run) run.text = `${run.text.slice(0, 3)}${text}`
        else p.runs.push({ text })
        log.push('type')
        break
      case 3: {
        const at = r.int(p.runs.length + 1)
        const near = p.runs[Math.max(0, at - 1)]
        p.runs.splice(at, 0, { text: ` ${text}`, ...(near?.src && !near.fld ? { src: near.src } : {}), ...(r.chance(0.5) ? { set: { i: true } } : {}) })
        log.push('split')
        break
      }
      case 4: {
        const at = r.int(spec.length)
        const src = spec[at].runs.find((x) => x.src && !x.fld)?.src
        spec.splice(at + 1, 0, { ...(r.chance(0.8) && spec[at].k !== undefined ? { k: spec[at].k } : {}), runs: [{ text, ...(src ? { src } : {}) }] })
        log.push('paragraph')
        break
      }
      case 5:
        if (spec.length > 1) {
          spec.splice(r.int(spec.length), 1)
          log.push('paragraph dropped')
        }
        break
      case 6:
        p.algn = r.pick(['left', 'center', 'right'] as const)
        if (r.chance(0.4)) p.bullet = r.pick(['none', 'bullet', 'number'] as const)
        log.push('layout')
        break
      case 7:
        if (run) run.text = `${run.text}\n${text}`
        log.push('line break')
        break
    }
  }
  return { spec, log: log.join(', ') || 'as it is' }
}

async function pptxRun(ctx: Ctx, rep: Replica, a: Action): Promise<string> {
  const c = rep.client
  const gx = ctx.data as { sent?: Sentinel[] }
  const count = () => c.info.pptx!.slides.length
  const slide = Math.min(a.slide as number | undefined ?? 0, count() - 1)
  const model = () => c.call('pptx.slide', slide)
  const pickEl = async () => {
    const els = touchable(await model())
    return els.length ? els[(a.pick as number) % els.length] : undefined
  }
  switch (a.fam) {
    case 'linkText': {
      const e = await pickEl()
      if (!e || e.t !== 'shape' || e.sid === undefined || !e.text) return `link: no shape on slide ${slide}`
      const r = new Rng(a.seed as number)
      const spec = specOf(e.text)
      const runs = spec.flatMap((p) => p.runs).filter((x) => !x.fld && x.text.trim())
      if (!runs.length) return `link: no text in shape ${e.top}`
      const link = r.pick(['https://a.test', 'mailto:bo@mail.test', null, null])
      const run = r.pick(runs)
      run.set = { ...run.set, link }
      await c.call('pptx.setText', slide, e.sid, spec)
      return `slide ${slide} shape ${e.top} link ${link} on ${JSON.stringify(run.text)}`
    }
    case 'text': {
      const e = await pickEl()
      if (!e || e.t !== 'shape' || e.sid === undefined || !e.text) return `text: no shape on slide ${slide}`
      const rich = a.rich as { seed: number; stale: boolean } | undefined
      if (rich) {
        // (what this replica's view held of the text the last time it edited it: someone who goes on typing sends that)
        const held = ((ctx.data.specs ??= new Map()) as Map<string, PParaSpec[]>)
        const key = `${rep.who}\n${c.info.pptx!.slides[slide].path}\n${e.sid}`
        const stale = rich.stale ? held.get(key) : undefined
        const { spec, log } = richEdit(stale ?? specOf(e.text), a.text as string, new Rng(rich.seed))
        held.set(key, spec)
        await c.call('pptx.setText', slide, e.sid, spec)
        return `slide ${slide} shape ${e.top} text ${stale ? 'typed on' : 'edited'} (${log}) ${a.text}`
      }
      await c.call('pptx.setText', slide, e.sid, para(a.text as string))
      return `slide ${slide} shape ${e.top} text = ${a.text}`
    }
    case 'move': {
      const e = await pickEl()
      if (!e) return `move: no shape on slide ${slide}`
      const b = e.box
      const box = a.resize ? { ...b, w: Math.max(10, b.w + (a.dw as number)) } : { ...b, x: b.x + (a.dx as number), y: b.y + (a.dy as number) }
      await c.call('pptx.shapes', slide, [{ op: 'xfrm', top: e.top, box }])
      return `slide ${slide} shape ${e.top} ${a.resize ? 'resize' : 'move'}`
    }
    case 'fill': {
      const e = await pickEl()
      if (!e) return `fill: no shape on slide ${slide}`
      await c.call('pptx.shapes', slide, [{ op: 'fill', top: e.top, color: a.color as string | null }])
      return `slide ${slide} shape ${e.top} fill ${a.color}`
    }
    case 'burst': {
      const m = await c.call('pptx.shapes', slide, [{ op: 'insert', kind: 'rect', box: { x: a.x as number, y: a.y as number, w: 120, h: 60 }, text: a.text as string }])
      const top = m!.els[m!.els.length - 1].top
      const log = [`insert -> id ${top}`]
      if (top === undefined) return 'burst: no id'
      for (const s of a.steps as string[]) {
        if (s === 'move') await c.call('pptx.shapes', slide, [{ op: 'xfrm', top, box: { x: (a.x as number) + 30, y: (a.y as number) + 20, w: 140, h: 70 } }])
        else if (s === 'fill') await c.call('pptx.shapes', slide, [{ op: 'fill', top, color: '#ff8800' }])
        else if (s === 'delete') await c.call('pptx.shapes', slide, [{ op: 'delete', top }])
        else {
          const cur = (await model()).els.find((e) => e.top === top)
          if (cur?.t === 'shape' && cur.sid !== undefined) await c.call('pptx.setText', slide, cur.sid, para(`${a.text} edited`))
        }
        log.push(s)
      }
      return `slide ${slide} burst ${log.join(', ')}`
    }
    case 'sentShape': {
      const id = `SENT${a.sid}w${rep.who}`
      await c.call('pptx.shapes', slide, [{ op: 'insert', kind: 'rect', box: { x: a.x as number, y: a.y as number, w: 100, h: 40 }, text: id }])
      gx.sent!.push({ id: a.sid as number, who: rep.who, kind: 'shape', undoneAfter: false, d: { text: id } })
      return `slide ${slide} sentinel shape ${id}`
    }
    case 'sentEdit': {
      // the author edits the text of one of its own sentinel shapes (nobody else touches those): the last text must survive
      const mine = (gx.sent ?? []).filter((x) => x.kind === 'shape' && x.who === rep.who)
      if (!mine.length) return 'sentEdit: no sentinel yet'
      const s = mine[(a.pick as number) % mine.length]
      for (let i = 0; i < count(); i++) {
        const m = await c.call('pptx.slide', i)
        const e = m.els.find((x) => x.t === 'shape' && x.sid !== undefined && x.text?.paras.some((p) => p.runs.map((r) => r.text ?? '').join('') === s.d.text))
        if (e && e.t === 'shape' && e.sid !== undefined) {
          const next = `SENT${s.id}w${rep.who}v${a.n}`
          await c.call('pptx.setText', i, e.sid, para(next))
          s.d.text = next
          return `slide ${i} sentinel shape ${e.top} text = ${next}`
        }
      }
      return `sentEdit: sentinel ${s.d.text} not found in this replica's view`
    }
    case 'delete': {
      const e = await pickEl()
      if (!e) return `delete: no shape on slide ${slide}`
      await c.call('pptx.shapes', slide, [{ op: 'delete', top: e.top }])
      return `slide ${slide} delete shape ${e.top}`
    }
    case 'duplicate': {
      const e = await pickEl()
      if (!e) return `duplicate: no shape on slide ${slide}`
      await c.call('pptx.shapes', slide, [{ op: 'duplicate', top: e.top, dx: a.dx as number, dy: a.dx as number }])
      return `slide ${slide} duplicate shape ${e.top}`
    }
    case 'slideAdd':
      await c.call('pptx.slides', { op: 'add', after: Math.min(a.after as number, count() - 1), layout: a.layout as 'blank' })
      return `slide add after ${a.after}`
    case 'slideMove': {
      const n = count()
      await c.call('pptx.slides', { op: 'move', from: (a.from as number) % n, to: (a.to as number) % n })
      return `slide move ${(a.from as number) % n} -> ${(a.to as number) % n}`
    }
    case 'slideDelete': {
      if (count() < 2) return 'slideDelete: only one slide'
      const i = (a.index as number) % count()
      await c.call('pptx.slides', { op: 'delete', index: i })
      return `slide delete ${i}`
    }
    case 'picture': {
      const bytes = Uint8Array.from(atob(PICTURES[a.pic as number]), (ch) => ch.charCodeAt(0))
      const rid = await c.call('pptx.image', slide, bytes.buffer.slice(0) as ArrayBuffer, 'png')
      await c.call('pptx.shapes', slide, [{ op: 'insert', kind: 'image', box: { x: a.x as number, y: a.y as number, w: 40, h: 40 }, rid }])
      return `slide ${slide} picture ${a.pic}`
    }
    case 'slideDup': {
      const i = (a.index as number) % count()
      await c.call('pptx.slides', { op: 'duplicate', index: i })
      return `slide copied: ${i}`
    }
    case 'slideHide': {
      const i = (a.index as number) % count()
      await c.call('pptx.slides', { op: 'hide', index: i, hidden: a.hidden as boolean })
      return `slide ${i} hidden=${a.hidden}`
    }
    case 'cellText': {
      // the first table of the deck, wherever its slide is now
      for (let i = 0; i < count(); i++) {
        const t = (await c.call('pptx.slide', i)).els.find((e) => e.t === 'table' && e.sid !== undefined)
        if (!t || t.t !== 'table' || t.sid === undefined) continue
        const [row, col] = [(a.row as number) % t.rows.length, (a.col as number) % (t.rows[0]?.cells.length || 1)]
        await c.call('pptx.setText', i, t.sid, [{ runs: [{ text: a.text as string, ...(a.bold ? { set: { b: true } } : {}) }] }], [row, col])
        return `slide ${i} table cell ${row},${col} = ${a.text}`
      }
      return 'cellText: no table'
    }
    case 'order': {
      const e = await pickEl()
      if (!e) return `order: no shape on slide ${slide}`
      await c.call('pptx.shapes', slide, [{ op: 'order', top: e.top, to: a.to as 'front' }])
      return `slide ${slide} shape ${e.top} ${a.to}`
    }
    case 'background':
      await c.call('pptx.shapes', slide, [{ op: 'bg', color: a.color as string | null }])
      return `slide ${slide} background ${a.color}`
    case 'group': {
      const els = touchable(await model())
      const tops = [...new Set([els[(a.pick as number) % els.length]?.top, els[(a.other as number) % els.length]?.top])].filter((t) => t !== undefined)
      if (tops.length < 2) return `group: not two shapes on slide ${slide}`
      await c.call('pptx.shapes', slide, [{ op: 'group', tops }]).catch((e: Error) => e.message)
      return `slide ${slide} group ${tops.join(', ')}`
    }
    case 'ungroup': {
      const m = await model()
      const groups = Object.keys(m.groups ?? {}).map(Number)
      if (!groups.length) return `ungroup: no group on slide ${slide}`
      const top = groups[(a.pick as number) % groups.length]
      await c.call('pptx.shapes', slide, [{ op: 'ungroup', top }]).catch((e: Error) => e.message)
      return `slide ${slide} ungroup ${top}`
    }
    case 'layout': {
      const { layouts } = await c.call('pptx.layouts', slide)
      const layout = layouts[(a.pick as number) % layouts.length].path
      await c.call('pptx.shapes', slide, [{ op: 'layout', layout }])
      return `slide ${slide} layout ${layout}`
    }
    case 'formatShape':
    case 'line': {
      const e = await pickEl()
      if (!e) return `${a.fam}: no shape on slide ${slide}`
      await c.call('pptx.shapes', slide, [a.fam === 'line' ? { op: 'line', top: e.top, color: a.color as string, w: a.w as number } : { op: 'format', top: e.top, ...(a.how as { step: 1 }) }])
      // (as the view does for a shape that grows to its text: some height)
      if (a.fam === 'formatShape' && e.t === 'shape' && e.sid !== undefined) await c.call('pptx.shapes', slide, [{ op: 'fit', top: e.top, sizes: [[e.sid, { h: 20 + ((a.pick as number) % 180) }]] }])
      return `slide ${slide} shape ${e.top} ${a.fam} ${JSON.stringify(a.how ?? a.color)}`
    }
    case 'anchor': {
      const e = await pickEl()
      if (!e || e.t !== 'shape' || e.sid === undefined) return `anchor: no shape on slide ${slide}`
      await c.call('pptx.shapes', slide, [{ op: 'anchor', sid: e.sid, anchor: a.anchor as 't' }])
      return `slide ${slide} shape ${e.top} anchor ${a.anchor}`
    }
    case 'shapePaste': {
      const e = await pickEl()
      const clip = e ? await c.call('pptx.copy', slide, [e.top]) : null
      if (!clip) return `paste: no shape on slide ${slide}`
      const to = (a.to as number) % count()
      await c.call('pptx.shapes', to, [{ op: 'paste', clip, dx: 12, dy: 12 }])
      return `shape ${e!.top} of slide ${slide} pasted on slide ${to}`
    }
    case 'reply': {
      const cm: DocComment | null = a.text === null ? null : { id: a.rid as string, parent: a.cid as string, author: { name: `u${rep.who}` }, time: '2026-01-02T00:00:00.000Z', text: a.text as string }
      await c.call('comments.set', a.rid as string, cm)
      return `reply ${a.rid} to ${a.cid} ${cm ? JSON.stringify(cm.text) : 'delete'}`
    }
    case 'undo':
      await c.call('pptx.undo', false)
      return 'undo'
    case 'redo':
      await c.call('pptx.undo', true)
      return 'redo'
    case 'comment': {
      const path = c.info.pptx!.slides[slide].path
      const m = await model()
      // (every other one is made on a shape, and goes with it)
      const e = Math.round(a.x as number) % 2 ? touchable(m)[0] : undefined
      const on = e?.top === undefined ? undefined : { shape: e.top, x: a.x as number, y: 28 }
      // (the place on the slide goes with it, as a view says it)
      const from = on ? (m.groups?.[e!.top!] ?? e!.box) : undefined
      const at = on && from ? { x: from.x + on.x, y: from.y + on.y, on } : { x: a.x as number, y: a.y as number }
      const cm: DocComment | null =
        a.text === null ? null : { id: a.cid as string, author: { name: `u${rep.who}` }, time: '2026-01-01T00:00:00.000Z', text: a.text as string, at: { slide: path, ...at } }
      await c.call('comments.set', a.cid as string, cm)
      return `comment ${a.cid} on slide ${slide} ${cm ? JSON.stringify(cm.text) : 'delete'}`
    }
  }
  throw new Error('unknown pptx action ' + a.fam)
}

async function pptxLoss(ctx: Ctx, rep: Replica, g: GenLog): Promise<string[]> {
  const out: string[] = []
  // a deleted slide may legitimately take the sentinel with it
  if (g.slideStructure) return out
  const c = rep.client
  const texts: string[] = []
  for (let i = 0; i < c.info.pptx!.slides.length; i++) {
    const m = await c.call('pptx.slide', i)
    for (const e of m.els) if (e.t === 'shape') for (const p of e.text?.paras ?? []) texts.push(p.runs.map((r) => r.text ?? '').join(''))
  }
  for (const s of g.sentinels.filter((x) => x.kind === 'shape' && !x.undoneAfter)) {
    const hits = texts.filter((t) => t === s.d.text).length
    if (hits !== 1) out.push(`shape sentinel ${s.d.text} (replica ${s.who}) found ${hits} times, expected 1; shape texts now: ${JSON.stringify(texts.filter(Boolean)).slice(0, 300)}`)
  }
  void ctx
  return out
}

const pptxDriver: Driver = {
  base: pBase,
  async prepare() {},
  gen: pptxGen,
  run: pptxRun,
  normalize: (part, text) => normalizeCommon(part, text),
  loss: pptxLoss,
  structural: (a) => ['slideAdd', 'slideMove', 'slideDelete', 'slideDup', 'slideHide'].includes(a.fam),
  describe: (a) => JSON.stringify(a),
}

const drivers: Partial<Record<Format, Driver>> = { xlsx: xlsxDriver, pptx: pptxDriver }

/** a format's driver kept in a module of its own (DOCX: test/collab-fuzz-docx.ts) */
export function registerDriver(format: Format, d: Driver) {
  drivers[format] = d
}

// ------------------------------------------------------------------------------------------------ run

export interface FuzzOptions {
  /** user actions per run (all replicas together; default 30) */
  ops?: number
  /** enable the generator families of these known bugs (all of them: `true`) */
  known?: boolean | readonly KnownBug[]
  /** replicas (default: 2 or 3 by seed) */
  clients?: number
  /** log every event as it is executed (the actions as generated; the resolved lines are in the failure's trace) */
  verbose?: boolean
  /** called with the full trace of a run, pass or fail (statistics, debugging) */
  onTrace?: (trace: string[]) => void
  /**
   * The server takes snapshots now and then, and a new replica joins from each (two at most): drawn from a stream of
   * their own, so a seed run without them is the same run as before they existed
   */
  snapshots?: boolean
  /** replicas save now and then along the way (drawn from a stream of their own, as the snapshots are) */
  saves?: boolean
  /**
   * The families added after seeds were pinned (a run with them is another run): the list of sheets (a sheet added,
   * copied, moved, deleted, hidden), replies to comments, fills, cleared cells, replaced and pasted text, gridlines,
   * borders, protection and formats of whole rows and columns, and rows fitted to their cells in a workbook; pictures,
   * slides copied and hidden, the text of table cells, shapes put in front, grouped, formatted and pasted, backgrounds,
   * layouts and replies in a presentation. The checks of what was lost do not follow a sheet or a slide that was copied
   * or moved, and are left out of such a run.
   */
  wide?: boolean
  /**
   * Another file of the driver's to start from. XLSX `excel`: the workbook with its numbers written as Excel writes
   * them, which is not how this engine does: what one replica writes again and another leaves as the file has it
   * shows in the bytes. `links` (XLSX and PPTX): a file with links, and actions that put links in, type addresses and
   * take links off among the others.
   */
  base?: string
}

export interface Failure {
  seed: number
  format: Format
  /** first broken invariant */
  kind: 'convergence' | 'model' | 'replay' | 'compact' | 'loss' | 'stuck' | 'session' | 'crash'
  message: string
  /** first part that differs */
  part?: string
  diff?: string
  /** other invariants broken too */
  also: string[]
  /** the events that led here, one line each, with what the actions resolved to */
  trace: string[]
  events: Ev[]
  clients: number
  /** the hub's log, one line per batch (what each op carried; long values cut) */
  hubLog: string[]
  /** the known-bug families that were on */
  known: KnownBug[]
  /** the file the run started from, when it is not the driver's usual one (`FuzzOptions.base`) */
  base?: string
  /** the wider families were on (`FuzzOptions.wide`) */
  wide?: boolean
}

const tick = () => new Promise<void>((r) => setImmediate(r))

/**
 * Lets every promise chain of the sessions and the engines run to its end. Engine calls may wait for real I/O
 * (streams, decompression): a fixed number of turns is not enough, so the calls in flight are counted (`Replica.engine`)
 * and the loop ends once none is in flight and none started during two turns in a row.
 */
async function pump(ctx: Ctx, minRounds = 2) {
  let last = ''
  let stable = 0
  for (let i = 0; i < 100_000 && (stable < 2 || i < minRounds); i++) {
    await Promise.all(ctx.reps.map((r) => r.collab.session.idle()))
    await tick()
    const sig = ctx.reps.map((r) => `${r.engine.calls}:${r.engine.inflight}`).join(',')
    stable = sig === last && ctx.reps.every((r) => r.engine.inflight === 0) ? stable + 1 : 0
    last = sig
  }
}

async function openReplica(d: Driver, who: number, base: Blob, hub: CollabHub, room: string, from = 0): Promise<Replica> {
  const client = await DocumentClient.open(base, { worker: false })
  await d.prepare(client)
  const engine = { calls: 0, inflight: 0 }
  const direct = client.direct.bind(client) as (...a: unknown[]) => Promise<unknown>
  client.direct = ((...a: unknown[]) => {
    engine.calls++
    engine.inflight++
    return direct(...a).finally(() => engine.inflight--)
  }) as typeof client.direct
  const wire = new Wire(hub)
  const collab = startCollab(client, { transport: wire, room, user: { name: `u${who}` }, base: from })
  const rep: Replica = { who, client, collab, wire, busy: 0, running: [], engine }
  return rep
}

/**
 * The server's snapshot of what the room published, from its snapshot before (as a store keeps it and the hub sends
 * it: through the codec), and a new replica that joins from it. Its join is delivered at once (an app lets nobody edit
 * a copy before its welcome); what the others send meanwhile waits on their wires as before.
 */
async function snapJoin(ctx: Ctx, d: Driver, who: number): Promise<string> {
  const room = ctx.hub.rooms.get(ROOM)
  if (!room || ctx.reps.length !== who) return `  (no snapshot: u${who} is not the next replica)`
  const last = ctx.snap
  const c = await DocumentClient.open(last && !last.snap.init ? last.file : ctx.base, { worker: false })
  let taken: Snapshot
  let file: Blob
  try {
    await d.prepare(c)
    const fresh = () => DocumentClient.open(last && !last.snap.init ? last.file : ctx.base, { worker: false })
    taken = await compact(c, { ...(last ? { from: last.snap } : {}), batches: room.log.filter((b) => b.seq <= room.published), fresh })
    file = taken.init ? ctx.base : await c.call('save')
  } finally {
    c.destroy()
  }
  const snap = decode<Snapshot>(encode(taken))
  if (!ctx.hub.snapshot(ROOM, snap)) return `  (snapshot @${snap.seq} refused by the hub)`
  ctx.snap = { snap, file }
  const rep = await openReplica(d, who, file, ctx.hub, ROOM, snap.seq)
  ctx.reps.push(rep)
  for (let i = 0; i < 200 && rep.collab.status !== 'live' && rep.collab.status !== 'error'; i++) {
    await pump(ctx, 2)
    rep.wire.deliverUp()
    rep.wire.deliverDown()
  }
  return `  server snapshot @${snap.seq}${snap.init ? ` (${snap.init.length} init ops)` : ''}: u${who} joins from it (${rep.collab.status}${rep.collab.session.error ? ': ' + rep.collab.session.error : ''})`
}

/** delivers until the replica is live (the welcome) */
async function bringLive(ctx: Ctx, reps: Replica[]) {
  for (let i = 0; i < 200; i++) {
    await pump(ctx, 2)
    if (reps.every((r) => r.collab.status === 'live')) return
    for (const r of reps) {
      r.wire.deliverUp()
      r.wire.deliverDown()
    }
  }
  throw new Error('replicas did not join: ' + reps.map((r) => r.collab.status).join(','))
}

const evLine = (e: Ev, note?: string) =>
  e.k === 'act'
    ? `u${e.who}: ${note ?? JSON.stringify(e.a)}`
    : e.k === 'deliver'
      ? `  ${e.dir === 'up' ? `u${e.who} -> hub` : `hub -> u${e.who}`}`
      : e.k === 'drop'
        ? `  u${e.who} connection DROPS`
        : e.k === 'snap'
          ? `  server snapshot: u${e.who} joins from it`
          : e.k === 'save'
            ? `  u${e.who} saves`
            : `  u${e.who} reconnects`

async function exec(ctx: Ctx, d: Driver, e: Ev, trace: string[], g?: GenState) {
  if (e.k === 'snap') {
    trace.push(await snapJoin(ctx, d, e.who))
    if (g && ctx.reps[e.who]) {
      g.n[e.who] ??= 0
      g.sentMade[e.who] ??= 0
    }
    return pump(ctx)
  }
  const rep = ctx.reps[e.who]
  if (!rep) return
  if (e.k === 'save') {
    trace.push(evLine(e))
    // (after what the replica is doing: the engine takes its calls one at a time)
    const p = rep.client.call('save').catch((err: Error) => ctx.notes.push(`u${e.who} save failed: ${err.message}`))
    rep.running.push(p)
    await p
    return pump(ctx)
  }
  if (e.k === 'deliver') {
    if (e.dir === 'up') rep.wire.deliverUp()
    else rep.wire.deliverDown()
    trace.push(evLine(e))
  } else if (e.k === 'drop') {
    rep.wire.drop()
    trace.push(evLine(e))
  } else if (e.k === 'join') {
    rep.wire.connect()
    trace.push(evLine(e))
  } else {
    const idx = trace.length
    trace.push(evLine(e))
    const structural = d.structural(e.a)
    if (structural) rep.busy++
    const p = d
      .run(ctx, rep, e.a)
      .then((note) => {
        trace[idx] = evLine(e, note)
      })
      .catch((err: Error) => {
        trace[idx] = evLine(e, `${JSON.stringify(e.a)} -> ERROR ${String(err.message).slice(0, 100)}`)
      })
      .finally(() => {
        if (structural) rep.busy--
      })
    rep.running.push(p)
    // undo / redo by the author of a sentinel makes it uncheckable
    if (g && (e.a.fam === 'undo' || e.a.fam === 'redo')) for (const s of g.sentinels) if (s.who === e.who) s.undoneAfter = true
  }
  await pump(ctx)
}

/** delivers everything, reconnects everyone, in a fixed order, until nothing moves */
async function drain(ctx: Ctx, trace: string[]): Promise<boolean> {
  for (const r of ctx.reps) if (!r.wire.connected) r.wire.connect()
  for (let i = 0; i < 2000; i++) {
    await pump(ctx, 3)
    let moved = false
    for (const r of ctx.reps) {
      if (r.wire.up.length) moved = r.wire.deliverUp() || moved
    }
    await pump(ctx, 2)
    for (const r of ctx.reps) {
      if (r.wire.down.length) moved = r.wire.deliverDown() || moved
    }
    if (!moved) {
      await pump(ctx, 4)
      const seq = ctx.hub.rooms.get('room')?.seq ?? 0
      const done = ctx.reps.every((r) => r.collab.status === 'live' && r.collab.pending === 0 && r.collab.session.rev === seq && !r.wire.up.length && !r.wire.down.length)
      if (done) return true
      if (ctx.reps.some((r) => r.collab.status === 'error')) return false
      // not done and nothing to deliver: give the engines a few more turns, then give up
      if (i > 1990) break
    }
  }
  trace.push('  (did not reach quiescence)')
  return false
}

export async function saveParts(client: DocumentClient, d: Driver): Promise<Map<string, string>> {
  const zip = await ZipArchive.open(await openSource(await client.call('save')))
  const out = new Map<string, string>()
  for (const e of zip.list()) {
    if (e.name.endsWith('/')) continue
    const bytes = await zip.bytes(e.name)
    // binary parts (images…) are compared by content, as latin1 text
    const text = /\.(xml|rels|vml)$/.test(e.name) || e.name === '[Content_Types].xml' ? new TextDecoder().decode(bytes) : 'bin:' + Buffer.from(bytes).toString('base64')
    out.set(e.name, d.normalize(e.name, text))
  }
  return out
}

/** the first difference of two documents (null: equal); `diff` shows the context of the first three differing parts */
export function firstDiff(a: Map<string, string>, b: Map<string, string>): { part: string; diff: string } | null {
  const names = [...new Set([...a.keys(), ...b.keys()])].sort()
  const differing = names.filter((n) => a.get(n) !== b.get(n))
  if (!differing.length) return null
  const one = (n: string) => {
    const x = a.get(n)
    const y = b.get(n)
    if (x === undefined || y === undefined) return `${n}: part only in ${x === undefined ? 'the second' : 'the first'} document`
    let i = 0
    while (i < x.length && i < y.length && x[i] === y[i]) i++
    const cut = (s: string) => JSON.stringify(s.slice(Math.max(0, i - 70), i + 70))
    return `${n} at char ${i} of ${x.length}/${y.length}:\n      first : ${cut(x)}\n      second: ${cut(y)}`
  }
  const more = differing.length > 3 ? `\n    (… and ${differing.length - 3} more differing parts)` : ''
  return { part: differing[0], diff: differing.slice(0, 3).map(one).join('\n    ') + more }
}

interface Checked {
  kind: Failure['kind']
  message: string
  part?: string
  diff?: string
}

async function check(ctx: Ctx, d: Driver, base: Blob, g: GenLog, quiet: boolean): Promise<Checked[]> {
  const found: Checked[] = []
  // 0. sessions that stopped
  for (const r of ctx.reps) if (r.collab.status === 'error') found.push({ kind: 'session', message: `replica ${r.who} stopped: ${r.collab.session.error}` })
  // 0b. the fingerprints, as the hub compares them while the copies work: before any of them saves here (a copy that
  // saved along the way reports the fingerprint of one that did not)
  if (!quiet) {
    const prints = await Promise.all(ctx.reps.map((r) => r.client.direct('collab.digest')))
    const i = prints.findIndex((p) => p !== prints[0])
    if (i > 0) found.push({ kind: 'convergence', message: `replica 0 and replica ${i} report different fingerprints (${prints[0]}, ${prints[i]}): the hub stops one` })
  }
  const docs: Map<string, string>[] = []
  for (const r of ctx.reps) docs.push(await saveParts(r.client, d))
  // 1. convergence (and whether the fingerprints the hub compares tell it: when they do, the hub stops a copy)
  for (let i = 1; i < docs.length; i++) {
    const df = firstDiff(docs[0], docs[i])
    if (df) {
      const [d0, di] = await Promise.all([ctx.reps[0], ctx.reps[i]].map((r) => r.client.direct('collab.digest')))
      const told = d0 === di ? 'their fingerprints agree' : 'their fingerprints differ: the hub stops one'
      found.push({ kind: 'convergence', message: `replica 0 and replica ${i} differ in ${df.part} (${told})`, ...df })
      break
    }
  }
  // 1b. what the format holds besides the file
  if (!quiet && d.extra) for (const m of await d.extra(ctx)) found.push({ kind: 'model', message: m })
  // 2. log replay: a fresh replica from the hub, and `compact` from the base file
  const room = ctx.hub.rooms.get('room')
  if (room && !quiet) {
    const fresh = await openReplica(d, 99, base, ctx.hub, 'room')
    const all = [...ctx.reps, fresh]
    const saved = ctx.reps
    ctx.reps = all
    try {
      for (let i = 0; i < 400 && fresh.collab.status !== 'live'; i++) {
        await pump(ctx, 2)
        fresh.wire.deliverUp()
        fresh.wire.deliverDown()
      }
      await pump(ctx)
      if (fresh.collab.status !== 'live' || fresh.collab.session.rev !== room.seq) found.push({ kind: 'replay', message: `a fresh replica stopped at ${fresh.collab.session.rev}/${room.seq} (${fresh.collab.status}: ${fresh.collab.session.error ?? ''})` })
      else {
        const df = firstDiff(docs[0], await saveParts(fresh.client, d))
        if (df) found.push({ kind: 'replay', message: `a fresh replica replaying the hub log differs from replica 0 in ${df.part}`, ...df })
      }
    } finally {
      ctx.reps = saved
      fresh.collab.close()
      fresh.client.destroy()
    }
    const c = await DocumentClient.open(base, { worker: false })
    try {
      await d.prepare(c)
      await compact(c, { batches: room.log })
      // (what compact saves is a file to join from, which keeps what was deleted: compared is the document it holds)
      if (c.kind === 'pptx') await c.direct('collab.pptx.keep', false)
      const df = firstDiff(docs[0], await saveParts(c, d))
      if (df) found.push({ kind: 'compact', message: `compact of the log from the base differs from replica 0 in ${df.part}`, ...df })
    } catch (e) {
      found.push({ kind: 'compact', message: `compact failed: ${(e as Error).message}` })
    } finally {
      c.destroy()
    }
  }
  // 3. silent loss (on replica 0; the replicas agree when 1 holds)
  const lost = await d.loss(ctx, ctx.reps[0], g)
  for (const m of lost) found.push({ kind: 'loss', message: m })
  return found
}

const ROOM = 'room'

function mkState(known: ReadonlySet<KnownBug>, n: number, seed: number, variant?: string): GenState {
  return { known, variant, who: 0, n: Array(n).fill(0), uid: 0, sentinels: [], slideStructure: false, seed, sentMade: Array(n).fill(0), sentN: 0 }
}

/** keeps the generator state in step with an action that was generated */
function track(g: GenState, who: number, a: Action) {
  g.n[who]++
  if (a.fam === 'del') (g.deleted ??= []).push(who)
  // (sentinels that may be gone by right: a slide deleted with one on it; changes rejected, a DOCX sentinel typed as one)
  if (a.fam === 'slideDelete' || (a.fam === 'review' && !a.accept)) g.slideStructure = true
  // (and those the checks do not follow: a sheet or a slide added, copied, moved or deleted; cells cleared, filled or replaced)
  if (['sheetAdd', 'sheetDup', 'sheetMove', 'sheetDel', 'slideDup', 'fill', 'clear', 'replace', 'look', 'autofit', 'pasteText', 'sheetHide', 'group', 'ungroup', 'layout', 'formatShape', 'shapePaste'].includes(a.fam)) g.slideStructure = true
  if (a.fam === 'sentShape') g.sentMade[who]++
}

/** the collab layer reports failures it survives with console.error; they are kept in `ctx.errors` */
function captureErrors(ctx: Ctx): () => void {
  const orig = console.error
  console.error = (...args: unknown[]) => {
    ctx.errors.push(args.map((a) => (a instanceof Error ? a.message : typeof a === 'string' ? a : JSON.stringify(a)?.slice(0, 200))).join(' ').slice(0, 300))
  }
  return () => {
    console.error = orig
  }
}

async function setup(format: Format, nClients: number, known: ReadonlySet<KnownBug>, seed: number, variant?: string) {
  const d = drivers[format]
  if (!d) throw new Error(`no fuzz driver for ${format} (import its module)`)
  const hub = new CollabHub()
  const base = await d.base(variant)
  const g = mkState(known, nClients, seed, variant)
  if (variant === 'links') g.links = new Rng(seed * 3571 + 5)
  const ctx: Ctx = { format, hub, base, reps: [], notes: [], errors: [], data: { sent: g.sentinels, plain: variant === 'plain' } }
  for (let i = 0; i < nClients; i++) ctx.reps.push(await openReplica(d, i, base, hub, ROOM))
  await bringLive(ctx, ctx.reps)
  await pump(ctx)
  return { d, hub, base, ctx, g }
}

function teardown(ctx: Ctx) {
  for (const r of ctx.reps) {
    r.collab.close()
    r.client.destroy()
  }
}

const knownSet = (k: FuzzOptions['known']): Set<KnownBug> => new Set(k === true ? (Object.keys(KNOWN_BROKEN) as KnownBug[]) : k || [])

function finish(seed: number, format: Format, nClients: number, checked: Checked[], trace: string[], events: Ev[], known: ReadonlySet<KnownBug> = new Set(), hub?: CollabHub, base?: string): Failure | null {
  if (!checked.length) return null
  const [first, ...rest] = checked
  const hubLog = (hub?.rooms.get(ROOM)?.log ?? []).map((b) => `#${b.seq} site ${b.site} base ${b.base}: ${JSON.stringify(b.ops).slice(0, 400)}`)
  return { seed, format, ...first, also: rest.map((r) => `${r.kind}: ${r.message}`), trace, events, clients: nClients, known: [...known], hubLog, ...(base ? { base } : {}) }
}

/** runs one seed: generates the events, executes them, drains, checks the invariants */
export async function runSeed(format: Format, seed: number, opts: FuzzOptions = {}): Promise<Failure | null> {
  const known = knownSet(opts.known)
  const sched = new Rng(seed * 7919 + 1)
  const nClients = opts.clients ?? 2 + (seed % 3 === 2 ? 1 : 0)
  const ops = opts.ops ?? 30
  const { d, base, ctx, g } = await setup(format, nClients, known, seed, opts.base)
  if (opts.wide) g.wide = new Rng(seed * 9973 + 17)
  const restore = captureErrors(ctx)
  const events: Ev[] = []
  const trace: string[] = []
  try {
    // one generator stream per replica: the actions of a replica do not depend on what the others did
    const gens = ctx.reps.map((_, i) => new Rng(seed * 104729 + i * 31 + 7))
    // some replicas are slow: their queues are served less often
    const speed = ctx.reps.map(() => [0.15, 0.4, 1, 1][sched.int(4)])
    const snaps = new Rng(seed * 6007 + 11)
    const saves = new Rng(seed * 4099 + 29)
    let acts = 0
    for (let step = 0; step < ops * 40 && acts < ops; step++) {
      if (opts.saves && acts > 0 && saves.chance(0.05)) {
        const ev: Ev = { k: 'save', who: saves.int(ctx.reps.length) }
        events.push(ev)
        await exec(ctx, d, ev, trace, g)
        if (opts.verbose) console.log(trace[trace.length - 1])
        continue
      }
      if (opts.snapshots && acts > 0 && ctx.reps.length < nClients + 2 && snaps.chance(0.03)) {
        const who = ctx.reps.length
        const ev: Ev = { k: 'snap', who }
        events.push(ev)
        await exec(ctx, d, ev, trace, g)
        if (opts.verbose) console.log(trace[trace.length - 1])
        if (ctx.reps[who]) {
          gens.push(new Rng(seed * 104729 + who * 31 + 7))
          speed.push([0.15, 0.4, 1, 1][snaps.int(4)])
        }
        continue
      }
      const waiting = ctx.reps.flatMap((r, i) => [r.wire.up.length ? { who: i, dir: 'up' as const } : null, r.wire.down.length ? { who: i, dir: 'down' as const } : null]).filter((x) => x !== null)
      const kind = sched.weighted([waiting.length ? 5 : 0, 4, 0.25, 0.5])
      let ev: Ev | null = null
      if (kind === 0) {
        const w = sched.weighted(waiting.map((x) => speed[x!.who]))
        ev = { k: 'deliver', who: waiting[w]!.who, dir: waiting[w]!.dir }
      } else if (kind === 1) {
        // an action of a replica (one waiting for the hub on its own row / column insert types too, shapes are made at once)
        const who = ctx.reps[sched.weighted(ctx.reps.map((r) => speed[r.who] + 0.3))].who
        g.who = who
        const a = d.gen(gens[who], g)
        if (!a) continue
        track(g, who, a)
        ev = { k: 'act', who, a }
        acts++
      } else if (kind === 2) {
        const up = ctx.reps.filter((r) => r.wire.connected)
        if (up.length) ev = { k: 'drop', who: sched.pick(up).who }
      } else {
        const down = ctx.reps.filter((r) => !r.wire.connected)
        if (down.length) ev = { k: 'join', who: sched.pick(down).who }
      }
      if (!ev) continue
      events.push(ev)
      await exec(ctx, d, ev, trace, g)
      if (opts.verbose) console.log(trace[trace.length - 1])
    }
    const drained = await drain(ctx, trace)
    await Promise.race([Promise.all(ctx.reps.flatMap((r) => r.running)), tick().then(tick)])
    const checked: Checked[] = []
    if (!drained) checked.push({ kind: 'stuck', message: 'no quiescence: ' + ctx.reps.map((r) => `u${r.who}:${r.collab.status} rev ${r.collab.session.rev} pending ${r.collab.pending}`).join(', ') + ` hub seq ${ctx.hub.rooms.get(ROOM)?.seq}` })
    checked.push(...(await check(ctx, d, base, g, !drained)))
    opts.onTrace?.(trace)
    const f = finish(seed, format, nClients, checked, trace, events, known, ctx.hub, opts.base)
    if (f && ctx.errors.length) f.also.push(...ctx.errors.slice(0, 3).map((e) => `console.error: ${e}`))
    if (f && opts.wide) f.wide = true
    return f
  } catch (e) {
    return { seed, format, kind: 'crash', message: (e as Error).stack ?? String(e), also: [], trace, events, clients: nClients, known: [...known], hubLog: [], ...(opts.base ? { base: opts.base } : {}), ...(opts.wide ? { wide: true } : {}) }
  } finally {
    restore()
    teardown(ctx)
  }
}

/** runs a recorded list of events (what `shrink` calls), then drains and checks */
export async function runTrace(format: Format, events: Ev[], nClients: number, seed = 0, onTrace?: (trace: string[]) => void, known: ReadonlySet<KnownBug> = new Set(), variant?: string): Promise<Failure | null> {
  const { d, base, ctx, g } = await setup(format, nClients, known, seed, variant)
  const restore = captureErrors(ctx)
  const trace: string[] = []
  try {
    for (const ev of events) {
      if (ev.k === 'act') {
        if (!ctx.reps[ev.who]) return null
        track(g, ev.who, ev.a)
      }
      await exec(ctx, d, ev, trace, g)
    }
    const drained = await drain(ctx, trace)
    await Promise.race([Promise.all(ctx.reps.flatMap((r) => r.running)), tick().then(tick)])
    const checked: Checked[] = []
    if (!drained) checked.push({ kind: 'stuck', message: 'no quiescence' })
    checked.push(...(await check(ctx, d, base, g, !drained)))
    onTrace?.(trace)
    return finish(seed, format, nClients, checked, trace, events, known, ctx.hub, variant)
  } catch (e) {
    return { seed, format, kind: 'crash', message: (e as Error).stack ?? String(e), also: [], trace, events, clients: nClients, known: [...known], hubLog: [], ...(variant ? { base: variant } : {}) }
  } finally {
    restore()
    teardown(ctx)
  }
}

/**
 * Runs a scripted list of events and returns the document of replica 0 after the drain, as parts (for scenarios whose
 * expected result is another script: "A, then B, then undo of A" must give what "B" alone gives).
 */
export async function replayDoc(format: Format, events: Ev[], nClients: number): Promise<{ doc: Map<string, string>; failure: Failure | null }> {
  const { d, base, ctx, g } = await setup(format, nClients, new Set(), 0)
  const restore = captureErrors(ctx)
  const trace: string[] = []
  try {
    for (const ev of events) {
      if (ev.k === 'act') track(g, ev.who, ev.a)
      await exec(ctx, d, ev, trace, g)
    }
    await drain(ctx, trace)
    await Promise.race([Promise.all(ctx.reps.flatMap((r) => r.running)), tick().then(tick)])
    const failure = finish(0, format, nClients, await check(ctx, d, base, g, false), trace, events)
    return { doc: await saveParts(ctx.reps[0].client, d), failure }
  } finally {
    restore()
    teardown(ctx)
  }
}

// ------------------------------------------------------------------------------------------------ shrinking

/**
 * Delta debugging (ddmin) over the events of a failing run: removes chunks while a run still breaks the same invariant
 * (`kind`). Deliveries and drops are events too, so the schedule shrinks along with the actions. A run takes a few
 * hundred ms: `budget` bounds the reruns.
 */
export async function shrink(f: Failure, budget = 120): Promise<Failure> {
  let best = f
  let events = f.events
  let runs = 0
  const still = async (evs: Ev[]) => {
    if (runs++ >= budget) return null
    const r = await runTrace(f.format, evs, f.clients, f.seed, undefined, new Set(f.known), f.base)
    if (r && f.wide) r.wide = true
    return r && r.kind === f.kind ? r : null
  }
  let n = 2
  while (events.length >= 2 && runs < budget) {
    const size = Math.ceil(events.length / n)
    let reduced = false
    for (let i = 0; i < events.length; i += size) {
      const cand = [...events.slice(0, i), ...events.slice(i + size)]
      const r = cand.length ? await still(cand) : null
      if (r) {
        best = r
        events = cand
        n = Math.max(n - 1, 2)
        reduced = true
        break
      }
    }
    if (!reduced) {
      if (size <= 1) break
      n = Math.min(events.length, n * 2)
    }
  }
  return best
}

/** a readable report of a failure */
export function formatFailure(f: Failure): string {
  const lines = [`FUZZ FAILURE  format=${f.format} seed=${f.seed} clients=${f.clients} invariant=${f.kind}`, `  ${f.message}`]
  if (f.part) lines.push(`  first differing part: ${f.part}`, `    ${f.diff}`)
  for (const a of f.also) lines.push(`  also: ${a}`)
  lines.push(`  trace (${f.events.length} events):`, ...f.trace.map((l) => '    ' + l))
  if (process.env.FUZZ_HUBLOG && f.hubLog.length) lines.push('  hub log:', ...f.hubLog.map((l) => '    ' + l))
  const snaps = (f.events.some((e) => e.k === 'snap') ? 'FUZZ_SNAPS=1 ' : '') + (f.events.some((e) => e.k === 'save') ? 'FUZZ_SAVES=1 ' : '')
  const base = (f.base ? `FUZZ_BASE=${f.base} ` : '') + (f.wide ? 'FUZZ_WIDE=1 ' : '')
  lines.push(f.format === 'docx' ? `  rerun: ${snaps}FUZZ_SEED=${f.seed} bun test test/collab-fuzz-docx.test.ts` : `  rerun: ${snaps}${base}FUZZ_FORMAT=${f.format} FUZZ_SEED=${f.seed} bun test test/collab-fuzz-xlsx-pptx.test.ts`)
  return lines.join('\n')
}

/** FUZZ_KNOWN: "1" / "all" -> every known bug on; "a,b" -> those; empty / "0" -> none */
export function parseKnown(v: string | undefined): boolean | KnownBug[] {
  if (!v || v === '0') return false
  if (v === '1' || v === 'all') return true
  return v.split(',').map((x) => x.trim() as KnownBug).filter((x) => x in KNOWN_BROKEN)
}

export const formats: Format[] = ['xlsx', 'pptx']

/** the document a format's runs start from, and what makes a client that opened it ready (for scripted scenarios on the same files) */
export const baseOf = (f: Format) => drivers[f]!.base()
export const prepareOf = (f: Format, client: DocumentClient) => drivers[f]!.prepare(client)
