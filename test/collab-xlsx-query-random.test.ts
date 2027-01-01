/**
 * Two tables filled by queries, both called `ExternalData_1` as Excel names them, in a room: cut to other sheets while
 * sheets are copied, moved and deleted, and taken back after that. A name of a sheet is told by the place of the sheet,
 * which all of these change. After every step the copies are equal and save one file, where each query has one name, on
 * the sheet its table is on (see `problems`): Excel opens no other. `QUERY_SEEDS=500` for more, `QUERY_FIRST` to start
 * at one.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { BookOp, Range } from '../src/core/xlsx/types'
import { at, book, rows, unzip } from './xlsx-builder'
import { problems } from './xlsx-valid'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const rels = (type: string, target: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r" Type="${REL}/${type}" Target="${target}"/></Relationships>`
const range = (ref: string): Range => {
  const [a, b = a] = ref.split(':').map(at)
  return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
}

/** sheets S and T with such a table each, U with formulas that read the cells of both */
const file = () =>
  book({
    names: ['S', 'T'].map((s, i) => `<definedName name="ExternalData_1" localSheetId="${i}" hidden="1">${s}!$A$1:$B$3</definedName>`).join(''),
    sheets: [
      ...[1, 2].map((n) => ({ name: 'ST'[n - 1], rows: rows([['A', 'B'], [n, 2], [3, 4], ['Total', { f: `SUBTOTAL(109,Data${n}[B])`, v: 6 }]]), tail: '<tableParts count="1"><tablePart r:id="r"/></tableParts>' })),
      { name: 'U', rows: rows([[{ f: 'SUM(S!ExternalData_1)', v: 10 }, { f: 'SUM(T!ExternalData_1)', v: 11 }, { f: 'SUM(Data1[A])', v: 4 }]]) },
    ],
    types: [1, 2].map((n) => `<Override PartName="/xl/tables/table${n}.xml" ContentType="${CT}.table+xml"/><Override PartName="/xl/queryTables/queryTable${n}.xml" ContentType="${CT}.queryTable+xml"/>`).join(''),
    parts: Object.fromEntries(
      [1, 2].flatMap((n) => [
        [`xl/worksheets/_rels/sheet${n}.xml.rels`, rels('table', `../tables/table${n}.xml`)],
        [`xl/tables/_rels/table${n}.xml.rels`, rels('queryTable', `../queryTables/queryTable${n}.xml`)],
        [`xl/tables/table${n}.xml`, `<table xmlns="${NS}" id="${n}" name="Data${n}" displayName="Data${n}" ref="A1:B4" tableType="queryTable" totalsRowCount="1"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" uniqueName="1" name="A" queryTableFieldId="1" totalsRowLabel="Total"/><tableColumn id="2" uniqueName="2" name="B" queryTableFieldId="2" totalsRowFunction="sum"/></tableColumns></table>`],
        [`xl/queryTables/queryTable${n}.xml`, `<queryTable xmlns="${NS}" name="ExternalData_1" connectionId="${n}"><queryTableRefresh nextId="3"><queryTableFields count="2"><queryTableField id="1" name="A" tableColumnId="1"/><queryTableField id="2" name="B" tableColumnId="2"/></queryTableFields></queryTableRefresh></queryTable>`],
      ]),
    ),
  })

type Copy = { client: DocumentClient; collab: Collab }
type Step = (c: Copy) => Promise<unknown>

async function join(hub: CollabHub, name: string, src: Blob): Promise<Copy> {
  const client = await DocumentClient.open(src, { worker: false })
  for (const s of client.info.xlsx!.sheets) await client.call('xlsx.load', s.index)
  return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } }) }
}

async function settle(cs: Copy[]) {
  for (let i = 0; i < 2000; i++) {
    await new Promise((r) => setTimeout(r, 1))
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

const saved = async (c: Copy) => {
  const blob = await c.client.call('save')
  const out = await unzip(blob)
  return { blob, parts: Object.fromEntries(await Promise.all(out.paths.map(async (p) => [p, await out.text(p)] as const))) }
}

/** the copies hold one document and save one file, which Excel opens */
async function check(cs: Copy[], done: string[]) {
  const digests = await Promise.all(cs.map((c) => c.client.direct('collab.digest')))
  expect([done, new Set(digests).size]).toEqual([done, 1])
  const files = await Promise.all(cs.map(saved))
  expect([done, await problems(files[0].blob)]).toEqual([done, []])
  for (const f of files.slice(1)) expect([done, f.parts]).toEqual([done, files[0].parts])
  return files[0].parts
}

/** where the workbook has its tables: the place of the sheet, and the cells */
function tables(parts: Record<string, string>) {
  const target = (id: string) => /Target="([^"]*)"/.exec(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`).exec(parts['xl/_rels/workbook.xml.rels'])![0])![1].replace(/^\/?(?:xl\/)?/, 'xl/')
  const sheets = [...parts['xl/workbook.xml'].matchAll(/<sheet [^>]*r:id="([^"]*)"/g)].map((m) => target(m[1]))
  const on = sheets.flatMap((path, sheet) => [...(parts[path.replace('worksheets/', 'worksheets/_rels/') + '.rels'] ?? '').matchAll(/tables\/(table\d+\.xml)/g)].map((m) => ({ sheet, area: range(/ ref="([^"]*)"/.exec(parts[`xl/tables/${m[1]}`])![1]) })))
  return { sheets: sheets.length, on }
}

const cut = (from: number, area: Range, to: number, ref: string): Step => async (c) => {
  const { r, c: col } = at(ref)
  const clip = await c.client.call('xlsx.copy', from, area, true)
  await c.client.call('xlsx.sheetOp', to, { op: 'paste', range: { r0: r, c0: col, r1: r + area.r1 - area.r0, c1: col + area.c1 - area.c0 }, cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: area.r0, c0: area.c0 }, moved: true, clears: true })
}
const sheets = (op: BookOp): Step => (c) => c.client.call('xlsx.bookOp', op)
const undo: Step = (c) => c.client.call('xlsx.undo')
const redo: Step = (c) => c.client.call('xlsx.redo')
const whole = range('A1:B4')

describe('sheets put in, moved or deleted between a cut and its Undo', () => {
  const toT = cut(0, whole, 1, 'H1')
  const toU = cut(1, whole, 2, 'B10')
  /** the names after the last step, by sheet */
  const cases: [string, Step[], string[]][] = [
    ['the sheet copied', [toT, sheets({ op: 'duplicate', index: 0 }), undo], ['S 1', 'T 1']],
    ['another moved to the front', [toT, sheets({ op: 'move', from: 2, to: 0 }), undo], ['S 1', 'T 1']],
    ['made again after that', [toT, sheets({ op: 'move', from: 2, to: 0 }), undo, redo], ['T 1', 'T 2']],
    ['a copy before it, and one moved', [sheets({ op: 'duplicate', index: 1 }), cut(1, whole, 3, 'B10'), sheets({ op: 'move', from: 3, to: 0 }), undo], ['S 1', 'T 1', "'T (2)' 1"]],
    ['one put in at the front', [toU, sheets({ op: 'add', after: -1, name: 'New' }), undo], ['S 1', 'T 1']],
    ['another deleted', [toU, sheets({ op: 'delete', index: 0 }), undo], []],
  ]
  test.each(cases)('%s', async (_, steps, names) => {
    const hub = new CollabHub()
    const src = await file()
    const cs = [await join(hub, 'Ann', src), await join(hub, 'Bob', src)]
    await settle(cs)
    let parts: Record<string, string> = {}
    for (const [i, step] of steps.entries()) {
      await step(cs[0])
      await settle(cs)
      parts = await check(cs, [String(i)])
    }
    const has = [...parts['xl/workbook.xml'].matchAll(/name="ExternalData_(\d)" localSheetId="\d" hidden="1">([^!]*)!/g)].map((m) => `${m[2]} ${m[1]}`)
    if (names.length) expect(has.sort()).toEqual(names.sort())
  })
})

const SEEDS = Number(process.env.QUERY_SEEDS ?? 12)
const FIRST = Number(process.env.QUERY_FIRST ?? 31)

test('cuts, copies, moves and deletions of sheets, Undo and Redo in any order', async () => {
  const src = await file()
  for (let seed = FIRST; seed < FIRST + SEEDS; seed++) {
    let s = seed * 7919 + 13
    const next = (n: number) => Math.floor((s = (s * 1103515245 + 12345) % 2147483648) / 65536) % n
    const hub = new CollabHub()
    const cs = [await join(hub, 'Ann', src), await join(hub, 'Bob', src)]
    await settle(cs)
    const done = [`seed ${seed}`]
    let now = tables(await check(cs, done))
    for (let i = 0; i < 9; i++) {
      // (mostly a cut to another sheet, then something with the sheets, then Undo or Redo, and mostly by one of them)
      const kind = next(5) ? i % 3 : next(3)
      const a = next(now.sheets)
      const other = (a + 1 + next(now.sheets - 1 || 1)) % now.sheets
      const t = now.on[next(now.on.length || 1)]
      let step: Step
      if (kind === 0 && t) {
        const to = next(5) ? (t.sheet + 1 + next(now.sheets - 1 || 1)) % now.sheets : t.sheet
        const ref = ['H1', 'B10', 'H10', 'A1'][next(4)]
        done.push(`cut the table of ${t.sheet} to ${to}!${ref}`)
        step = cut(t.sheet, t.area, to, ref)
      } else if (kind < 2) {
        const op = (['duplicate', 'duplicate', 'move', 'move', 'delete'] as const)[next(5)]
        done.push(op === 'move' ? `move ${a} to ${other}` : `${op} ${a}`)
        step = sheets(op === 'move' ? { op, from: a, to: other } : { op, index: a })
      } else {
        const back = next(4) > 0
        done.push(back ? 'undo' : 'redo')
        step = back ? undo : redo
      }
      // (a table over another, the last sheet deleted: refused, and nothing is done)
      await step(cs[next(4) ? 0 : 1]).catch(() => done.push('(refused)'))
      await settle(cs)
      now = tables(await check(cs, done))
    }
    for (const c of cs) c.collab.close()
  }
}, 60000)
