/**
 * Tables and snapshots: what a table's parts and its totals row say in a file (as Excel wants it) and what the copies
 * in a room hold are one document. A copy that joins from the snapshot holds what the others hold and saves what they
 * save, then and after what each of them does next.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { SheetOp } from '../src/core/xlsx/types'
import { at, book, rows, unzip, type CellSpec } from './xlsx-builder'
import { problems } from './xlsx-valid'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const rels = (list: [string, string, string][]) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, to]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${to}"/>`).join('')}</Relationships>`
const override = (path: string, type: string) => `<Override PartName="/${path}" ContentType="${CT}.${type}+xml"/>`
const range = (a: string, b = a) => ({ r0: at(a).r, c0: at(a).c, r1: at(b).r, c1: at(b).c })
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

type Copy = { client: DocumentClient; collab: Collab }
type Step = (c: Copy) => Promise<unknown>
/** what Ann and Bob do at the same moment, or Ann alone */
type First = Step | [Step, Step]
const set = (ref: string, input: string, sheet = 0): Step => (c) => c.client.call('xlsx.set', sheet, [{ ...at(ref), input }], { grow: true })
const op = (o: SheetOp, sheet = 0): Step => (c) => c.client.call('xlsx.sheetOp', sheet, o)
const insertCols = (at: number, n = 1) => op({ op: 'insertCols', at, n })
const deleteCols = (at: number, n = 1) => op({ op: 'deleteCols', at, n })
const insertRow = (at: number) => op({ op: 'insertRows', at, n: 1 })
const duplicate: Step = (c) => c.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
const cut = (area: string, ref: string, to = 0, from = 0): Step => async (c) => {
  const [a, b] = area.split(':')
  const g = range(a, b)
  const { r, c: col } = at(ref)
  const clip = await c.client.call('xlsx.copy', from, g, true)
  await c.client.call('xlsx.sheetOp', to, { op: 'paste', range: { r0: r, c0: col, r1: r + g.r1 - g.r0, c1: col + g.c1 - g.c0 }, cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true })
}
const undo: Step = (c) => c.client.call('xlsx.undo')
const redo: Step = (c) => c.client.call('xlsx.redo')

async function join(hub: CollabHub, name: string, src: Blob, base = 0): Promise<Copy> {
  const client = await DocumentClient.open(src, { worker: false })
  for (const s of client.info.xlsx!.sheets) await client.call('xlsx.load', s.index)
  return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name }, base }) }
}

async function settle(cs: Copy[]) {
  for (let i = 0; i < 1000; i++) {
    await sleep(2)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle: ' + cs.map((c) => `${c.collab.status} ${c.collab.session.error ?? ''}`).join(', '))
}

/** the room's snapshot as a server takes it (from its snapshot before, when it has one), and the file to join it from */
async function snapshot(hub: CollabHub, upload: Blob, last?: { snap: Snapshot; file: Blob }) {
  const server = await DocumentClient.open(last?.file ?? upload, { worker: false })
  const snap = decode<Snapshot>(encode(await compact(server, { ...(last ? { from: last.snap } : {}), batches: hub.rooms.get('r')!.log })))
  const file = await server.call('save')
  server.destroy()
  expect(hub.snapshot('r', snap)).toBe(true)
  return { snap, file }
}

/** the parts of the file, as text; Excel opens it */
async function parts(file: Blob): Promise<Record<string, string>> {
  expect(await problems(file)).toEqual([])
  const out = await unzip(file)
  return Object.fromEntries(await Promise.all(out.paths.map(async (p) => [p, await out.text(p)] as const)))
}

/** the copies hold one document: the hub would tell them apart by their fingerprints, and they save the same file */
async function same(cs: Copy[], when: string) {
  const digests = await Promise.all(cs.map((c) => c.client.direct('collab.digest')))
  expect([when, new Set(digests).size]).toEqual([when, 1])
  const files = await Promise.all(cs.map(async (c) => parts(await c.client.call('save'))))
  for (const f of files.slice(1)) expect(f).toEqual(files[0])
  return files[0]
}

/**
 * Ann does `before` (a pair: she the first and Bob the second, at once) with Bob in the room; Cat joins from a snapshot of it, Dan from one a server took of that one.
 * Then each step of `after` is one of the four's (0 to 3), and after each they are the same.
 */
async function room(file: Blob, before: First[], after: [number, string, Step][] = []): Promise<Copy[]> {
  const hub = new CollabHub()
  const cs = [await join(hub, 'Ann', file), await join(hub, 'Bob', file)]
  await settle(cs)
  for (const step of before) {
    await (Array.isArray(step) ? Promise.all(step.map((one, i) => one(cs[i]))) : step(cs[0]))
    if (Array.isArray(step)) await settle(cs)
  }
  await settle(cs)
  const first = await snapshot(hub, file)
  cs.push(await join(hub, 'Cat', first.file, first.snap.seq))
  await settle(cs)
  await same(cs, 'joined')
  const second = await snapshot(hub, file, first)
  expect(await parts(second.file)).toEqual(await parts(first.file))
  cs.push(await join(hub, 'Dan', second.file, second.snap.seq))
  await settle(cs)
  await same(cs, 'joined from the second')
  for (const [who, what, step] of after) {
    await step(cs[who])
    await settle(cs)
    await same(cs, what)
  }
  return cs
}

describe('a value in a totals row (#1518)', () => {
  /** two rows of data and a totals row, `last` its cells; the table says nothing of the total of Hours but `hours` */
  const make = (last: (CellSpec | null)[] = ['Total'], hours = '', pr?: string) =>
    book({
      ...(pr ? { pr } : {}),
      // (a date the file has as one)
      sheets: [{ name: 'S', rows: rows([['Who', 'Hours', 'Pay'], ['Ann', 1, 10], ['Bob', 2, 20], last]).replace(/ t="inlineStr"><is><t>(\d{4}-\d\d-\d\d)<\/t><\/is>/g, ' t="d"><v>$1</v>'), tail: '<tableParts count="1"><tablePart r:id="t"/></tableParts>' }],
      types: override('xl/tables/table1.xml', 'table'),
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': rels([['t', 'table', '../tables/table1.xml']]),
        'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="Pay" displayName="Pay" ref="A1:C4" totalsRowCount="1"><autoFilter ref="A1:C3"/><tableColumns count="3"><tableColumn id="1" name="Who" totalsRowLabel="Total"/><tableColumn id="2" name="Hours"${hours}/><tableColumn id="3" name="Pay"/></tableColumns></table>`,
      },
    })
  const more: [number, string, Step][] = [
    [2, 'filled to the right', op({ op: 'fill', range: range('B4', 'C4'), dir: 'right' })],
    [1, 'filled down, past the table', op({ op: 'fill', range: range('B4', 'B6'), dir: 'down' })],
    [3, 'read by a formula', set('F1', '=B4')],
    [2, 'a row inserted above', insertRow(2)],
    [0, 'what was done first taken back', undo],
    [0, 'and done again', redo],
    [1, 'the sheet copied', duplicate],
    [2, 'the copy edited', set('A2', 'Zed', 1)],
    [2, 'the rows sorted', op({ op: 'sort', range: range('A2', 'C4'), col: 1, desc: true })],
    [3, 'another value', set('B5', '7')],
    [2, 'a formula over it', set('B5', '=7')],
    [2, 'the totals row deleted', op({ op: 'deleteRows', at: 4, n: 1 })],
  ]

  test.each([
    ['a number', '32'],
    ['a very large number', '1E+25'],
    ['a number larger than a formula may say', '1.5E+308'],
    ['one smaller', '-3E-310'],
    ['a formula that has several values', '=B2:C2'],
    ['a date', '2027-01-02'],
    ['a percentage', '10%'],
    ['TRUE', 'TRUE'],
    ['an error', '#N/A'],
    ['a formula that is a number', '=32'],
    ['a text', 'none'],
  ])('%s', async (_, input) => {
    const cs = await room(await make(), [set('B4', input)])
    const cells = await Promise.all(cs.map((c) => c.client.call('xlsx.cell', 0, 3, 1)))
    for (const c of cells.slice(1)) expect(c).toEqual(cells[0])
    expect(cells[0]?.formula).toBe(input[0] === '=' ? input : undefined)
  }, 30000)

  test('what each does after it', async () => {
    await room(await make(), [set('B4', '32')], more)
    await room(await make(), [set('B4', '=32')], more)
  }, 60000)

  test('a value over a total, and one filled into the row', async () => {
    const sum = () => make(['Total', { f: 'SUBTOTAL(109,Pay[Hours])', v: 3 }], ' totalsRowFunction="sum"')
    await room(await sum(), [set('B4', '5')], more)
    await room(await sum(), [op({ op: 'fill', range: range('B3', 'B4'), dir: 'down' })], more)
  }, 60000)

  test('a table whose cells went elsewhere, cut on to another sheet or another place: its columns say no total', async () => {
    const all = 'A1:C4'
    const add: Step = (c) => c.client.call('xlsx.bookOp', { op: 'add', name: 'T' })
    // (Bob takes his cut back as Ann cuts the cells away from where it put them)
    const before: First[] = [add, [set('H9', '1'), cut(all, 'A2')], [cut('A2:C5', 'B10'), undo]]
    for (const [ref, to] of [['A1', 1], ['H1', 0]] as const) {
      const cs = await room(await make(['Total', { f: 'SUBTOTAL(109,Pay[Hours])', v: 3 }], ' totalsRowFunction="sum"'), before, [[1, 'cut on', cut(all, ref, to)], [2, 'typed', set('F2', 'x')]])
      expect((await parts(await cs[0].client.call('save')))['xl/tables/table1.xml']).not.toMatch(/totalsRow(?:Label|Function)/)
    }
  }, 60000)

  test('a date of the file as one, counted from 1904 too', async () => {
    for (const pr of [undefined, 'date1904="1"']) await room(await make(['Total', '2027-01-02'], '', pr), [set('F2', 'x')], more)
  }, 60000)
})

describe('a table filled from outside (#1520)', () => {
  const NAMES = ['A', 'B', 'C']
  /** `cells`: what the name of the query's cells says; `formula`: in E1; `lost`: no column of the table is the query's, its one is gone; `more`: sheets */
  const make = (type: 'queryTable' | 'xml', totals = false, { cells = '$A$1:$C$3', formula, lost, more = [] }: { cells?: string; formula?: CellSpec; lost?: boolean; more?: { name: string; rows: string }[] } = {}) =>
    book({
      ...(type === 'queryTable' ? { names: '<definedName name="Q" localSheetId="0" hidden="1">S!' + cells + '</definedName>' } : {}),
      sheets: [{ name: 'S', rows: rows([[...NAMES, ...(formula ? [null, formula] : [])], [1, 2, 3], [4, 5, 6], ...(totals ? [['Total', { f: 'SUBTOTAL(109,Data[B])', v: 7 }]] : [])]), tail: '<tableParts count="1"><tablePart r:id="t"/></tableParts>' }, ...more],
      types: override('xl/tables/table1.xml', 'table') + (type === 'queryTable' ? override('xl/queryTables/queryTable1.xml', 'queryTable') : ''),
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': rels([['t', 'table', '../tables/table1.xml']]),
        'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="Data" displayName="Data" ref="A1:C${totals ? 4 : 3}" tableType="${type}" ${totals ? 'totalsRowCount="1"' : 'totalsRowShown="0"'}><autoFilter ref="A1:C3"/><tableColumns count="3">${NAMES.map((n, i) => {
          const total = totals ? ['totalsRowLabel="Total"', 'totalsRowFunction="sum"', ''][i] : ''
          return type === 'xml' ? `<tableColumn id="${i + 1}" uniqueName="${n}" name="${n}"><xmlColumnPr mapId="1" xpath="/R/${n}" xmlDataType="double"/></tableColumn>` : `<tableColumn id="${i + 1}" uniqueName="${i + 1}" name="${n}" queryTableFieldId="${i + 1}" ${total}/>`
        }).join('')}</tableColumns></table>`,
        ...(type === 'queryTable'
          ? {
              'xl/tables/_rels/table1.xml.rels': rels([['q', 'queryTable', '../queryTables/queryTable1.xml']]),
              'xl/queryTables/queryTable1.xml': `<queryTable xmlns="${NS}" name="Q" connectionId="1"><queryTableRefresh nextId="4"><queryTableFields count="3">${NAMES.map((n, i) => `<queryTableField id="${i + 1}" name="${n}"${lost ? ' dataBound="0"' : ''} tableColumnId="${i + 1}"/>`).join('')}${lost ? '<queryTableField id="4" name="D" tableColumnId="4"/>' : ''}</queryTableFields></queryTableRefresh></queryTable>`,
            }
          : {}),
      },
    })
  const more: [number, string, Step][] = [
    [2, 'a column inserted', insertCols(1)],
    [0, 'one at the end', insertCols(2)],
    [3, 'one deleted', deleteCols(1)],
    [2, 'two inserted', insertCols(1, 2)],
    [2, 'taken back', undo],
    [2, 'a row inserted', insertRow(2)],
    [2, 'the rows sorted', op({ op: 'sort', range: range('A2', 'A4'), col: 0, desc: true })],
    [2, 'a formula that reads the table', set('H1', '=SUM(Data[])')],
    [0, 'one that reads the cells the query fills', set('H2', '=SUM(S!Q)')],
    [2, 'typed below', set('A5', '9')],
    [0, 'typed beside', set('D2', '9')],
    [1, 'the sheet copied', duplicate],
    [2, 'the first column deleted', deleteCols(0)],
    [3, 'and the next', deleteCols(0)],
  ]
  const beside: [string, Step[]][] = [
    ['a column in the middle', [insertCols(1)]],
    ['a column left at the start', [insertCols(1), deleteCols(0)]],
    ['a column left at the end', [insertCols(2), deleteCols(3)]],
    ['a column deleted, others inserted', [deleteCols(1), insertCols(1), insertCols(1)]],
    ['rows inserted, one above the totals row', [insertRow(3), insertRow(2)]],
  ]

  test.each(beside)('%s', async (_, before) => {
    await room(await make('queryTable'), before, more)
    await room(await make('queryTable', true), before, more)
    await room(await make('xml'), before, more)
  }, 60000)

  /** the cells the query fills as the file names them, and what M1, a formula that reads them, shows in each copy */
  const said = async (cs: Copy[]) => {
    const name = /<definedName name="Q" localSheetId="(\d)"[^>]*>([^<]*)</.exec((await parts(await cs[0].client.call('save')))['xl/workbook.xml'])!
    return [name.slice(1).join(' '), ...new Set(await Promise.all(cs.map(async (c) => (await c.client.call('xlsx.block', 0, 0, 1)).rows[0]?.cells.find((x) => x[0] === 12)?.[1])))]
  }

  test('two cut the table at once to two places', async () => {
    const other = { more: [{ name: 'T', rows: '' }] }
    const sum = [set('M1', '=SUM(S!Q)'), set('M2', '=SUM(T!Q)')]
    for (const totals of [false, true]) {
      const area = totals ? 'A1:C4' : 'A1:C3'
      const last = totals ? 9 : 8
      const after: [number, string, Step][] = [
        [2, 'a formula by one who joined', set('N1', '=ROWS(S!Q)*COLUMNS(S!Q)')],
        [0, 'a row inserted', insertRow(1)],
        [1, 'taken back', undo],
        [3, 'typed', set('M3', '1')],
      ]
      for (const [one, two] of [['H1', 'B10'], ['B10', 'H1'], ['B1', 'H1']]) {
        const cs = await room(await make('queryTable', totals, other), [...sum, [cut(area, one), cut(area, two)]], after)
        expect((await said(cs)).length).toBe(2)
      }
      // to two sheets, and the one who was first takes it back
      for (const [a, b] of [[0, 1], [1, 0], [1, 1]]) {
        const cs = await room(await make('queryTable', totals, other), [...sum, [cut(area, 'H1', a), cut(area, `B${last}`, b)]], [...after, [0, 'taken back', undo], [0, 'made again', redo]])
        expect((await said(cs)).length).toBe(2)
      }
    }
  }, 60000)

  test('a formula that read a name that went shows #NAME? in every copy; one with a name never there keeps the value of the file', async () => {
    const other = { more: [{ name: 'T', rows: '' }], formula: { f: 'SUM(Nowhere)', v: 7 } }
    const shows = async (cs: Copy[]) => [...new Set(await Promise.all(cs.map(async (c) => (await c.client.call('xlsx.block', 0, 0, 2)).rows.flatMap((r) => r?.cells.filter((x) => x[0] === 4 || x[0] === 12).map((x) => x[1]) ?? []).join(' '))))]
    const cs = await room(await make('queryTable', false, other), [set('M1', '=SUM(Q)'), set('M2', '=IFERROR(Q,1)+SUM(Q)'), cut('A1:C3', 'E2', 1)], [[2, 'typed', set('H4', '1')]])
    expect(await shows(cs)).toEqual(['7 #NAME? #NAME?'])
    await undo(cs[0])
    await settle(cs)
    await same(cs, 'taken back')
    expect((await shows(cs))[0]).toStartWith('7 21 ')
  }, 60000)

  test('the table cut again and again, and by one who joined', async () => {
    const other = { more: [{ name: 'T', rows: '' }] }
    await room(await make('queryTable', true, other), [set('M1', '=SUM(S!Q)'), cut('A1:C4', 'E2', 1), set('F5', '32', 1)], [
      [2, 'back to the first sheet', cut('E2:G5', 'A1', 0, 1)],
      [0, 'a column inserted', insertCols(1)],
      [3, 'on the same sheet', cut('A1:D4', 'H3')],
      [1, 'a row above the totals row', insertRow(5)],
      [2, 'to the other again', cut('H3:K7', 'B1', 1)],
      [2, 'taken back', undo],
      [2, 'made again', redo],
      [0, 'typed', set('M3', '1')],
    ])
  }, 60000)

  test('an upload an older version saved: the name of the cells is not that of the data', async () => {
    const cs = await room(await make('queryTable', true, { cells: '$A$1:$C$2', formula: { f: 'SUM(S!Q)', v: 6 } }), [], [[2, 'typed', set('H4', '1')], [0, 'typed again', set('H5', '1')], ...more])
    expect(cs.length).toBe(4)
    const again = await room(await make('queryTable', true, { cells: '$A$1:$C$2' }), [set('M1', '=SUM(S!Q)')], [[2, 'typed', set('H4', '1')]])
    expect(await said(again)).toEqual(['0 S!$A$1:$C$3', '21'])
  }, 60000)

  test('an upload an older version saved: no column is the query’s', async () => {
    const cs = await room(await make('queryTable', false, { lost: true }), [set('H9', 'x')], [[2, 'typed below by one who joined', set('A4', '9')], [0, 'and by one who was there', set('A5', '9')], ...more.slice(0, 4)])
    const table = (await parts(await cs[0].client.call('save')))['xl/tables/table1.xml']
    expect(table).not.toMatch(/tableType|uniqueName|queryTableFieldId/)
  }, 60000)

  test('all of its columns deleted but one made here: a table like others in every copy, that takes in what is typed below it', async () => {
    const gone = [insertCols(1), deleteCols(2, 2), deleteCols(0)]
    for (const type of ['queryTable', 'xml'] as const) {
      const cs = await room(await make(type), gone, [[2, 'typed below by one who joined', set('A4', '9')], [0, 'and by one who was there', set('A5', '9')]])
      const table = (await parts(await cs[0].client.call('save')))['xl/tables/table1.xml']
      expect(table).toContain('ref="A1:A5"')
      expect(table).not.toMatch(/tableType|uniqueName|queryTableFieldId/)
      await room(await make(type), gone, more)
    }
  }, 60000)
})
