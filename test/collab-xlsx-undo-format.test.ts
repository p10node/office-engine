/**
 * In a room, Undo of a format takes back what it had changed of the format and nothing that somebody else gave the same
 * cells, columns or rows since. The measure: the sheet then looks as what the other did alone would have made it,
 * whichever of the two the room took first. `UNDO_SEEDS=500` for more random rooms, `UNDO_FIRST` to start at one.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { getAttr, kidOf, kidsOf, local, parseRaw, rootEl, textContent, type RNode } from '../src/core/raw'
import { DocumentClient } from '../src/core/worker/client'
import type { FmtPatch, SheetOp } from '../src/core/xlsx/types'
import { book, unzip } from './xlsx-builder'
import { problems } from './xlsx-valid'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const R = (ref: string) => {
  const [a, b = a] = ref.split(':').map((x) => ({ c: x.charCodeAt(0) - 65, r: Number(x.slice(1)) - 1 }))
  return { r0: a!.r, c0: a!.c, r1: b!.r, c1: b!.c }
}
const COLS = (a: number, b = a) => ({ r0: 0, c0: a, r1: 1048575, c1: b })
const ROWS = (a: number, b = a) => ({ r0: a - 1, c0: 0, r1: b - 1, c1: 16383 })
type Act = (c: DocumentClient) => Promise<unknown>
const fmt = (range: ReturnType<typeof R>, patch: FmtPatch): Act => (c) => c.call('xlsx.format', 0, range, patch)
const op = (o: SheetOp): Act => (c) => c.call('xlsx.sheetOp', 0, o)

// formats of the file: 1 a bold heading on gray, 2 green italic text with a line around it, 3 a percentage, centred; 4 is as 1 once more
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<fonts count="3"><font><sz val="11"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font><font><b/><sz val="12"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font><font><i/><sz val="11"/><color rgb="FF00AA00"/><name val="Arial"/><family val="2"/></font></fonts>' +
  '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDDDDD"/><bgColor indexed="64"/></patternFill></fill></fills>' +
  '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/>' +
  '<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="center"/></xf><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs></styleSheet>'

/** row 1 is a heading, row 2 of green cells, D a column of percentages, row 5 one with a format of its own; rows 3 and 4 and columns F:G are groups */
const file = () => {
  const row = (r: number, s: (c: number) => number, attrs = '') => `<row r="${r}"${attrs}>${'ABCDE'.split('').map((l, c) => `<c r="${l}${r}"${s(c) ? ` s="${s(c)}"` : ''}><v>${r * 10 + c}</v></c>`).join('')}</row>`
  const own = (c: number) => (c === 3 ? 3 : 0)
  return book({
    styles: STYLES,
    sheets: [{
      name: 'Data',
      head: '<sheetPr><outlinePr summaryBelow="1"/></sheetPr><cols><col min="4" max="4" width="12" style="3" customWidth="1"/><col min="6" max="7" width="9.140625" outlineLevel="1"/></cols>',
      rows: row(1, (c) => (c % 2 ? 4 : 1)) + row(2, () => 2) + row(3, own, ' outlineLevel="1"') + row(4, own, ' outlineLevel="1"') + row(5, () => 1, ' s="1" customFormat="1"') + row(6, own),
    }],
  })
}

/** what the sheet of a saved workbook looks like: its columns, rows and cells, their formats as content. (An empty cell that shows what its place would show without it is none) */
async function looks(client: DocumentClient) {
  const zip = await unzip(await client.call('save'))
  const styles = rootEl(parseRaw(await zip.text('xl/styles.xml')))!
  const entry = (section: string, i: string | undefined) => kidsOf(kidOf(styles, section))[Number(i ?? 0)]!
  const codes = new Map(kidsOf(kidOf(styles, 'numFmts')).map((n) => [getAttr(n, 'numFmtId'), getAttr(n, 'formatCode')]))
  // (attributes in any order, and what says nothing left out)
  const text = (n: RNode): string => [local(n.q), ...[...n.a.matchAll(/\S+="[^"]*"/g)].map((m) => m[0]).sort(), ...kidsOf(n).map((k) => `(${text(k)})`)].join(' ')
  const format = (s: string | undefined) => {
    const x = entry('cellXfs', s)
    const id = getAttr(x, 'numFmtId') ?? '0'
    const parts = [...kidsOf(entry('fonts', getAttr(x, 'fontId'))), ...kidsOf(entry('fills', getAttr(x, 'fillId'))), ...kidsOf(entry('borders', getAttr(x, 'borderId'))).filter((k) => k.a), ...kidsOf(x).filter((k) => k.a.trim())]
    return [codes.get(id) ?? id, ...parts.map(text)].join(', ')
  }
  const sheet = rootEl(parseRaw(await zip.text('xl/worksheets/sheet1.xml')))!
  const said = (n: RNode, ...names: string[]) => names.flatMap((a) => (getAttr(n, a) === undefined ? [] : [`${a}=${getAttr(n, a)}`])).join(' ')
  const none = format('0')
  const out: Record<string, string> = {}
  const cols = new Map<number, string>()
  const put = (key: string, what: string, look: string) => {
    if (what || look !== none) out[key] = [what, look === none ? '' : look].filter(Boolean).join(' ')
  }
  for (const c of kidsOf(kidOf(sheet, 'cols'))) {
    for (let i = Number(getAttr(c, 'min')); i <= Math.min(40, Number(getAttr(c, 'max'))); i++) {
      cols.set(i, format(getAttr(c, 'style')))
      // (the usual width, written or not, is the same)
      put(`column ${i}`, said(c, 'width', 'hidden', 'outlineLevel', 'collapsed').replace(/^width=(\d+(?:\.\d\d?)?)\d* ?/, (_, w) => (w === '9.14' ? '' : `width=${w} `)), cols.get(i)!)
    }
  }
  for (const row of kidsOf(kidOf(sheet, 'sheetData'))) {
    const own = getAttr(row, 'customFormat') === '1' ? format(getAttr(row, 's')) : undefined
    // (that it says it has none counts where that shows: in a place without a cell in a column with a format)
    const bare = own === none && [...cols].some(([i, look]) => look !== none && !kidsOf(row).some((c) => getAttr(c, 'r') === String.fromCharCode(64 + i) + getAttr(row, 'r')))
    put(`row ${getAttr(row, 'r')}`, said(row, 'ht', 'customHeight', 'hidden', 'outlineLevel', 'collapsed') + (bare ? ' no format' : ''), own ?? none)
    for (const c of kidsOf(row)) {
      const ref = getAttr(c, 'r')!
      const look = format(getAttr(c, 's'))
      if (c.c.length) out[ref] = `${textContent(c)}: ${look}`
      else if (look !== (own ?? cols.get(ref.charCodeAt(0) - 64) ?? none)) out[ref] = look
    }
  }
  return out
}

interface Copy {
  client: DocumentClient
  collab: Collab
}

async function join(hub: CollabHub, name: string, src: Blob, latency: number, base = 0): Promise<Copy> {
  const client = await DocumentClient.open(src, { worker: false })
  await client.call('xlsx.load', 0)
  return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => latency), room: 'x', user: { name }, base }) }
}

async function settle(all: Copy[]) {
  for (let i = 0; i < 2000; i++) {
    await sleep(2)
    await Promise.all(all.map((c) => c.collab.session.idle()))
    if (all.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(all.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle: ' + all.map((c) => `${c.collab.status} ${c.collab.session.error ?? ''}`).join(', '))
}

/** every copy holds the same and saves the same bytes; what it looks like */
async function same(all: Copy[]) {
  expect(new Set(await Promise.all(all.map((c) => c.client.direct('collab.digest')))).size).toBe(1)
  const saved = await Promise.all(all.map(async (c) => {
    const zip = await unzip(await c.client.call('save'))
    return Promise.all(zip.paths.filter((p) => p.endsWith('.xml')).sort().map(async (p) => [p, (await zip.text(p)).replace('<calcPr fullCalcOnLoad="1"/>', '')]))
  }))
  for (const s of saved.slice(1)) expect(s).toEqual(saved[0]!)
  return looks(all[0]!.client)
}

/** what the file looks like when one person does this to it */
async function alone(...acts: Act[]) {
  const client = await DocumentClient.open(await file(), { worker: false })
  await client.call('xlsx.load', 0)
  for (const act of acts) await act(client)
  const state = await looks(client)
  client.destroy()
  return state
}

const ORDERS = ['Bob after Ann', 'at the same moment, Ann first', 'at the same moment, Bob first'] as const
type Order = (typeof ORDERS)[number]

/** Ann and Bob in a room, and what each of them did */
async function room(order: Order, ann: Act, bob: Act): Promise<{ hub: CollabHub; a: Copy; b: Copy; all: Copy[]; step: (who: Copy, act: Act) => Promise<Record<string, string>>; close: () => void }> {
  const hub = new CollabHub()
  const src = await file()
  const a = await join(hub, 'Ann', src, order === 'at the same moment, Bob first' ? 15 : 1)
  const b = await join(hub, 'Bob', src, order === 'at the same moment, Ann first' ? 15 : 1)
  const all = [a, b]
  await settle(all)
  if (order === 'Bob after Ann') {
    await ann(a.client)
    await settle(all)
    await bob(b.client)
  } else await Promise.all([ann(a.client), bob(b.client)])
  await settle(all)
  const step = async (who: Copy, act: Act) => {
    await act(who.client)
    await settle(all)
    return same(all)
  }
  return { hub, a, b, all, step, close: () => all.forEach((c) => (c.collab.close(), c.client.destroy())) }
}

const undo: Act = (c) => c.call('xlsx.undo')
const redo: Act = (c) => c.call('xlsx.redo')
const YELLOW = { fill: '#ffff00' }
const MONEY = { numFmt: '"$"#,##0.00' }

/** what Ann does, and Bob to the same cells */
const CASES: [string, Act, Act][] = [
  ['cells italic; some of them yellow', fmt(R('A2:C4'), { i: true }), fmt(R('B2:B3'), YELLOW)],
  ['cells bold; a currency', fmt(R('A1:E6'), { b: true }), fmt(R('A1:E6'), MONEY)],
  ['a currency; bold, red, 20 points', fmt(R('A1:E6'), MONEY), fmt(R('B1:D6'), { b: true, color: '#ff0000', sz: 20 })],
  ['another font in blue; struck out, underlined', fmt(R('A1:E3'), { font: 'Georgia', color: '#0000ff' }), fmt(R('A2:E4'), { strike: true, u: true })],
  ['empty cells yellow; bold, and then typed in', fmt(R('H8:I9'), YELLOW), async (c) => { await fmt(R('I9:J9'), { b: true })(c); await c.call('xlsx.set', 0, [{ r: 8, c: 8, input: 'x' }]) }],
  ['centred, wrapped; turned, at the top', fmt(R('A1:E6'), { align: 'center', wrap: true }), fmt(R('A1:E6'), { rotate: 45, valign: 'top' })],
  ['unlocked; hidden formulas', fmt(R('A1:E3'), { locked: false }), fmt(R('A1:E3'), { hidden: true })],
  ['a red outline; a line between all rows, in the same cells', fmt(R('B2:D4'), { border: 'outer', borderColor: '#ff0000' }), fmt(R('B2:D4'), { lines: { insideH: { style: 'dashed', color: '#0000ff' } } })],
  ['lines around the cells; the cells beside them yellow', fmt(R('B3:C4'), { border: 'all' }), fmt(R('A2:D5'), YELLOW)],
  ['formats cleared; struck out', fmt(R('A1:E6'), { clear: true }), fmt(R('A1:C6'), { strike: true })],
  ['columns italic; one of them yellow', fmt(COLS(0, 3), { i: true }), fmt(COLS(1), YELLOW)],
  ['columns yellow; cells in them bold, a row struck out', fmt(COLS(1, 3), YELLOW), async (c) => { await fmt(R('B2:C6'), { b: true })(c); await fmt(ROWS(3), { strike: true })(c) }],
  ['rows italic; one of them yellow', fmt(ROWS(2, 5), { i: true }), fmt(ROWS(5), YELLOW)],
  ['a row of its own format cleared; struck out', fmt(ROWS(5), { clear: true }), fmt(ROWS(4, 5), { strike: true })],
  ['columns hidden; yellow', op({ op: 'hideCols', a: 0, b: 2, hidden: true }), fmt(COLS(1, 3), YELLOW)],
  ['columns wider; yellow', op({ op: 'colWidth', c0: 1, c1: 4, px: 150 }), fmt(COLS(2, 7), YELLOW)],
  ['columns yellow; wider', fmt(COLS(1, 4), YELLOW), op({ op: 'colWidth', c0: 2, c1: 7, px: 150 })],
  ['rows hidden; yellow', op({ op: 'hideRows', a: 1, b: 4, hidden: true }), fmt(ROWS(3, 6), YELLOW)],
  ['rows higher; yellow', op({ op: 'rowHeight', r0: 1, r1: 4, px: 50 }), fmt(ROWS(3, 6), YELLOW)],
  ['rows yellow; higher, one hidden', fmt(ROWS(2, 5), YELLOW), async (c) => { await op({ op: 'rowHeight', r0: 2, r1: 6, px: 50 })(c); await op({ op: 'hideRows', a: 3, b: 3, hidden: true })(c) }],
  ['a group of rows shut; yellow', op({ op: 'outline', axis: 'rows', hide: [[2, 3]], show: [], marks: [[4, true]] }), fmt(ROWS(3, 5), YELLOW)],
]

describe('a shared undo of a format leaves what others gave the same cells since', () => {
  for (const [name, ann, bob] of CASES) {
    test(name, async () => {
      const bobs = await alone(bob)
      const both = await alone(ann, bob)
      for (const order of ORDERS) {
        const { a, b, step, close } = await room(order, ann, bob)
        expect([order, await step(a, undo)]).toEqual([order, bobs])
        // (made again and taken back once more; then Bob's too, in as many steps as he made)
        await step(a, redo)
        if (order === 'Bob after Ann') expect(await looks(a.client)).toEqual(both)
        expect(await step(a, undo)).toEqual(bobs)
        for (let i = 0; i < 2; i++) await step(b, undo)
        expect(await looks(a.client)).toEqual(await alone())
        close()
      }
    })
  }
})

describe('what is of the format, and what of it somebody else made theirs', () => {
  /** Ann, then Bob; Ann takes hers back, and the sheet looks as `left` makes it */
  const after = (name: string, ann: Act, bob: Act, ...left: Act[]) =>
    test(name, async () => {
      const { a, step, close } = await room('Bob after Ann', ann, bob)
      const both = await looks(a.client)
      expect(await step(a, undo)).toEqual(await alone(...left))
      expect(await step(a, redo)).toEqual(both)
      close()
    })
  const g = R('A1:D6')
  after('a part both set stays as it was set last, the rest goes', fmt(g, { b: true, fill: '#ff0000', sz: 20 }), fmt(R('B1:C6'), YELLOW), fmt(R('B1:C6'), YELLOW))
  after('one side of a border is a part of it', fmt(g, { border: 'all' }), fmt(R('B6:C6'), { lines: { bottom: { style: 'thick', color: '#00ff00' } } }), fmt(R('B6:C6'), { lines: { bottom: { style: 'thick', color: '#00ff00' } } }))
  after('a font is its name and all that goes with the name', fmt(g, { font: 'Georgia', i: true }), fmt(R('B1:C6'), { font: 'Verdana' }), fmt(R('B1:C6'), { font: 'Verdana' }))
  after('cells cleared of their formats stay so', fmt(R('A1:D2'), { b: true, fill: '#ff0000' }), fmt(R('B1:C2'), { clear: true }), fmt(R('B1:C2'), { clear: true }))
  after('the width both gave a column stays as it was given last, and what else of it is theirs', op({ op: 'colWidth', c0: 0, c1: 4, px: 150 }), async (c) => { await op({ op: 'colWidth', c0: 1, c1: 1, px: 60 })(c); await fmt(COLS(1, 2), YELLOW)(c) }, op({ op: 'colWidth', c0: 1, c1: 1, px: 60 }), fmt(COLS(1, 2), YELLOW))
  after('so does the height of a row', op({ op: 'rowHeight', r0: 0, r1: 4, px: 50 }), async (c) => { await op({ op: 'rowHeight', r0: 2, r1: 2, px: 30 })(c); await fmt(ROWS(3, 4), YELLOW)(c) }, op({ op: 'rowHeight', r0: 2, r1: 2, px: 30 }), fmt(ROWS(3, 4), YELLOW))
})

describe('empty cells, and rows as high as what they hold', () => {
  const nothing = fmt(R('A1:A1'), { i: true })
  const rows: [string, Act, Act, Act[]][] = [
    // (D is a column of percentages: a row given a format makes D9)
    ['where a row and a column cross, the format of the column comes back', fmt(ROWS(9), YELLOW), fmt(R('D9'), { b: true }), [fmt(R('D9'), { b: true })]],
    ['a cell cleared of its format has it again in a column that somebody colored', async (c) => { await fmt(R('H9'), { b: true })(c); await fmt(R('H9'), { clear: true })(c) }, fmt(COLS(7), YELLOW), [fmt(R('H9'), { b: true }), fmt(COLS(7), YELLOW)]],
  ]
  for (const [line, g, h] of [['column', COLS(7), COLS(8)], ['row', ROWS(9), ROWS(10)]] as const) {
    const white: Act = async (c) => { await fmt(g, YELLOW)(c); await fmt(R('H9'), { clear: true })(c) }
    rows.push([`a cell without a format in a yellow ${line} stays so when a format painted over the ${line} is taken back`, async (c) => { await white(c); await fmt(g, { block: await c.call('xlsx.formats', 0, h) })(c) }, nothing, [white, nothing]])
  }
  for (const [name, ann, bob, left] of rows)
    test(name, async () => {
      const { a, step, close } = await room('Bob after Ann', ann, bob)
      const both = await looks(a.client)
      expect(await step(a, undo)).toEqual(await alone(...left))
      expect(await step(a, redo)).toEqual(both)
      expect(await step(a, undo)).toEqual(await alone(...left))
      close()
    })

  test('a height measured for what a row held does not come back under a larger text of somebody else', async () => {
    const src = await book({ sheets: [{ name: 'Data', rows: '<row r="1" ht="15"><c r="A1"><v>1</v></c></row>' }] })
    const hub = new CollabHub()
    const all = [await join(hub, 'Ann', src, 1), await join(hub, 'Bob', src, 1)]
    await settle(all)
    const height = async () => /<row r="1"[^>]*>/.exec(await (await unzip(await all[0]!.client.call('save'))).text('xl/worksheets/sheet1.xml'))![0]
    const steps: [number, Act, string][] = [[0, fmt(R('A1'), { sz: 20 }), '<row r="1">'], [0, undo, '<row r="1" ht="15">'], [0, redo, '<row r="1">'], [1, fmt(R('A1'), { sz: 36 }), '<row r="1">'], [0, undo, '<row r="1">']]
    for (const [who, act, is] of steps) {
      await act(all[who]!.client)
      await settle(all)
      expect(await height()).toBe(is)
    }
    all.forEach((c) => (c.collab.close(), c.client.destroy()))
  })
})

describe('those who come later', () => {
  /** one who joins from a snapshot of the room as it is */
  const fromSnapshot = async (hub: CollabHub): Promise<Copy> => {
    const server = await DocumentClient.open(await file(), { worker: false })
    const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('x')!.log })))
    expect(hub.snapshot('x', snap)).toBe(true)
    const copy = await join(hub, 'Di', await server.call('save'), 1, snap.seq)
    server.destroy()
    return copy
  }
  /** (one that read the columns from the file of a snapshot writes their attributes in another order) */
  const alike = async (di: Copy, all: Copy[], state: Record<string, string>) => {
    await settle([...all, di])
    expect(await looks(di.client)).toEqual(state)
    expect(await di.client.direct('collab.digest')).toBe(await all[0]!.client.direct('collab.digest'))
  }
  const leave = (c: Copy) => (c.collab.close(), c.client.destroy())

  test('from the operations or from a snapshot, have the same formats', async () => {
    const { hub, a, all, step, close } = await room('at the same moment, Bob first', async (c) => { await fmt(COLS(1, 3), { i: true, border: 'all' })(c); await fmt(ROWS(3, 5), { sz: 20 })(c) }, async (c) => { await fmt(R('A2:E6'), YELLOW)(c); await fmt(COLS(2, 8), MONEY)(c) })
    await step(a, undo)
    const di = await fromSnapshot(hub)
    all.push(await join(hub, 'Cy', await file(), 1))
    for (const act of [undo, redo, redo, undo, undo]) await alike(di, all, await step(a, act))
    leave(di)
    close()
  })

  // (the saved file has no cell where an empty one says it has no format and none shows)
  for (const [line, g] of [['column', COLS(8)], ['row', ROWS(9)]] as const)
    test(`have the same in an empty cell that was cleared of the format of its ${line}`, async () => {
      const { hub, a, b, all, step, close } = await room('Bob after Ann', fmt(g, { b: true }), fmt(R('I9'), { clear: true }))
      await step(a, undo)
      const di = await fromSnapshot(hub)
      await alike(di, all, await step(a, redo))
      await alike(di, all, await step(b, (c) => c.call('xlsx.set', 0, [{ r: 8, c: 8, input: 'x' }])))
      leave(di)
      close()
    })
})

// What a random format sets: each of the two has kinds of their own, so that nothing of one is the other's by then.
const KINDS: ((n: (k: number) => number) => FmtPatch | 'columns' | 'rows')[] = [
  (n) => ({ b: !!n(3) }), (n) => ({ i: !!n(3) }), () => ({ u: true }), () => ({ strike: true }), (n) => ({ sz: 8 + n(20) }), (n) => ({ color: ['#ff0000', '#0000ff'][n(2)] }), (n) => ({ font: ['Georgia', 'Verdana'][n(2)] }),
  (n) => ({ fill: ['#ffff00', '#00ffff', '#ff00ff', null][n(4)] }), (n) => ({ numFmt: ['0.00', '0%', 'General'][n(3)] }), (n) => ({ align: (['left', 'center', null] as const)[n(3)] }), (n) => ({ rotate: [45, 255, null][n(3)] }), (n) => ({ locked: !n(3) }),
  (n) => (n(2) ? { border: (['all', 'outer', 'none'] as const)[n(3)], borderColor: '#ff0000' } : { lines: { insideH: { style: 'dashed', color: '#0000ff' }, left: null } }),
  () => 'columns', () => 'rows',
]

function random(seed: number) {
  let s = (seed * 7919) | 0
  return (k: number) => {
    s = (s + 0x6d2b79f5) | 0
    let t = Math.imul(s ^ (s >>> 15), 1 | s)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return Math.floor((((t ^ (t >>> 14)) >>> 0) / 4294967296) * k)
  }
}

/** a format of some cells, whole columns or whole rows, or their size, or whether they show */
function some(n: (k: number) => number, patch: FmtPatch | 'columns' | 'rows'): [string, Act] {
  const [c0, r0] = [n(5), n(6)]
  const [c1, r1] = [Math.min(4, c0 + n(3)), Math.min(5, r0 + n(3))]
  if (patch === 'columns') return n(2) ? [`columns ${c0}-${c1} wider`, op({ op: 'colWidth', c0, c1, px: 50 + n(200) })] : [`columns ${c0}-${c1} hidden`, op({ op: 'hideCols', a: c0, b: c1, hidden: !!n(3) })]
  if (patch === 'rows') return n(2) ? [`rows ${r0}-${r1} higher`, op({ op: 'rowHeight', r0, r1, px: 20 + n(60) })] : [`rows ${r0}-${r1} hidden`, op({ op: 'hideRows', a: r0, b: r1, hidden: !!n(3) })]
  const where = n(4)
  return [`${JSON.stringify(patch)} on ${['columns', 'rows', 'cells'][Math.min(2, where)]} ${r0},${c0}-${r1},${c1}`, fmt(!where ? COLS(c0, c1) : where === 1 ? ROWS(r0 + 1, r1 + 1) : { r0, c0, r1, c1 }, patch)]
}

const [FIRST, SEEDS] = [Number(process.env.UNDO_FIRST ?? 1), Number(process.env.UNDO_SEEDS ?? 8)]
for (let seed = FIRST; seed < FIRST + SEEDS; seed++)
  test(`two people who format at random, and one takes all of theirs back (seed ${seed})`, async () => {
    const n = random(seed)
    const kinds = KINDS.map((kind) => ({ kind, at: n(1000) })).sort((x, y) => x.at - y.at)
    const acts = [0, 1].map((who) => Array.from({ length: 3 }, () => some(n, kinds.filter((_, i) => i % 2 === who)[n(7)]!.kind(n))))
    const names = acts.map((list) => list.map(([name]) => name))
    const each = (list: [string, Act][]): Act => async (c) => { for (const [, act] of list) await act(c) }
    const { a, step, close } = await room(ORDERS[seed % 3]!, each(acts[0]!), each(acts[1]!))
    const all = (act: Act): Act => async (c) => { for (let i = 0; i < 3; i++) await act(c) }
    const [both, bobs] = [await looks(a.client), await alone(each(acts[1]!))]
    expect([names, await step(a, all(undo))]).toEqual([names, bobs])
    expect([names, await step(a, all(redo))]).toEqual([names, both])
    expect([names, await step(a, all(undo))]).toEqual([names, bobs])
    expect(await problems(await a.client.call('save'))).toEqual([])
    close()
  })
