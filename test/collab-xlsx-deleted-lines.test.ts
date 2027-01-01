/**
 * Cells pasted over rows or columns that somebody else deletes at the same moment: whichever of the two the room takes
 * first, what is lost is what was pasted into the deleted ones, and the document is the one that somebody gets who
 * pastes first and deletes then. `LINE_SEEDS=500` for more random rooms, `LINE_FIRST` to start at one.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { transformX, type XOp } from '../src/collab/xlsx-ops'
import { DocumentClient } from '../src/core/worker/client'
import type { SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { book, cell, rows, unzip } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const R = (ref: string) => {
  const [a, b = a] = Array.from(ref.matchAll(/([A-Z]+)(\d+)/g), ([, col, row]) => ({ c: [...col!].reduce((n, l) => n * 26 + l.charCodeAt(0) - 64, 0) - 1, r: Number(row) - 1 }))
  return { r0: a!.r, c0: a!.c, r1: b!.r, c1: b!.c }
}
/** what somebody does; `before`: what they did already when all do theirs at the same moment */
type Act = ((c: DocumentClient) => Promise<unknown>) & { before?: (c: DocumentClient) => Promise<unknown> }
const op = (o: SheetOp, sheet = 0): Act => (c) => c.call('xlsx.sheetOp', sheet, o)
const gone = (kind: 'deleteRows' | 'deleteCols' | 'insertRows' | 'insertCols', at: number, n = 1, sheet = 0) => op({ op: kind, at, n }, sheet)
const paste = (from: string, to: string, cut: boolean): Act => {
  const clips = new WeakMap<DocumentClient, XlsxClip>()
  const before = async (c: DocumentClient) => clips.set(c, await c.call('xlsx.copy', 0, R(from), cut))
  return Object.assign(async (c: DocumentClient) => {
    if (!clips.has(c)) await before(c)
    const clip = clips.get(c)!
    const [g, d] = [clip.range, R(to)]
    await c.call('xlsx.sheetOp', 0, { op: 'paste', range: { ...d, r1: d.r0 + g.r1 - g.r0, c1: d.c0 + g.c1 - g.c0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, ...(clip.size ? { size: clip.size } : {}), ...(cut ? { moved: true, clears: true } : {}) } as SheetOp)
  }, { before })
}

/** what a saved workbook says: the cells of its sheets, its names, rules, links and merged cells */
async function said(client: DocumentClient) {
  const zip = await unzip(await client.call('save'))
  const out: Record<string, string> = {}
  for (const path of zip.paths.filter((n) => /^xl\/worksheets\/[^/]*\.xml$/.test(n)).sort()) {
    const xml = await zip.text(path)
    const sheet = path.replace(/^.*sheet(\d+)\.xml$/, '$1!')
    for (const [, ref, body] of xml.matchAll(/<c r="([A-Z]+\d+)"[^>]*?>(.*?)<\/c>/g)) {
      const f = /<f[^>]*>([^<]*)<\/f>/.exec(body!)?.[1]
      const v = f !== undefined ? '=' + f : (/<(?:t|v)[^>]*>([^<]*)</.exec(body!)?.[1] ?? '')
      if (v) out[sheet + ref] = v
    }
    for (const [x, tag] of xml.matchAll(/<(dataValidation|cfRule|hyperlink|mergeCell|conditionalFormatting) [^>]*>(?:<formula1?>[^<]*)?/g)) (out[sheet + tag] ??= ''), (out[sheet + tag] += x.replace(/ (?:r:id|priority|xmlns:r)="[^"]*"/g, '').replace(/="(\w+):\1"/g, '="$1"'))
  }
  for (const [, name, text] of (await zip.text('xl/workbook.xml')).matchAll(/<definedName name="([^"]*)"[^>]*>([^<]*)/g)) out[name!] = text!
  return out
}

/** what one person gets who does all of `acts` */
async function alone(file: Blob, acts: Act[], sheets = 2) {
  const client = await DocumentClient.open(file, { worker: false })
  for (let i = 0; i < sheets; i++) await client.call('xlsx.load', i)
  for (const act of acts) await act(client)
  const state = await said(client)
  client.destroy()
  return state
}

/** what a room gets in which each of `people` does one thing at the same moment, the hub taking them in the order `order` (indexes of `people`); every copy has the same */
async function room(file: Blob, people: Act[], order: number[], then?: Act, sheets = 2) {
  const hub = new CollabHub()
  const all: { client: DocumentClient; collab: ReturnType<typeof startCollab> }[] = []
  for (let i = 0; i < people.length; i++) {
    const client = await DocumentClient.open(file, { worker: false })
    for (let k = 0; k < sheets; k++) await client.call('xlsx.load', k)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1 + order.indexOf(i) * 12), room: 'x', user: { name: `p${i}` } })
    all.push({ client, collab })
  }
  const settle = async () => {
    for (let i = 0; i < 1000; i++) {
      await sleep(3)
      await Promise.all(all.map((c) => c.collab.session.idle()))
      if (all.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(all.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  await settle()
  for (const [i, act] of people.entries()) await act.before?.(all[i]!.client)
  await Promise.all(people.map((act, i) => act(all[i]!.client)))
  await settle()
  if (then) await then(all[0]!.client).then(settle)
  const states = []
  for (const c of all) states.push(await said(c.client))
  for (const s of states.slice(1)) expect(s).toEqual(states[0]!)
  for (const c of all) c.collab.close(), c.client.destroy()
  return states[0]!
}

/** A1:B3 to be pasted over D5:E7, and who reads what */
const spec = (more: Parameters<typeof rows>[0] = []) =>
  book({
    sheets: [
      {
        name: 'One',
        rows: rows([['a1', 1], ['a2', 2], ['a3', { f: 'B1+B2' }], [], ['x5', 5, null, 'd5', 'e5'], ['x6', 6, null, 'd6', 'e6'], ['x7', 7, null, 'd7', 'e7'], ['x8', 8, null, 'd8', 'e8'], [{ f: 'SUM(B1:B3)' }, { f: 'B2' }, { f: 'B3*2' }], ...more]),
        tail: '<conditionalFormatting sqref="A1:A3"><cfRule type="expression" priority="1"><formula>$B1&gt;1</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="custom" sqref="B1:B3"><formula1>B1&gt;0</formula1></dataValidation></dataValidations>',
      },
      { name: 'Two', rows: rows([[{ f: 'One!B1' }, { f: 'SUM(One!B1:B3)' }], [{ f: 'One!B2' }, { f: 'Twos' }]]) },
    ],
    names: '<definedName name="Block">One!$A$1:$B$3</definedName><definedName name="Twos">One!$B$2</definedName>',
  })

describe('cells pasted over rows deleted at the same moment', () => {
  const pasted = (s: Record<string, string>, at = 'D', to = 'E') => [4, 5, 6, 7, 8].map((r) => `${s[`1!${at}${r}`] ?? '-'} ${s[`1!${to}${r}`] ?? '-'}`)
  for (const cut of [false, true]) {
    const what = cut ? 'cut' : 'copied'
    test(`${what} cells lose those of the deleted rows and no other, in either order`, async () => {
      const file = await spec()
      for (const [at, n, want] of [
        [4, 1, ['- -', 'a2 2', 'a3 =#REF!+E5', 'd8 e8', '- -']],
        [5, 1, ['- -', 'a1 1', 'a3 =E5+#REF!', 'd8 e8', '- -']],
        [6, 1, ['- -', 'a1 1', 'a2 2', 'd8 e8', '- -']],
        [3, 2, ['a2 2', 'a3 =#REF!+E4', 'd8 e8', '- -', '- -']],
        [6, 2, ['- -', 'a1 1', 'a2 2', '- -', '- -']],
      ] as [number, number, string[]][]) {
        const acts = [paste('A1:B3', 'D5', cut), gone('deleteRows', at, n)]
        const one = await alone(file, acts)
        expect(pasted(one)).toEqual(want)
        for (const order of [[0, 1], [1, 0]]) expect(await room(file, acts, order)).toEqual(one)
      }
    })
    test(`${what} cells, over columns`, async () => {
      const file = await spec()
      for (const [at, n] of [[3, 1], [4, 1], [2, 2]]) {
        const acts = [paste('A1:B3', 'D5', cut), gone('deleteCols', at!, n)]
        const one = await alone(file, acts)
        for (const order of [[0, 1], [1, 0]]) expect(await room(file, acts, order)).toEqual(one)
      }
    })
  }
  test('of cells cut, what reads them reads them where they went, and a lost one is a deleted one', async () => {
    const file = await spec()
    const acts = [paste('A1:B3', 'D5', true), gone('deleteRows', 5)]
    const s = await room(file, acts, [1, 0])
    expect([s['1!A8'], s['1!B8'], s['1!C8']]).toEqual(['=SUM(E5:E6)', '=#REF!', '=E6*2'])
    expect([s['2!A1'], s['2!B1'], s['2!A2'], s.Block, s.Twos]).toEqual(['=One!E5', '=SUM(One!E5:E6)', '=One!#REF!', 'One!$D$5:$E$6', 'One!#REF!'])
    expect([s['1!conditionalFormatting'], s['1!dataValidation']].join()).toContain('sqref="D5:D6"')
    expect(s['1!dataValidation']).toContain('sqref="E5:E6"')
  })
  test('a rule that goes with cells cut reads what it did beside them, and a range goes on ending at its last cell', async () => {
    const file = await book({
      sheets: [{
        name: 'One',
        rows: rows([...[1, 2, 3, 4].map((v) => [`a${v}`, v, v * 10]), [], [{ f: 'SUM(C1:C4)' }]]),
        tail: '<conditionalFormatting sqref="A1:A4"><cfRule type="expression" priority="1"><formula>$B1&gt;1</formula></cfRule></conditionalFormatting>',
      }],
    })
    const both = async (acts: Act[]) => {
      const one = await alone(file, acts, 1)
      for (const order of [[0, 1], [1, 0]]) expect(await room(file, acts, order, undefined, 1)).toEqual(one)
      return one
    }
    const rule = await both([paste('A1:A4', 'D5', true), gone('deleteRows', 5)])
    expect([rule['1!conditionalFormatting'], rule['1!cfRule']].join()).toMatch(/sqref="D5:D7".*<formula>\$B1&gt;1/)
    expect((await both([paste('C4', 'C9', true), gone('deleteRows', 8)]))['1!A6']).toBe('=SUM(C1:C8)')
  })
  test('pasted beside themselves, cells cut go on as one block without the deleted rows', async () => {
    const file = await spec([[], [{ f: 'COUNTA(D7:E8)' }, null, null, 'd11']])
    // (the last ones: of a block that ends in a row or a column past those the sheet has)
    for (const [cells, to, act] of [['A1:B3', 'D1', gone('deleteRows', 0)], ['A1:B3', 'D1', gone('deleteRows', 1)], ['A1:B3', 'D1', gone('deleteRows', 1, 2)], ['D7:F8', 'D13', gone('deleteCols', 5)], ['D11:D13', 'G11', gone('deleteRows', 12)]] as [string, string, Act][]) {
      const acts = [paste(cells, to, true), act]
      const one = await alone(file, acts)
      for (const order of [[0, 1], [1, 0]]) expect(await room(file, acts, order)).toEqual(one)
    }
  })
  test('empty rows and columns cut with them are theirs too, and whole columns stay whole ones', async () => {
    const reads = ['SUM(One!B5:D5)', 'SUM(One!D5:D7)', 'SUM(One!D5:D14)', 'SUM(One!B1:D1)', 'SUM(One!B:B)', 'SUM(One!B6:B7)'].map((f) => ({ f }))
    const file = await book({ sheets: [{ name: 'One', rows: rows(Array.from({ length: 7 }, (_, r) => [1, 2, 3, 4, 5].map((v) => v * 10 ** (r % 3)))) }, { name: 'Two', rows: rows([reads]) }] })
    for (const [acts, want] of [
      [[paste('D5:D14', 'E5', true), gone('deleteRows', 12, 2)], { 'A1': 'SUM(One!B5:E5)', 'B1': 'SUM(One!E5:E7)', 'C1': 'SUM(One!E5:E12)' }],
      [[paste('D5:H7', 'D9', true), gone('deleteCols', 6, 2)], { 'B1': 'SUM(One!D9:D11)' }],
      [[paste('B1:B1048576', 'A1', true), gone('deleteRows', 30)], { 'D1': 'SUM(One!A1:D1)', 'E1': 'SUM(One!A:A)' }],
      [[paste('B1:B1048576', 'A1', true), gone('deleteRows', 1)], { 'D1': 'SUM(One!A1:D1)', 'E1': 'SUM(One!A:A)' }],
      [[paste('A7:XFD7', 'A9', true), gone('deleteCols', 20)], { 'F1': 'SUM(One!B6:B9)' }],
    ] as [Act[], Record<string, string>][]) {
      const one = await alone(file, acts)
      for (const [ref, f] of Object.entries(want)) expect([ref, one[`2!${ref}`]]).toEqual([ref, `=${f}`])
      for (const order of [[0, 1], [1, 0]]) expect(await room(file, acts, order)).toEqual(one)
    }
  })
  test('a range does not grow over cells it never read where all rows or columns they go to are deleted', async () => {
    const file = await book({ sheets: [{ name: 'One', rows: rows(Array.from({ length: 8 }, (_, r) => Array.from({ length: 8 }, (_, c) => r * 10 + c))) }, { name: 'Two', rows: rows([[{ f: 'SUM(One!A2:B4)' }, { f: 'SUM(One!E3:G4)' }]]) }] })
    for (const [acts, ref, want] of [
      [[paste('B3:C4', 'E1', true), gone('deleteRows', 0, 2)], 'A1', 'SUM(One!A1:B2)'],
      [[paste('G4', 'E7', true), gone('deleteCols', 3, 3)], 'B1', 'SUM(One!D3:D4)'],
    ] as [Act[], string, string][]) {
      const one = await alone(file, acts)
      expect(one[`2!${ref}`]).toBe(`=${want}`)
      for (const order of [[0, 1], [1, 0]]) expect(await room(file, acts, order)).toEqual(one)
    }
  })
  test('with every row of the block deleted nothing is pasted', async () => {
    const file = await spec()
    for (const order of [[0, 1], [1, 0]]) expect(pasted(await room(file, [paste('A1:B3', 'D5', false), gone('deleteRows', 4, 3)], order))).toEqual(['- -', 'd8 e8', '- -', '- -', '- -'])
  })
  test('an Undo of the paste brings back what is left of what was there', async () => {
    const file = await spec()
    for (const cut of [false, true]) expect(await room(file, [paste('A1:B3', 'D5', cut), gone('deleteRows', 5)], [1, 0], (c) => c.call('xlsx.undo'))).toEqual(await alone(file, [gone('deleteRows', 5)]))
  })
  test('an Undo of a cut gives those who read the cells these back, also where all that they went to is deleted', async () => {
    const file = await spec()
    for (const [cells, to, act] of [['B3', 'A1', gone('deleteRows', 0)], ['B3', 'A1', gone('deleteCols', 0)], ['B1:B3', 'D5', gone('deleteRows', 4, 3)]] as [string, string, Act][])
      expect(await room(file, [paste(cells, to, true), act], [1, 0], (c) => c.call('xlsx.undo'))).toEqual(await alone(file, [act]))
  })
})

test('formulas copied read the cells beside where they go, with rows put in or deleted above at the same moment', async () => {
  const file = await spec([[], [1, 2, { f: 'A11+B$1+Two!A1' }], [], [3, 4]])
  for (const act of [gone('insertRows', 0), gone('deleteRows', 3), gone('insertCols', 0), gone('insertRows', 0, 1, 1)]) {
    const acts = [paste('C11', 'C13', false), act]
    const one = await alone(file, acts)
    for (const order of [[0, 1], [1, 0]]) expect(await room(file, acts, order)).toEqual(one)
  }
})

test('an array formula is one over the cells of it that are left', async () => {
  const file = await book({ sheets: [{ name: 'One', rows: `<row r="1"><c r="A1"><f t="array" ref="A1:A3">{1;2;3}*2</f><v>2</v></c></row><row r="2">${cell('A2', 4)}</row><row r="3">${cell('A3', 6)}</row>` }] })
  const op = { t: 'sheet', id: 'b.1', sheet: 's', op: { op: 'paste', range: R('C5:C7'), cells: [[[1, 2, 0, '{1;2;3}*2', null, { array: [3, 1] }]], [[1, 4, 0]], [[1, 6, 0]]], from: { sheet: 's', r0: 0, c0: 0 } } } as XOp
  const next = transformX(op, { t: 'sheet', id: 'a.1', sheet: 's', op: { op: 'deleteRows', at: 5, n: 1 } }) as any
  expect(next.op.cells.map((l: any) => [l[0][1], l[0][5]?.array])).toEqual([[2, [2, 1]], [6, undefined]])
  for (const order of [[0, 1], [1, 0]]) {
    const s = await room(file, [paste('A1:A3', 'C5', false), gone('deleteRows', 5)], order, undefined, 1)
    expect([s['1!C5'], s['1!C6'], s['1!C7'] ?? '']).toEqual(['={1;2;3}*2', '4', ''])
  }
})

describe('a cut whose lines went nowhere (`from.lost`)', () => {
  const cut = (lost: unknown) => ({ t: 'sheet', id: 'b.1', sheet: 's', op: { op: 'paste', range: R('D5:D6'), cells: [[[1, 1, 0]], [[1, 3, 0]]], from: { sheet: 's', r0: 0, c0: 0, name: 'One', lost }, moved: true } }) as XOp
  const typed = (r: number) => ({ t: 'comment', id: 'c.1', cid: 'x', c: { id: 'x', author: { name: 'n' }, time: '', text: 't', at: { sheet: 's', r, c: 0 } } }) as unknown as XOp
  test('takes along the comments of the others, those of the lost ones go', () => {
    const prior = cut({ rows: [[1, 1]], cols: [] })
    expect([0, 1, 2, 3].map((r) => (transformX(typed(r), prior) as any)?.c.at)).toEqual([{ sheet: 's', r: 4, c: 3 }, undefined, { sheet: 's', r: 5, c: 3 }, { sheet: 's', r: 3, c: 0 }])
  })
  test('counts a line deleted twice once, and the lines left from the first again when one went where they were too', () => {
    const del = (at: number, n = 1) => ({ t: 'sheet', id: 'a.1', sheet: 's', name: 'One', op: { op: 'deleteRows', at, n } }) as XOp
    const block = { t: 'sheet', id: 'b.1', sheet: 's', op: { op: 'paste', range: R('D1:D5'), cells: [0, 1, 2, 3, 4].map((v) => [[1, v, 0]]), from: { sheet: 's', r0: 20, c0: 0, name: 'One' }, moved: true } } as XOp
    const twice = transformX(transformX(block, del(1))!, del(1)) as any
    expect([twice.op.cells.map((l: any) => l[0][1]), twice.op.from.lost, twice.op.from.r0]).toEqual([[0, 3, 4], { rows: [[1, 2]], cols: [] }, 18])
    const beside = { ...block, op: { ...(block as any).op, from: { sheet: 's', r0: 0, c0: 0, name: 'One' } } } as XOp
    const closed = transformX(transformX(beside, del(1))!, del(3)) as any
    expect([closed.op.cells.map((l: any) => l[0][1]), closed.op.from, closed.op.moved]).toEqual([[0, 2, 3], { sheet: 's', r0: 0, c0: 0, name: 'One' }, true])
  })
  test('said in another way by a peer, it is a cut like any other', async () => {
    const file = await spec()
    for (const lost of [7, 'x', { rows: 'a' }, { rows: [[2, 1]], cols: [] }, { rows: [[0, 1e12]], cols: [] }, {}]) {
      const said1 = []
      for (let i = 0; i < 2; i++) {
        const client = await DocumentClient.open(file, { worker: false })
        for (const k of [0, 1]) await client.call('xlsx.load', k)
        await client.call('xlsx.sheetOp', 0, { op: 'paste', range: R('D5:E7'), cells: ((await client.call('xlsx.copy', 0, R('A1:B3'), true)) as XlsxClip).cells, from: { sheet: 'xl/worksheets/sheet1.xml', r0: 0, c0: 0, ...(i ? { lost } : {}) }, moved: true, clears: true } as unknown as SheetOp)
        said1.push(await said(client))
        client.destroy()
      }
      expect(said1[1]).toEqual(said1[0]!)
    }
  })
})

describe('cells filled from a row or column deleted at the same moment', () => {
  const file = () => book({ sheets: [{ name: 'One', rows: rows([['x', 'p', 'q'], ['b', 2, 3], ['c', 4, 5], ['d', 6, 7]]) }] })
  const fill = (range: string, dir: 'down' | 'right', skip?: [number, number][]) => ({ op: 'fill', range: R(range), dir, ...(skip ? { skip } : {}) }) as SheetOp
  test('keep what they hold, where the room takes the deletion first', async () => {
    const book1 = await file()
    for (const [act, del, want] of [
      [fill('A1:A4', 'down'), gone('deleteRows', 0), [['x', 'x', 'x'], ['b', 'c', 'd']]],
      [fill('A1:A4', 'down'), gone('deleteRows', 1), [['x', 'x', 'x'], ['x', 'x', 'x']]],
      [fill('A1:B3', 'right'), gone('deleteCols', 0), [['x', 'b', 'c'], ['p', '2', '4']]],
      [fill('B1:C3', 'right'), gone('deleteCols', 0), [['p', '2', '4'], ['p', '2', '4']]],
    ] as [SheetOp, Act, string[][]][]) {
      for (const first of [0, 1]) {
        const s = await room(book1, [op(act), del], first ? [1, 0] : [0, 1], undefined, 1)
        expect([1, 2, 3].map((r) => s[`1!A${r}`])).toEqual(want[first]!)
      }
    }
  })
  test('the first row filled from is the first one that is shown', () => {
    const rest = (at: number, ...skip: [number, number][]) => transformX({ t: 'sheet', id: 'b.1', sheet: 's', op: fill('A2:A9', 'down', skip) }, { t: 'sheet', id: 'a.1', sheet: 's', op: { op: 'deleteRows', at, n: 1 } }) as { op: { range: unknown } } | null
    expect([rest(1)?.op.range, rest(2)?.op.range, rest(1, [1, 2])?.op.range, rest(3, [1, 2])?.op.range]).toEqual([undefined, R('A2:A8'), R('A2:A8'), undefined])
  })
})

describe('whole rows and cells to the end of the sheet, with a column or row put in or deleted at the same moment', () => {
  const [COL, ROW] = [16383, 1048575]
  const bold = (range: ReturnType<typeof R>): Act => (c) => c.call('xlsx.format', 0, range, { b: true })
  /** the sheet as it is saved, the bold cells, rows and columns marked as such */
  async function sheet(c: DocumentClient) {
    const zip = await unzip(await c.call('save'))
    const styles = zip.has('xl/styles.xml') ? await zip.text('xl/styles.xml') : ''
    const fonts = [...styles.matchAll(/<font>.*?<\/font>/gs)].map(([f]) => f.includes('<b/>'))
    const xfs = [...(/<cellXfs.*?<\/cellXfs>/s.exec(styles)?.[0] ?? '').matchAll(/<xf [^>]*fontId="(\d+)"/g)].map((m) => fonts[Number(m[1])])
    return (await zip.text('xl/worksheets/sheet1.xml')).replace(/ (?:s|style)="(\d+)"/g, (_, i) => (xfs[Number(i)] ? ' bold' : ''))
  }
  /** what one person gets who does both, and a room that takes the second first; `then`: in the room alone */
  async function both(acts: [Act, Act], then?: Act) {
    const file = await book({ sheets: [{ name: 'One', rows: rows([['h', 'i', 'j', 'k'], [1, 2, 3, 4], [5, 6, 7, 8], [9]]) }] })
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    for (const act of acts) await act(client)
    const one = await sheet(client)
    client.destroy()
    let xml = ''
    await room(file, acts, [1, 0], async (c) => {
      await then?.(c)
      xml = await sheet(c)
    }, 1)
    if (!then) expect(xml).toBe(one)
    return xml
  }
  test('whole rows formatted are formatted as rows, and Undo takes it back', async () => {
    const two = { ...R('A2:A3'), c1: COL }
    for (const act of [gone('deleteCols', 2), gone('deleteCols', 0), gone('insertCols', 1), gone('insertCols', 0, 2)]) {
      const xml = await both([bold(two), act])
      expect([...xml.matchAll(/<row r="(\d+)"[^>]* bold/g)].map((m) => m[1])).toEqual(['2', '3'])
      expect(xml.match(/<c /g)!.length).toBeLessThan(20)
      expect(await both([bold(two), act], (c) => c.call('xlsx.undo'))).not.toContain('bold')
    }
  })
  test('whole rows cleared, filled, sorted or pasted lose nothing and bring nothing else', async () => {
    const [two, all] = [{ ...R('A2:A3'), c1: COL }, { ...R('A1:A4'), c1: COL }]
    for (const act of [gone('deleteCols', 2), gone('deleteCols', 0), gone('insertCols', 0, 2)]) {
      for (const made of [op({ op: 'clear', range: two }), op({ op: 'sort', range: all, col: 1, desc: true }), op({ op: 'fill', range: two, dir: 'down' }), paste('A2:D3', 'A6', false), paste('A2:D3', 'A6', true)]) await both([made, act])
    }
  })
  test('cells to the last column go on to the last one, and never into the next row', async () => {
    const two = { ...R('C2:C2'), c1: COL }
    const act = gone('insertCols', 1)
    expect((await both([bold(two), act])).match(/<c r="A3"[^>]*>/)![0]).not.toContain('bold')
    expect(await both([op({ op: 'merge', range: two }), act])).toContain('<mergeCell ref="D2:XFD2"/>')
    expect(await both([op({ op: 'merge', range: { ...two, c0: 0 } }), act])).toContain('<mergeCell ref="A2:XFD2"/>')
    expect(await both([op({ op: 'hideCols', a: 2, b: COL, hidden: true }), act])).toMatch(/<col min="4" max="16384"[^>]* hidden="1"/)
    expect(await both([op({ op: 'colWidth', c0: 2, c1: COL, px: 40 }), act])).toMatch(/<col min="4" max="16384"/)
  })
  test('cells to the last row go on to the last one: the workbook can be saved', async () => {
    const end = { r0: ROW - 3, c0: 1, r1: ROW, c1: 1 }
    const act = gone('insertRows', 1)
    const last = (xml: string) => Math.max(...[...xml.matchAll(/<row r="(\d+)"/g)].map((m) => Number(m[1])))
    expect(last(await both([bold(end), act]))).toBe(ROW + 1)
    expect(await both([op({ op: 'merge', range: end }), act])).toContain(`<mergeCell ref="B${ROW - 1}:B${ROW + 1}"/>`)
    expect(last(await both([op({ op: 'hideRows', a: end.r0, b: ROW, hidden: true }), act]))).toBe(ROW + 1)
    expect(last(await both([op({ op: 'rowHeight', r0: end.r0, r1: ROW, px: 40 }), act]))).toBe(ROW + 1)
  })
})

test('random rooms: cells pasted, rows and columns deleted at the same moment', async () => {
  const first = Number(process.env.LINE_FIRST ?? 1)
  const perms = [[0, 1, 2], [0, 2, 1], [1, 0, 2], [1, 2, 0], [2, 0, 1], [2, 1, 0]]
  // (values of their own, and formulas that read beside them and across the block, by cell, range and name. Some blocks go on past them, some are of empty cells in part)
  const grid = Array.from({ length: 8 }, (_, r) => Array.from({ length: 4 }, (_, c) => (r === 5 ? null : c === 2 ? { f: `A${r + 1}&B${r + 1}` } : c === 3 ? { f: `COUNTA(A${r + 1}:B${r + 3})&Here` } : r * 9 + c + 100)))
  const file = await book({ sheets: [{ name: 'One', rows: rows(grid) }, { name: 'Two', rows: rows([[{ f: 'One!A3' }, { f: 'SUM(One!A2:B6)' }], [{ f: 'Here' }]]) }], names: '<definedName name="Here">One!$B$4</definedName>' })
  for (let seed = first; seed < first + Number(process.env.LINE_SEEDS ?? 12); seed++) {
    let state = (seed * 2654435761) | 0
    const rand = (n: number) => {
      state = (Math.imul(state ^ (state >>> 15), 2246822519) + 0x9e3779b9) | 0
      return (state >>> 7) % n
    }
    const cut = rand(2) > 0
    const [h, w, r, c] = [1 + rand(4), 1 + rand(3), rand(6), rand(3)]
    // (beside itself, or below: a cut whose own rows are deleted where the block does not go is no move any more)
    const [tr, tc] = rand(2) ? [r, c + w + rand(3)] : [r + h + 1 + rand(3), 9 + rand(3)]
    const at = (row: number, col: number) => String.fromCharCode(65 + col) + (row + 1)
    const acts = [paste(`${at(r, c)}:${at(r + h - 1, c + w - 1)}`, at(tr, tc), cut)]
    for (let k = 0; k < 2; k++) {
      const row = rand(3) > 0
      acts.push(gone(row ? 'deleteRows' : 'deleteCols', row ? tr + rand(h) : tc + rand(w), 1))
    }
    // (the paste first: what is deleted after it is all that is lost)
    const states = []
    for (const order of perms) states.push(await room(file, acts, order))
    for (const s of states.slice(1)) expect({ seed, state: s }).toEqual({ seed, state: states[0]! })
  }
}, 120_000)
