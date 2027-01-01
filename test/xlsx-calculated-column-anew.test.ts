/** a formula typed over the one of a table's calculated column goes to every row of it (#1588) */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { at, book, openBook, rows, unzip, type Opened } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const OWN = 'Stock1[[#This Row],[Qty]]*Stock1[[#This Row],[Price]]'
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;')

/** Stock1 on A1:D5: Item, Qty, Price, Amount. `cells`: what Amount holds, `own`: the formula its column is said to have */
const stock = (o: { cells?: (string | number | null)[]; own?: string | null; totals?: string; rows?: number } = {}) => {
  const data = [[10, 2], [4, 5], [7, 3], [3, 8]].slice(0, o.rows ?? 4)
  const own = o.own === undefined ? '[[#This Row],[Qty]]*[[#This Row],[Price]]' : o.own
  const end = data.length + 1 + (o.totals ? 1 : 0)
  return book({
    sheets: [{
      name: 'S',
      rows: rows([['Item', 'Qty', 'Price', 'Amount'], ...data.map(([q, p], i) => {
        const c = o.cells ? o.cells[i] : OWN
        return [`i${i}`, q, p, typeof c === 'string' ? { f: c } : c]
      }), ...(o.totals ? [['Total', null, null, { f: o.totals }]] : [])]),
      tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
    }],
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="Stock1" displayName="Stock1" ref="A1:D${end}"${o.totals ? ' totalsRowCount="1"' : ' totalsRowShown="0"'}><tableColumns count="4"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/><tableColumn id="3" name="Price"/><tableColumn id="4" name="Amount">${own === null ? '' : `<calculatedColumnFormula>${esc(own)}</calculatedColumnFormula>`}</tableColumn></tableColumns></table>`,
    },
  })
}
const type = (o: Opened, c: string, input: string) => o.engine.call('xlsx.set', [0, [{ ...at(c), input }], { grow: true }])
const amounts = (o: Opened, end = 5) => Promise.all(Array.from({ length: end - 1 }, (_, i) => o.shown(0, i + 1, 3)))
const column = async (o: Opened) => /<calculatedColumnFormula>([^<]*)</.exec(await (await o.save()).text('xl/tables/table1.xml'))?.[1]
const open = async (o?: Parameters<typeof stock>[0]) => openBook(await stock(o))

describe('a formula typed over the one of the column', () => {
  test('goes to every row and to the column; Undo takes the rows back first, then the cell; a new row has it', async () => {
    const o = await open()
    await type(o, 'D3', '=[@Qty]*[@Price]*1.1')
    expect(await amounts(o)).toEqual(['22', '22', '23.1', '26.4'])
    expect(await column(o)).toBe(`${OWN}*1.1`)
    await o.engine.call('xlsx.undo', [])
    expect(await amounts(o)).toEqual(['20', '22', '21', '24'])
    expect(await column(o)).toBe('[[#This Row],[Qty]]*[[#This Row],[Price]]')
    await o.engine.call('xlsx.undo', [])
    expect(await amounts(o)).toEqual(['20', '20', '21', '24'])
    await o.engine.call('xlsx.redo', [])
    await o.engine.call('xlsx.redo', [])
    expect(await amounts(o)).toEqual(['22', '22', '23.1', '26.4'])
    await type(o, 'B6', '100')
    await type(o, 'C6', '2')
    expect(await amounts(o, 6)).toEqual(['22', '22', '23.1', '26.4', '220'])
    const re = await openBook((await o.save()).blob)
    expect(await amounts(re, 6)).toEqual(['22', '22', '23.1', '26.4', '220'])
  })

  test('written with cells, whatever its spaces and the case of its names, and with a totals row, which is left alone', async () => {
    const o = await open({ own: 'B2*C2', cells: ['B2*C2', 'b3 * c3', 'B4* C4', ' B5*c5'], totals: 'SUBTOTAL(109,Stock1[Amount])' })
    await type(o, 'D5', '=B5+C5')
    expect(await amounts(o, 6)).toEqual(['12', '9', '10', '11', '42'])
    expect(await column(o)).toBe('B2+C2')
    await type(o, 'D2', '=[@Qty]')
    expect(await amounts(o, 6)).toEqual(['10', '4', '7', '3', '24'])
    // the only row of a table: the column has the new one, for the rows to come
    const one = await open({ rows: 1 })
    await type(one, 'D2', '=[@Qty]+1')
    expect(await column(one)).toBe('Stock1[[#This Row],[Qty]]+1')
  })

  test.each<[string, Parameters<typeof stock>[0], string, string[]]>([
    ['a row holds a number', { cells: [OWN, OWN, 99, OWN] }, '=[@Qty]', ['20', '4', '99', '24']],
    ['a row holds another formula', { cells: [OWN, OWN, OWN, 'B5'] }, '=[@Qty]', ['20', '4', '21', '3']],
    ['a row is empty', { cells: [null, OWN, OWN, OWN] }, '=[@Qty]', ['', '4', '21', '24']],
    ['the cell itself held something else', { cells: [OWN, 5, OWN, OWN] }, '=[@Qty]', ['20', '4', '21', '24']],
    ['the column has no formula of its own', { own: null }, '=[@Qty]', ['20', '4', '21', '24']],
    ['the table has no such column', {}, '=[@Nope]*2', ['20', '#REF!', '21', '24']],
    ['there is no such table', {}, '=SUM(Nope[Qty])', ['20', '#NAME?', '21', '24']],
    ['it is no formula', {}, '=[@Qty]*', ['20', '=[@Qty]*', '21', '24']],
    ['a row holds the text of the formula in another case', { own: '[@Qty]&"a"', cells: ['[@Qty]&"a"', '[@Qty]&"a"', '[@Qty]&"A"', '[@Qty]&"a"'] }, '=[@Qty]', ['10a', '4', '7A', '3a']],
    ['a total of the column is typed in it', {}, '=0*SUM(D2:D5)', ['20', '0', '21', '24']],
    ['a value is typed', {}, '7', ['20', '7', '21', '24']],
    ['the cell is emptied', {}, '', ['20', '', '21', '24']],
  ])('only the cell changes when %s', async (_, spec, input, want) => {
    const o = await open(spec)
    const had = await column(o)
    await type(o, 'D3', input)
    expect(await amounts(o)).toEqual(want)
    expect(await column(o)).toBe(had)
    await o.engine.call('xlsx.undo', [])
    expect(await o.engine.call('xlsx.undo', [])).toBeNull()
  })

  test('entered in two cells at once, or pasted, it stays in those cells', async () => {
    const o = await open()
    await o.engine.call('xlsx.set', [0, ['D3', 'D4'].map((c) => ({ ...at(c), input: '=[@Qty]' })), { grow: true }])
    expect(await amounts(o)).toEqual(['20', '4', '7', '24'])
    const p = await open()
    await p.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: { r0: 2, c0: 3, r1: 2, c1: 3 }, cells: [[[0, 5, 0, 'B3+1']]], from: { sheet: '', r0: 2, c0: 3 }, grow: true }])
    expect(await amounts(p)).toEqual(['20', '5', '21', '24'])
  })

  test('the same formula typed again is one step and changes nothing', async () => {
    const o = await open()
    await type(o, 'D3', '=[@Qty]*[@Price]')
    expect(await column(o)).toBe('[[#This Row],[Qty]]*[[#This Row],[Price]]')
    await o.engine.call('xlsx.undo', [])
    expect(await o.engine.call('xlsx.undo', [])).toBeNull()
  })
})

describe('in a room', () => {
  async function room(file: Blob, people: number) {
    const hub = new CollabHub()
    const copies: { client: DocumentClient; collab: Collab }[] = []
    for (let i = 0; i < people; i++) {
      const client = await DocumentClient.open(file, { worker: false })
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: `p${i}` } })
      while (collab.status !== 'live') await Bun.sleep(2)
      copies.push({ client, collab })
    }
    const settle = async () => {
      for (;;) {
        await Promise.all(copies.map((c) => c.collab.session.idle()))
        if (copies.every((c) => !c.collab.pending) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
        await Bun.sleep(2)
      }
    }
    /** the formulas of the saved files, the same in every copy: the cells', then the column's */
    const same = async () => {
      await settle()
      const digests = await Promise.all(copies.map((c) => c.client.direct('collab.digest')))
      for (const d of digests) expect(d).toEqual(digests[0])
      const all = await Promise.all(copies.map(async (c) => {
        const z = await unzip(await c.client.call('save'))
        return [...((await z.text('xl/worksheets/sheet1.xml')) + (await z.text('xl/tables/table1.xml'))).matchAll(/<(?:f|calculatedColumnFormula)>([^<]*)</g)].map((m) => m[1])
      }))
      for (const x of all) expect(x).toEqual(all[0])
      return all[0]
    }
    const put = (c: DocumentClient, cell: string, input: string) => c.call('xlsx.set', 0, [{ ...at(cell), input }], { grow: true })
    return { copies, settle, same, put, close: () => copies.forEach((c) => (c.collab.close(), c.client.destroy())) }
  }

  test('every copy has it; what somebody puts in a row at the same moment stays; Undo gives the rows back', async () => {
    const r = await room(await stock({ own: OWN }), 2)
    const [a, b] = r.copies.map((c) => c.client)
    await r.put(a, 'D3', '=[@Qty]+1')
    const next = 'Stock1[[#This Row],[Qty]]+1'
    expect(await r.same()).toEqual(Array(5).fill(next))
    await a.call('xlsx.undo')
    expect(await r.same()).toEqual([OWN, next, OWN, OWN, OWN])
    await a.call('xlsx.redo')
    expect(await r.same()).toEqual(Array(5).fill(next))
    await Promise.all([r.put(a, 'D3', '=[@Qty]+2'), r.put(b, 'D5', '8')])
    expect(await r.same()).toEqual([...Array(3).fill('Stock1[[#This Row],[Qty]]+2'), 'Stock1[[#This Row],[Qty]]+2'])
    r.close()
  })

  test('random edits of three people at once: every copy ends alike', async () => {
    const rounds = Number(process.env.OE_ROUNDS ?? 6)
    for (let seed = 1; seed <= rounds; seed++) {
      let s = seed * 977
      const pick = (n: number) => {
        s = (s + 0x6d2b79f5) | 0
        let t = Math.imul(s ^ (s >>> 15), 1 | s)
        t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
        return ((t ^ (t >>> 14)) >>> 0) % n
      }
      const r = await room(await stock({ own: OWN }), 3)
      const under: Promise<unknown>[] = []
      for (let i = 0; i < 14; i++) {
        const c = r.copies[pick(3)].client
        const how = pick(10)
        const row = 2 + pick(5)
        const run =
          how < 4 ? r.put(c, `D${row}`, ['=[@Qty]*2', '=[@Qty]+[@Price]', `=B${row}*C${row}`, '=[@Price]'][pick(4)])
          : how === 4 ? r.put(c, `${'BD'[pick(2)]}${row}`, String(pick(9)))
          : how === 5 ? c.call('xlsx.sheetOp', 0, { op: pick(3) ? 'insertRows' : 'deleteRows', at: 1 + pick(5), n: 1 })
          : how === 6 ? c.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 1, c0: 0, r1: 4, c1: 3 }, col: 1 + pick(2) })
          : how === 7 ? c.call('xlsx.redo')
          : c.call('xlsx.undo')
        const done = Promise.resolve(run).catch(() => undefined)
        under.push(done)
        if (pick(3)) await done
        if (!pick(3)) await r.settle()
      }
      try {
        await Promise.all(under)
        await r.same()
      } catch (e) {
        console.log('seed', seed)
        throw e
      }
      r.close()
    }
  }, 600_000)
})
