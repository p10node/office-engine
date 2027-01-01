/** An array formula over several cells stays one when all of it is copied, cut or filled (#619), alone and in a room. */
import { describe, expect, test } from 'bun:test'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { openSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import type { Range, XlsxClip } from '../src/core/xlsx/types'
import { ZipArchive } from '../src/core/zip'
import { at, book, cell, openBook, type Opened } from './xlsx-builder'

const range = (a: string, b = a): Range => ({ r0: at(a).r, c0: at(a).c, r1: at(b).r, c1: at(b).c })
const SHEET1 = 'xl/worksheets/sheet1.xml'
/** numbers in A1:B3; C1:C3 is `{=A1:A3*2}`, and C5:D5 is `{=$A$1:$B$1+1}` */
const ROWS =
  `<row r="1">${cell('A1', 1)}${cell('B1', 10)}<c r="C1"><f t="array" ref="C1:C3">A1:A3*2</f><v>2</v></c></row>` +
  `<row r="2">${cell('A2', 2)}${cell('B2', 20)}${cell('C2', 4)}</row><row r="3">${cell('A3', 3)}${cell('B3', 30)}${cell('C3', 6)}</row>` +
  `<row r="5"><c r="C5"><f t="array" ref="C5:D5">$A$1:$B$1+1</f><v>2</v></c>${cell('D5', 11)}</row>`
const open = async (rows = ROWS) => openBook(await book({ sheets: [{ name: 'S', rows }, { name: 'T' }] }))

const op = (o: Opened, x: object, sheet = 0) => o.engine.call('xlsx.sheetOp', [sheet, x as never])
const copy = (o: Opened, g: Range, cut = false) => o.engine.call('xlsx.copy', [0, g, cut]) as Promise<XlsxClip>
const pasteOf = (clip: XlsxClip, to: string, more: object = {}) => {
  const p = at(to)
  const w = Math.max(...clip.cells.map((row) => row.length))
  return { op: 'paste', range: { r0: p.r, c0: p.c, r1: p.r + clip.cells.length - 1, c1: p.c + w - 1 }, cells: clip.cells, ...(clip.size ? { size: clip.size } : {}), from: { sheet: clip.sheet, r0: clip.range.r0, c0: clip.range.c0, ...(clip.rows ? { rows: clip.rows } : {}) }, ...more }
}
const paste = (o: Opened, clip: XlsxClip, to: string, more: object = {}, sheet = 0) => op(o, pasteOf(clip, to, more), sheet)
const arraysIn = (xml: string) => [...xml.matchAll(/<f t="array" ref="([^"]*)"[^>]*>([^<]*)/g)].map((m) => `${m[1]} ${m[2]}`)
const arrays = async (o: Opened, sheet = 1) => arraysIn(await (await o.save()).text(`xl/worksheets/sheet${sheet}.xml`))
const shown = (o: Opened, refs: string[], sheet = 0) => Promise.all(refs.map((x) => o.shown(sheet, at(x).r, at(x).c)))
const OWN = ['C1:C3 A1:A3*2', 'C5:D5 $A$1:$B$1+1']

describe('an array formula over several cells', () => {
  test('copied whole: the copy is one, follows what it reads, and Undo and Redo take and bring it', async () => {
    const o = await open()
    await paste(o, await copy(o, range('C1', 'C3')), 'D1')
    expect(await arrays(o)).toEqual(['C1:C3 A1:A3*2', 'D1:D3 B1:B3*2', 'C5:D5 $A$1:$B$1+1'])
    await o.set(0, 'B2', '21')
    expect(await shown(o, ['D1', 'D2', 'D3'])).toEqual(['20', '42', '60'])
    // it is one thing: no cell of it is typed over alone
    await expect(o.set(0, 'D2', '5')).rejects.toThrow(/part of an array formula/)
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    expect(await arrays(o)).toEqual(OWN)
    expect(await shown(o, ['D1', 'D2', 'D3'])).toEqual(['', '', ''])
    await o.engine.call('xlsx.redo', [])
    await o.engine.call('xlsx.redo', [])
    expect(await shown(o, ['D1', 'D2', 'D3'])).toEqual(['20', '42', '60'])
    // saved and opened again it still is
    const again = await openBook((await o.save()).blob)
    await again.set(0, 'B3', '31')
    expect(await shown(again, ['D1', 'D2', 'D3'])).toEqual(['20', '42', '62'])
  })

  test('whose results the file does not have: Undo leaves none of them behind', async () => {
    const cells = ['E1', 'E2', 'E3', 'F1', 'F2', 'F3']
    const o = await open(`<row r="1">${cell('A1', 1)}<c r="C1"><f t="array" ref="C1:C3">$A$1*{1;2;3}</f><v>1</v></c></row>`)
    const clip = await copy(o, range('C1', 'C3'))
    expect(clip.cells.length).toBe(1)
    await paste(o, clip, 'E1')
    expect(await shown(o, cells)).toEqual(['1', '2', '3', '', '', ''])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, cells)).toEqual(['', '', '', '', '', ''])
    expect(await arrays(o)).toEqual(['C1:C3 $A$1*{1;2;3}'])
    expect(await (await o.save()).text(SHEET1)).not.toMatch(/r="E\d"/)
    await o.engine.call('xlsx.redo', [])
    expect(await shown(o, cells)).toEqual(['1', '2', '3', '', '', ''])
  })

  test('copied with the cells around it, and to another sheet and another workbook', async () => {
    const o = await open()
    const clip = await copy(o, range('A1', 'D5'))
    await o.load(1)
    await paste(o, clip, 'B2', {}, 1)
    expect(await arrays(o, 2)).toEqual(['D2:D4 B2:B4*2', 'D6:E6 $A$1:$B$1+1'])
    await o.set(1, 'B3', '7')
    expect(await shown(o, ['D2', 'D3', 'D4'], 1)).toEqual(['2', '14', '6'])
    const other = await openBook(await book({ sheets: [{ name: 'Else' }] }))
    await paste(other, clip, 'A1', { from: { sheet: 'none', r0: 0, c0: 0 }, styles: {} })
    expect(await arrays(other)).toEqual(OWN)
    await other.set(0, 'A3', '5')
    expect(await shown(other, ['C1', 'C2', 'C3', 'D5'])).toEqual(['2', '4', '10', '11'])
  })

  test('cut: it moves whole, onto cells of its own too, and Undo puts it back', async () => {
    for (const [to, want, cells] of [['F1', 'F1:F3 A1:A3*2', ['F1', 'F2', 'F3']], ['C2', 'C2:C4 A1:A3*2', ['C2', 'C3', 'C4']]] as const) {
      const o = await open()
      await paste(o, await copy(o, range('C1', 'C3'), true), to, { moved: true, clears: true })
      expect((await arrays(o)).sort()).toEqual([want, OWN[1]].sort())
      await o.set(0, 'A3', '9')
      expect(await shown(o, [...cells])).toEqual(['2', '4', '18'])
      await o.engine.call('xlsx.undo', [])
      await o.engine.call('xlsx.undo', [])
      expect(await arrays(o)).toEqual(OWN)
      await o.set(0, 'A3', '8')
      expect(await shown(o, ['C1', 'C2', 'C3'])).toEqual(['2', '4', '16'])
    }
  })

  test('filled right and down, and by the fill handle: each copy is one', async () => {
    const o = await open()
    await op(o, { op: 'fill', range: range('C1', 'E3'), dir: 'right' })
    expect(await arrays(o)).toEqual(['C1:C3 A1:A3*2', 'D1:D3 B1:B3*2', 'E1:E3 C1:C3*2', 'C5:D5 $A$1:$B$1+1'])
    await op(o, { op: 'fill', range: range('C5', 'D7'), dir: 'down' })
    expect((await arrays(o)).slice(3)).toEqual(['C5:D5 $A$1:$B$1+1', 'C6:D6 $A$1:$B$1+1', 'C7:D7 $A$1:$B$1+1'])
    await o.set(0, 'B1', '11')
    expect(await shown(o, ['D1', 'D6', 'D7'])).toEqual(['22', '12', '12'])
    // two rows of source, of which the array has both: repeated with it, its results are no series; the rest of a
    // block that ends in the middle of one is an ordinary formula, as before
    const h = await open(`<row r="1">${cell('A1', 1)}<c r="C1"><f t="array" ref="C1:C2">$A$1*{1;2}</f><v>1</v></c></row><row r="2">${cell('C2', 2)}</row>`)
    await op(h, { op: 'fill', range: range('C1', 'C5'), dir: 'down', mode: 'auto', src: range('C1', 'C2') })
    expect(await arrays(h)).toEqual(['C1:C2 $A$1*{1;2}', 'C3:C4 $A$1*{1;2}'])
    await h.set(0, 'A1', '5')
    expect(await shown(h, ['C1', 'C2', 'C3', 'C4', 'C5'])).toEqual(['5', '10', '5', '10', '5'])
    await h.engine.call('xlsx.undo', [])
    await h.engine.call('xlsx.undo', [])
    expect(await arrays(h)).toEqual(['C1:C2 $A$1*{1;2}'])
  })

  test('a part of one is copied as values, or an ordinary formula; a part of another is not pasted over', async () => {
    const o = await open()
    await paste(o, await copy(o, range('C2', 'C3')), 'F1')
    await paste(o, await copy(o, range('C1', 'C2')), 'G1')
    expect(await arrays(o)).toEqual(OWN)
    expect(await o.formula(0, 0, 5)).toBeUndefined()
    expect(await o.formula(0, 0, 6)).toBe('=E1:E3*2')
    expect(await shown(o, ['F1', 'F2'])).toEqual(['4', '6'])
    const clip = await copy(o, range('C5', 'D5'))
    await expect(paste(o, clip, 'B2')).rejects.toThrow(/part of an array formula/)
    expect(await arrays(o)).toEqual(OWN)
    // over all of another it takes its place, and Undo brings that back
    await paste(o, await copy(o, range('C1', 'C3')), 'C5').then(() => expect.unreachable(), (e: Error) => expect(e.message).toMatch(/part of an array formula/))
    const over = await open(ROWS + `<row r="8"><c r="C8"><f t="array" ref="C8:D8">$A$1:$B$1+1</f><v>2</v></c>${cell('D8', 11)}</row>`)
    await over.set(0, 'A1', '1')
    const same = await copy(over, range('C5', 'D5'))
    await paste(over, same, 'C8')
    expect(await arrays(over)).toEqual([...OWN, 'C8:D8 $A$1:$B$1+1'])
    await over.engine.call('xlsx.undo', [])
    expect(await arrays(over)).toEqual([...OWN, 'C8:D8 $A$1:$B$1+1'])
  })

  test('rows the filter hides among its cells, merged cells or a table where it goes: no array formula is made', async () => {
    const head = `<row r="1">${cell('A1', 'n')}</row>` + [2, 3, 4].map((r) => `<row r="${r}">${cell(`A${r}`, r)}${r === 2 ? '<c r="C2"><f t="array" ref="C2:C4">A2:A4*2</f><v>4</v></c>' : cell(`C${r}`, r * 2)}</row>`).join('')
    const hidden = await open(head)
    await op(hidden, { op: 'filter', range: range('A1', 'A4') })
    await op(hidden, { op: 'filterBy', col: 0, shown: ['2', '4'] })
    await paste(hidden, await copy(hidden, range('C2', 'C4')), 'F6')
    expect(await arrays(hidden)).toEqual(['C2:C4 A2:A4*2'])
    expect(await shown(hidden, ['F6', 'F7'])).toEqual(['0', '8'])
    const o = await open()
    await op(o, { op: 'merge', range: range('F1', 'F2') })
    await paste(o, await copy(o, range('C1', 'C3')), 'F1')
    expect(await arrays(o)).toEqual(OWN)
    // (said by a peer: only a size that can be one)
    for (const array of [[0, 1], [2], [1.5, 1], [2e6, 1], 'x']) {
      await op(o, { op: 'paste', range: range('H1'), cells: [[[0, 1, 0, 'A1', null, { array }]], [[0, 1, 0]]], from: { sheet: SHEET1, r0: 0, c0: 7 } })
      expect(await arrays(o)).toEqual(OWN)
    }
    // (nor one over cells the paste does not write)
    await op(o, { op: 'paste', range: range('H1'), cells: [[[0, 1, 0, 'A1', null, { array: [2, 2] }]], [[0, 1, 0]]], from: { sheet: SHEET1, r0: 0, c0: 7 } })
    expect(await arrays(o)).toEqual(OWN)
  })
})

describe('in a room', () => {
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
  const join = async (hub: CollabHub, file: Blob, name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    await sleep(20)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'arrays', user: { name } }) }
  }
  type Copy = Awaited<ReturnType<typeof join>>
  const alike = async (all: Copy[]) => {
    for (let i = 0; i < 40; i++) {
      await sleep(10)
      if (all.every((x) => !(x.collab as unknown as { pending?: unknown[] }).pending?.length)) break
    }
    await sleep(30)
    const xml = await Promise.all(all.map(async (x) => new TextDecoder().decode(await (await ZipArchive.open(await openSource(await x.client.call('save')))).bytes(SHEET1))))
    for (const other of xml.slice(1)) expect(other.slice(other.indexOf('<sheetData'))).toBe(xml[0].slice(xml[0].indexOf('<sheetData')))
    expect(new Set(await Promise.all(all.map((x) => x.client.call('collab.digest')))).size).toBe(1)
    return arraysIn(xml[0])
  }

  test('copied, cut, filled and taken back, with rows put in by another, every copy has the same arrays', async () => {
    const hub = new CollabHub()
    const file = await book({ sheets: [{ name: 'S', rows: ROWS }] })
    const [a, b] = [await join(hub, file, 'Ann'), await join(hub, file, 'Bob')]
    await alike([a, b])
    const clip = (await a.client.call('xlsx.copy', 0, range('C1', 'C3'))) as XlsxClip
    await a.client.call('xlsx.sheetOp', 0, pasteOf(clip, 'D1') as never)
    expect(await alike([a, b])).toEqual(['C1:C3 A1:A3*2', 'D1:D3 B1:B3*2', OWN[1]])
    // one that opens what is saved now goes on from there
    const all = [a, b, await join(hub, await a.client.call('save'), 'Cem')]
    await b.client.call('xlsx.set', 0, [{ r: 1, c: 1, input: '25' }])
    await alike(all)
    await b.client.call('xlsx.sheetOp', 0, { op: 'fill', range: range('D1', 'E3'), dir: 'right' } as never)
    expect(await alike(all)).toEqual(['C1:C3 A1:A3*2', 'D1:D3 B1:B3*2', 'E1:E3 C1:C3*2', OWN[1]])
    // at the same moment: Ann cuts one away, Bob puts a row in above
    const cut = (await a.client.call('xlsx.copy', 0, range('D1', 'D3'), true)) as XlsxClip
    await Promise.all([a.client.call('xlsx.sheetOp', 0, pasteOf(cut, 'H1', { moved: true, clears: true }) as never), b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 } as never)])
    expect((await alike(all)).sort()).toEqual(['C2:C4 A2:A4*2', 'C6:D6 $A$2:$B$2+1', 'E2:E4 C2:C4*2', 'H2:H4 B2:B4*2'])
    // a row put in, or deleted (the one cell goes with it), among the cells she pastes one onto; what it gives there is nobody's typing, so all of it is taken back
    for (const [place, op, at] of [['M10', 'insertRows', 'M10:M12 K10:K12*2'], ['N10', 'deleteRows', 'N10:N11 L10:L11*2']]) {
      const before = await alike(all)
      const more = (await a.client.call('xlsx.copy', 0, range('C2', 'C4'))) as XlsxClip
      await Promise.all([a.client.call('xlsx.sheetOp', 0, pasteOf(more, place) as never), b.client.call('xlsx.sheetOp', 0, { op, at: 10, n: 1 } as never)])
      expect(await alike(all)).toEqual([...before, at])
      await a.client.call('xlsx.undo')
      expect(await alike(all)).toEqual(before)
      await a.client.call('xlsx.redo')
      expect(await alike(all)).toEqual([...before, at])
      await a.client.call('xlsx.undo')
    }
    // Bob types where Ann pastes one: what is typed stays, or it is pasted over, the same everywhere
    const again = (await a.client.call('xlsx.copy', 0, range('C2', 'C4'))) as XlsxClip
    await Promise.all([a.client.call('xlsx.sheetOp', 0, pasteOf(again, 'K2') as never), b.client.call('xlsx.set', 0, [{ r: 2, c: 10, input: 'mine' }])])
    await alike(all)
    await a.client.call('xlsx.undo')
    await alike(all)
    await b.client.call('xlsx.undo')
    await a.client.call('xlsx.undo')
    expect(await alike(all)).toContain('D2:D4 B2:B4*2')
    for (const x of all) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)
})
