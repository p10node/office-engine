/** What a sort takes along with the rows: conditional formats on some of the cells, beside links and validations (#358) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { BlockOut } from '../src/core/xlsx/types'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>' +
  '<cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'
let priority = 0
const cf = (sqref: string, formula: string) => `<conditionalFormatting sqref="${sqref}"><cfRule type="expression" dxfId="0" priority="${++priority}"><formula>${formula}</formula></cfRule></conditionalFormatting>`
const GRID: CellSpec[][] = [['d', 4], ['z', 99], ['b', 2], ['a', 1]]
const make = (tail: string, grid = GRID, hidden?: number) => {
  const xml = rows(grid)
  return book({ styles: STYLES, sheets: [{ name: 'S', rows: hidden === undefined ? xml : xml.replace(`<row r="${hidden}"`, `<row r="${hidden}" hidden="1"`), tail }] })
}
const sort = (o: Opened, r0: number, r1: number, desc = false) => o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0, c0: 0, r1, c1: 1 }, col: 0, desc }])
const undo = (o: Opened) => o.engine.call('xlsx.undo', [] as never)
const redo = (o: Opened) => o.engine.call('xlsx.redo', [] as never)
const rules = (xml: string) => [...xml.matchAll(/<conditionalFormatting sqref="([^"]*)".*?<formula>(.*?)<\/formula>/g)].map((m) => `${m[1]}: ${m[2]}`)
const saved = async (o: Opened) => rules(await (await o.save()).text('xl/worksheets/sheet1.xml'))
/** the cells that are coloured */
const pink = async (o: Opened) => {
  const b = (await o.engine.call('xlsx.block', [0, 0, 20, true])) as BlockOut
  return b.rows.flatMap((r) => (r.cf ?? []).flatMap(([a, z]) => Array.from({ length: Math.min(z, 5) - a + 1 }, (_, i) => 'ABCDEF'[a + i] + (r.r + 1)))).join(' ')
}
const names = async (o: Opened) => (await Promise.all(GRID.map((_, r) => o.shown(0, r, 0)))).join('')

describe('conditional formats in a sort', () => {
  test('one on a single cell goes with its row, its formula too; undone and done again', async () => {
    const o = await openBook(await make(cf('A1', 'B1&gt;3')))
    expect(await pink(o)).toBe('A1')
    await sort(o, 0, 3)
    expect(await names(o)).toBe('abdz')
    expect(await pink(o)).toBe('A3')
    expect(await saved(o)).toEqual(['A3: B3&gt;3'])
    await undo(o)
    expect([await names(o), await pink(o), ...(await saved(o))]).toEqual(['dzba', 'A1', 'A1: B1&gt;3'])
    await redo(o)
    expect([await pink(o), ...(await saved(o))]).toEqual(['A3', 'A3: B3&gt;3'])
    // it computes on from where it is
    await o.set(0, 'B3', '1')
    expect(await pink(o)).toBe('')
    const again = await openBook((await o.save()).blob)
    expect(await pink(again)).toBe('')
    await again.set(0, 'B3', '9')
    expect(await pink(again)).toBe('A3')
  })

  test('one on all the rows sorted, and one beside them, are as they were, to the byte', async () => {
    const o = await openBook(await make(cf('A1:B4', '$B1&gt;3') + cf('D1', 'B1&gt;3') + cf('A6', 'TRUE')))
    await sort(o, 0, 3)
    expect(await saved(o)).toEqual(['A1:B4: $B1&gt;3', 'D1: B1&gt;3', 'A6: TRUE'])
    expect(await pink(o)).toBe('A3 B3 A4 B4 A6')
  })

  test('one on some of the rows is on the same cells after it, on one element; its columns outside the sort stay', async () => {
    // rows 1 and 2 (d, z), columns A to C of which A and B are sorted
    const o = await openBook(await make(cf('A1:C2', '$B1&gt;0')))
    await sort(o, 0, 3)
    expect(await names(o)).toBe('abdz')
    const [rule, ...more] = await saved(o)
    expect(more).toEqual([])
    expect(rule.split(': ')[0].split(' ').sort()).toEqual(['A3:B4', 'C1:C2'])
    // (written for its first cell, C1)
    expect(rule.split(': ')[1]).toBe('$B1&gt;0')
    expect(await pink(o)).toBe('C1 C2 A3 B3 A4 B4')
  })

  test('a row hidden by hand stays with what it holds, its conditional format too', async () => {
    const o = await openBook(await make(cf('A2', 'TRUE') + cf('A4', 'TRUE'), GRID, 2))
    await sort(o, 0, 3)
    expect(await names(o)).toBe('azbd')
    expect(await saved(o)).toEqual(['A2: TRUE', 'A1: TRUE'])
  })

  test('where the formula reads above the first row, it reads the end of the sheet', async () => {
    const grid: CellSpec[][] = [['c', 1], ['b', 2], ['a', 3]]
    const o = await openBook(await make(cf('A3', 'B1=1'), grid))
    await sort(o, 0, 2)
    expect(await saved(o)).toEqual(['A1: B1048575=1'])
  })

  test('one that would be scattered over more than 1,000 places stays', async () => {
    const n = 4000
    // every second row goes to the front: the first half of the rows ends on every second row
    const grid = Array.from({ length: n }, (_, i): CellSpec[] => [i < n / 2 ? i * 2 : (i - n / 2) * 2 + 1, i])
    const o = await openBook(await make(cf(`A1:A${n / 2}`, 'B1&gt;0') + cf('A2', 'B2&gt;0'), grid))
    await sort(o, 0, n - 1)
    expect(await saved(o)).toEqual([`A1:A${n / 2}: B1&gt;0`, 'A3: B3&gt;0'])
  })

  test('a colour scale on some of the cells stays one scale; a rule of the extension list goes too', async () => {
    const scale = '<conditionalFormatting sqref="B1:B2"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>'
    const ext =
      '<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
      '<x14:cfRule type="expression" priority="2" id="{00000000-0000-0000-0000-000000000001}"><xm:f>B1&gt;3</xm:f></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>'
    const o = await openBook(await make(scale + ext))
    await sort(o, 0, 3)
    const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
    expect(xml.match(/<conditionalFormatting /g)).toHaveLength(1)
    expect(xml).toContain('<conditionalFormatting sqref="B3:B4">')
    expect(xml).toContain('<xm:f>B3&gt;3</xm:f>')
    expect(xml).toContain('<xm:sqref>A3</xm:sqref>')
  })
})

test('the steps of the issue: a hidden row stays, the link and the list go with their cell', async () => {
  const o = await openBook(await make('<dataValidations count="1"><dataValidation type="list" sqref="A1"><formula1>"b,c"</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="A1" location="S!B1" tooltip="for d"/></hyperlinks>', GRID, 2))
  await sort(o, 0, 3)
  expect(await names(o)).toBe('azbd')
  const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
  expect(xml).toContain('<hyperlink ref="A4" location="S!B1" tooltip="for d"/>')
  expect(xml).toContain('sqref="A4"')
})

/** two people in one room; `both`: what `read` finds in the sheet each of them saves, which is the same */
const pair = async (file: Blob) => {
  const hub = new CollabHub()
  const join = async (name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    await new Promise((r) => setTimeout(r, 30))
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 5), room: 'sorted', user: { name } }) }
  }
  const [a, b] = [await join('Ann'), await join('Bo')]
  const settle = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      await Promise.all([a.collab.session.idle(), b.collab.session.idle()])
      if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
    }
    throw new Error('did not settle')
  }
  await settle()
  const both = async (read: (xml: string) => string[]) => {
    const [x, y] = await Promise.all([a, b].map(async ({ client }) => {
      const o = await openBook((await client.call('save')) as Blob)
      const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
      return [(await Promise.all(Array.from({ length: 6 }, (_, r) => o.shown(0, r, 0)))).join(''), (await Promise.all([0, 1].map((r) => o.shown(0, r, 3)))).join(''), ...read(xml)].join(' | ')
    }))
    expect(y).toBe(x)
    return x
  }
  const run = async (who: 'a' | 'b', ...args: unknown[]) => {
    await (who === 'a' ? a : b).client.call(...(args as ['xlsx.undo']))
    await settle()
  }
  const sorts = (who: 'a' | 'b', c0: number, c1: number, r1: number) => run(who, 'xlsx.sheetOp', 0, { op: 'sort', range: { r0: 0, c0, r1, c1 }, col: c0 })
  return { a, b, settle, both, run, sorts, close: () => (a.collab.close(), b.collab.close()) }
}

test('in a shared room both copies have the rule on the same cells, also undone after another edit', async () => {
  const { a, b, settle, both, run, close } = await pair(await make(cf('A1', 'B1&gt;3')))
  // at one moment: a value typed by one, the sort by the other
  await Promise.all([a.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 0, c0: 0, r1: 3, c1: 1 }, col: 0 }), b.client.call('xlsx.set', 0, [{ r: 5, c: 4, input: 'x' }])])
  await settle()
  expect(await both(rules)).toBe('abdz |  | A3: B3&gt;3')
  await run('b', 'xlsx.set', 0, [{ r: 6, c: 4, input: 'y' }])
  await run('a', 'xlsx.undo')
  expect(await both(rules)).toBe('dzba |  | A1: B1&gt;3')
  close()
})

describe('two sorts of one sheet in a shared room, each taken back by who made it', () => {
  const WIDE: CellSpec[][] = [['d', 4, '', 'y'], ['z', 99, '', 'x'], ['b', 2], ['a', 1]]
  const bar = (at: string, n: number) =>
    `<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="{00000000-0000-0000-0000-00000000000${n}}"><x14:dataBar><x14:cfvo type="num"><xm:f>${at.replace('A', 'B')}</xm:f></x14:cfvo><x14:cfvo type="max"/></x14:dataBar></x14:cfRule><xm:sqref>${at}</xm:sqref></x14:conditionalFormatting>`
  const EXT = (...bars: string[]) => `<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings>${bars.join('')}</x14:conditionalFormattings></ext></extLst>`
  const bars = (xml: string) => [...xml.matchAll(/<xm:f>([^<]*)<.*?<xm:sqref>([^<]*)</g)].map((m) => `${m[2]}: ${m[1]}`)
  const sorted = (at: string) => at.split(' ').sort().join(' ')
  const places = (xml: string) => rules(xml).map((r) => sorted(r.split(':')[0]))

  const CASES: [string, string, (xml: string) => string[], (ann: boolean, bo: boolean) => string][] = [
    ['one rule on cells of both', cf('A1 D1', 'TRUE'), places, (ann, bo) => sorted(`${ann ? 'A3' : 'A1'} ${bo ? 'D2' : 'D1'}`)],
    ['two rules of the extension list', EXT(bar('A1', 1), bar('D1', 2)), bars, (ann, bo) => `${ann ? 'A3: B3' : 'A1: B1'} | ${bo ? 'D2: D2' : 'D1: D1'}`],
  ]
  for (const [what, tail, read, want] of CASES) {
    for (const first of ['a', 'b'] as const) {
      test(`${what}, ${first === 'a' ? 'the first sort' : 'the second sort'} taken back first`, async () => {
        const { both, run, sorts, close } = await pair(await make(tail, WIDE))
        const state = { a: true, b: true }
        const check = async () => expect(await both(read)).toBe(`${state.a ? 'abdz' : 'dzba'} | ${state.b ? 'xy' : 'yx'} | ${want(state.a, state.b)}`)
        await sorts('a', 0, 1, 3)
        await sorts('b', 3, 3, 1)
        await check()
        const step = async (who: 'a' | 'b', on: boolean) => {
          await run(who, on ? 'xlsx.redo' : 'xlsx.undo')
          state[who] = on
          await check()
        }
        const second = first === 'a' ? 'b' : 'a'
        await step(first, false)
        await step(second, false)
        await step(first, true)
        await step(second, true)
        await step(second, false)
        await step(first, false)
        close()
      })
    }
  }

  test('a rule that a sort leaves where it is stays there when that sort is taken back, whatever happened beside it', async () => {
    // (every second row goes to the front: the rule on the first half would be on more than 1,000 places)
    const n = 4000
    const grid = Array.from({ length: n }, (_, i): CellSpec[] => [i < n / 2 ? i * 2 : (i - n / 2) * 2 + 1, i, '', ['y', 'x'][i] ?? ''])
    const half = `A1:A${n / 2}`
    const tail = EXT(bar(half, 1).replace(`<xm:f>${half.replace('A', 'B')}`, '<xm:f>B1'), bar('D1', 2), bar('A2', 3))
    const { both, run, sorts, close } = await pair(await make(tail, grid))
    await sorts('a', 0, 1, n - 1)
    await sorts('b', 3, 3, 1)
    expect(await both(bars)).toBe(`012345 | xy | ${half}: B1 | D2: D2 | A3: B3`)
    await run('a', 'xlsx.undo')
    expect(await both(bars)).toBe(`0246810 | xy | ${half}: B1 | D2: D2 | A2: B2`)
    await run('b', 'xlsx.undo')
    expect(await both(bars)).toBe(`0246810 | yx | ${half}: B1 | D1: D1 | A2: B2`)
    close()
  })

  test('what somebody put on the sorted cells since goes back with them: a rule for typing, a link, a comment', async () => {
    const { a, both, run, sorts, close } = await pair(await make('<hyperlinks><hyperlink ref="A1" location="S!B1"/></hyperlinks>', WIDE))
    await sorts('a', 0, 1, 3)
    // on d, which is in A3 now, and on z, in A4
    await run('b', 'xlsx.sheetOp', 0, { op: 'validate', range: { r0: 2, c0: 0, r1: 2, c1: 0 }, rule: { values: ['d', 'e'] } })
    await run('b', 'comments.set', 'k', { id: 'k', author: { name: 'Bo' }, time: '2026-01-01T00:00:00Z', text: 'on z', at: { sheet: 'xl/worksheets/sheet1.xml', r: 3, c: 0 } })
    await run('a', 'xlsx.undo')
    const read = (xml: string) => [/<dataValidation [^>]*sqref="([^"]*)"/.exec(xml)?.[1] ?? '', /<hyperlink ref="([^"]*)"/.exec(xml)?.[1] ?? '']
    expect(await both(read)).toBe('dzba | yx | A1 | A1')
    expect(((await a.client.call('comments.list')) as any[]).map((c) => c.at.r)).toEqual([1])
    await run('a', 'xlsx.redo')
    expect(await both(read)).toBe('abdz | yx | A3 | A3')
    close()
  })

  test('taken back after rows were put in above', async () => {
    const { both, run, sorts, close } = await pair(await make(cf('A1 D1', 'TRUE'), WIDE))
    await sorts('a', 0, 1, 3)
    await run('b', 'xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })
    expect(await both(places)).toBe('abdz | y | A4 D2')
    await run('a', 'xlsx.undo')
    expect(await both(places)).toBe('dzba | y | A2 D2')
    close()
  })
})

test('100 rules over all the rows cost a sort next to nothing', async () => {
  const took = async (n: number) => {
    const grid = Array.from({ length: 20_000 }, (_, i): CellSpec[] => [(i * 7919) % 20_000, i])
    const o = await openBook(await make(Array.from({ length: n }, () => cf('A1:B20000', '$B1&lt;0')).join(''), grid))
    const t = performance.now()
    await sort(o, 0, 19_999)
    return performance.now() - t
  }
  await took(1)
  const [one, many] = [Math.min(await took(1), await took(1)), Math.min(await took(100), await took(100))]
  expect(many).toBeLessThan(one * 2 + 100)
})
