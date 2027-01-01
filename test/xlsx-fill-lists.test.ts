/** what a fill goes on with beyond numbers (#363): names of days and months, quarters, ordinals, months of dates, times */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { seriesNames } from '../src/core/xlsx/series'
import type { SheetOp } from '../src/core/xlsx/types'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

// style 1: a date, 2: a time
const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="170" formatCode="d mmm yyyy"/><numFmt numFmtId="171" formatCode="h:mm"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="3"><xf/><xf numFmtId="170" applyNumberFormat="1"/><xf numFmtId="171" applyNumberFormat="1"/></cellXfs></styleSheet>'
const EPOCH = Date.UTC(1899, 11, 30)
const day = (y: number, m: number, d: number): CellSpec => ({ s: 1, v: (Date.UTC(y, m - 1, d) - EPOCH) / 86400000 })
const down = (len: number, to: number, more: Partial<Extract<SheetOp, { op: 'fill' }>> = {}): SheetOp => ({ op: 'fill', range: { r0: 0, c0: 0, r1: to, c1: 0 }, dir: 'down', mode: 'auto', src: { r0: 0, c0: 0, r1: len - 1, c1: 0 }, ...more })

/** the column that holds `cells`, filled down to `n` cells: what it shows */
async function filled(cells: CellSpec[], n = 6, more: Parameters<typeof down>[2] = {}, pr?: string) {
  const o = await openBook(await book({ styles: STYLES, pr, sheets: [{ name: 'S', rows: rows(cells.map((c) => [c])) }] }))
  await o.engine.call('xlsx.sheetOp', [0, down(cells.length, n - 1, more)])
  return Promise.all(Array.from({ length: n }, (_, r) => o.shown(0, r, 0)))
}

describe('the drag of the fill handle goes on with', () => {
  const cases: [CellSpec[], string][] = [
    [['Mon'], 'Mon, Tue, Wed, Thu, Fri, Sat'],
    [['Monday'], 'Monday, Tuesday, Wednesday, Thursday, Friday, Saturday'],
    [['Jan'], 'Jan, Feb, Mar, Apr, May, Jun'],
    [['January', 'February'], 'January, February, March, April, May, June'],
    [['Q1'], 'Q1, Q2, Q3, Q4, Q1, Q2'],
    [['Q4'], 'Q4, Q1, Q2, Q3, Q4, Q1'],
    [['1st'], '1st, 2nd, 3rd, 4th, 5th, 6th'],
    [[day(2026, 1, 31), day(2026, 2, 28)], '31 Jan 2026, 28 Feb 2026, 31 Mar 2026, 30 Apr 2026, 31 May 2026, 30 Jun 2026'],
    [[{ s: 2, v: 0.375 }], '9:00, 10:00, 11:00, 12:00, 13:00, 14:00'],
  ]
  for (const [cells, want] of cases) test(want, async () => expect((await filled(cells)).join(', ')).toBe(want))

  test('names at the step they have, forwards or back, in the case they are written in', async () => {
    expect((await filled(['Mon', 'Wed'])).join()).toBe('Mon,Wed,Fri,Sun,Tue,Thu')
    expect((await filled(['mar', 'feb'], 4)).join()).toBe('mar,feb,jan,dec')
    expect((await filled(['NOVEMBER'], 4)).join()).toBe('NOVEMBER,DECEMBER,JANUARY,FEBRUARY')
    // (May is a short name and a long one: the cell before it says which)
    expect((await filled(['May'], 3)).join()).toBe('May,Jun,Jul')
    expect((await filled(['April', 'May'], 4)).join()).toBe('April,May,June,July')
  })

  test('uneven steps, and a name twice, are repeated; a word that is no name too', async () => {
    expect((await filled(['Jan', 'Feb', 'Apr'])).join()).toBe('Jan,Feb,Apr,Jan,Feb,Apr')
    expect((await filled(['Q1', 'Q2', 'Q4'])).join()).toBe('Q1,Q2,Q4,Q1,Q2,Q4')
    expect((await filled(['Fri', 'Fri'], 4)).join()).toBe('Fri,Fri,Fri,Fri')
    expect((await filled(['Monkey', 'Mon'], 4)).join()).toBe('Monkey,Mon,Monkey,Mon')
  })

  test('a quarter with its year goes on into the next year; what is no quarter counts up as before', async () => {
    expect((await filled(['Q3 2026'], 4)).join()).toBe('Q3 2026,Q4 2026,Q1 2027,Q2 2027')
    expect((await filled(['Q1 2026', 'Q1 2027'], 4)).join()).toBe('Q1 2026,Q1 2027,Q1 2028,Q1 2029')
    expect((await filled(['2026-Q4'], 3)).join()).toBe('2026-Q4,2027-Q1,2027-Q2')
    expect((await filled(["4Q '99"], 3)).join()).toBe("4Q '99,1Q '00,2Q '00")
    expect((await filled(['Q5'], 3)).join()).toBe('Q5,Q6,Q7')
    expect((await filled(['Q1 item 3'], 3)).join()).toBe('Q1 item 3,Q1 item 4,Q1 item 5')
  })

  test('two digits after a dot, a hyphen or an underscore number a part; a year has four there', async () => {
    for (const [a, b, c] of [
      ['Q1.01', 'Q1.02', 'Q1.03'], ['Q1-10', 'Q1-11', 'Q1-12'], ['Q4_09', 'Q4_10', 'Q4_11'], ['Q1 - 10', 'Q1 - 11', 'Q1 - 12'], ['10-Q4', '10-Q5', '10-Q6'], ['10.Q4', '10.Q5', '10.Q6'], ['4Q-10', '4Q-11', '4Q-12'],
      ['Q4.2026', 'Q1.2027', 'Q2.2027'], ['Q4-2026', 'Q1-2027', 'Q2-2027'], ['2026_Q4', '2027_Q1', '2027_Q2'], ['4Q-2026', '1Q-2027', '2Q-2027'],
      ['Q4 26', 'Q1 27', 'Q2 27'], ['Q4/26', 'Q1/27', 'Q2/27'], ['Q4-FY26', 'Q1-FY27', 'Q2-FY27'], ['FY26-Q4', 'FY27-Q1', 'FY27-Q2'], ["Q4-'26", "Q1-'27", "Q2-'27"], ['26Q4', '27Q1', '27Q2'],
    ]) expect((await filled([a], 3)).join()).toBe([a, b, c].join())
    expect((await filled(['Q1.01', 'Q1.03'], 4)).join()).toBe('Q1.01,Q1.03,Q1.05,Q1.07')
  })

  test('ordinals with the letters of their number', async () => {
    expect((await filled(['9th'], 6)).join()).toBe('9th,10th,11th,12th,13th,14th')
    expect((await filled(['20TH'], 5)).join()).toBe('20TH,21ST,22ND,23RD,24TH')
    expect((await filled(['1st', '3rd'], 4)).join()).toBe('1st,3rd,5th,7th')
    expect((await filled(['11st'], 3)).join()).toBe('11st,11st,11st')
  })

  test('ordinals before a space and a word; after the 4th Quarter comes the 1st', async () => {
    expect((await filled(['1st Period'], 4)).join()).toBe('1st Period,2nd Period,3rd Period,4th Period')
    expect((await filled(['1st Place', '2nd Place'], 4)).join()).toBe('1st Place,2nd Place,3rd Place,4th Place')
    expect((await filled(['20TH MEETING (new)'], 3)).join()).toBe('20TH MEETING (new),21ST MEETING (new),22ND MEETING (new)')
    expect((await filled(['3rd half', '1st half'], 4)).join()).toBe('3rd half,1st half,1st half,3rd half')
    expect((await filled(['1st Quarter'])).join()).toBe('1st Quarter,2nd Quarter,3rd Quarter,4th Quarter,1st Quarter,2nd Quarter')
    expect((await filled(['4th quarter', '3rd quarter'], 6)).join()).toBe('4th quarter,3rd quarter,2nd quarter,1st quarter,4th quarter,3rd quarter')
    // (other words, no right ordinal, and a number at the end, which counts as it did)
    expect((await filled(['1st Floor', '2nd Room'], 4)).join()).toBe('1st Floor,2nd Room,1st Floor,2nd Room')
    expect((await filled(['2st Floor'], 2)).join()).toBe('2st Floor,2st Floor')
    expect((await filled(['1st Floor 2'], 3)).join()).toBe('1st Floor 2,1st Floor 3,1st Floor 4')
  })
})

describe('dates whole months apart', () => {
  test('the same day of each month (its last day where it has no such day), years, quarter ends', async () => {
    expect((await filled([day(2026, 1, 15), day(2026, 2, 15)], 4)).join()).toBe('15 Jan 2026,15 Feb 2026,15 Mar 2026,15 Apr 2026')
    expect((await filled([day(2025, 12, 30), day(2026, 1, 30)], 4)).join()).toBe('30 Dec 2025,30 Jan 2026,28 Feb 2026,30 Mar 2026')
    expect((await filled([day(2023, 3, 1), day(2024, 3, 1)], 4)).join()).toBe('1 Mar 2023,1 Mar 2024,1 Mar 2025,1 Mar 2026')
    expect((await filled([day(2026, 6, 30), day(2026, 9, 30)], 4)).join()).toBe('30 Jun 2026,30 Sep 2026,30 Dec 2026,30 Mar 2027')
    expect((await filled([day(2026, 3, 31), day(2026, 2, 28)], 4)).join()).toBe('31 Mar 2026,28 Feb 2026,31 Jan 2026,31 Dec 2025')
  })

  test('the same day in every cell is kept, also where it is the last of its months; else the last days go on', async () => {
    expect((await filled([day(2026, 2, 28), day(2027, 2, 28)], 4)).join()).toBe('28 Feb 2026,28 Feb 2027,28 Feb 2028,28 Feb 2029')
    expect((await filled([day(2026, 4, 30), day(2026, 6, 30)], 4)).join()).toBe('30 Apr 2026,30 Jun 2026,30 Aug 2026,30 Oct 2026')
    expect((await filled([day(2024, 2, 29), day(2025, 2, 28)], 5)).join()).toBe('29 Feb 2024,28 Feb 2025,28 Feb 2026,28 Feb 2027,29 Feb 2028')
    expect((await filled([day(2026, 1, 31), day(2026, 3, 31)], 5)).join()).toBe('31 Jan 2026,31 Mar 2026,31 May 2026,31 Jul 2026,30 Sep 2026')
    expect((await filled([day(2026, 6, 30), day(2026, 9, 30), day(2026, 12, 31)], 5)).join()).toBe('30 Jun 2026,30 Sep 2026,31 Dec 2026,31 Mar 2027,30 Jun 2027')
  })

  test('other dates go on by days, plain numbers by their difference', async () => {
    expect((await filled([day(2026, 1, 1), day(2026, 1, 8)], 4)).join()).toBe('1 Jan 2026,8 Jan 2026,15 Jan 2026,22 Jan 2026')
    expect((await filled([day(2026, 1, 1), day(2026, 2, 2)], 3)).join()).toBe('1 Jan 2026,2 Feb 2026,6 Mar 2026')
    expect((await filled([46023, 46054], 4)).join()).toBe('46023,46054,46085,46116')
  })

  test('in a workbook that counts its days from 1904', async () => {
    const at = (y: number, m: number, d: number): CellSpec => ({ s: 1, v: (Date.UTC(y, m - 1, d) - Date.UTC(1904, 0, 1)) / 86400000 })
    expect((await filled([at(2026, 1, 31), at(2026, 2, 28)], 4, {}, 'date1904="1"')).join()).toBe('31 Jan 2026,28 Feb 2026,31 Mar 2026,30 Apr 2026')
  })
})

test('Fill Series does the same, and the drag says it was a series', async () => {
  expect((await filled(['Mon'], 3, { mode: 'series' })).join()).toBe('Mon,Tue,Wed')
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['Mon']]) }] }))
  expect(((await o.engine.call('xlsx.sheetOp', [0, down(1, 2)])) as { filled?: string }).filled).toBe('series')
  await o.engine.call('xlsx.undo', [])
  expect([await o.shown(0, 0, 0), await o.shown(0, 1, 0)]).toEqual(['Mon', ''])
  await o.engine.call('xlsx.redo', [])
  const saved = await openBook((await o.engine.call('save', [])) as Blob)
  expect([await saved.shown(0, 1, 0), await saved.shown(0, 2, 0)]).toEqual(['Tue', 'Wed'])
})

describe('the names of a language', () => {
  test('come with the fill; the dot of an abbreviation may be left out', async () => {
    expect((await filled(['Montag'], 3)).join()).toBe('Montag,Montag,Montag')
    expect((await filled(['Montag'], 3, { names: seriesNames('de-DE') })).join()).toBe('Montag,Dienstag,Mittwoch')
    expect((await filled(['Monday'], 3, { names: seriesNames('de-DE') })).join()).toBe('Monday,Tuesday,Wednesday')
    expect((await filled(['xa.', 'ya'], 3, { names: [['xa.', 'ya', 'za.']] })).join()).toBe('xa.,ya,za.')
    expect((await filled(['xa'], 3, { names: [['xa.', 'ya', 'za.']] })).join()).toBe('xa,ya,za')
    expect([seriesNames('en-GB'), seriesNames(undefined), seriesNames('no_tag!')]).toEqual([undefined, undefined, undefined])
  })

  test('names that are numbers, labels with a number or single letters are none, whoever sends them', async () => {
    const digits = Array.from({ length: 12 }, (_, i) => String(i + 1).padStart(2, '0'))
    for (const names of [seriesNames('lt-LT'), seriesNames('bg-BG'), [digits], [digits.map((x) => x + '.')], [digits.map((x) => '٠' + x)]]) {
      expect((await filled(['11'], 4, { names })).join()).toBe('11,12,13,14')
      expect((await filled(['11', '12'], 4, { names })).join()).toBe('11,12,13,14')
    }
    expect((await filled(['P6'], 3, { names: [['LP', 'P1', 'P2', 'P3', 'P4', 'P5', 'P6']] })).join()).toBe('P6,P7,P8')
    for (const names of [seriesNames('et'), seriesNames('hu'), [['K', 'N']], [['b.', 'c.', 'n.']]]) expect((await filled(['N'], 3, { names })).join()).toBe('N,N,N')
    expect((await filled(['x'], 3, { names: [['x', 'X.', 'y']] })).join()).toBe('x,x,x')
    // (the long names of these languages go on, and names that say a number and more)
    expect((await filled([seriesNames('lt')![3][11]], 2, { names: seriesNames('lt') })).join()).toBe([seriesNames('lt')![3][11], seriesNames('lt')![3][0]].join())
    expect((await filled(['Tháng 12'], 2, { names: [Array.from({ length: 12 }, (_, i) => `Tháng ${i + 1}`)] })).join()).toBe('Tháng 12,Tháng 1')
    expect((await filled(['12月'], 2, { names: [Array.from({ length: 12 }, (_, i) => `${i + 1}月`)] })).join()).toBe('12月,1月')
    expect((await filled(['日'], 3, { names: [['日', '月', '火', '水', '木', '金', '土']] })).join()).toBe('日,月,火')
  })

  test('lists that are none are passed over, whoever sends them', async () => {
    for (const names of [7, [7], [['a']], [['a', 7]], [['a', 'a']], [Array(400).fill('a')], { length: 9 }]) {
      expect((await filled(['a'], 3, { names: names as unknown as string[][] })).join()).toBe('a,a,a')
    }
  })

  test('in a room every copy has the same cells, whatever language each is in', async () => {
    const file = await book({ sheets: [{ name: 'S', rows: rows([['Januar']]) }] })
    const hub = new CollabHub()
    const open = async (name: string) => {
      const client = await DocumentClient.open(file, { worker: false })
      await client.call('xlsx.load', 0)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name } }) }
    }
    const [a, b] = [await open('Ann'), await open('Bo')]
    const same = async () => {
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 10))
        if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) break
      }
      const texts = await Promise.all([a, b].map(async (x) => (await x.client.call('xlsx.block', 0, 0, 10)).rows.map((r) => r.cells[0]?.[1])))
      expect(texts[1]).toEqual(texts[0])
      return texts[0].join()
    }
    await same()
    await a.client.call('xlsx.sheetOp', 0, down(1, 3, { names: seriesNames('de') }))
    expect(await same()).toBe('Januar,Februar,März,April')
    await a.client.call('xlsx.undo')
    expect(await same()).toStartWith('Januar')
    await a.client.call('xlsx.redo')
    expect(await same()).toBe('Januar,Februar,März,April')
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })
})
