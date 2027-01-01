/**
 * MATCH with -1 gives the first of several equal values of a falling list, as Excel does (#1698). The lists are that of
 * the report and those ClosedXML has the results of Excel for.
 */
import { expect, test } from 'bun:test'
import { book, openBook, rows } from './xlsx-builder'

const LIST = [100, 80, 80, 50, 50, 30]
/** D1:D6 the list, E1:E6 A1 to B3; formulas in A: typed */
const open = async (formulas: string[], list: (number | string | boolean | null)[] = LIST) =>
  openBook(await book({ sheets: [{ name: 'S', rows: rows(Array.from({ length: Math.max(formulas.length, list.length) }, (_, i) => [formulas[i] ? { f: formulas[i] } : null, null, null, list[i] ?? null, i < 6 ? `${'AB'[i % 2]}${i}` : null])) }] }))
const shown = (o: Awaited<ReturnType<typeof open>>, n: number) => Promise.all(Array.from({ length: n }, (_, i) => o.shown(0, i, 0)))

test('the first of the equal ones; not in the list, the last above it', async () => {
  const cases: [string, string][] = [
    ['MATCH(80,D1:D6,-1)', '2'],
    ['MATCH(50,D1:D6,-1)', '4'],
    ['INDEX(E1:E6,MATCH(80,D1:D6,-1))', 'B1'],
    ['MATCH(60,D1:D6,-1)', '3'],
    ['MATCH(100,D1:D6,-1)', '1'],
    ['MATCH(30,D:D,-1)', '6'],
    ['MATCH(20,D1:D6,-1)', '6'],
    ['MATCH(101,D1:D6,-1)', '#N/A'],
    ['MATCH(5,{10,5,4,5,5,5,5,5},-1)', '2'],
    ['MATCH(5,{10,4,5},-1)', '1'],
    ['MATCH(5,{"5",10,"4",FALSE,TRUE,#DIV/0!,5,3},-1)', '7'],
    ['MATCH(6,{"4",10,"4",FALSE,TRUE,#DIV/0!,5,3},-1)', '2'],
    ['MATCH("c",{"E",4,"D","B"},-1)', '3'],
    ['MATCH(FALSE,{TRUE,TRUE,"FALSE",0,FALSE,FALSE},-1)', '5'],
    ['MATCH("b",{"C";"B";"b";"A"},-1)', '2'],
    // (the other kinds of match are as they were)
    ['MATCH(80,D1:D6,0)', '2'],
    ['MATCH(50,{30,50,50,80})', '3'],
  ]
  const o = await open(cases.map(([f]) => f))
  await o.set(0, 'D6', '31')
  await o.set(0, 'D6', '30')
  expect(await shown(o, cases.length)).toEqual(cases.map(([, v]) => v))
})

test('many formulas over one range, which share what they read of it, and an edit of it', async () => {
  const list = Array.from({ length: 60 }, (_, i) => 100 - 10 * Math.floor(i / 7))
  const wanted = (x: number) => String(list.includes(x) ? list.indexOf(x) + 1 : list.filter((v) => v > x).length || '#N/A')
  const xs = Array.from({ length: 60 }, (_, i) => 5 + ((i * 5) % 105))
  const o = await open(xs.map((x) => `MATCH(${x},$D$1:$D$60,-1)`), list)
  for (const [ref, v] of [['D60', 15], ['D8', 95], ['D1', 105]] as const) {
    list[Number(ref.slice(1)) - 1] = v
    await o.set(0, ref, String(v))
    expect(await shown(o, xs.length)).toEqual(xs.map(wanted))
  }
})
