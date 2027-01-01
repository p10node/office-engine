/** LAMBDAs that call themselves: as deep as Excel computes them, whatever is in them and whatever formula they are in. */
import { describe, expect, test } from 'bun:test'
import * as formula from '../src/core/xlsx/formula'
import { evaluateDynamic, evaluateFormula, FormulaError, parseFormula, type CellProvider } from '../src/core/xlsx/formula'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

const names = new Map(Object.entries({
  Down: 'LAMBDA(n,IF(n=0,0,1+Down(n-1)))',
  Back: 'LAMBDA(t,IF(LEN(t)<2,t,Back(MID(t,2,LEN(t)))&LEFT(t)))',
  Isdual: 'LAMBDA(n,IF(n=0,TRUE,Notdual(n-1)))',
  Notdual: 'LAMBDA(n,IF(n=0,FALSE,Isdual(n-1)))',
  Endless: 'LAMBDA(n,Endless(n+1))',
  Loop: 'Loop+1',
  Twice: 'LAMBDA(x,x*2)',
  Plus: 'LAMBDA(a,[b],IF(ISOMITTED(b),a,a+b))',
  Uk: 'LAMBDA(g,g("05/12/2026")+0*DATEVALUE("25/12/2026"))',
  Later: 'IF(TRUE,,5)',
}).map(([name, f]) => [name.toLowerCase(), parseFormula(f)]))
const provider: CellProvider = {
  value: () => null,
  bounds: () => ({ rows: 10, cols: 10 }),
  hasSheet: (n) => n === 'S',
  name: (n) => names.get(n.toLowerCase()),
}
const ctx = { provider, sheet: 'S', r: 9, c: 9 }
const ev = (f: string) => evaluateFormula(f, ctx)
const NUM = new FormulaError('#NUM!')
/** a function that calls itself `n` times: `body` with what it gives at the end, and how it calls itself */
const itself = (body: string, n: number) => `LET(f,LAMBDA(me,n,${body}),f(f,${n}))`
const ms = (f: () => void) => {
  const t = performance.now()
  f()
  return performance.now() - t
}

describe('a LAMBDA that calls itself', () => {
  test('is computed 1,000 calls deep, and is #NUM! past that', () => {
    const count = (n: number) => ev(itself('IF(n=0,0,1+me(me,n-1))', n))
    for (const n of [190, 200, 300, 400, 999]) expect(count(n)).toBe(n)
    for (const n of [1000, 1100, 100000]) expect(count(n)).toEqual(NUM)
    expect(ev('Down(400)')).toBe(400)
    expect(ev('Down(1100)')).toEqual(NUM)
  })

  test('whatever its body is made of', () => {
    const bodies: [string, string][] = [
      ['LET', 'LET(x,n-1,y,x,IF(n=0,0,LET(z,me(me,x),z+1)))'],
      ['IFS', 'IFS(n=0,0,n>0,1+me(me,n-1))'],
      ['SWITCH', 'SWITCH(n,0,0,1+me(me,n-1))'],
      ['CHOOSE', 'CHOOSE(1+(n>0),0,1+me(me,n-1))'],
      ['IFERROR', 'IF(n=0,0,IFERROR(1/0,1+me(me,n-1)))'],
      ['an IF of an array', 'IF(n=0,0,SUM(IF({TRUE,FALSE},1+me(me,n-1),0)))'],
      ['arguments of functions', 'IF(n=0,0,ROUND(ABS(SUM(MAX(MIN(1+me(me,n-1))))),0))'],
      ['many functions in one another', `IF(n=0,0,${'IF(n>0,'.repeat(60)}1+me(me,n-1)${')'.repeat(60)})`],
      ['MAP', 'IF(n=0,0,1+SUM(MAP({1},LAMBDA(x,me(me,n-1)))))'],
      ['REDUCE', 'IF(n=0,0,REDUCE(1,{1},LAMBDA(a,x,a+me(me,n-1))))'],
      ['SCAN', 'IF(n=0,0,SUM(SCAN(1,{1},LAMBDA(a,x,a+me(me,n-1)))))'],
      ['BYROW', 'IF(n=0,0,1+SUM(BYROW({1},LAMBDA(x,me(me,n-1)))))'],
      ['BYCOL', 'IF(n=0,0,1+SUM(BYCOL({1},LAMBDA(x,me(me,n-1)))))'],
      ['MAKEARRAY', 'IF(n=0,0,1+SUM(MAKEARRAY(1,1,LAMBDA(x,y,me(me,n-1)))))'],
    ]
    const wrong = bodies.flatMap(([what, body]) => {
      const v = ev(itself(body, 400))
      return v === 400 ? [] : [`${what}: ${v instanceof FormulaError ? v.code : v}`]
    })
    expect(wrong).toEqual([])
    // what it gives on the way, not a count: a text turned round, two that call each other, one that gives another
    const text = 'Ab1'.repeat(150)
    const back = [...text].reverse().join('')
    expect(ev(`LET(r,LAMBDA(me,t,IF(LEN(t)<2,t,me(me,MID(t,2,LEN(t)))&LEFT(t))),r(r,"${text}"))`)).toBe(back)
    expect(ev(`Back("${text}")`)).toBe(back)
    expect([ev('Isdual(401)'), ev('Isdual(400)')]).toEqual([false, true])
    expect(ev('LET(f,LAMBDA(me,LAMBDA(n,IF(n=0,0,1+me(me)(n-1)))),f(f)(400))')).toBe(400)
  })

  test('gives the same wherever it is called from: in its first call and in its 300th', () => {
    const parts = [
      '{1,2;3,4}', 'C3:D4', 'NA()', 'IF(TRUE,,5)', 'LET(a,1,b,a+1,a*10+b)', 'LAMBDA(x,[y],IF(ISOMITTED(y),x,y))(3)', 'LAMBDA(x,x)(1,2)', 'LAMBDA(x,x/0)(1)', 'LAMBDA(x,x+1)',
      'IFERROR(MAP({1,2},3),7)', 'IFERROR(REDUCE(0,{1,2},LAMBDA(a,x,a/0)),7)', 'IFERROR(MAP({1,0,2},LAMBDA(x,1/x)),7)', 'MAP({1,2},{3;4},LAMBDA(a,b,a+b))', 'MAP({1,2,3},Twice)', 'MAP({1,-2},ABS)',
      'REDUCE(,{1,2,3},LAMBDA(a,x,a*10+x))', 'SCAN(0,{1,2;3,4},LAMBDA(a,x,a+x))', 'BYROW({1,2;3,4},LAMBDA(r,SUM(r)))', 'BYCOL({1,2;3,4},MAX)', 'MAKEARRAY(2,3,LAMBDA(r,c,r*10+c))', 'MAKEARRAY(0,3,LAMBDA(r,c,1))',
      'GROUPBY({1;2;1},{4;5;6},LAMBDA(x,SUM(x)),0,0)', 'GROUPBY({1;2;1},{4;5;6},SUM,0,0)', 'Twice(4)', 'Plus(1)', 'Plus(1,2)', 'Plus(1,)', 'Down(20)', 'SUM(MAP({1,2,3},LAMBDA(x,Down(x))))',
      // (an argument left out that a name hands on, before a call that is waited for)
      'COUNT(Later,Twice(1))', 'HSTACK(Later,Twice(1))&"|"', 'IF(ISBLANK(Later),Twice(1),Twice(2))',
      'LET(k,10,add,LAMBDA(x,x+k),k,1,add(5))', 'CHOOSE({1,2},LAMBDA(x,x)(1),2)', 'IF({TRUE,FALSE},LAMBDA(x,x)(1),2)', 'SUM(OFFSET(C3,{0,1,2},0),LAMBDA(x,x)(1))',
      // (dates are read as where the LAMBDA is called, unless it has one of its own)
      'Uk(LAMBDA(x,DATEVALUE(x)))', 'Uk(LAMBDA(x,DATEVALUE(x)+0*DATEVALUE("12/25/2026")))', 'LAMBDA(g,g("05/12/2026"))(LAMBDA(x,DATEVALUE(x)))', 'MAP({"05/12/2026"},LAMBDA(x,DATEVALUE(x)))',
    ]
    for (const part of parts) {
      const at = (n: number) => evaluateDynamic(parseFormula(itself(`IF(n=0,${part},me(me,n-1))`, n)), ctx)
      expect([part, at(300)]).toEqual([part, at(1)])
      expect([part, at(1)]).toEqual([part, evaluateDynamic(parseFormula(`IF(TRUE,${part})`), ctx)])
    }
    expect(ev(itself('IF(n=0,Uk(LAMBDA(x,DATEVALUE(x))),me(me,n-1))', 300))).toBe(46361)
  })

  test('works out once what is before the call in its body: a random number is drawn once', () => {
    // (each level hands its number down, and compares what comes back with it)
    expect(ev('LET(f,LAMBDA(me,n,r,IF(n=0,r,LET(s,RAND(),IF(me(me,n-1,s)=s,r,NA())))),f(f,400,7))')).toBe(7)
    expect(ev('LET(f,LAMBDA(me,n,r,IF(n=0,r,LET(s,RANDARRAY(2,2),IF(AND(me(me,n-1,s)=s),r,NA())))),SUM(f(f,400,{3,4})))')).toBe(7)
  })

  test('gives arrays and references from its end', () => {
    expect(evaluateDynamic(parseFormula(itself('IF(n=0,{1,2;3,4},me(me,n-1)+1)', 400)), ctx)).toEqual([[401, 402], [403, 404]])
    expect(ev(itself('IF(n=0,C3:E5,me(me,n-1))', 400).replace(/^(.*)$/, 'ROWS($1)+COLUMN(INDEX($1,1,1))'))).toBe(6)
    // calls of many: each of an array, and each in the one before
    expect(ev(itself('IF(n=0,0,MAX(MAP(SEQUENCE(3),LAMBDA(x,IF(x=2,1+me(me,n-1),0)))))', 300))).toBe(300)
    expect(ev('LET(f,LAMBDA(me,n,IF(n<2,n,me(me,n-1)+me(me,n-2))),g,LAMBDA(me,n,IF(n=0,f(f,15),me(me,n-1))),g(g,300))')).toBe(610)
  })

  test('without end is #NUM! soon', () => {
    const endless = [
      itself('me(me,n+1)', 1), itself('me(me,n+1)+me(me,n+1)', 1), itself('IF(n>600,me(me,n+1)+me(me,n+1),me(me,n+1))', 1),
      itself('IFERROR(me(me,n+1)+me(me,n+2),me(me,n+1))', 1), itself('SUM(MAP(SEQUENCE(50),LAMBDA(x,me(me,n+x))))', 1),
      itself('REDUCE(0,SEQUENCE(50),LAMBDA(a,x,a+me(me,n+x)))', 1), 'Endless(1)', 'Loop',
    ]
    for (const f of endless) {
      let v: unknown
      expect(ms(() => (v = ev(f)))).toBeLessThan(3000)
      expect([f, v]).toEqual([f, NUM])
    }
  })

  test('with an end, but twice as many calls at each level, is #NUM! after half a million calls once it is deep', () => {
    // (a body that waits for two calls reads the cell up to three times)
    let reads = 0
    const counting = { ...ctx, provider: { ...provider, value: () => (reads++, 0) } }
    const of = (n: number) => evaluateFormula(itself('IF(n<2+A1,n,me(me,n-1)+me(me,n-2))', n), counting)
    expect([of(200), reads > 500_000, reads < 1_500_000]).toEqual([NUM, true, true])
    // (and one that is not so deep goes on as before)
    expect(of(20)).toBe(6765)
  }, 30000)

  test('keeps no array that is used up while it waits for the calls below', () => {
    const heap = () => (Bun.gc(true), process.memoryUsage().heapUsed)
    let low = 0
    const weighing = { ...ctx, provider: { ...provider, value: () => ((low = heap()), 0) } }
    // (the same where another function is given them)
    for (const sum of ['SUM(SEQUENCE(20000))', 'LAMBDA(v,SUM(v))(SEQUENCE(20000))', 'SUM(BYROW(SEQUENCE(20,1000),SUM))']) {
      const before = heap()
      expect(evaluateFormula(itself(`IF(n=0,A1,${sum}-200010000+me(me,n-1))`, 150), weighing)).toBe(0)
      // (150 arrays of 20,000 numbers are some 190 MB)
      expect([sum, low - before < 40e6]).toEqual([sum, true])
    }
  })

  test('gives the same with much of the stack in use, as when many cells wait for it', () => {
    const inside = (f: string) => `${'IF(TRUE,'.repeat(110)}${f}${')'.repeat(110)}`
    const group = (n: number) => itself('IF(n=0,0,1+SUM(INDEX(GROUPBY({1},{1},LAMBDA(x,me(me,n-1)),0,0),1,2)))', n)
    const of: [string, unknown][] = [
      // (more than a third of the calls one formula may make)
      ['REDUCE(0,SEQUENCE(1800,2000),LAMBDA(a,x,a+1))', 3_600_000],
      // (GROUPBY calls its function by itself, on the stack)
      [group(16), 16], [group(17), NUM],
      // a function of the engine given as a value
      [`LET(m,MAP,${itself('IF(n=0,0,1+SUM(m({1},LAMBDA(x,me(me,n-1)))))', 60)})`, 60],
      ['LET(q,RANDBETWEEN,f,LAMBDA(me,n,r,IF(n=0,r,LET(s,q(1,10^9),IF(me(me,n-1,s)=s,r,NA())))),f(f,20,7))', 7],
    ]
    for (const [f, want] of of) expect([f, ev(f), ev(inside(f))]).toEqual([f, want, want] as never)
  }, 30000)

  test('leaves no trace when it ends in an error', () => {
    for (let i = 0; i < 300; i++) {
      expect(ev(`IFERROR(${itself('IF(n=0,1/0,1+me(me,n-1))', i)},7)`)).toBe(7)
      expect(ev(itself('IF(n=0,INDEX({1,2},9),SUM(MAP(1,LAMBDA(x,me(me,n-1)))))', i))).toEqual(new FormulaError('#REF!'))
    }
    expect(formula.crowded()).toBe(false)
  })
})

test('many operators in a row are worked out from the first on', () => {
  expect(ev(Array.from({ length: 4000 }, (_, i) => i).join('+'))).toBe(7998000)
  expect(ev(`1${'*2-1'.repeat(2000)}&"a"${'&"b"'.repeat(3)}="-3997abbb"`)).toBe(true)
  expect(ev('1+1/0+NA()')).toEqual(new FormulaError('#DIV/0!'))
  expect(ev('10-4-3&"x"&2^3^2&-2^2')).toBe('3x644')
  expect(evaluateDynamic(parseFormula('{1,2}+{10;20}+C3:D3*2-1'), ctx)).toEqual([[10, 11], [20, 21]])
})

describe('formulas that read one another', () => {
  const fx = (s: string) => s.replace(/\b(LET|LAMBDA)\(/g, '_xlfn.$1(').replace(/\b(f|me|n|r)\b(?=[,(+\-=)>])/g, '_xlpm.$1')
  const open = async (grid: (CellSpec | null)[][]) => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }], calcPr: '<calcPr fullCalcOnLoad="1"/>' }))
    // (they are computed a moment after the sheet is read)
    while (!o.events.some((e) => e.event === 'xlsx:progress' && e.data.recalc)) await new Promise((r) => setTimeout(r, 5))
    return o
  }

  test('a column of 200, each with a function 100 calls deep that reads the next', async () => {
    const o = await open(Array.from({ length: 200 }, (_, i) => [i === 199 ? 1 : { f: fx(`LET(f,LAMBDA(me,n,IF(n=0,A${i + 2},me(me,n-1)+1)),f(f,100))`), v: 0 }]))
    expect([await o.shown(0, 0, 0), await o.shown(0, 150, 0), await o.shown(0, 198, 0)]).toEqual(['19901', '4901', '101'])
  })

  test('a function in a cell of the older language gives the same when a chain of others reads it first', async () => {
    const shown = async (len: number) => {
      const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(Array.from({ length: len + 2 }, (_, i) => [
        i < len ? { f: `IF(1,IF(1,(((A${i + 2}&"")))))` } : i === len ? { f: 'LAMBDA(x,SUM(--BYROW($C$1:$D$2,ISNUMBER)))(1)' } : null, null, i < 2 ? i + 1 : null, i < 2 ? i + 3 : null,
      ])) }] }))
      return o.shown(0, 0, 0)
    }
    for (const len of [0, 20, 24, 44, 47]) expect([len, await shown(len)]).toEqual([len, '#CALC!'])
  })

  test('a function that goes down 400 cells, none of them computed before it', async () => {
    const o = await open(Array.from({ length: 400 }, (_, i) => [i ? { f: `C${i + 1}*2`, v: 0 } : { f: fx('LET(f,LAMBDA(me,r,IF(r>400,0,INDEX(A:A,r)+me(me,r+1))),f(f,2))'), v: 0 }, null, i + 1]))
    expect(await o.shown(0, 0, 0)).toBe(String(400 * 401 - 2))
  })
})
