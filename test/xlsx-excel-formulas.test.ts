import { describe, expect, test } from 'bun:test'
import { asExcel, excelFault, formulaForFile, type Book } from '../src/core/xlsx/formula/excel'
import { excelArity, MACRO_NAMES } from '../src/core/xlsx/formula/excel-names'
import { FUNCTIONS } from '../src/core/xlsx/formula/functions'
import { stripFunctionPrefixes, withFunctionPrefixes } from '../src/core/xlsx/formula'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { excelFormula } from '../src/core/legacy/odf/ods-formula'
import { parseFormula } from '../src/core/xlsx/formula/parser'
import { at, book, openBook, rows, type Opened, type CellSpec } from './xlsx-builder'

const SHEET = 'xl/worksheets/sheet1.xml'

const sheets = () =>
  book({ sheets: [{ name: 'S', rows: rows([[1, 2, 3, 4], [5, 6, 7, 8]]) }, { name: 'T2', rows: rows([[10], [20], [30]]) }] })

/** what cell (0, c) of the saved sheet holds between its tags */
const held = (xml: string, ref: string) => new RegExp(`<c r="${ref}"[^>]*>(.*?)</c>`).exec(xml)?.[1] ?? ''

async function typed(o: Opened, input: string, ref = 'F1') {
  await o.set(0, ref, input)
  const { r, c } = at(ref)
  return { bar: await o.formula(0, r, c), shown: await o.shown(0, r, c), file: held(await (await o.save()).text(SHEET), ref) }
}

const validated = (o: Opened, input: string) =>
  o.engine.call('xlsx.set', [0, [{ ...at('F1'), input }], { validate: true }]).then(
    () => '',
    (e: Error) => e.message,
  )

describe('what is typed is a formula Excel reads, or is refused, or is a text', () => {
  // [typed, what the file holds in <f>, what the cell shows]
  const READ: [string, string, string][] = [
    ['=SUM (A1:B1)', 'SUM(A1:B1)', '3'],
    ['=IF (A1>40,"High","Low")', 'IF(A1&gt;40,"High","Low")', 'Low'],
    ['=D2\u2013C2', 'D2-C2', '1'],
    ['=IF(C2\u22655,1,0)', 'IF(C2&gt;=5,1,0)', '1'],
    ['=A1\u00d7B1\u00f7A1', 'A1*B1/A1', '2'],
    ['=A1&\u201cx\u2013"y"\u201d', 'A1&amp;"x\u2013""y"""', '1x\u2013"y"'],
    ['="a\u00a0\u2013b"', '"a\u00a0\u2013b"', 'a\u00a0\u2013b'],
    ['=SUM(\u00a0A1:B1)\u00a0+1', 'SUM( A1:B1) +1', '4'],
    ['=COUNTA(A1:A)', 'COUNTA(A1:A$1048576)', '2'],
    ['=SUM(C1:C)', 'SUM(C1:C$1048576)', '10'],
    ['=SUM(B1:.B100)', 'SUM(_xlfn._TRO_TRAILING(B1:B100))', '8'],
    ['=SUM(S!A.:.A)', 'SUM(_xlfn._TRO_ALL(S!A:A))', '6'],
    ['=LET(x1,2,x1*3)', '_xlfn.LET(_xlpm.x1_,2,_xlpm.x1_*3)', '6'],
    ['=LET(qty1,B2,qty1*2)', '_xlfn.LET(_xlpm.qty1_,B2,_xlpm.qty1_*2)', '12'],
    ['=LET(a,A1,A1,a+1,A1)', '_xlfn.LET(_xlpm.a,A1,_xlpm.A1_,_xlpm.a+1,_xlpm.A1_)', '2'],
    ['=LAMBDA(s1,v1,s1*v1)(2,3)', '_xlfn.LAMBDA(_xlpm.s1_,_xlpm.v1_,_xlpm.s1_*_xlpm.v1_)(2,3)', '6'],
    ['=LAMBDA(x,[y],IF(ISOMITTED(y),x,x*y))(5)', '_xlfn.LAMBDA(_xlpm.x,_xlop.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.x*_xlpm.y))(5)', '5'],
    ['=SPLIT("a b"," ")', '_xludf.SPLIT("a b"," ")', 'a'],
    ['=EVALUATE("1+2")', '_xludf.EVALUATE("1+2")', '#NAME?'],
    ['=NEXT()', '_xludf.NEXT()', '#NAME?'],
    ['+A1-B1', '+A1-B1', '-1'],
    ['+SUM (A1:B1)', '+SUM(A1:B1)', '3'],
    ['=SUM(T2!A2:A)', 'SUM(T2!A2:A$1048576)', '50'],
    ["=COUNTA('T2'!A2:A)", "COUNTA('T2'!A2:A$1048576)", '2'],
    ['=SUM\uff08A1\uff0cT2!A1\uff09\uff0b1', 'SUM(A1,T2!A1)+1', '12'],
    ['=SUM \uff08A1\uff1aB1\uff09', 'SUM(A1:B1)', '3'],
    ['=SUM(T2!A1:A3)', 'SUM(T2!A1:A3)', '60'],
    // what other programs let one leave out
    ['=ROUND(D2/3)', 'ROUND(D2/3,0)', '3'],
    ['=ROUND(D2/3', 'ROUND(D2/3,0)', '3'],
    ['=ROUNDUP(A1/3)+ROUNDDOWN( D2/3 )', 'ROUNDUP(A1/3,0)+ROUNDDOWN( D2/3 ,0)', '3'],
    ['=CEILING(A1/3)', 'CEILING(A1/3,1)', '1'],
    ['=FLOOR(ROUND(-D2/3))', 'FLOOR(ROUND(-D2/3,0),1)', '-3'],
    ['=ROUND(D2/3,1)', 'ROUND(D2/3,1)', '2.7'],
    ['=ROUND(D2/3,)', 'ROUND(D2/3,)', '3'],
    // values that are worked out first
    ['=COUNTIF(A1:B2*2,">4")', 'SUM(IFERROR(--(A1:B2*2&gt;4),0*ROWS(A1:B2)))', '2'],
    ['=SUMIF(MOD(A1:D1,2),1,A2:D2)', 'SUM(IF(IFERROR(MOD(A1:D1,2)=1,FALSE)/(COLUMNS(A1:D1)=COLUMNS(A2:D2)),A2:D2))', '12'],
    ['=1/COUNTIF(MOD(A1:D1,2),2*3-4)', '1/SUM(IFERROR(--(MOD(A1:D1,2)=(2*3-4)),0*ROWS(A1:D1)))', '#DIV/0!'],
    ['=10/AVERAGEIF(MOD(A1:D1,2),1,A2:D2)', '10/AVERAGE(IF(IFERROR(MOD(A1:D1,2)=1,FALSE)/(COLUMNS(A1:D1)=COLUMNS(A2:D2))*(1-ISBLANK(A2:D2)),A2:D2,""))', '1.666666667'],
    ['=COUNTIF(A1:D1,COUNTIF(A1:D1*1,">3"))', 'COUNTIF(A1:D1,SUM(IFERROR(--(A1:D1*1&gt;3),0*ROWS(A1:D1))))', '1'],
    ['=COUNTIF(MOD(A1:D1,A2:D2),"<>1")', 'SUM(IFERROR(--(MOD(A1:D1,A2:D2)&lt;&gt;1),1+0*ROWS(A1:D1)*ROWS(A2:D2)))', '3'],
    ['=COUNTIF(TEXT(A1:D1,"yyyy-mm"),"1900-01")', 'SUM(IFERROR(--(TEXT(A1:D1,"yyyy-mm")="1900-01"),0*ROWS(A1:D1)))', '4'],
    ['=COUNTIF(YEAR(A1:D1),YEAR(TODAY()))', 'SUM(IFERROR(--(YEAR(A1:D1)=YEAR(TODAY())),0*ROWS(A1:D1)))', '0'],
    ['=SUMIF(A1:D1*MAX(A2:B2)*$A$1,12,A2:D2)', 'SUM(IF(IFERROR(A1:D1*MAX(A2:B2)*$A$1=12,FALSE)/(COLUMNS(A1:D1)=COLUMNS(A2:D2))/(ROWS(A2:B2)&gt;0)/(ROWS($A$1)&gt;0),A2:D2))', '6'],
    ['=COUNTIF(IF(A1:D1>2,"yes","no"),"yes")', 'SUM(IFERROR(--(IF(A1:D1&gt;2,"yes","no")="yes"),0*ROWS(A1:D1)))', '2'],
    ['=COUNTIF(IF(A1>0,A1:D1,A2:D2),2)', 'COUNTIF(IF(A1&gt;0,A1:D1,A2:D2),2)', '1'],
    ['=SUMIF(IF(A1>5,A1:D1*1,0),0,A2:D2)', 'SUMIF(IF(A1&gt;5,A1:D1*1,0),0,A2:D2)', '5'],
    ['=COUNTIF((A1:D1),2)', 'COUNTIF((A1:D1),2)', '1'],
    ['=COUNTIF(A1:D1,">2")', 'COUNTIF(A1:D1,"&gt;2")', '2'],
  ]
  for (const [input, f, shown] of READ) {
    test(input, async () => {
      const got = await typed(await openBook(await sheets()), input)
      expect(got.file).toContain(`>${f}</f>`)
      expect(got.shown).toBe(shown)
    })
  }

  const REFUSED: [string, string][] = [
    ['=IF(D2>10,"Many","Few","Other")', 'IF: Too many'],
    ['=SUM()', 'SUM: Too few'],
    ['=ROUND()', 'ROUND: Too few'],
    ['=MROUND(C4/3', 'MROUND: Too few'],
    ['=VLOOKUP(1,A1:B2)', 'VLOOKUP: Too few'],
    ['=SUMIFS(A1:A2,B1:B2,1,C1:C2)', 'SUMIFS: Too few'],
    ['=SUMIF("a",1)', 'SUMIF: This argument'],
    ['=COUNTIFS(YEAR(A1:A2),2026)', 'COUNTIFS: This argument'],
    ['=COUNTIF(LEFT(A1:A2,1),"a*")', 'COUNTIF: This argument'],
    ['=COUNTIF(YEAR(A:A),"<>2026")', 'COUNTIF: This argument'],
    ['=COUNTIF({1,2,3},1)', 'COUNTIF: This argument'],
    ['=COUNTIF(A1:D1*2,C1)', 'COUNTIF: This argument'],
    ['=COUNTIF(A1:D1*2,">"&B1)', 'COUNTIF: This argument'],
    ['=COUNTIF(A1:D1-A2:D2,0)', 'COUNTIF: This argument'],
    ['=COUNTIF(TEXT(A1:D1,"hh:mm"),"0:00")', 'COUNTIF: This argument'],
    ['=COUNTIF(A1:D1&"","12:00")', 'COUNTIF: This argument'],
    // (a name of LET that is a function too)
    ['=LET(round,LAMBDA(x,x*2),round(5))', 'ROUND: Too few'],
    ['=LET(countif,LAMBDA(x,y,7),countif(A1:D1*2,4))', 'COUNTIF: This argument'],
    ['=COUNTIF(A1:D1&"",1234567890123456)', 'COUNTIF: This argument'],
    ['=COUNTIF(COUNTIF(A1:D1,A1:D1),1)', 'COUNTIF: This argument'],
    ['=COUNTIF(TEXT(A1:D1,"h:mm"),"<>0:00")', 'COUNTIF: This argument'],
    ['=COUNTIF(A1:D1&"",0.1+0.2)', 'COUNTIF: This argument'],
    ['=AVERAGEIF(YEAR(A1),1999)', 'AVERAGEIF: This argument'],
    ['=SUMIF(A1:D1&"",1)', 'SUMIF: This argument'],
    ['=SUBTOTAL(9,FILTER(A1:A2,A1:A2>0))', 'SUBTOTAL: This argument'],
    ['=LET(x,1,x,2,x)', 'LET: The same name'],
    ['=LET(1,2,3)', 'LET: A name'],
    ['=LET(x1,A1,SUM(x1:B1))', 'LET: A name'],
    ['=LAMBDA(x,)(5)', 'LAMBDA: There is nothing'],
    ['=C(1)', 'C: C and R'],
    ['=1E308*10', 'The number is larger'],
    ['=SUM({1E308,1})', 'The number is larger'],
    // what these give is an array to Excel, also where it is the cells they were given
    ['=COUNTIF(IFERROR(A1:A2,0),">100")', 'COUNTIF: This argument'],
    ['=SUMIF(A1:A2,1,IFNA(B1:B2,0))', 'SUMIF: This argument'],
    ['=SUMIFS(CHOOSECOLS(A1:B2,1),A1:A2,1)', 'SUMIFS: This argument'],
    ['=ROW(CHOOSEROWS(A1:B2,1))', 'ROW: This argument'],
    ['=RANK(1,EXPAND(A1:A2,3))', 'RANK: This argument'],
    ['=DSUM(SORT(A1:B2),1,C1:C2)', 'DSUM: This argument'],
    ['=DAVERAGE(FILTER(A1:B2,A1:A2>0),1,C1:C2)', 'DAVERAGE: This argument'],
    ['=CELL("row",5)', 'CELL: This argument'],
    ['=ISFORMULA(5)', 'ISFORMULA: This argument'],
    ['=FORMULATEXT("A1")', 'FORMULATEXT: This argument'],
    ['=PHONETIC(T(A1))', 'PHONETIC: This argument'],
    // nothing, and an error
    ['=SUBTOTAL(9,,A1:A2)', 'SUBTOTAL: This argument'],
    ['=SUBTOTAL(9,A1:A2,)', 'SUBTOTAL: This argument'],
    ['=MAXIFS(B1:B2,,1)', 'MAXIFS: This argument'],
    ['=SUMIF(A1:A2,1,)', 'SUMIF: This argument'],
    ['=RANK(4,#N/A,1)', 'RANK: This argument'],
    ['=COUNTIF((#N/A),1)', 'COUNTIF: This argument'],
    // half a pair
    ['=IFS(B2>=50,"pass","fail")', 'IFS: Too few'],
    ['=SORTBY(A1:A2,B1:B2,1,A1:A2)', 'SORTBY: Too few'],
    ['=REDUCE(B1:B2,LAMBDA(a,x,a+x))', 'REDUCE: Too few'],
    ['=SCAN(B1:B2,LAMBDA(a,x,a+x))', 'SCAN: Too few'],
    ['=1E-310+1', 'The number is closer to 0'],
    ['=-1E-400', 'The number is closer to 0'],
    ['=SUM({-1E-310,1})', 'The number is closer to 0'],
  ]
  for (const [input, message] of REFUSED) {
    test(input, async () => {
      const o = await openBook(await sheets())
      expect(await validated(o, input)).toStartWith(message)
      expect(await o.formula(0, 0, 5)).toBeUndefined()
      // (set without asking, by the controller or a paste: the text, which a file holds)
      const got = await typed(o, input)
      expect([got.bar, got.shown]).toEqual([undefined, input])
      expect(got.file).not.toContain('<f')
    })
  }

  for (const input of ['+7:00', '=-5:00', '=(1,2)', '=A1:5', '=SUM(A1:IFERROR(B1,0))', '=SUM((A1,SUM(1)))', '=0E-400', '=0E400', '=A1+A2:(A1+1)', '=A1\u2248B1', '=$A', '=C+1',
    // (signs of running text are mended in a formula only: they do not make one)
    '+A1\u2013B1', '-5\u201310', '+10\u201315', '+49\u201389\u20131234567', '+1\u2013800\u2013555\u20131234', '- Q1\u2013Q4', '-A1\u00d7B1']) {
    test(`${input} stays a text`, async () => {
      const got = await typed(await openBook(await sheets()), input)
      expect([got.bar, got.shown]).toEqual([undefined, input])
      expect(got.file).not.toContain('<f')
    })
  }

  test('a text longer than Excel takes in a formula is written in parts, and is the same text', async () => {
    const o = await openBook(await sheets())
    const long = (n: number, of = 'y') => of.repeat(n)
    const list: [string, string, string][] = [
      [`=LEN("${long(600)}")`, `LEN("${long(255)}"&amp;"${long(255)}"&amp;"${long(90)}")`, '600'],
      // (a doubled quote and a character of two units stay whole: 127 of them to a part)
      [`=LEN("${long(150, '""')}")`, `LEN("${long(127, '""')}"&amp;"${long(23, '""')}")`, '150'],
      [`=LEN("${long(150, '\u{1F600}')}")`, `LEN("${long(127, '\u{1F600}')}"&amp;"${long(23, '\u{1F600}')}")`, '300'],
      // beside what binds closer than a join does
      [`=-"${long(256, '0')}"+5`, `-("${long(255, '0')}"&amp;"0")+5`, '5'],
      [`="${long(256, '0')}"%+5`, `("${long(255, '0')}"&amp;"0")%+5`, '5'],
      [`=1+"${long(256, '0')}"`, `1+("${long(255, '0')}"&amp;"0")`, '1'],
      [`="${long(256)}"="${long(256)}"`, `"${long(255)}"&amp;"y"="${long(255)}"&amp;"y"`, 'TRUE'],
      [`=LEN("a"&"${long(256)}"&"b")`, `LEN("a"&amp;"${long(255)}"&amp;"y"&amp;"b")`, '258'],
      [`=LEN("${long(255)}")`, `LEN("${long(255)}")`, '255'],
    ]
    for (const [input, file, shown] of list) {
      expect(await validated(o, input)).toBe('')
      const got = await typed(o, input)
      expect([got.shown, got.file]).toEqual([shown, expect.stringContaining(`>${file}</f>`)])
    }
  })

  test('what is wrong with the cells themselves is no count of 0', async () => {
    const o = await openBook(await sheets())
    const list = [['COUNTIF(YEAR(#),2026)', '0'], ['COUNTIF(#*2,"<>2")', '3'], ['SUMIF(#*2,4)', '4'], ['SUMIF(MOD(#,2),1,A2:D2)', '12'], ['COUNTIF(MOD(#,A2:D2),1)', '1']]
    for (const [f, shown] of list) {
      await o.set(0, 'F1', '=' + f.replace('#', 'A1:D1'))
      expect([f, await o.shown(0, 0, 5)]).toEqual([f, shown])
      // (a sheet there is none of)
      await o.set(0, 'F1', '=' + f.replace('#', 'Gone!A1:D1'))
      expect([f, await o.shown(0, 0, 5)]).toEqual([f, '#REF!'])
    }
    // a name there is none of
    await o.set(0, 'F1', '=COUNTIF(YEAR(Daets),2026)')
    expect([await o.formula(0, 0, 5), await o.shown(0, 0, 5)]).toEqual(['=SUM(IFERROR(--(YEAR(Daets)=2026),0*ROWS(Daets)))', '#NAME?'])
    // the cells are deleted
    await o.set(0, 'F4', '=COUNTIF(T2!A1:A3*2,20)')
    expect(await o.shown(0, 3, 5)).toBe('1')
    await o.engine.call('xlsx.sheetOp', [1, { op: 'deleteCols', at: 0, n: 1 }])
    expect(await o.shown(0, 3, 5)).toBe('#REF!')
  })

  test('a total whose ranges are no longer of one size, or are gone, is an error and no other number', async () => {
    const dates: CellSpec[][] = [[46043, 46079, 1, 2], [46085, 46100, 10, 20], [46120, 45000, 100, 200]]
    const open = async () => openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]) }, { name: 'D', rows: rows(dates) }, { name: 'T', rows: rows([[1], [2], [3]]) }] }))
    const list: [string, string, [number, string, number, number][], string][] = [
      // (each: typed, its value, what is deleted on which sheet, and the value then)
      ['SUMIF(YEAR(D!A1:B3),2026,D!C1:D3)', '133', [[1, 'deleteCols', 1, 1]], '#DIV/0!'],
      ['AVERAGEIF(YEAR(D!A1:B3),2026,D!C1:D3)', '26.6', [[1, 'deleteCols', 1, 1]], '#DIV/0!'],
      ['SUMIF(YEAR(D!A1:B2),2026,D!C1:D2)', '33', [[1, 'deleteCols', 3, 1]], '#DIV/0!'],
      ['SUMIF(YEAR(D!A1:A2),2026,T!A1:A2)', '3', [[1, 'deleteRows', 1, 1]], '#DIV/0!'],
      ['SUMIF(YEAR(D!A1:A3),2026,D!C1:C3)', '111', [[1, 'deleteRows', 1, 1]], '101'],
      ['SUMIF(YEAR(D!A1:A3),2026,D!C1:C3)', '111', [[1, 'deleteRows', 1, 2]], '1'],
      ['SUMIF(YEAR(D!A1:A3),2024,D!C1:C3)', '0', [[1, 'deleteCols', 2, 1]], '#REF!'],
      ['SUMIF(YEAR(D!A1:A3),2024,D!C1:C3)', '0', [[1, 'deleteCols', 0, 1]], '#REF!'],
      ['AVERAGEIF(YEAR(D!A1:A3),2024,D!C1:C3)', '#DIV/0!', [[1, 'deleteCols', 2, 1]], '#REF!'],
      ['SUMIF(YEAR(D!A1:A3)*T!A1,2026,D!C1:C3)', '111', [[2, 'deleteRows', 0, 1]], '#REF!'],
      // (cells that one number is made of may be fewer, also where they were as many)
      ['SUMIF(D!C1:C3*MAX(T!A1:A3),">3",D!D1:D3)', '220', [[2, 'deleteRows', 0, 1]], '220'],
      ['SUMIF(D!C1:C3/SUM(T!A1:A3),">1",D!D1:D3)', '220', [[2, 'insertRows', 1, 1]], '220'],
      ['SUMIF(D!C1:C3*MAX(D!C1:C3),">100",D!D1:D3)', '220', [[1, 'deleteRows', 0, 1]], '220'],
    ]
    for (const [f, before, edits, after] of list) {
      const o = await open()
      expect([f, await validated(o, `=${f}`), await o.shown(0, 0, 5)]).toEqual([f, '', before])
      for (const [sheet, op, at, n] of edits) await o.engine.call('xlsx.sheetOp', [sheet, { op, at, n }])
      expect([f, await o.shown(0, 0, 5)]).toEqual([f, after])
    }
    // an average of which one row is left, and none is asked for
    const o = await open()
    await o.set(0, 'F1', '=AVERAGEIF(YEAR(D!A2:A3),2024,D!C2:C3)')
    await o.engine.call('xlsx.sheetOp', [1, { op: 'deleteRows', at: 2, n: 1 }])
    expect(await o.shown(0, 0, 5)).toMatch(/^#(?:VALUE|DIV\/0)!$/)
  })

  test('the total of an amount typed so is shown as an amount', async () => {
    const o = await openBook(await sheets())
    await o.set(0, 'A2', '$5')
    for (const f of ['SUMIF(MOD(A1:D1,2),1,A2:D2)', 'AVERAGEIF(MOD(A1:D1,2),1,A2:D2)']) {
      await o.set(0, 'F1', '')
      await o.set(0, 'F1', `=${f}`)
      expect([f, await o.shown(0, 0, 5)]).toEqual([f, expect.stringContaining('$')])
    }
    // (not where the other case has a unit of its own)
    await o.set(0, 'A3', '50%')
    await o.set(0, 'F1', '')
    await o.set(0, 'F1', '=SUM(IF(A1:D1>9,A3:D3,A2:D2))')
    expect(await o.shown(0, 0, 5)).not.toContain('%')
  })

  test('the name of a function Excel does not have stays as typed: an add-in may have it, and a row put in above does not change that', async () => {
    const rule = '<dataValidations count="1"><dataValidation type="custom" sqref="H2"><formula1>BDP(A2)&gt;0</formula1></dataValidation></dataValidations>'
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1, 2, 3, 4], [5, 6, 7, 8]]), tail: rule }] }))
    const theirs = ['BDP(A2,"PX_LAST")', 'USDOLLAR(A2)', 'THAIDIGIT(A2)', 'CONTOSO.ADD(A2,1)', 'MyUdf(A2)', 'FLATTEN(A2:B2)', 'JOIN(",",A2:B2)']
    for (const [i, f] of theirs.entries()) await o.set(0, `F${i + 1}`, `=${f}`)
    const file = async () => (await o.save()).text(SHEET)
    let xml = await file()
    for (const [i, f] of theirs.entries()) expect(held(xml, `F${i + 1}`)).toContain(`>${f}</f>`)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 1 }])
    xml = await file()
    for (const [i, f] of theirs.entries()) expect(held(xml, `F${i + 2}`)).toContain(`>${f.replace(/([AB])2/g, '$13')}</f>`)
    expect(xml).toContain('<formula1>BDP(A3)&gt;0</formula1>')
    expect(xml).not.toContain('_xludf')
  })

  test('a sheet renamed to a name with a sign gets quotes, in formulas and in the file', async () => {
    for (const name of ['T1\u2013T6', 'A\u20ab', '\u2713', 'x\u20acy']) {
      const o = await openBook(await sheets())
      await o.set(0, 'F1', '=SUM(T2!A1:A3)')
      await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 1, name }])
      expect(await o.formula(0, 0, 5)).toBe(`=SUM('${name}'!A1:A3)`)
      expect(held(await (await o.save()).text(SHEET), 'F1')).toContain(`>SUM('${name}'!A1:A3)</f>`)
    }
  })

  test('#CALC! and #SPILL! are written as #VALUE!, and are what they were when read again', async () => {
    const o = await openBook(await sheets())
    await o.set(0, 'F1', '=FILTER(A1:A2,A1:A2>99)')
    await o.set(0, 'G2', 'x')
    await o.set(0, 'G1', '=SEQUENCE(2)')
    const saved = await o.save()
    const xml = await saved.text(SHEET)
    expect(xml).not.toContain('<v>#CALC!')
    expect(xml).not.toContain('<v>#SPILL!')
    const again = await openBook(saved.blob)
    const shown = async () => [await again.shown(0, 0, 5), await again.shown(0, 0, 6)]
    // (computed once all the sheets are read, the other one behind this one)
    for (let i = 0; i < 400 && (await shown()).includes('#VALUE!'); i++) await new Promise((r) => setTimeout(r, 5))
    expect(await shown()).toEqual(['#CALC!', '#SPILL!'])
  })

  test('a list whose source is a table column, or an array', async () => {
    const table = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Items" displayName="Items" ref="A1:A3"><tableColumns count="1"><tableColumn id="1" name="Item"/></tableColumns></table>'
    const o = await openBook(
      await book({
        sheets: [{ name: 'S', rows: rows([['Item'], ['Desk'], ['Lamp']]), tail: '<tableParts count="1"><tablePart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></tableParts>' }],
        parts: {
          'xl/tables/table1.xml': table,
          'xl/worksheets/_rels/sheet1.xml.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
        },
      }),
    )
    const rule = (source: string, r: number) => o.engine.call('xlsx.sheetOp', [0, { op: 'validate', range: { r0: r, c0: 4, r1: r, c1: 4 }, rule: { source } }])
    await rule('Items[Item]', 1)
    await rule('Items', 2)
    await expect(rule('{1,2,3}', 3)).rejects.toThrow()
    expect(((await o.engine.call('xlsx.listValues', [0, 1, 4])) as { values: string[] }).values).toEqual(['Desk', 'Lamp'])
    const xml = await (await o.save()).text(SHEET)
    expect(xml).toContain('<formula1>INDIRECT("Items[Item]")</formula1>')
    expect(xml).toContain('<formula1>INDIRECT("Items")</formula1>')
  })
})

describe('what Excel opens is taken', () => {
  const named: Book = { names: new Set(['cells1', 'five']) }
  // what may give cells is only known once it is computed: also where it gives a value, Excel opens the file
  const MAY = [
    'IF(TRUE,A2:A4,B2:B4)', 'IF(TRUE,5,6)', 'IF(TRUE,IFERROR(A2:A4,0),A2:A4)', 'IFS(TRUE,A2:A4)', 'SWITCH(1,1,A2:A4)', 'CHOOSE(1,IFERROR(A2:A4,0))', 'XLOOKUP(1,A2:A4,A2:B4)', 'TAKE(SORT(A2:A4),1)', 'DROP(A2:A4,1)',
    'TRIMRANGE(IFERROR(A2:A4,0))', 'INDEX(SORT(A2:A4),1)', 'INDIRECT("A2")', 'OFFSET(A2,1,0)', '(A2:A4)', '@IFERROR(A2:A4,0)', '#REF!', 'A2:A4 A3:B3', '(A2:A3,A4)', 'A2:INDEX(A2:A4,2)',
    'Cells1', 'Five', 'MyUdf(A2)', 'LET(x,IFERROR(A2:A4,0),x)', 'LAMBDA(x,x)(A2:A4)', 'REDUCE(A2,A2:A4,LAMBDA(a,b,A2:A4))',
  ]
  const PLACES = [
    'COUNTIF(?,1)', 'COUNTIFS(?,1)', 'SUMIF(?,1)', 'SUMIF(A2:A4,1,?)', 'SUMIFS(?,A2:A4,1)', 'AVERAGEIF(?,1)', 'MINIFS(A2:A4,?,1)', 'COUNTBLANK(?)', 'RANK(3,?)', 'SUBTOTAL(9,?)', 'OFFSET(?,1,0)', 'ROW(?)', 'COLUMN(?)', 'AREAS(?)',
    'CELL("row",?)', 'ISFORMULA(?)', 'FORMULATEXT(?)', 'PHONETIC(?)', 'DSUM(?,1,B1:B2)',
  ]
  test('where a function needs cells', () => {
    for (const place of PLACES) for (const x of MAY) expect(excelFault(asExcel(place.replace('?', x), named), named), place.replace('?', x)).toBeUndefined()
  })

  test('a name of LET or a parameter of LAMBDA, whatever it holds', () => {
    for (const f of ['LET(r,IFERROR(A2:A4,0),SUMIF(r,1))', 'LAMBDA(r,COUNTIF(r,1))(IFERROR(A2:A4,0))', 'LET(r,SORT(A1:B4),DSUM(r,1,B1:B2))', 'BYROW(A2:B4,LAMBDA(r,SUBTOTAL(9,r)))', 'MAP(A2:A4,LAMBDA(v,ISFORMULA(v)))'])
      expect(excelFault(f), f).toBeUndefined()
  })

  test('an array or nothing where it is read as one', () => {
    for (const x of ['IFERROR(A2:A4,0)', 'SORT(A2:A4)', '{1,2}', '#N/A', '', '5'])
      for (const place of ['AGGREGATE(9,6,?)', 'AGGREGATE(14,6,?,1)', 'DSUM(A1:B4,1,?)', 'COUNTIF(A2:A4,?)', 'RANK(?,A2:A4)', 'SUMIFS(A2:A4,B2:B4,?)']) expect(excelFault(place.replace('?', x)), place.replace('?', x)).toBeUndefined()
    for (const f of ['ROW()', 'COLUMN()', 'CELL("row")', 'OFFSET(A2,,)', 'ROWS(IFERROR(A2:A4,0))', 'INDEX(IFNA(A2:A4,0),1)', 'ISREF(IFERROR(A2,0))']) expect(excelFault(f), f).toBeUndefined()
  })

  test('pairs, and a start that is left empty', () => {
    for (const f of [
      'IFS(A2>1,"p")', 'IFS(A2>1,"p",TRUE,"f")', 'IFS(A2>1,)', 'SORTBY(A2:A4,B2:B4)', 'SORTBY(A2:A4,B2:B4,-1)', 'SORTBY(A2:A4,B2:B4,)', 'SORTBY(A2:A4,B2:B4,,A2:A4,-1)',
      'REDUCE(,A2:A4,LAMBDA(a,x,a+x))', 'SCAN(,A2:A4,LAMBDA(a,x,a+x))', 'REDUCE(0,A2:A4,SUM)', 'SWITCH(1,1,2,3)', 'SWITCH(1,1,2,3,4)', 'MAP(A2:A4,B2:B4,LAMBDA(x,y,x+y))',
    ])
      expect(excelFault(f), f).toBeUndefined()
  })

  test('small numbers down to 1E-309, and a 0 with a power of ten', () => {
    for (const f of ['2.2E-308', '1E-308', '1E-309', '-9.9E-309', '22E-309', '10000E-311', '{1E-309,1}', '0E-308', '0E308', '0.0E-307', '0.000', '"1E-310"+1']) expect(excelFault(f), f).toBeUndefined()
  })
})

describe('in a room', () => {
  test('a refused entry leaves no operation, and every copy takes a mended one alike', async () => {
    const hub = new CollabHub()
    const src = await sheets()
    const join = async () => {
      const client = await DocumentClient.open(src, { worker: false })
      await client.call('xlsx.load', 0)
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: 'u' } })
      for (let i = 0; i < 400 && collab.status !== 'live'; i++) await new Promise((r) => setTimeout(r, 1))
      return { client, collab }
    }
    const [a, b] = [await join(), await join()]
    const settle = async () => {
      for (let i = 0; i < 100; i++) await new Promise((r) => setTimeout(r, 1))
      await Promise.all([a.collab.session.idle(), b.collab.session.idle()])
    }
    const ops = () => hub.rooms.get('r')!.log.length
    await expect(a.client.call('xlsx.set', 0, [{ r: 0, c: 5, input: '=MROUND(1)' }], { validate: true })).rejects.toThrow('MROUND: Too few')
    await settle()
    expect(ops()).toBe(0)
    await a.client.call('xlsx.set', 0, [{ r: 0, c: 5, input: '=LET(x1,A1,SUM (x1,1))' }], { validate: true })
    await settle()
    // (a formula that is written in another way is written so once: where it is typed)
    await Promise.all([
      a.client.call('xlsx.set', 0, [{ r: 0, c: 6, input: '=COUNTIF(A1:D1*2,6)' }, { r: 1, c: 6, input: '-1:30' }, { r: 2, c: 6, input: '=ROUND(D2/3)' }], { validate: true }),
      b.client.call('xlsx.set', 0, [{ r: 0, c: 2, input: 'x' }]),
    ])
    await settle()
    for (const { client } of [a, b]) {
      const held = await Promise.all([0, 1, 2].map((r) => client.call('xlsx.cell', 0, r, 6) as Promise<{ formula?: string; text?: string }>))
      expect(held.map((x) => x.formula)).toEqual(['=SUM(IFERROR(--(A1:D1*2=6),0*ROWS(A1:D1)))', undefined, '=ROUND(D2/3,0)'])
      expect(await client.call('xlsx.stats', 0, { r0: 1, c0: 6, r1: 1, c1: 6 })).toMatchObject({ sum: -0.0625, sumText: '-1:30' })
    }
    for (const { client, collab } of [a, b]) {
      expect(((await client.call('xlsx.cell', 0, 0, 5)) as { formula?: string }).formula).toBe('=LET(x1_,A1,SUM(x1_,1))')
      collab.close()
      client.destroy()
    }
  })
})

describe('what is in a workbook by another way is written as Excel reads it', () => {
  const none: Book = {}
  const file = (f: string, b = none) => formulaForFile(f, b)

  test('formulas of another program or of an older version', () => {
    expect(file('SPLIT(A2," ")')).toEqual({ f: '_xludf.SPLIT(A2," ")' })
    expect(file('ROUND(C4)')).toEqual({ f: 'ROUND(C4,0)' })
    expect(file('MROUND(C4)')).toEqual({ f: '_xludf.MROUND(C4)' })
    expect(file('_xlfn.XLOOKUP(1)')).toEqual({ f: '_xludf.XLOOKUP(1)' })
    expect(file('COUNTIF(IFERROR(A1:A3,0),1)')).toEqual({ f: '_xludf.COUNTIF(IFERROR(A1:A3,0),1)' })
    expect(file('IFS(A1>0,1,2)')).toEqual({ f: '_xludf.IFS(A1>0,1,2)' })
    expect(file('IF (A1,1)')).toEqual({ f: 'IF(A1,1)' })
    expect(file('SUM(A1)\u00a0')).toEqual({ f: 'SUM(A1) ' })
    expect(file('SUM(T1\u2013T6!A1)')).toEqual({ f: "SUM('T1\u2013T6'!A1)" })
    expect(file('_xlfn.LAMBDA(_xlpm.x,[_xlpm.y],_xlpm.x)(1)')).toEqual({ f: '_xlfn.LAMBDA(_xlpm.x,_xlop.y,_xlpm.x)(1)' })
    expect(file('-5:00')).toEqual({ text: '-5:00' })
    expect(file('_xlfn.LET(_xlpm.x,1,_xlpm.x,2,_xlpm.x)')).toEqual({ text: '=_xlfn.LET(_xlpm.x,1,_xlpm.x,2,_xlpm.x)' })
    expect(file('C(1)')).toEqual({ text: '=C(1)' })
  })

  test('a formula Excel does not read stays what it is in the file it was opened from, also after an edit beside it', async () => {
    const theirs = ['COUNTIF(IFERROR(A1:A2,0),1)', '_xlfn.IFS(A1&gt;0,1,2)', 'SUBTOTAL(9,,A1:A2)', '1E-310+1']
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: `<row r="1"><c r="A1"><v>1</v></c>${theirs.map((f, i) => `<c r="${'CDEF'[i]}1"><f>${f}</f><v>7</v></c>`).join('')}</row>` }] }))
    const kept = async () => {
      const xml = await (await o.save()).text(SHEET)
      theirs.forEach((f, i) => expect(held(xml, `${'CDEF'[i]}1`)).toBe(`<f>${f}</f><v>7</v>`))
    }
    await o.load(0)
    expect([await o.formula(0, 0, 2), await o.shown(0, 0, 2)]).toEqual(['=COUNTIF(IFERROR(A1:A2,0),1)', '7'])
    await kept()
    await o.set(0, 'H1', 'x')
    await kept()
    // (typed over and taken back)
    await o.set(0, 'C1', '1')
    await o.engine.call('xlsx.undo', [])
    expect(await o.formula(0, 0, 2)).toBe('=COUNTIF(IFERROR(A1:A2,0),1)')
  })

  test('only a command of the old macros is marked: any other unknown name may be a function of the workbook or of an add-in', () => {
    expect(file('Split(A1)', { names: new Set(['split']) })).toEqual({ f: 'Split(A1)' })
    expect(file('MyUdf(A1)+BDP(A1,"x")+QUERY(A1:B2,"q")+EVALUATE("1")')).toEqual({ f: 'MyUdf(A1)+BDP(A1,"x")+QUERY(A1:B2,"q")+_xludf.EVALUATE("1")' })
    expect([...MACRO_NAMES].filter((n) => excelArity(n))).toEqual([])
  })

  test('a formula longer than Excel takes is not gone through', () => {
    let f = 'A1'
    for (let i = 0; f.length < 32000; i++) f = `COUNTIF(LET(a${i},1,${f}),1)`
    const t0 = performance.now()
    expect(file(f)).toEqual({ f: withFunctionPrefixes(f) })
    expect(performance.now() - t0).toBeLessThan(3000)
  })

  test('what is right is left as it is', () => {
    for (const f of [
      'SUM(A1:B2,3)', 'A1 B1:C3', 'SUM((A1,B1))', 'SUMPRODUCT((A1:A3>1)*B1:B3)', "SUM('My Sheet'!A1,Été!B2,売上!C3)", 'SUM([1]Sheet1!A1)', 'SUM(First:Last!A1)',
      'Items[[#This Row],[Price \u2013 EUR]]*2', '"a\u00a0\u2013\u2265 \u201cb\u201d"', '_xlfn.ECMA.CEILING(A1,1)', '_xlfn._xlws.PY(0,1,A1)', '__xludf.DUMMYFUNCTION("x")',
      'SUM(A1:INDEX(B1:B9,3))', 'COUNTIF(OFFSET(A1,0,0,3),1)', 'COUNTIF(IF(A1,B1:B3,C1:C3),1)', 'ISERROR(#REF!)', '_xlfn.MAKEARRAY(2,2,_xlfn.LAMBDA(_xlpm.r,_xlpm.c,_xlpm.r*_xlpm.c))', 'SUM({1,-2;3,4})',
    ])
      expect(file(f)).toEqual({ f })
  })

  test('ODS: the arguments LibreOffice leaves out are given, a macro command is marked', () => {
    expect(excelFormula('of:=ROUND([.B2])')).toBe('ROUND(B2,0)')
    expect(excelFormula('of:=ROUNDUP([.B2])+ROUNDDOWN([.B2])')).toBe('ROUNDUP(B2,0)+ROUNDDOWN(B2,0)')
    expect(excelFormula('of:=IF([.B2])')).toBe('IF(B2,TRUE())')
    expect(excelFormula('of:=IF([.B2];)')).toBe('IF(B2,)')
    expect(excelFormula('of:=JOIN(",";[.B2])')).toBe('JOIN(",",B2)')
    expect(excelFormula('of:=EVALUATE([.B2])')).toBe('_xludf.EVALUATE(B2)')
    expect(excelFormula('of:=SOMETHING([.B2])')).toBe('SOMETHING(B2)')
  })
})

describe('the functions of Excel and their counts of arguments', () => {
  /** the functions of Google Sheets: Excel has none of them */
  const GOOGLE = 'ADD ARRAYFORMULA ARRAY_CONSTRAIN AVERAGE.WEIGHTED COUNTUNIQUE COUNTUNIQUEIFS DIVIDE EPOCHTODATE EQ FLATTEN GT GTE IMCOTH IMLOG IMTANH ISBETWEEN ISDATE ISEMAIL ISURL JOIN LT LTE MARGINOFERROR MINUS MULTIPLY NE POW QUERY REGEXMATCH SORTN SPLIT TO_DATE TO_DOLLARS TO_PERCENT TO_PURE_NUMBER TO_TEXT UMINUS UNARY_PERCENT UPLUS'.split(' ')

  test('every function computed here is one of Excel or of Google Sheets', () => {
    const unknown = Object.keys(FUNCTIONS).filter((n) => /^[A-Z_]/.test(n) && !excelArity(n) && !GOOGLE.includes(n))
    expect(unknown).toEqual([])
  })

  test('what Excel takes is computed: the counts here are no narrower than Excel’s', () => {
    const narrower = Object.entries(FUNCTIONS).flatMap(([name, def]) => {
      const excel = excelArity(name)
      return excel && (def.min > excel[0] || Math.min(def.max, 255) < excel[1]) ? [`${name} ${def.min}-${def.max} / ${excel[0]}-${excel[1]}`] : []
    })
    expect(narrower).toEqual([])
  })

  test('the functions a file gives a prefix are known', () => {
    for (const [name] of Object.keys(FUNCTIONS).map((n) => [n]))
      if (/^[A-Z]/.test(name) && withFunctionPrefixes(`${name}(1)`).startsWith('_xlfn.')) expect(excelArity(name), name).toBeDefined()
  })
})

const parses = (f: string) => {
  try {
    parseFormula(f)
    return true
  } catch {
    return false
  }
}

// ---------------------------------------------------------------- random formulas of our own grammar

/** a seeded generator, so that a failure is found again */
function random(seed: number) {
  let s = seed
  const next = () => (s = (Math.imul(s, 1103515245) + 12345) >>> 0) / 2 ** 32
  const pick = <T>(list: T[]) => list[Math.floor(next() * list.length)]
  const many = (n: number, f: () => string, sep = ',') => Array.from({ length: n }, f).join(sep)
  const space = () => (next() < 0.1 ? pick([' ', '\u00a0', '  ']) : '')
  const expr = (d: number): string => {
    if (d > 3 || next() < 0.3)
      return pick(['1', '2.5', '"a\u2013b "', 'TRUE', '#N/A', '#SPILL!', 'A1', '$B$2', 'B2:C9', 'A:A', '1:3', 'A2:A', 'A1:.B9', 'C.:.C', 'Total', 'T2!A1', 'T1\u2013T6!A1', "'My Sheet'!B2", 'Items[Price \u2013 EUR]', '{1,2;3,4}', 'x1', 'C', '1E308'])
    const k = Math.floor(next() * 8)
    if (k === 0) return `${expr(d + 1)}${space()}${pick(['+', '-', '*', '/', '^', '&', '=', '<>', '<=', '\u2013', '\u2265', '\u00d7', '\u2260'])}${space()}${expr(d + 1)}`
    if (k === 1) return `(${many(next() < 0.8 ? 1 : 2, () => expr(d + 1))})`
    if (k === 2) return `${pick(['-', '+', '@'])}${expr(d + 1)}`
    if (k === 3) return `${pick(['LET', 'let'])}(${pick(['a', 'x1', 'qty1', 'a'])},${expr(d + 1)},${next() < 0.3 ? `${pick(['a', 'x1'])},${expr(d + 1)},` : ''}${expr(d + 1)})`
    if (k === 4) return `LAMBDA(x,${pick(['y', '[y]', 'v1'])},${next() < 0.9 ? expr(d + 1) : ''})(${expr(d + 1)})`
    if (k === 5) return `${expr(d + 1)}${pick([':', ' ', '%'])}${next() < 0.5 ? 'B3' : expr(d + 1)}`
    const name = pick(['SUM', 'IF', 'ROUND', 'COUNTIF', 'SUMIFS', 'INDEX', 'VLOOKUP', 'FILTER', 'SEQUENCE', 'SPLIT', 'EVALUATE', 'MYFUNC', 'C', 'XLOOKUP', 'OFFSET', 'NOW', 'IFS', 'LOG10'])
    return `${name}${next() < 0.15 ? ' ' : ''}(${many(Math.floor(next() * 5), () => (next() < 0.1 ? '' : expr(d + 1)))})`
  }
  return () => expr(0)
}

/** what no formula of a file may hold outside its texts, quoted names and brackets (ECMA-376 part 1, 18.17.2) */
function notExcels(f: string): string | undefined {
  const bare = f.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'/g, '""').replace(/\[(?:\[[^\]]*\]|[^\]])*\]/g, '[]')
  const sign = /[^\p{L}\p{N}\p{M}_.$ ,;:!(){}+\-*/^&=<>%#?\\"[\]]/u.exec(bare)
  if (sign) return `the sign ${sign[0]}`
  for (const [, name] of bare.matchAll(/(?<![\p{L}\p{N}_.])([\p{L}_][\p{L}\p{N}_.]*)\s+\(/gu)) if (excelArity(name.toUpperCase())) return `a space after ${name}`
  for (const [, name] of bare.matchAll(/(?<![\p{L}\p{N}_.])([A-Za-z_][\w.]*)\(/gu)) {
    const word = name.toUpperCase()
    if (!/^_X(LFN|LUDF|LPM)\./.test(word) && !excelArity(word) && word !== 'MYFUNC') return `the function ${name}`
  }
  return undefined
}

describe('random formulas through both gates', () => {
  const b: Book = { sheets: new Set(['s', 't2', 't1\u2013t6', 'my sheet']), names: new Set(['total', 'myfunc']) }

  test('what is written holds nothing Excel does not read, and written again it is the same', () => {
    const next = random(7)
    let taken = 0
    for (let i = 0; i < 20000; i++) {
      const input = next()
      const out = formulaForFile(input, b)
      if ('text' in out) continue
      // (what does not parse is no formula of ours either: it is never in a workbook as one)
      const read = asExcel(input, b)
      if (excelFault(read, b) !== undefined || !parses(read)) continue
      taken++
      expect(notExcels(out.f), `${input} -> ${out.f}`).toBeUndefined()
      expect(formulaForFile(out.f, b), input).toEqual(out)
      // (and as it is shown, entered again, it is written the same)
      const shown = asExcel(stripFunctionPrefixes(out.f), b)
      expect(formulaForFile(shown, b), `${input} -> ${out.f} -> ${shown}`).toEqual(out)
    }
    expect(taken).toBeGreaterThan(3000)
  }, 60_000)
})
