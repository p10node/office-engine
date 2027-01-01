import { describe, expect, test } from 'bun:test'
import { book, rows, type CellSpec } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

async function open(texts?: string, grid: (CellSpec | null)[][] = [[1, 2, 3, 40]]) {
  const blob = await book({ sheets: [{ name: 'Data', rows: rows(grid) }], calcPr: '<calcPr fullCalcOnLoad="1"/>' })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'stock.xlsx', editable: true, ...(texts ? { texts } : {}) })
}

describe('xlsx: a formula Excel cannot read', () => {
  test('is not entered: it is said what is wrong with which function, and it is back in its cell to be put right', async () => {
    const v = await open()
    await v.typeCell('B3', '=ROUND(D1/3)')
    expect(await v.toast()).toBe('ROUND: Too few arguments for this function.')
    await v.page.waitForFunction(() => (document.activeElement as HTMLTextAreaElement | null)?.value === '=ROUND(D1/3)')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.insertText('=ROUND (D1/3,0)')
    await v.page.keyboard.press('Enter')
    await v.waitShown('B3', '13')
    expect(v.errors.filter((e) => !e.includes('[office-engine]'))).toEqual([])
  })

  test('in the language of the view', async () => {
    const v = await open('de')
    await v.typeCell('B3', '=COUNTIF({1,2},1)')
    expect(await v.toast()).toBe('COUNTIF: Dieses Argument der Funktion muss ein Zellbereich sein.')
  })

  test('an error, a name or a number no formula has is said, and what a file writes otherwise reads as typed', async () => {
    const v = await open()
    await v.typeCell('B3', '=IF(A1=#CALC!,1,2)')
    expect(await v.toast()).toContain('#CALC!: This error cannot be written in a formula.')
    await v.page.waitForFunction(() => (document.activeElement as HTMLTextAreaElement | null)?.value === '=IF(A1=#CALC!,1,2)')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.insertText('=SUM(BYROW(A1:D1,sum))')
    await v.page.keyboard.press('Enter')
    await v.waitShown('B3', '46')
    await v.typeCell('B4', '=IFERROR(SUM(A1:D1 #REF!),7)')
    await v.waitShown('B4', '7')
    expect(v.errors.filter((e) => !e.includes('[office-engine]'))).toEqual([])
  })
})

describe('xlsx: the stack of the worker', () => {
  test('is enough for a function that calls itself 400 deep, 200 formulas that read one another and a sum of 1,500', async () => {
    // (each of 40 functions in one another, or with a function 100 calls deep)
    const ifs = (next: string) => `${'IF(1=1,'.repeat(40)}${next}+1${')'.repeat(40)}`
    const calls = (next: string) => `_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.me,_xlpm.n,IF(_xlpm.n=0,${next},_xlpm.me(_xlpm.me,_xlpm.n-1)+1)),_xlpm.f(_xlpm.f,100))`
    const v = await open(undefined, Array.from({ length: 200 }, (_, i) => (i === 199 ? [1, 1] : [{ f: ifs(`A${i + 2}`), v: 0 }, { f: calls(`B${i + 2}`), v: 0 }, i ? null : { f: Array(1500).fill('A200').join('+'), v: 0 }])))
    await v.waitShown('A1', '200')
    await v.waitShown('C1', '1500')
    await v.waitShown('B1', '19901')
    await v.typeCell('D1', '=LET(f,LAMBDA(me,n,IF(n=0,0,1+me(me,n-1))),f(f,400))')
    await v.waitShown('D1', '400')
    await v.typeCell('D2', '=LET(f,LAMBDA(me,n,me(me,n+1)),f(f,1))')
    await v.waitShown('D2', '#NUM!')
    expect(v.errors.filter((e) => !e.includes('[office-engine]'))).toEqual([])
  })
})
