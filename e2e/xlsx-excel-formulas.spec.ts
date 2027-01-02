import { describe, expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

async function open(texts?: string) {
  const blob = await book({ sheets: [{ name: 'Data', rows: rows([[1, 2, 3, 40]]) }] })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'stock.xlsx', editable: true, ...(texts ? { texts } : {}) })
}

describe('xlsx: a formula Excel cannot read', () => {
  test('is not entered: it is said what is wrong with which function, and it is back in its cell to be put right', async () => {
    const v = await open()
    await v.typeCell('B3', '=MROUND(D1/3)')
    expect(await v.toast()).toBe('MROUND: Too few arguments for this function.')
    await v.page.waitForFunction(() => (document.activeElement as HTMLTextAreaElement | null)?.value === '=MROUND(D1/3)')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.insertText('=ROUND (D1/3)')
    await v.page.keyboard.press('Enter')
    await v.waitShown('B3', '13')
    // (the argument left out is written in, as Excel needs it)
    expect(await v.formula('B3')).toBe('=ROUND(D1/3,0)')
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
