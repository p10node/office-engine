/** a section of a number format that is an empty text (`""`) shows nothing (#1300) */
import { expect, test } from 'bun:test'
import { book, rows, type CellSpec } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="170" formatCode="#,##0;-#,##0;&quot;&quot;"/></numFmts>' +
  '<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="170" applyNumberFormat="1"/></cellXfs></styleSheet>'

test('a zero hidden by `""` is an empty cell, before and after a number is typed in it', async () => {
  const n = (v: number): CellSpec => ({ s: 1, v })
  const blob = await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows([['Sold', n(1250), n(-40), n(0)], ['Sum', { f: 'SUM(B1:D1)', v: 1210 }, { f: 'TEXT(D1,"0;-0;""""")&"!"', v: '!' }]]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true })
  await v.waitShown('B1', '1,250')
  expect([await v.shown('C1'), await v.shown('D1'), await v.shown('B2')]).toEqual(['-40', '', '1210'])
  await v.typeCell('D1', '7')
  await v.waitShown('D1', '7')
  await v.waitShown('C2', '7!')
  await v.typeCell('D1', '0')
  await v.waitShown('C2', '!')
  expect(await v.shown('D1')).toBe('')
  await v.clickCell('D1')
  await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('.de-fx-input')?.value === '0')
  expect(v.errors).toEqual([])
})

test('the formula bar and F2 have the number of a date or a duration that its format hides', async () => {
  const codes = ['[h]:mm;-[h]:mm;""', 'dd/mm/yyyy;;""', 'h:mm;""', 'h:mm;"";""']
  const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="${codes.length}">${codes.map((c, i) => `<numFmt numFmtId="${170 + i}" formatCode="${c.replace(/"/g, '&quot;')}"/>`).join('')}</numFmts><cellXfs count="${codes.length + 1}"><xf numFmtId="0"/>${codes.map((_, i) => `<xf numFmtId="${170 + i}" applyNumberFormat="1"/>`).join('')}</cellXfs></styleSheet>`
  const blob = await book({ styles, sheets: [{ name: 'S', rows: rows([[{ s: 1, v: 0 }, { s: 1, v: 1.5 }], [{ s: 2, v: 0 }], [{ s: 3, v: -1.5 }], [{ s: 4, v: 0 }]]) }] })
  const src = `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`
  for (const [locale, said] of [['en-US', ['0', '0', '-36:00:00', '12:00:00 AM']], ['de-DE', ['0', '0', '-36:00:00', '00:00:00']], [undefined, ['0', '0', '-36:00:00', '00:00:00']]] as const) {
    const v = await viewer({ src, name: 'b.xlsx', editable: true, ...(locale ? { locale } : {}) })
    await v.waitShown('B1', '36:00')
    // (a duration of 0 is `0`, or `0:00:00` where one is edited as hours, minutes and seconds: #1279; a time below zero is one of hours too: #1227)
    for (const [i, value] of said.entries()) {
      await v.clickCell(`A${i + 1}`)
      await v.page.waitForFunction((want) => document.querySelector<HTMLTextAreaElement>('.de-fx-input')?.value.replace(/^0:00:00$/, '0') === want, value)
      expect([locale, codes[i], await v.shown(`A${i + 1}`)]).toEqual([locale, codes[i], ''])
    }
    // (F2 and Enter keep the 0, and the cell stays empty)
    await v.clickCell('A1')
    await v.page.waitForFunction(() => /^0(:00:00)?$/.test(document.querySelector<HTMLTextAreaElement>('.de-fx-input')?.value ?? ''))
    await v.page.keyboard.press('F2')
    await v.page.waitForFunction(() => /^0(:00:00)?$/.test((document.activeElement as HTMLTextAreaElement | null)?.value ?? ''))
    await v.page.keyboard.press('Enter')
    await v.clickCell('A1')
    await v.page.waitForFunction(() => /^0(:00:00)?$/.test(document.querySelector<HTMLTextAreaElement>('.de-fx-input')?.value ?? ''))
    expect(await v.shown('A1')).toBe('')
    // (and so with the hours below zero, which are -1.5 days still)
    await v.clickCell('A3')
    await v.page.keyboard.press('F2')
    await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('textarea.de-cell-edit')?.value === '-36:00:00')
    await v.page.keyboard.press('Enter')
    await v.page.waitForSelector('textarea.de-cell-edit', { state: 'detached' })
    await v.typeCell('C3', '=A3*2')
    await v.waitShown('C3', '-3')
    expect(await v.shown('A3')).toBe('')
    expect(v.errors).toEqual([])
  }
})
