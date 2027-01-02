import { describe, expect, test } from 'bun:test'
import { book, unzip } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>' +
  '<cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0"/><xf numFmtId="2" fontId="0" fillId="0" borderId="0"/>' +
  '<xf numFmtId="0" fontId="1" fillId="0" borderId="0"/></cellXfs></styleSheet>'

async function open(rows: string, tail = '', head = '') {
  const blob = await book({ sheets: [{ name: 'S', rows, tail, head }], styles: STYLES })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'f.xlsx', editable: true, onSave: true })
  await v.page.locator('.de-cell').first().waitFor()
  return v
}

describe('the selection’s figures and the paint format', () => {
  test('moving the active cell within a selection writes the figures anew without counting anew (#716)', async () => {
    const v = await open('<row r="1"><c r="A1" s="1"><v>1</v></c></row><row r="2"><c r="A2" s="2"><v>2</v></c></row>')
    const status = () => v.page.evaluate(() => document.body.innerText.match(/Sum: \S+/)?.[0])
    await v.selectRange('A1', 'A2')
    await v.page.waitForFunction(() => document.body.innerText.includes('Sum: 300%'))
    await v.page.evaluate(() => {
      const w = window as unknown as { __waited: number }
      w.__waited = 0
      new MutationObserver(() => {
        if (document.body.innerText.includes('Sum: …')) w.__waited++
      }).observe(document.body, { subtree: true, childList: true, characterData: true })
    })
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(500)
    expect(await status()).toBe('Sum: 3.00')
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(500)
    expect(await status()).toBe('Sum: 300%')
    expect(await v.page.evaluate(() => (window as unknown as { __waited: number }).__waited)).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('the figures of small numbers, and one decimal more of a number shown with an exponent', async () => {
    const v = await open('<row r="1"><c r="A1"><v>0.0000001</v></c><c r="B1"><v>1.23456E-7</v></c><c r="C1"><v>1234567</v></c></row><row r="2"><c r="A2"><v>0.0000002</v></c></row>', '', '<cols><col min="1" max="2" width="20" customWidth="1"/><col min="3" max="3" width="6" customWidth="1"/></cols>')
    await v.selectRange('A1', 'A2')
    await v.page.waitForFunction(() => document.body.innerText.includes('Sum: 0.0000003'))
    expect(await v.page.evaluate(() => document.body.innerText.match(/Average: \S+/)?.[0])).toBe('Average: 0.00000015')
    const shows = (text: string) => v.page.waitForFunction((t) => [...document.querySelectorAll('.de-cell')].some((c) => c.textContent === t), text)
    await v.clickCell('B1')
    await shows('1.23456E-07')
    await v.btn('Increase decimal places').click()
    await shows('1.234560E-07')
    await v.btn('Decrease decimal places').click()
    await v.btn('Decrease decimal places').click()
    await shows('1.2346E-07')
    for (let i = 0; i < 3; i++) await v.btn('Undo').click()
    await shows('1.23456E-07')
    await v.btn('Redo').click()
    await shows('1.234560E-07')
    // (a number that has an exponent only for want of room in its column is none of those)
    await v.clickCell('C1')
    await shows('1E+06')
    await v.btn('Increase decimal places').click()
    await v.page.waitForFunction(() => ![...document.querySelectorAll('.de-cell')].some((c) => c.textContent === '1E+06'))
    const saved = await unzip(new Blob([(await v.save()).bytes]))
    expect(await saved.text('xl/styles.xml')).toContain('formatCode="0.000000E+00"')
    expect(await saved.text('xl/styles.xml')).toContain('formatCode="0.0"')
    expect(v.errors).toEqual([])
  })

  test('paint format from a merged cell onto one cell formats that one cell (#718)', async () => {
    const x = (ref: string, s = 0) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t>x</t></is></c>`
    const v = await open(`<row r="1">${x('A1', 3)}<c r="B1"/>${x('D1')}${x('E1', 1)}</row>`, '<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>')
    await v.clickCell('A1')
    await v.btn('Paint format').click()
    await v.clickCell('D1')
    await v.page.waitForTimeout(500)
    const xml = await (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet1.xml')
    const styles = Object.fromEntries([...xml.matchAll(/<c r="([A-Z]+\d+)"(?: s="(\d+)")?/g)].map((m) => [m[1], Number(m[2] ?? 0)]))
    expect(styles).toMatchObject({ D1: 3, E1: 1 })
    expect(v.errors).toEqual([])
  })
})
