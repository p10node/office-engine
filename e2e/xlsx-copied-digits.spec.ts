/** a copied number arrives whole in another workbook, with its format beside it; a text program gets what the cell shows */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { book, rows } from '../test/xlsx-builder'
import { docxParas, openFile, paraText, useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

useBrowser()

const STYLES = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="170" formatCode="d-mmm"/><numFmt numFmtId="171" formatCode="0.0%"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf/><xf numFmtId="2" fontId="1" applyNumberFormat="1" applyFont="1"/><xf numFmtId="171" applyNumberFormat="1"/><xf numFmtId="170" applyNumberFormat="1"/></cellXfs></styleSheet>'
type Grid = Parameters<typeof rows>[0]
const GRID = [[{ s: 1, f: '1/3', v: 1 / 3 }], [0.983278426211], [{ s: 2, v: 0.123456789 }], [{ s: 3, v: 46065.25 }], [1234567890.1234567], [12345678901234568], ['007'], [1e21]] as Grid
const VALUES = [1 / 3, 0.983278426211, 0.123456789, 46065.25, 1234567890.1234567, 12345678901234568, '007', 1e21]
const SHOWN = ['0.33', '0.983278426', '12.3%', '12-Feb', '1234567890', '1.23457E+16', '007', '1E+21']

const open = async (grid: Grid = [['a']], params: Record<string, string | boolean> = {}, pr?: string, styles = STYLES) => {
  const blob = await book({ styles, sheets: [{ name: 'S', rows: rows(grid) }], pr })
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true, onSave: true, locale: 'en-US', ...params })
}
const copied = (v: Viewer, how: 'copy' | 'cut' = 'copy') =>
  v.page.evaluate((how) => {
    const dt = new DataTransfer()
    document.activeElement!.dispatchEvent(new ClipboardEvent(how, { clipboardData: dt, bubbles: true, cancelable: true }))
    return { html: dt.getData('text/html'), text: dt.getData('text/plain') }
  }, how)
/** `values`: after the keys Ctrl+Shift+V, for which the browser gives the text alone */
const paste = (v: Viewer, clip: { html: string; text: string }, values = false) =>
  v.page.evaluate(
    ([html, text, values]) => {
      const el = document.activeElement!
      if (values) for (const mod of ['ctrlKey', 'metaKey']) el.dispatchEvent(new KeyboardEvent('keydown', { key: 'V', code: 'KeyV', shiftKey: true, [mod]: /Mac/.test(navigator.platform) === (mod === 'metaKey'), bubbles: true, cancelable: true }))
      const dt = new DataTransfer()
      if (html && !values) dt.setData('text/html', html as string)
      dt.setData('text/plain', text as string)
      el.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }))
    },
    [clip.html, clip.text, values] as const,
  )
/** column C (or another) of a saved file, read again: values and formats */
const column = async (v: Viewer, n = 8, c = 2) => {
  const { bytes } = await v.save()
  const { engine } = await xlsxSheet(bytes)
  const { info } = await openFile(bytes)
  const clip: any = await engine.call('xlsx.copy', [0, { r0: 0, c0: c, r1: n - 1, c1: c }])
  return { values: clip.cells.map((l: any) => l[0]?.[1]), formats: clip.cells.map((l: any) => info.xlsx!.formats[l[0]?.[2] ?? 0]), bold: info.xlsx!.styles[clip.cells[0]?.[0]?.[2] ?? 0]?.fontWeight === 700 }
}

for (const [from, to] of [['en-US', 'en-US'], ['de-DE', 'en-US'], ['en-US', 'de-DE']])
  test(`a range copied from one workbook into another keeps every digit (${from} to ${to})`, async () => {
    const v = await open(GRID, { locale: from })
    await v.selectRange('A1', 'A8')
    const clip = await copied(v)
    if (from === 'en-US') expect(clip.text.split('\n')).toEqual(SHOWN)
    const w = await open(undefined, { locale: to })
    await w.clickCell('C1')
    await paste(w, clip)
    await w.waitShown('C7', '007')
    const got = await column(w)
    expect(got.values).toEqual(VALUES)
    expect(got.formats.slice(0, 5)).toEqual(['0.00', 'General', '0.0%', 'd-mmm', 'General'])
    // (a text that looks like a number is text without the format for it)
    expect(got.formats.slice(6)).toEqual(['General', 'General'])
    expect(got.bold).toBe(true)
    await w.page.keyboard.press('ControlOrMeta+z')
    await w.waitShown('C7', '')
    await w.page.keyboard.press('ControlOrMeta+Shift+z')
    await w.waitShown('C7', '007')
    expect((await column(w)).values).toEqual(VALUES)
    expect([...v.errors, ...w.errors]).toEqual([])
  })

test('one copied cell too, also one cut, and one of a view that cannot be edited', async () => {
  for (const editable of [true, false]) {
    const v = await open(GRID, { editable })
    const w = await open()
    for (let i = 0; i < GRID.length; i++) {
      await v.clickCell(`A${i + 1}`)
      const clip = await copied(v, editable && i % 2 ? 'cut' : 'copy')
      expect(clip.text).toBe(SHOWN[i])
      // (for a text it is words, no table)
      expect(await w.page.evaluate((html) => [new DOMParser().parseFromString(html, 'text/html').querySelectorAll('table').length, new DOMParser().parseFromString(html, 'text/html').body.textContent], clip.html)).toEqual([0, SHOWN[i]])
      await w.clickCell(`C${i + 1}`)
      await paste(w, clip)
      // (a column that is not as wide shows fewer digits)
      for (const until = Date.now() + 10_000; !(await w.shown(`C${i + 1}`)) && Date.now() < until; ) await Bun.sleep(50)
    }
    const got = await column(w)
    expect(got.values).toEqual(VALUES)
    expect(got.formats.slice(0, 4)).toEqual(['0.00', 'General', '0.0%', 'd-mmm'])
    expect(got.bold).toBe(true)
    expect([...v.errors, ...w.errors]).toEqual([])
  }
})

test('a copy of more rows than are at hand says the same as a short one', async () => {
  const v = await open([...(GRID as unknown[][]), ...Array.from({ length: 2100 }, (_, i) => (i === 2099 ? ['last'] : []))] as Grid)
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  await v.selectRange('A1', 'A8')
  const marks = (html: string) => [...html.matchAll(/(?:x:num|sdval|sdnum)="[^"]*"/g)].map((m) => m[0]).slice(0, 21)
  const short = marks((await copied(v)).html)
  await v.page.locator('.de-head-c', { hasText: /^A$/ }).click()
  await v.page.keyboard.press('ControlOrMeta+c')
  let got = ''
  for (const until = Date.now() + 15_000; !got.includes('<table') && Date.now() < until; await Bun.sleep(100))
    got = await v.page.evaluate(async () => {
      try {
        const [item] = await navigator.clipboard.read()
        return item.types.includes('text/html') ? await (await item.getType('text/html')).text() : ''
      } catch {
        return ''
      }
    })
  expect(short.length).toBe(21)
  expect(marks(got)).toEqual(short)
  expect(v.errors).toEqual([])
})

test('a date of a workbook that counts from 1904 is the same day, and its hours', async () => {
  const v = await open([[{ s: 3, v: 46065.25 - 1462 }]] as Grid, {}, 'date1904="1"')
  await v.clickCell('A1')
  const clip = await copied(v)
  expect(clip.text).toBe('12-Feb')
  const w = await open()
  await w.clickCell('C1')
  await paste(w, clip)
  await w.waitShown('C1', '12-Feb')
  expect((await column(w, 1)).values).toEqual([46065.25])
})

test('Ctrl+Shift+V of cells copied here pastes their values, with every digit and without their looks', async () => {
  const v = await open(GRID)
  await v.selectRange('A1', 'A8')
  const clip = await copied(v)
  await v.clickCell('C1')
  await paste(v, clip, true)
  await v.waitShown('C7', '007')
  expect(await v.formula('C1')).not.toContain('=')
  const got = await column(v)
  expect(got.values).toEqual(VALUES)
  expect([got.formats[0], got.formats[2], got.formats[3], got.bold]).toEqual(['General', '0.0%', 'd-mmm', false])
  // (the same text copied elsewhere, pasted as ever, is that text: #706)
  await v.clickCell('A1')
  const one = await copied(v)
  await v.clickCell('C2')
  await paste(v, one, true)
  // (as many digits as the column has room for)
  for (const until = Date.now() + 10_000; !(await v.shown('C2')).startsWith('0.333') && Date.now() < until; ) await Bun.sleep(50)
  await v.clickCell('C1')
  await paste(v, { html: '', text: '0.33' })
  await v.waitShown('C1', '0.33')
  expect((await column(v, 2)).values).toEqual([0.33, 1 / 3])
  expect(v.errors).toEqual([])
})

test('Ctrl+Shift+V gives the value, not the number its text reads as: thousands, a fraction, words', async () => {
  const styles = STYLES.replace('numFmts count="2"', 'numFmts count="5"').replace('</numFmts>', '<numFmt numFmtId="172" formatCode="#,##0,"/><numFmt numFmtId="173" formatCode="# ?/?"/><numFmt numFmtId="174" formatCode="&quot;Yes&quot;;&quot;No&quot;"/></numFmts>').replace('cellXfs count="4"', 'cellXfs count="7"').replace('</cellXfs>', '<xf numFmtId="172" applyNumberFormat="1"/><xf numFmtId="173" applyNumberFormat="1"/><xf numFmtId="174" applyNumberFormat="1"/></cellXfs>')
  const v = await open([[{ s: 4, v: 1234567.891 }], [{ s: 5, v: 0.3 }], [{ s: 6, v: 1 }], ['end']] as Grid, {}, undefined, styles)
  await v.selectRange('A1', 'A4')
  const clip = await copied(v)
  expect(clip.text.split('\n')).toEqual(['1,235', ' 2/7', 'Yes', 'end'])
  await v.clickCell('C1')
  await paste(v, clip, true)
  await v.waitShown('C4', 'end')
  expect((await column(v, 3)).values).toEqual([1234567.891, 0.3, 1])
  // (pressed while the cells copied are still being read: over themselves)
  await v.clickCell('A2')
  await v.page.evaluate(() => {
    const el = document.activeElement!
    const dt = new DataTransfer()
    el.dispatchEvent(new ClipboardEvent('copy', { clipboardData: dt, bubbles: true, cancelable: true }))
    for (const mod of ['ctrlKey', 'metaKey']) el.dispatchEvent(new KeyboardEvent('keydown', { key: 'V', code: 'KeyV', shiftKey: true, [mod]: /Mac/.test(navigator.platform) === (mod === 'metaKey'), bubbles: true, cancelable: true }))
    const text = new DataTransfer()
    text.setData('text/plain', dt.getData('text/plain'))
    el.dispatchEvent(new ClipboardEvent('paste', { clipboardData: text, bubbles: true, cancelable: true }))
  })
  await v.clickCell('E1')
  await v.page.keyboard.type('done')
  await v.page.keyboard.press('Enter')
  await v.waitShown('E1', 'done')
  expect((await column(v, 2, 0)).values).toEqual([1234567.891, 0.3])
})

test('a number without a format has none where it is pasted; one of Excel that says so for all its cells leaves the one there', async () => {
  const v = await open([[0.125]] as Grid)
  await v.clickCell('A1')
  const clip = await copied(v)
  const w = await open([[null, null, { s: 2, v: 5 }], [null, null, { s: 2, v: 5 }], [null, null, 'x']] as Grid)
  await w.clickCell('C1')
  await paste(w, clip)
  await w.waitShown('C1', '0.125')
  await w.clickCell('C2')
  await paste(w, { html: '<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style>td{mso-number-format:General;}</style></head><body><table><tr><td x:num="0.123456789">0.1235</td></tr></table></body></html>', text: '0.1235' })
  await w.waitShown('C2', '12.3%')
  // (a copied cell with words around it is those words)
  await w.clickCell('C3')
  await paste(w, { html: `<p>Share ${clip.html.slice(clip.html.indexOf('<span'), clip.html.indexOf('</span>') + 7)}</p>`, text: 'Share 0.125' })
  await w.waitShown('C3', 'Share 0.125')
  const got = await column(w, 3)
  expect([got.values, got.formats]).toEqual([[0.125, 0.123456789, 'Share 0.125'], ['General', '0.0%', 'General']])
  expect([...v.errors, ...w.errors]).toEqual([])
})

test('what LibreOffice and Google Sheets say of a cell is read whole', async () => {
  const v = await open()
  await v.clickCell('C1')
  // (LibreOffice 25.8 writes the number of `data-sheets-value` without its decimals)
  await paste(v, { html: '<table><tr><td align="right" sdval="0.333333333333333" sdnum="1033;0;0.00" data-sheets-value="{ &quot;1&quot;: 3, &quot;3&quot;: 0}" data-sheets-numberformat="{ &quot;1&quot;: 2, &quot;2&quot;: &quot;0.00&quot;, &quot;3&quot;: 1}"><font face="Arial">0.33</font></td></tr></table>', text: '0.33' })
  await v.waitShown('C1', '0.33')
  // one cell of Google Sheets: words, no table
  await v.clickCell('C2')
  await paste(v, { html: '<meta charset="utf-8"><style type="text/css"><!--td {border: 1px solid #cccccc;}--></style><span style="font-size:10pt;font-family:Arial;font-weight:bold;" data-sheets-root="1" data-sheets-value="{&quot;1&quot;:3,&quot;3&quot;:0.6666666666666666}" data-sheets-numberformat="{&quot;1&quot;:2,&quot;2&quot;:&quot;0.0&quot;,&quot;3&quot;:1}">0.7</span>', text: '0.7' })
  await v.waitShown('C2', '0.7')
  const got = await column(v, 2)
  expect(got.values).toEqual([0.333333333333333, 2 / 3])
  expect(got.formats).toEqual(['0.00', '0.0'])
  expect(v.errors).toEqual([])
})

test('a copied cell is words in a line of a document, as the cell shows them', async () => {
  const v = await open(GRID)
  await v.clickCell('A1')
  const clip = await copied(v)
  const doc = Buffer.from(await (await bareDocx(para('One ') + para('Two'), {})).arrayBuffer()).toString('base64')
  const w = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${doc}`, name: 'a.docx', editable: true, onSave: true })
  await w.page.locator('.de-page-inner [data-pa="0"]').click()
  await w.page.keyboard.press('End')
  await w.page.evaluate(([html, text]) => {
    const dt = new DataTransfer()
    dt.setData('text/html', html)
    dt.setData('text/plain', text)
    document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: dt, bubbles: true, cancelable: true, composed: true }))
  }, [clip.html, clip.text])
  await w.page.getByText('0.33').first().waitFor()
  expect((await docxParas((await w.save()).bytes)).map(paraText)).toEqual(['One 0.33', 'Two'])
  expect(w.errors).toEqual([])
})
