/** HTML alone on the clipboard, pasted into cells: its lines are rows, or lines of a cell of its table (#846) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const paste = (v: Viewer, html: string) =>
  v.page.evaluate((html) => {
    const dt = new DataTransfer()
    dt.setData('text/html', html)
    document.activeElement!.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }))
  }, html)

/** the HTML, and the rows it gives in a column (one after them: nothing is written below) */
const CASES: [string, string, string[]][] = [
  ['a list and paragraphs', '<ul><li>Pen</li><li>Ink</li></ul><p>First</p><p>Second</p>', ['Pen', 'Ink', 'First', 'Second']],
  ['white space and line breaks of the source', '<ul>\n  <li>Pen\n    and paper</li>\n\n  <li>Ink</li>\n</ul>\n', ['Pen and paper', 'Ink']],
  ['blocks in blocks', '<div><div><h2>Head</h2><div>a <b>b</b><i>c</i></div></div></div><section><p>d</p></section>', ['Head', 'a bc', 'd']],
  ['a list in a list', '<ol><li>One<ul><li><p>Two</p></li></ul></li><li>Three</li></ol>', ['One', 'Two', 'Three']],
  ['words before and after a block', 'before<p>in</p>after', ['before', 'in', 'after']],
  ['<br>, also at the end of a block', '<p>a<br>b<br></p><p>c</p>', ['a', 'b', 'c']],
  ['an empty line that is there to see', '<p>a</p><p><br></p><p>b</p><p>&nbsp;</p><p>c</p><p></p><p>d</p>', ['a', '', 'b', '', 'c', 'd']],
  ['lines of a <pre>', '<pre>x = 1\ny = 2</pre><p style="white-space:pre-wrap">p\nq</p>', ['x = 1', 'y = 2', 'p', 'q']],
  ['a term and what it means, a rule', '<dl><dt>T</dt><dd>D</dd></dl><hr>z', ['T', 'D', 'z']],
  ['quotes are characters', '<p>"One" two</p><p>"three"</p><p>"four</p><p>five"</p>', ['"One" two', '"three"', '"four', 'five"']],
  ['the marks of a quotation', '<p>He said <q>a <q>b</q></q></p><p lang="fr"><q>oui</q></p>', ['He said “a ‘b’”', '«oui»']],
  ['words without a block, as before', 'just <b>some</b> words', ['just some words']],
]

test('each block is a row', async () => {
  const blob = await book({ sheets: [{ name: 'S', rows: rows([['a']]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true })
  await v.page.locator('.de-ebar').waitFor()
  for (const [name, html, want] of CASES) {
    await v.clickCell('B1')
    await paste(v, html)
    await v.waitShown('B1', want[0])
    const got: string[] = []
    for (let i = 0; i <= want.length; i++) got.push(await v.shown(`B${i + 1}`))
    expect([name, ...got]).toEqual([name, ...want, ''])
    // (one paste, one step back)
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.waitShown('B1', '')
  }
  // in a table: lines of the cell
  await v.clickCell('B1')
  await paste(v, '<table><tr><td><p>First</p>\n<p>Second\n line</p></td><td><ul><li>x</li><li>y</li></ul></td></tr><tr><td>under</td><td>a<br>b</td></tr></table>')
  await v.waitShown('B2', 'under')
  const holds = async (cells: [ref: string, text: string][]) => {
    for (const [ref, text] of cells) {
      await v.clickCell(ref)
      await v.page.waitForFunction(([ref, text]) => document.querySelector('.de-fx-ref')?.textContent === ref && document.querySelector<HTMLTextAreaElement>('.de-fx-input')?.value === text, [ref, text])
    }
  }
  await holds([['B1', 'First\nSecond line'], ['C1', 'x\ny'], ['C2', 'a\nb']])
  // (a cell reaches no further than the part of the table it is in)
  await v.clickCell('B4')
  await paste(v, '<table><thead><tr><th rowspan="2">H</th><th>I</th></tr></thead><tfoot><tr><td>F</td></tr></tfoot><tbody><tr><td><q>c</q></td><td>d</td></tr></tbody></table>')
  await v.waitShown('B6', 'F')
  await holds([['B4', 'H'], ['C4', 'I'], ['B5', '“c”'], ['C5', 'd']])
  expect(v.errors).toEqual([])
})

test('Paste of the menu reads it the same way', async () => {
  const blob = await book({ sheets: [{ name: 'S', rows: rows([['a', 'kept']]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true })
  await v.page.locator('.de-ebar').waitFor()
  await v.page.evaluate(() => {
    const read = async () => [new ClipboardItem({ 'text/html': new Blob(['<ul><li>Pen</li><li>Ink</li></ul>'], { type: 'text/html' }) })]
    Object.defineProperty(navigator, 'clipboard', { value: { read }, configurable: true })
  })
  const p = await v.cellPoint('C1')
  await v.page.mouse.click(p.x, p.y, { button: 'right' })
  await v.page.getByRole('menuitem', { name: /^Paste/ }).first().click()
  await v.waitShown('C1', 'Pen')
  await v.waitShown('C2', 'Ink')
  expect(v.errors).toEqual([])
})
