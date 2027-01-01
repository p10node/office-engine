/**
 * The rows of a table pasted from Word, a spreadsheet or a web page keep their height, and a header row (`<thead>`) is
 * repeated on each page, as Word takes them from the same HTML; and the HTML of a copy made here says both.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Table } from '../src/core/docx/types'
import { htmlToParas } from '../src/core/html'
import { bareDocx, para } from './docx-builder'
import { cellRoom } from './docx-cell-paste'
import { caret, load } from './docx-table-harness'

type Doc = Awaited<ReturnType<typeof load>>
const open: { close(): void }[] = []
afterEach(() => open.splice(0).forEach((d) => d.close()))

const board = (html?: string) => {
  const held = new Map<string, string>(html === undefined ? [] : [['text/html', html]])
  return { files: [], getData: (k: string) => held.get(k) ?? '', setData: (k: string, v: string) => void held.set(k, v) } as unknown as DataTransfer
}
const file = async (body = para('first') + para('') + para('end')) => {
  const d = await load(await bareDocx(body))
  open.push(d)
  return d
}
const settle = async (d: Doc) => {
  for (let i = 0; i < 4; i++) {
    await d.settle()
    await Bun.sleep(0)
  }
}
const tableIn = (blocks: Block[]) => blocks.find((b): b is Table => b.t === 'tbl')!
/** height, `!` exact, `^` a header row */
const rows = (blocks: Block[]) => tableIn(blocks).rows.map((r) => `${r.header ? '^' : ''}${r.h ?? ''}${r.exact ? '!' : ''}`)
const pasted = async (html: string) => {
  const d = await file()
  d.ed.pasteRich(caret('1'), board(html))
  await settle(d)
  return d
}
/** as the page shows them, and the saved file */
const both = async (d: Doc) => {
  const now = rows(d.blocks)
  const again = await d.reopen()
  open.push(again)
  expect(rows(again.blocks)).toEqual(now)
  return now
}

const WORD =
  "<table class=MsoNormalTable border=1 style='border-collapse:collapse'><thead><tr style='mso-yfti-irow:0;page-break-inside:avoid;height:35.0pt;mso-height-rule:exactly'><td style='height:35.0pt;mso-height-rule:exactly'><p class=MsoNormal>Item</p></td><td><p class=MsoNormal>Price</p></td></tr></thead>" +
  "<tr style='mso-yfti-irow:1;height:45.0pt'><td><p class=MsoNormal>Pen</p></td><td><p class=MsoNormal>1</p></td></tr><tr style='mso-yfti-irow:2'><td><p class=MsoNormal>Cap</p></td><td><p class=MsoNormal>2</p></td></tr></table>"

describe('a pasted table', () => {
  test('of Word: heights, one that is exact, and the header row, in the saved file too', async () => {
    const d = await pasted(WORD)
    expect(await both(d)).toEqual(['^35!', '45', ''])
    expect(await d.xml()).toContain('<w:trPr><w:trHeight w:val="700" w:hRule="exact"/><w:tblHeader/></w:trPr>')
  })

  test('of a page or a spreadsheet: pixels, the height of a cell, an attribute; what is no height is none', async () => {
    const d = await pasted('<table><thead><tr><th>a</th></tr><tr><th>b</th></tr></thead><tbody><tr style="height:60px"><td>c</td></tr><tr height="30"><td>d</td></tr><tr><td style="height:50px">e</td></tr><tr style="height:50%"><td>f</td></tr><tr style="height:99999px"><td>g</td></tr></tbody></table>')
    expect(await both(d)).toEqual(['^', '^', '45', '22.5', '37.5', '', ''])
  })

  test('into an HTML or a Markdown file: nothing its save does not write', async () => {
    for (const [name, text] of [['a.html', '<p>here</p>\n'], ['a.md', 'here\n']]) {
      const d = await load(new File([text], name))
      open.push(d)
      d.ed.pasteRich(caret(String(d.blocks.findIndex((b) => b.t === 'p'))), board(WORD.replace('<td>', "<td valign=bottom>")))
      await settle(d)
      expect(rows(d.blocks)).toEqual(['', '', ''])
      expect(tableIn(d.blocks).rows.flatMap((r) => r.cells.map((c) => c.vAlign))).toEqual(Array(6).fill(undefined))
    }
  })

  test('a cell over two rows gives neither its height; a hidden row takes no place; a header in the middle is none', async () => {
    const rowsOf = (html: string) => htmlToParas(html, false, { tables: true, paste: true, cells: true })[0].rows
    expect(rowsOf('<table><tr><td rowspan="2" style="height:90px">a</td><td>b</td></tr><tr><td>c</td></tr></table>')).toEqual([{}, {}])
    expect(rowsOf('<table><tr style="display:none;height:10px"><td>a</td></tr><tr style="height:20px"><td>b</td></tr></table>')).toEqual([{ h: 15 }])
    expect(rowsOf('<table><tr><td>a</td></tr><thead><tr><td>b</td></tr></thead></table>')).toEqual([{}, {}])
  })

  test('a row put in below the first has its height and is no header; Track changes marks the rows and keeps both', async () => {
    const d = await pasted(WORD)
    const at = d.blocks.findIndex((b) => b.t === 'tbl')
    d.ed.input.sel = () => caret(`${at}.0.0.0`)
    d.ed.tableOp('rowBelow')
    await d.settle()
    expect(await both(d)).toEqual(['^35!', '35!', '45', ''])
    const e = await file()
    e.ed.setTracking(true)
    e.ed.pasteRich(caret('1'), board(WORD))
    await settle(e)
    expect(await both(e)).toEqual(['^35!', '45', ''])
    expect((await e.xml()).match(/<w:trPr>.*?<\/w:trPr>/g)![0]).toMatch(/^<w:trPr><w:trHeight [^>]*><w:tblHeader\/><w:ins [^>]*><\/w:trPr>$/)
  })
})

test('text stands where its cell says; in a row with a height, in the middle where nothing says it', async () => {
  const d = await pasted('<table><tr style="height:60px"><td>a</td><td valign="top">b</td><td style="vertical-align:bottom">c</td></tr><tr valign="bottom"><td>d</td><td style="vertical-align:baseline">e</td><td valign="middle">f</td></tr><tr><td>g</td><td>h</td><td>i</td></tr></table>')
  const at = (blocks: Block[]) => tableIn(blocks).rows.map((r) => r.cells.map((c) => c.vAlign ?? 'top').join(' '))
  const want = ['middle top bottom', 'bottom bottom middle', 'top top top']
  expect(at(d.blocks)).toEqual(want)
  const again = await d.reopen()
  open.push(again)
  expect(at(again.blocks)).toEqual(want)
})

test('a table copied here and pasted in another document has both', async () => {
  const src = await file(para('a') + '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' + ['<w:trPr><w:trHeight w:val="700" w:hRule="exact"/><w:tblHeader/></w:trPr>', '<w:trPr><w:trHeight w:val="900"/></w:trPr>', ''].map((pr, i) => `<w:tr>${pr}<w:tc><w:tcPr/>${para(`r${i}`)}</w:tc></w:tr>`).join('') + '</w:tbl>' + para('z'))
  const data = board()
  expect(src.ed.copy({ a: { pa: '0', o: 0 }, f: { pa: '2', o: 1 } }, data, false)).toBe(true)
  const d = await pasted(data.getData('text/html'))
  expect(await both(d)).toEqual(['^35!', '45', ''])
  expect(tableIn(d.blocks).rows.map((r) => r.cells[0].vAlign ?? 'top')).toEqual(['top', 'top', 'top'])
})

test('in a room both have them, and one who joins from a snapshot', async () => {
  const room = await cellRoom(['Ann', 'Bob'], bareDocx(para('first') + para('') + para('end')))
  const [ann, bob] = room.copies
  ann.ed.pasteRich(caret('1'), board(WORD))
  await Bun.sleep(5)
  await room.same()
  expect(rows(bob.st.blocks)).toEqual(['^35!', '45', ''])
  const at = bob.st.blocks.findIndex((b: Block) => b.t === 'tbl')
  bob.ed.input.sel = () => caret(`${at}.1.0.0`)
  bob.ed.tableOp('rowBelow')
  await room.same()
  await room.enter('Cyd', true)
  await room.same()
  for (const c of room.copies) expect(rows(c.st.blocks)).toEqual(['^35!', '45', '45', ''])
  room.close()
})
