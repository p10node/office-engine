/**
 * A pasted table has the lines its page gives it, as Word takes them from the same HTML: those of its cells, by their
 * `style` or the page's style sheet, none where the page says so; and black ones only where it says nothing of lines.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Table } from '../src/core/docx/types'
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
/** the lines of each cell, top right bottom left: width, first letter of the style (not of solid), color (not of black); `-` none */
const lines = (blocks: Block[]) =>
  tableIn(blocks).rows.map((r) => r.cells.map((c) => (['t', 'r', 'b', 'l'] as const).map((s) => (c.borders[s] ?? 'none').replace(/^none$/, '-').replace(/pt (\w)\w* /, (_, k) => (k === 's' ? '' : k)).replace('#000000', '')).join(' ')).join(' | '))
const pasted = async (html: string) => {
  const d = await file()
  d.ed.pasteRich(caret('1'), board(html))
  await settle(d)
  return d
}
/** as the page shows them, and the saved file */
const of = async (html: string) => {
  const d = await pasted(html)
  const now = lines(d.blocks)
  const again = await d.reopen()
  open.push(again)
  expect(lines(again.blocks)).toEqual(now)
  return now
}
const BLACK = '0.5 0.5 0.5 0.5'
const NONE = '- - - -'

describe('the lines of a pasted table', () => {
  test('of Word: the width it means, a side it leaves to the cell beside it, and a table without lines', async () => {
    const line = (side: string) => `border${side}:solid windowtext 1.0pt;mso-border${side}-alt:solid windowtext .5pt;`
    expect(
      await of(`<table class=MsoTableGrid border=1 style='border-collapse:collapse;border:none'><tr><td style='${line('')}'>a</td><td style='${line('')}border-left:none;mso-border-left-alt:solid windowtext .5pt'>b</td></tr>` +
        `<tr><td style='border:none;border-bottom:solid #C00000 2.0pt;mso-border-bottom-alt:solid #C00000 1.5pt'>c</td><td style='border:none'>d</td></tr></table>`),
    ).toEqual([`${BLACK} | ${BLACK}`, `- - 1.5#c00000 - | ${NONE}`])
    // (what it means for all sides is not for one it gives no line)
    expect(await of(`<table class=MsoTableGrid border=1><tr><td style='border:solid windowtext 1.0pt;border-top:none;mso-border-alt:solid windowtext .5pt'>a</td></tr></table>`)).toEqual(['- 0.5 0.5 0.5'])
    expect(await of(`<table class=MsoNormalTable style='border-collapse:collapse'><tr><td>a</td><td>b</td></tr></table>`)).toEqual([`${NONE} | ${NONE}`])
  })

  test('of a spreadsheet: the classes of its style sheet; cells that have none, and a range without any', async () => {
    const sheet = '<html><head><style>td{padding:0;border:none;} .xl65{border:.5pt solid windowtext;} .xl66{border-top:none;border-right:1.0pt solid red;border-bottom:2.25pt double windowtext;border-left:none;}</style></head><body>'
    expect(await of(`${sheet}<table border=0 style='border-collapse:collapse'><tr><td class=xl65>1</td><td class=xl66>2</td></tr><tr><td>3</td><td class=xl66 style="border-bottom:none">4</td></tr></table>`)).toEqual([`${BLACK} | - 1#ff0000 2.25d -`, `${NONE} | - 1#ff0000 - -`])
    expect(await of('<table border=0><tr><td>1</td><td>2</td></tr></table>')).toEqual([`${NONE} | ${NONE}`])
    // (a web spreadsheet: lines for the cells that say nothing)
    expect(await of('<table border="1" style="border-collapse:collapse;border:none"><tr><td style="padding:2px">1</td><td style="border:1px solid rgb(204, 204, 204)">2</td></tr></table>')).toEqual([`${BLACK} | 0.75#cccccc 0.75#cccccc 0.75#cccccc 0.75#cccccc`])
  })

  test('of a web page: one to four values, widths with a name, what shows nothing, and the last one said', async () => {
    const one = async (css: string) => (await of(`<table><tr><td style="${css}">a</td></tr></table>`))[0]
    expect(await one('border-style:solid;border-width:1px 2px 3px 0;border-color:red green blue')).toBe('0.75#ff0000 1.5#008000 2.25#0000ff -')
    expect(await one('border-style:solid;border-width:1px;border-color:red blue')).toBe('0.75#ff0000 0.75#0000ff 0.75#ff0000 0.75#0000ff')
    expect(await one('border:thin dashed #123456')).toBe(Array(4).fill('0.75d#123456').join(' '))
    expect(await one('border:solid')).toBe('2.25 2.25 2.25 2.25')
    for (const none of ['border:1px', 'border:0 solid', 'border:1px solid transparent', 'border:1px hidden red', 'border-width:medium;border-style:none']) expect(await one(none)).toBe(NONE)
    expect(await one('border:1px solid red;border-left:none !important;border-top-color:blue')).toBe('0.75#0000ff 0.75#ff0000 0.75#ff0000 -')
  })

  test('of a color partly seen, as it looks on white; of one that is not read, gray; none of one not seen', async () => {
    const one = async (css: string) => (await of(`<table><tr><td style="${css}">a</td></tr></table>`))[0]
    const all = (line: string) => Array(4).fill(line).join(' ')
    for (const [color, want] of [
      ['rgba(0, 0, 0, 0.12)', '#e0e0e0'], ['rgb(0 0 0 / 12%)', '#e0e0e0'], ['#0000001f', '#e0e0e0'], ['#f008', '#ff7777'], ['hsla(0, 100%, 50%, .5)', '#ff8080'], ['rgba(255, 0, 0, 1)', '#ff0000'],
      ['oklch(0.928 0.006 264.531)', '#bfbfbf'], ['oklch(0.145 0 0 / 0.1)', '#bfbfbf'], ['color-mix(in srgb, rgb(0, 0, 0) 10%, transparent 90%)', '#bfbfbf'], ['var(--line)', '#bfbfbf'],
      ['currentcolor', ''], ['windowtext', ''],
    ]) {
      expect([color, await one(`border:1px solid ${color}`)]).toEqual([color, all(`0.75${want}`)])
      expect([color, await one(`border-style:solid;border-width:1px;border-color:${color}`)]).toEqual([color, all(`0.75${want}`)])
    }
    for (const color of ['transparent', 'rgba(0, 0, 0, 0)', 'rgb(0 0 0 / 0%)', '#0000', '#ff000000', 'oklch(0.5 0.1 20 / 0)', 'color(srgb 1 1 1 / 0)']) {
      expect([color, await one(`border:1px solid ${color}`)]).toEqual([color, NONE])
      expect([color, await one(`border:1px solid red;border-color:${color}`)]).toEqual([color, NONE])
    }
    // (as a browser copies them: a color for each side)
    expect(await one('border-width:0 0 1px;border-style:solid;border-color:currentcolor currentcolor rgba(0, 0, 0, 0.12)')).toBe('- - 0.75#e0e0e0 -')
    // (a variable can be a width or all of it: then it says nothing)
    expect(await one('border:1px solid red;border-width:var(--w);border-top:var(--line)')).toBe(all('0.75#ff0000'))
  })

  test('of the table and of its rows: at their edges, merged cells too', async () => {
    const at = (style: string, tr = '') => of(`<table style="border-collapse:collapse;${style}"><tr${tr}><td rowspan="2">a</td><td>b</td></tr><tr${tr}><td>c</td></tr><tr><td colspan="2">d</td></tr></table>`)
    expect(await at('border:2px solid red')).toEqual(['1.5#ff0000 - - 1.5#ff0000 | 1.5#ff0000 1.5#ff0000 - -', '- 1.5#ff0000 - -', '- 1.5#ff0000 1.5#ff0000 1.5#ff0000'])
    expect(await at('', ' style="border-bottom:1px solid gray"')).toEqual(['- - 0.75#808080 - | - - 0.75#808080 -', '- - 0.75#808080 -', NONE])
  })

  test('black ones where the page says nothing of them', async () => {
    expect(await of('<table><tr><td>a</td><td style="color:red">b</td></tr></table>')).toEqual([`${BLACK} | ${BLACK}`])
    expect(await of('<table border><tr><td>a</td></tr></table>')).toEqual([BLACK])
  })
})

test('a table copied here and pasted in another document has its lines, and has none where it had none', async () => {
  const tbl = (borders: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr>${borders}</w:tcPr>${para('cell')}</w:tc></w:tr></w:tbl>`
  for (const [borders, want] of [
    ['', NONE],
    ['<w:tcBorders><w:top w:val="single" w:sz="12" w:space="0" w:color="C00000"/><w:bottom w:val="dotted" w:sz="8" w:space="0" w:color="auto"/></w:tcBorders>', '1.5#c00000 - 1d -'],
  ]) {
    const src = await file(para('a') + tbl(borders) + para('z'))
    const data = board()
    expect(src.ed.copy({ a: { pa: '0', o: 0 }, f: { pa: '2', o: 1 } }, data, false)).toBe(true)
    expect(await of(data.getData('text/html'))).toEqual([want])
  }
})

test('a table pasted into an HTML or a Markdown file has the lines of its tables: the save writes no others', async () => {
  for (const [name, text] of [['a.html', '<p>here</p>\n'], ['a.md', 'here\n']]) {
    const d = await load(new File([text], name))
    open.push(d)
    d.ed.pasteRich(caret(String(d.blocks.findIndex((b) => b.t === 'p'))), board('<table><tr><td style="border:3px dashed blue">a</td><td style="border:none">b</td></tr></table>'))
    await settle(d)
    expect(lines(d.blocks)).toEqual([`${BLACK} | ${BLACK}`])
  }
})

test('in a room all have them, one who joins from a snapshot too', async () => {
  const room = await cellRoom(['Ann', 'Bob'], bareDocx(para('first') + para('') + para('end')))
  const [ann, bob] = room.copies
  ann.ed.pasteRich(caret('1'), board('<table border=0><tr><td style="border:1px solid red">a</td><td>b</td></tr></table>'))
  await Bun.sleep(5)
  await room.same()
  const red = Array(4).fill('0.75#ff0000').join(' ')
  const at = bob.st.blocks.findIndex((b: Block) => b.t === 'tbl')
  bob.ed.input.sel = () => caret(`${at}.0.0.0`)
  bob.ed.tableOp('rowBelow')
  await room.same()
  await room.enter('Cyd', true)
  await room.same()
  for (const c of room.copies) expect(lines(c.st.blocks)).toEqual([`${red} | ${NONE}`, `${red} | ${NONE}`])
  room.close()
})
