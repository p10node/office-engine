/**
 * Headings, items and aligned lines pasted with Track changes on, then rejected: the paragraph pasted into looks as it
 * did. The look of a paragraph is no tracked change, so what has a look of its own stands in paragraphs of its own, which
 * go with their marks; the one that was there keeps its mark, as in Word.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, listParts } from './docx-builder'
import { cellRoom } from './docx-cell-paste'
import { caret, load } from './docx-table-harness'

type Doc = Awaited<ReturnType<typeof load>>
const open: Doc[] = []
afterEach(() => open.splice(0).forEach((d) => d.close()))

const HEAD = '<w:pStyle w:val="H1"/>'
const QUOTE = '<w:pStyle w:val="QU"/>'
const ITEM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
const PARTS = {
  ...listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'),
  styles:
    '<w:style w:type="paragraph" w:default="1" w:styleId="N"><w:name w:val="Normal"/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:next w:val="N"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="QU"><w:name w:val="Quote"/><w:next w:val="QU"/><w:qFormat/></w:style>',
}
const by = (id: number) => `w:id="${id}" w:author="Ann" w:date="2024-01-01T00:00:00Z"`
const p = (t: string, pPr = '') => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}${t && `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`}</w:p>`
const KINDS: [string, string][] = [['plain', ''], ['a heading', HEAD], ['an item', ITEM], ['centered', '<w:jc w:val="center"/>']]
const HTML: [string, string][] = [
  ['a heading', '<h1>Terms</h1>'],
  ['a heading and text', '<h1>Terms</h1><p>Goods</p>'],
  ['text and a heading', '<p>Goods</p><h1>Terms</h1>'],
  ['a list', '<ul><li>one<ul><li>two</li></ul></li></ul>'],
  ['a numbered list', '<ol><li>one</li><li>two</li></ol>'],
  ['lines at the right', '<p>one</p><p style="text-align:right">two</p>'],
  ['a table and a heading', '<table><tr><td>a</td><td>b</td></tr></table><h1>Terms</h1>'],
]

const look = (b: Block): string => {
  if (b.t === 'tbl') return `[${b.rows.map((x) => x.cells.map((c) => c.blocks.map(look).join('/')).join(',')).join(';')}]`
  if (b.t !== 'p') return `<${b.t}>`
  return `${b.sid === 'H1' ? 'H ' : b.sid === 'QU' ? 'Q ' : ''}${b.marker ? '* ' : ''}${b.ps.align ? `${b.ps.align} ` : ''}${b.runs.map((x) => (x.t === 'text' ? x.text + (x.s.b ? '!' : '') : '?')).join('')}`
}
const looks = (d: { blocks: Block[] }) => d.blocks.map(look)
const board = (html?: string) => {
  const held = new Map<string, string>(html === undefined ? [] : [['text/html', html]])
  return { files: [], getData: (k: string) => held.get(k) ?? '', setData: (k: string, v: string) => void held.set(k, v) } as unknown as DataTransfer
}
const ready = (d: Doc) => {
  open.push(d)
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  return d
}
const file = async (body: string) => ready(await load(await bareDocx(body, PARTS)))
async function paste(d: Doc, data: DataTransfer, sel: Sel) {
  d.ed.setTracking(true)
  d.ed.input.lastSel = sel
  d.ed.pasteRich(sel, data)
  for (let i = 0; i < 5; i++) {
    await d.settle()
    await Bun.sleep(0)
  }
}
const written = async (d: Doc) => (await d.xml()).replace(/ xml:space="preserve"/g, '')
/** rejects all in `d`, and in the file it saves: each shows `was` again, as does `d` after Undo of it and of the paste; `xml`: and is written as that */
async function goesBack(d: Doc, was: string[], xml?: string) {
  const again = ready(await d.reopen())
  for (const x of [again, d]) {
    await x.ed.reviewAll(false)
    await x.settle()
    expect(looks(x)).toEqual(was)
    if (xml && x === d) expect(await written(x)).toBe(xml)
  }
  while (d.ed.canUndo) d.ed.undo()
  await d.settle()
  expect(looks(d)).toEqual(was)
}

describe('pasted from another program and rejected', () => {
  for (const [name, html] of HTML)
    test(`${name}, at any place of a line of any kind`, async () => {
      for (const [, pPr] of KINDS)
        for (const where of [0, 4, 9, -1]) {
          const d = await file(p('first') + p(where < 0 ? '' : 'text here', pPr) + p('next', pPr ? '' : HEAD))
          const was = looks(d)
          await paste(d, board(html), caret('1', Math.max(0, where)))
          expect(looks(d)).not.toEqual(was)
          await goesBack(d, was)
        }
    })

  test('accepted, in an empty line, all have their look and the line stays below', async () => {
    const d = await file(p('first') + p('') + p('next'))
    await paste(d, board('<h1>Terms</h1><ul><li>one</li></ul>'), caret('1'))
    await d.ed.reviewAll(true)
    expect(looks(d)).toEqual(['first', 'H Terms!', '* one', '', 'next'])
  })

  test('with Track changes off no line more is there', async () => {
    const d = await file(p('first') + p('') + p('next'))
    d.ed.pasteRich(caret('1'), board('<h1>Terms</h1><ul><li>one</li></ul>'))
    await Bun.sleep(5)
    await d.settle()
    expect(looks(d)).toEqual(['first', 'H Terms!', '* one', 'next'])
  })
})

describe('copied in the document and rejected', () => {
  const src = p('Title', HEAD) + p('body') + p('Last', HEAD)
  for (const [name, to, o] of [['a heading', '0', 5], ['a heading and text', '1', 4], ['all of them', '2', 4]] as const)
    test(name, async () => {
      for (const [, pPr] of KINDS)
        for (const where of [0, 4, 9, -1]) {
          const d = await file(src + p(where < 0 ? '' : 'text here', pPr) + p('z'))
          const was = looks(d)
          const data = board()
          d.ed.copy({ a: { pa: '0', o: 0 }, f: { pa: to, o } }, data, false)
          await paste(d, data, caret('3', Math.max(0, where)))
          expect(looks(d)).not.toEqual(was)
          await goesBack(d, was)
        }
    })

  test('a plain line in an empty one is that line: none is put in', async () => {
    const d = await file(src + p('') + p('z'))
    const data = board()
    d.ed.copy({ a: { pa: '1', o: 0 }, f: { pa: '1', o: 4 } }, data, false)
    await paste(d, data, caret('3'))
    expect(looks(d).slice(3)).toEqual(['body', 'z'])
  })
})

describe('over what is selected, and rejected', () => {
  const DOC = p('first') + p('Gamma') + p('Head', HEAD) + p('item', ITEM) + p('', ITEM) + p('', '<w:jc w:val="center"/>') + p('zz', HEAD)
  const over = (a: string, ao: number, f: string, fo: number): Sel => ({ a: { pa: a, o: ao }, f: { pa: f, o: fo } })
  const PLACES: [string, Sel][] = [
    ['a line', over('1', 0, '1', 5)],
    ['its end', over('1', 2, '1', 5)],
    ['its start', over('1', 0, '1', 2)],
    ['two lines', over('1', 0, '2', 4)],
    ['a line with its mark', over('1', 0, '2', 0)],
    ['a heading', over('2', 0, '2', 4)],
    ['an empty line with its mark', over('5', 0, '6', 0)],
    ['an empty line and bold text', over('5', 0, '6', 1)],
  ]
  for (const [name, html] of [...HTML, ['three lines', '<p>one</p><p>two</p><p>three</p>']])
    test(`${name} of another program`, async () => {
      for (const [, sel] of PLACES) {
        const d = await file(DOC)
        const was = looks(d)
        const xml = await written(d)
        await paste(d, board(html), sel)
        expect(looks(d)).not.toEqual(was)
        await goesBack(d, was, xml)
      }
    })
  for (const [name, from, to, o] of [['a line and a heading', '1', '2', 4], ['items and empty lines', '3', '6', 0], ['an item', '3', '3', 4]] as const)
    test(`${name} of the document`, async () => {
      for (const [, sel] of PLACES) {
        const d = await file(DOC)
        const was = looks(d)
        const xml = await written(d)
        const data = board()
        d.ed.copy(over(from, 0, to, o), data, false)
        await paste(d, data, sel)
        await goesBack(d, was, xml)
      }
    })

  test('the text suggested stands before what is struck out, and accepted it is all there is', async () => {
    const d = await file(DOC)
    await paste(d, board('<h1>Terms</h1><p>Goods</p>'), over('1', 0, '1', 5))
    expect(looks(d).slice(0, 4)).toEqual(['first', 'H Terms!', 'GoodsGamma', 'H Head!'])
    await d.ed.reviewAll(true)
    expect(looks(d).slice(0, 4)).toEqual(['first', 'H Terms!', 'Goods', 'H Head!'])
    // (no empty line below a table)
    const e = await file(DOC)
    await paste(e, board('<ul><li>one</li></ul><table><tr><td>a</td></tr></table>'), over('1', 0, '2', 0))
    await e.ed.reviewAll(true)
    expect(looks(e).slice(0, 4)).toEqual(['first', 'one', '[a]', 'H Head!'])
  })
})

describe('over lines the author put in, which go as a whole', () => {
  const cell = (...lines: string[]) => `<w:tc>${lines.join('')}</w:tc>`
  const table = (...cells: string[]) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cells.join('')}</w:tr></w:tbl>`
  const over = (a: string, f: string, fo: number): Sel => ({ a: { pa: a, o: 0 }, f: { pa: f, o: fo } })
  const LINES = '<p>t1</p><p>t2</p>'
  const PLACES: [string, string, string, Sel][] = [
    ['from the last of them into the next cell', p('a') + table(cell(p('')), cell(p('x'))) + p('after'), '1.0.0.0', over('1.0.0.1', '1.0.1.0', 1)],
    ['from the first of them into the next cell', p('a') + table(cell(p('')), cell(p('x'))) + p('after'), '1.0.0.0', over('1.0.0.0', '1.0.1.0', 1)],
    ['from the last of them to the line after the table', p('a') + table(cell(p('x')), cell(p(''))) + p('after'), '1.0.1.0', over('1.0.1.1', '2', 5)],
    ['in a table the document begins with', table(cell(p('')), cell(p('x'))) + p('after'), '0.0.0.0', over('0.0.0.1', '1', 5)],
    ['from the first of them into a table', p('') + table(cell(p('q')), cell(p('x'))) + p('after'), '0', over('0', '2.0.0.0', 1)],
    ['from the last of them into a table', p('') + table(cell(p('q')), cell(p('x'))) + p('after'), '0', over('1', '2.0.0.0', 1)],
  ]
  const said = (d: Doc) => looks(d).join(' ')
  for (const [name, body, at, sel] of PLACES)
    test(name, async () => {
      for (const html of [LINES, '<h1>A</h1><p>B</p>', '<ul><li>A</li><li>B</li></ul>', '<p>A</p><table><tr><td>B</td></tr></table>', '<table><tr><td>A</td></tr></table><p>B</p>']) {
        const d = await file(body)
        const was = looks(d)
        await paste(d, board(LINES), caret(at))
        const mid = looks(d)
        await paste(d, board(html.replace('t1', 'A').replace('t2', 'B')), sel)
        // (the text is there, each line of it once, and the one that was selected is not)
        expect([said(d).split('A').length, said(d).split('B').length, said(d).includes('t2')]).toEqual([2, 2, false])
        d.ed.undo()
        expect(looks(d)).toEqual(mid)
        d.ed.redo()
        await goesBack(d, was)
      }
    })

  test('the same in every copy of a room', async () => {
    const room = await cellRoom(['Ann', 'Bob'], bareDocx(PLACES[0][1], PARTS))
    const { ed } = room.copies[0]
    ed.styles = (await file(PLACES[0][1])).ed.styles
    ed.input.sel = () => ed.input.lastSel
    ed.input.readSel = () => null
    ed.setTracking(true)
    for (const [html, sel] of [[LINES, caret('1.0.0.0')], ['<h1>A</h1><p>B</p>', PLACES[0][3]]] as const) {
      ed.input.lastSel = sel
      ed.pasteRich(sel, board(html))
      await Bun.sleep(5)
      await room.same()
    }
    for (const c of room.copies) expect(looks({ blocks: c.st.blocks }).slice(0, 2)).toEqual(['a', '[H A!/B,x]'])
    room.close()
  })
})

describe('an empty heading', () => {
  const EMPTY = ['<h1><br></h1>', '<p>t</p><h1><br></h1>', '<p>t</p><h1></h1><p>u</p>', '<h1><br></h1><p>t</p>', '<h1>A</h1><h1><br></h1><h1><br></h1>']
  test('with other lines, in an empty line, item or cell, rejected: the line is none', async () => {
    const cells = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${p('')}</w:tc></w:tr></w:tbl>`
    for (const [body, at] of [[p('a') + p('') + p('z'), '1'], [p('a', ITEM) + p('', ITEM) + p('z', ITEM), '1'], [p('a') + cells + p('z'), '1.0.0.0'], [p(''), '0']])
      for (const html of EMPTY) {
        const d = await file(body)
        const was = looks(d)
        await paste(d, board(html), caret(at))
        await goesBack(d, was)
      }
  })

  test('is an empty line then, and a heading where the line pasted into could not be taken for the one after it', async () => {
    const d = await file(p('a') + p('') + p('z'))
    await paste(d, board(EMPTY[1]), caret('1'))
    await d.ed.reviewAll(true)
    expect(looks(d)).toEqual(['a', 't', '', '', 'z'])
    const e = await file(p('a') + p('', QUOTE) + p('z'))
    await paste(e, board(EMPTY[1]), caret('1'))
    expect(looks(e)).toEqual(['a', 'Q t', 'H ', 'Q ', 'z'])
    await goesBack(e, ['a', 'Q ', 'z'])
  })

  test('or another empty line, before one of a style that is followed by itself: the line is as it was', async () => {
    const d = await file(p('a') + p('', QUOTE) + p('z'))
    await paste(d, board('<p>t</p><p style="text-align:right"><br></p><p>u</p>'), caret('1'))
    expect(looks(d)).toEqual(['a', 'Q t', 'Q right ', 'Q u', 'z'])
    await goesBack(d, ['a', 'Q ', 'z'])
  })

  test('with Track changes off it is one', async () => {
    const d = await file(p('a') + p('') + p('z'))
    d.ed.pasteRich(caret('1'), board(EMPTY[2]))
    await Bun.sleep(5)
    await d.settle()
    expect(looks(d)).toEqual(['a', 't', 'H ', 'u', 'z'])
    const e = await file(p('Head', HEAD) + p('', HEAD) + p('text') + p('') + p('z'))
    const data = board()
    e.ed.copy({ a: { pa: '0', o: 4 }, f: { pa: '2', o: 4 } }, data, false)
    e.ed.pasteRich(caret('3'), data)
    await Bun.sleep(5)
    await e.settle()
    expect(looks(e).slice(3)).toEqual(['H ', 'H ', 'text', 'z'])
  })

  test('copied in the document, with the line after it', async () => {
    for (const brk of ['', '<w:pageBreakBefore/>']) {
      const d = await file(p('Head', HEAD) + p('', HEAD) + p('text') + p('', brk) + p('z'))
      const was = looks(d)
      const data = board()
      d.ed.copy({ a: { pa: '0', o: 4 }, f: { pa: '2', o: 4 } }, data, false)
      await paste(d, data, caret('3'))
      expect(looks(d).slice(3)).toEqual(['', '', 'text', 'z'])
      expect(d.blocks.filter((b) => b.t === 'p' && b.ps.pageBreakBefore).length).toBe(brk ? 1 : 0)
      await goesBack(d, was)
    }
  })
})

test('a plain line of another document in an empty heading, rejected: it is a heading still', async () => {
  const s = await file(p('one') + p('z'))
  const data = board()
  s.ed.copy({ a: { pa: '0', o: 0 }, f: { pa: '0', o: 3 } }, data, false)
  const d = await file(p('a') + p('', HEAD) + p('z'))
  await paste(d, board(data.getData('text/html').replace(/ data-oe-clip="\w+"/, '')), caret('1'))
  expect(looks(d)).toEqual(['a', 'one', 'H ', 'z'])
  await goesBack(d, ['a', 'H ', 'z'])
  // (in a plain one it is that line. Here only one style is named Normal)
  const e = ready(await load(await bareDocx(p('a') + p('') + p('z'))))
  await paste(e, board(data.getData('text/html').replace(/ data-oe-clip="\w+"/, '')), caret('1'))
  expect(looks(e)).toEqual(['a', 'one', 'z'])
})

test('three lines in a heading, at its start and in it, rejected: it is a heading still', async () => {
  for (const [html, o] of [['<p>one</p><p>two</p><p>three</p>', 0], ['<p>one</p><p>two</p><p>three</p>', 2], ['<p>one</p><p>two</p><h1>x</h1><p>four</p>', 2]] as const) {
    const d = await file(p('Title', HEAD) + p('z'))
    await paste(d, board(html), caret('0', o))
    await goesBack(d, ['H Title!', 'z'])
  }
})

test('empty lines before an empty one of another look, rejected: that one is as it was', async () => {
  for (const [pPr, first] of [['', ITEM], ['<w:jc w:val="right"/>', ITEM], [HEAD, ITEM], [QUOTE, HEAD]]) {
    const d = await file(p('', first) + p('', '<w:jc w:val="center"/>') + p('body') + p('', pPr) + p('z'))
    const was = looks(d)
    const data = board()
    d.ed.copy({ a: { pa: '0', o: 0 }, f: { pa: '2', o: 0 } }, data, false)
    await paste(d, data, caret('3'))
    expect(looks(d).length).toBe(was.length + 2)
    await goesBack(d, was)
  }
})

test('lines of another document, centered, indented or neither, rejected: the line is as it was', async () => {
  const src = await file(p('a', '<w:jc w:val="center"/>') + p('b', '<w:ind w:left="720"/>') + p('c', '<w:ind w:left="720"/>') + p('d'))
  for (const [from, to] of [['0', '0'], ['0', '1'], ['1', '1'], ['1', '2'], ['3', '3']])
    for (const [text, pPr] of [['', ''], ['text', ''], ['', '<w:jc w:val="right"/>']]) {
      const data = board()
      src.ed.copy({ a: { pa: from, o: 0 }, f: { pa: to, o: 1 } }, data, false)
      const d = await file(p('first') + p(text, pPr) + p('z'))
      const at = d.blocks.map((b) => (b as Paragraph).ps)
      await paste(d, board(data.getData('text/html').replace(/ data-oe-clip="\w+"/, '')), caret('1', text.length))
      await d.ed.reviewAll(false)
      expect(d.blocks.map((b) => (b as Paragraph).ps)).toEqual(at)
    }
})

test('a part of them selected and rejected: the line pasted into is as it was', async () => {
  const d = await file(p('first') + p('', '<w:jc w:val="center"/>') + p('z'))
  const was = looks(d)
  await paste(d, board('<h1>Terms</h1><p>one</p>'), caret('1'))
  d.ed.input.lastSel = { a: { pa: '1', o: 0 }, f: { pa: '2', o: 3 } }
  d.ed.review(false)
  await d.settle()
  expect(looks(d)).toEqual(was)
})

describe('no line more is there', () => {
  test('for an item in an empty one of another look, of this document and of another program', async () => {
    for (const own of [true, false]) {
      const d = await file(p('one', ITEM) + p('a') + p('', `${ITEM}<w:jc w:val="center"/>`) + p('z'))
      const data = board(own ? undefined : '<ul><li>one</li></ul>')
      if (own) d.ed.copy({ a: { pa: '0', o: 0 }, f: { pa: '0', o: 3 } }, data, false)
      await paste(d, data, caret('2'))
      expect(looks(d)).toEqual(['* one', 'a', '* center one', 'z'])
    }
  })

  test('where tracked changes are all a document allows: the lines are as the one pasted into', async () => {
    const d = await file(p('first') + p('', '<w:jc w:val="center"/>') + p('z'))
    d.ed.tracksOnly = true
    await paste(d, board('<p>one</p><h1>Terms</h1>'), caret('1'))
    expect(looks(d)).toEqual(['first', 'center one', 'center Terms', 'z'])
  })
})

test('a heading put behind text is text of that line, and the lines after it are as that one', async () => {
  const d = await file(p('text', QUOTE) + p('z'))
  await paste(d, board('<h1>A</h1><p>b</p><p>c</p>'), caret('0', 4))
  expect(looks(d)).toEqual(['Q textA', 'Q b', 'Q c', 'z'])
  await goesBack(d, ['Q text', 'z'])
})

describe('a file with such a paste', () => {
  const ins = (t: string, pPr: string, mark = true) => `<w:p><w:pPr>${pPr}${mark ? `<w:rPr><w:ins ${by(1)}/></w:rPr>` : ''}</w:pPr><w:ins ${by(2)}><w:r><w:t>${t}</w:t></w:r></w:ins></w:p>`
  const body = p('a') + ins('Title', HEAD) + ins('more', '<w:jc w:val="right"/>') + ins('body', '<w:jc w:val="center"/>', false) + p('z')

  test('rejected, the line left is as the last one, whose mark was there', async () => {
    const d = await file(body)
    await goesBackTo(d, ['a', 'center ', 'z'])
  })
  async function goesBackTo(d: Doc, left: string[]) {
    await d.ed.reviewAll(false)
    await d.settle()
    expect(looks(d)).toEqual(left)
    const again = ready(await d.reopen())
    expect(looks(again)).toEqual(left)
  }

  test('the same in every copy of a room, and in one that joins from a snapshot', async () => {
    const room = await cellRoom(['Ann', 'Bob'], bareDocx(body, PARTS))
    const [ann, bob] = room.copies
    const all = ann.ed.reviewAll(false)
    opInsert(bob.ed, caret('4', 1), '!')
    await all
    await room.same()
    await room.enter('Cyd', true)
    await room.same()
    for (const c of room.copies) expect(looks({ blocks: c.st.blocks })).toEqual(['a', 'center ', 'z!'])
    opInsert(room.copies[2].ed, caret('1'), 'x')
    await room.same()
    expect((ann.st.blocks[1] as Paragraph).ps.align).toBe('center')
    room.close()
  })
})

test('Enter at the end of a heading, and text typed on the new line, rejected: it is a heading still', async () => {
  const d = await file(p('Title', HEAD) + p('z'))
  d.ed.setTracking(true)
  opEnter(d.ed, (d.ed.input.lastSel = caret('0', 5)))
  opInsert(d.ed, (d.ed.input.lastSel = caret('1')), 'more')
  await d.settle()
  expect(looks(d)).toEqual(['H Title!', 'more', 'z'])
  await goesBack(d, ['H Title!', 'z'])
})

test('Enter in an empty heading, and text on the new line, rejected: the empty line is a heading still', async () => {
  const d = await file(p('', HEAD) + p('z'))
  const was = looks(d)
  d.ed.setTracking(true)
  opEnter(d.ed, (d.ed.input.lastSel = caret('0')))
  opInsert(d.ed, (d.ed.input.lastSel = caret('1')), 'more')
  await d.settle()
  await goesBack(d, was)
})
