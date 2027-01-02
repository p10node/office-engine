/**
 * Which paragraph's look (style, list, alignment, page break before) is left when two become one, as in Word: a
 * selection from the start of one into another leaves that of the other (#1593), Accept all and Reject all that of the
 * second (#1533), and the page shows what the file has, after a paste with a table too (#1594).
 */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { saveMarkdown } from '../src/core/markdown/save'
import { docxToMarkdown } from '../src/react/file/text'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, listParts, wordPart, type DocxParts } from './docx-builder'
import { docxRoom } from './docx-room'
import { load } from './docx-table-harness'

type Doc = Awaited<ReturnType<typeof load>>
const open: Doc[] = []
afterEach(() => open.splice(0).forEach((d) => d.close()))

const HEAD = '<w:pStyle w:val="H1"/>'
const QUOTE = '<w:pStyle w:val="Q"/>'
const ITEM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
const MID = '<w:jc w:val="center"/>'
const PAGE = '<w:pageBreakBefore/>'
const SECT = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>'
const r = (text: string, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (text: string, pPr = '') => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}${text.startsWith('<') || !text ? text : r(text)}</w:p>`
const cell = (inner: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${inner}</w:tc></w:tr></w:tbl>`
const control = (inner: string) => `<w:sdt><w:sdtPr><w:alias w:val="Name"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`
/** the paragraphs and content controls of a file, and their text */
const controls = (xml: string) => /<w:body>([^]*)<w:sectPr/.exec(xml)![1].replace(/<w:sdtPr>.*?<\/w:sdtPr>/g, '').replace(/<\/?w:(?!p>|sdt>)[^>]*>/g, '')
const by = 'w:id="9" w:author="Ann" w:date="2024-01-01T00:00:00Z"'
const gone = (text: string) => `<w:del ${by}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`
/** the properties `pPr` with the mark of the paragraph deleted or inserted as a change */
const mark = (k: 'del' | 'ins', pPr = '') => `${pPr}<w:rPr><w:${k} ${by}/></w:rPr>`

const PARTS: DocxParts = {
  ...listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'),
  styles:
    '<w:style w:type="paragraph" w:default="1" w:styleId="N"><w:name w:val="Normal"/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:next w:val="N"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Q"><w:name w:val="Quote"/><w:rPr><w:i/></w:rPr></w:style>',
}

/** a paragraph: H a heading, Q a quote, * an item, ~ centered, ^ a page starts there; then its text. A table in brackets */
const look = (b: Block): string => {
  if (b.t === 'tbl') return `[${b.rows.map((x) => x.cells.map((c) => c.blocks.map(look).join('/')).join(',')).join(';')}]`
  if (b.t !== 'p') return `<${b.t}>`
  return `${b.sid === 'H1' ? 'H' : b.sid === 'Q' ? 'Q' : ''}${b.marker ? '*' : ''}${b.ps.align === 'center' ? '~' : ''}${b.pb ? '^' : ''} ${b.runs.map((x) => (x.t === 'text' ? x.text : '?')).join('')}`
}
const looks = (d: { blocks: Block[] }) => d.blocks.map(look)
/** all that the page draws of the paragraphs: the look above, and how each piece of text is written */
const drawn = (d: { blocks: Block[] }): string[] => {
  const runs = (list: Inline[]) => {
    const out: [string, string][] = []
    for (const x of list) {
      if (x.t !== 'text' || !x.text) continue
      const s = `${x.s.b ? 'b' : ''}${x.s.i ? 'i' : ''}${x.s.sz ?? ''}${x.s.color ?? ''}${x.tc ? x.tc.k : ''}`
      if (out.at(-1)?.[1] === s) out.at(-1)![0] += x.text
      else out.push([x.text, s])
    }
    return out.map((x) => x.join(':')).join('+')
  }
  const paras = (b: Block): Paragraph[] => (b.t === 'p' ? [b] : b.t === 'tbl' ? b.rows.flatMap((x) => x.cells.flatMap((c) => c.blocks.flatMap(paras))) : [])
  return d.blocks.map((b) => `${look(b)} {${paras(b).map((x) => runs(x.runs)).join('|')}}`)
}

async function file(body: string, more: DocxParts = {}): Promise<Doc> {
  const d = await load(await bareDocx(body, { ...PARTS, ...more }))
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  open.push(d)
  return d
}
const sel = (pa: string, a: number, end = pa, b = a): Sel => ({ a: { pa, o: a }, f: { pa: end, o: b } })
type Act = (d: Doc) => void
const at = (d: Doc, s: Sel) => (d.ed.input.lastSel = s)
const cut = (...s: [string, number, string, number]): Act => (d) => opDelete(d.ed, at(d, sel(...s)))
const typed = (text: string, ...s: [string, number, string, number]): Act => (d) => opInsert(d.ed, at(d, sel(...s)), text)
const enter = (...s: [string, number, string, number]): Act => (d) => opEnter(d.ed, at(d, sel(...s)))
const back = (pa: string): Act => (d) => opBackspace(d.ed, at(d, sel(pa, 0)))
const del = (pa: string, o: number): Act => (d) => opDeleteForward(d.ed, at(d, sel(pa, o)))
/** what `from` copies of `s`, pasted at `to` */
const copied = (from: Doc, s: Sel) => {
  const data = new Map<string, string>()
  const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
  from.ed.copy(s, dt, false)
  return dt
}

/** `act` done: what is shown is what the file has; undone, all is as it was; done again, as it became */
async function does(d: Doc, act: Act, want?: string[]) {
  const was = drawn(d)
  act(d)
  await d.settle()
  const now = drawn(d)
  if (want) expect(looks(d)).toEqual(want)
  const same = async (what: string[]) => {
    await d.settle()
    expect(drawn(d)).toEqual(what)
    const again = await d.reopen()
    expect(drawn(again)).toEqual(what)
    again.close()
  }
  await same(now)
  while (d.ed.canUndo) d.ed.undo()
  await same(was)
  while (d.ed.canRedo) d.ed.redo()
  await same(now)
}

describe('a selection from the start of a paragraph into another: what is left is the other one (#1593)', () => {
  const two = p('Term', HEAD) + p('All work is done.') + p('End')
  test.each<[string, string, Act, string[]]>([
    ['Delete', two, cut('0', 0, '1', 3), ['  work is done.', ' End']],
    ['typed over', two, typed('X', '0', 0, '1', 3), [' X work is done.', ' End']],
    ['Enter', two, enter('0', 0, '1', 3), [' ', '  work is done.', ' End']],
    ['to the end of it', two, cut('0', 0, '1', 17), [' ', ' End']],
    ['several paragraphs', p('a', HEAD) + p('b', ITEM) + p('c', QUOTE) + p('last', MID), cut('0', 0, '3', 2), ['~ st']],
    ['into a heading', p('plain') + p('Heading', HEAD), cut('0', 0, '1', 3), ['H ding']],
    ['into an item', p('plain') + p('item', ITEM) + p('z', ITEM), cut('0', 0, '1', 2), ['* em', '* z']],
    ['from an item', p('item', ITEM) + p('plain'), cut('0', 0, '1', 2), [' ain']],
    ['into one that starts a page', p('one') + p('two', HEAD) + p('three', PAGE), cut('1', 0, '2', 2), [' one', '^ ree']],
    ['from one that starts a page', p('one') + p('two', HEAD + PAGE) + p('three'), cut('1', 0, '2', 2), [' one', ' ree']],
    ['from an empty one', p('', HEAD) + p('three'), cut('0', 0, '1', 2), [' ree']],
    ['over a table', p('Term', HEAD) + cell(p('c')) + p('plain'), cut('0', 0, '2', 2), [' ain']],
    ['in a cell', cell(p('Term', HEAD) + p('plain')) + p('z'), cut('0.0.0.0', 0, '0.0.0.1', 2), ['[ ain]', ' z']],
    ['into the end of a section', p('Term', HEAD) + p('plain', SECT) + p('z'), cut('0', 0, '1', 2), [' ain', '<sect>', ' z']],
  ])('%s', async (_, body, act, want) => does(await file(body), act, want))

  // some of the first one is left: the text of the second goes on in it
  test.each<[string, string, Act, string[]]>([
    ['Delete from inside it', two, cut('0', 2, '1', 3), ['H Te work is done.', ' End']],
    ['typed over from inside it', two, typed('X', '0', 2, '1', 3), ['H TeX work is done.', ' End']],
    ['Delete from inside it, over a table', p('Term', HEAD) + cell(p('c')) + p('plain'), cut('0', 2, '2', 2), ['H Teain']],
    ['Backspace at the start of the second', two, back('1'), ['H TermAll work is done.', ' End']],
    ['Delete at the end of the first', two, del('0', 4), ['H TermAll work is done.', ' End']],
    ['an empty second one', p('Term', HEAD) + p('') + p('z'), back('1'), ['H Term', ' z']],
  ])('as before: %s', async (_, body, act, want) => does(await file(body), act, want))

  test('pasted over: the last line is in the second one', async () => {
    const d = await file(two)
    await does(d, (d) => opInsert(d.ed, at(d, sel('0', 0, '1', 3)), 'one\ntwo'), [' one', ' two work is done.', ' End'])
  })

  // (what is typed over text looks as that did, as in Word: it is said of it, for its paragraph is the second one)
  const LINE = '<w:i/><w:sz w:val="40"/>'
  test.each<[string, string, string]>([
    ['a heading', p('Term', HEAD) + p('plain'), ' Xain {X:b16+ain:11}'],
    ['a heading in red', p(r('Term', '<w:color w:val="FF0000"/>'), HEAD) + p('plain'), ' Xain {X:b16#ff0000+ain:11}'],
    ['plain text, into a heading', p('Term') + p('Heading', HEAD), 'H Xading {X:11+ading:b16}'],
    ['a quote, into a heading', p('Term', QUOTE) + p('Heading', HEAD), 'H Xading {X:i11+ading:b16}'],
    ['bold text, into plain text', p(r('Term', '<w:b/>')) + p('plain'), ' Xain {X:b11+ain:11}'],
    ['plain text, into plain text', p('Term') + p('plain'), ' Xain {Xain:11}'],
    ['an empty line with a look', p('', `<w:rPr>${LINE}</w:rPr>`) + p('plain'), ' Xain {X:i20+ain:11}'],
    ['an empty heading', p('', HEAD) + p('plain'), ' Xain {X:b16+ain:11}'],
    ['an empty line, into one with an italic mark', p('') + p('plain', '<w:rPr><w:i/></w:rPr>'), ' Xain {Xain:11}'],
    ['an empty line with a look, into one with a bold mark', p('', `<w:rPr>${LINE}</w:rPr>`) + p('plain', '<w:rPr><w:b/></w:rPr>'), ' Xain {X:i20+ain:11}'],
  ])('typed over: %s', async (_, body, want) => {
    const d = await file(body)
    await does(d, typed('X', '0', 0, '1', 2))
    expect(drawn(d)).toEqual([want])
  })

  test('typed over an empty line with more of a look', async () => {
    const more = '<w:strike/><w:highlight w:val="yellow"/><w:u w:val="single"/><w:vertAlign w:val="superscript"/>'
    const d = await file(p('', `<w:rPr>${more}</w:rPr>`) + p('plain'))
    typed('X', '0', 0, '1', 2)(d)
    expect(await d.xml()).toContain(`<w:p><w:r><w:rPr>${more}</w:rPr><w:t xml:space="preserve">X</w:t></w:r><w:r><w:t xml:space="preserve">ain<`)
  })

  test('typed over: a line just made by Enter in a paragraph with a look', async () => {
    const d = await file(p(r('Term', LINE), `<w:rPr>${LINE}</w:rPr>`) + p('plain'))
    opEnter(d.ed, at(d, sel('0', 4)))
    typed('X', '1', 0, '2', 2)(d)
    const again = await d.reopen()
    for (const it of [d, again]) expect(drawn(it)).toEqual([' Term {Term:i20}', ' Xain {X:i20+ain:11}'])
    again.close()
  })

  test('typed over from inside a heading: only the text is new', async () => {
    const d = await file(two)
    typed('X', '0', 2, '1', 3)(d)
    expect(await d.xml()).toMatch(/<\/w:pPr><w:r><w:t[^>]*>TeX work is done\.<\/w:t>/)
  })

  test('typed over plain text, into a heading in red: it is said to have the automatic color', async () => {
    const d = await file(p('Term') + p('Heading', HEAD), { styles: PARTS.styles!.replace('<w:b/>', '<w:b/><w:color w:val="FF0000"/>') })
    await does(d, typed('X', '0', 0, '1', 2))
    expect(drawn(d)).toEqual(['H Xading {X:11+ading:b16#ff0000}'])
  })

  test('typed over as a change: it is in the first one, and stays like it when that is accepted', async () => {
    const d = await file(two)
    d.ed.setTracking(true)
    typed('X', '0', 0, '1', 3)(d)
    expect(await d.xml()).toMatch(/<w:ins [^>]*><w:r><w:rPr><w:b\/><w:bCs\/><w:sz w:val="32"\/><w:szCs w:val="32"\/><\/w:rPr><w:t[^>]*>X<\/w:t>/)
    d.ed.review(true, true)
    await d.settle()
    expect(drawn(d)[0]).toBe(' X work is done. {X:b16+ work is done.:11}')
  })

  // (`off`: what is said of the text, for the style it now stands in has it and the one it was in has not)
  const CLAUSE = '<w:caps/><w:smallCaps/><w:strike/><w:u w:val="single"/><w:spacing w:val="40"/>'
  const OFF = '<w:caps w:val="0"/><w:smallCaps w:val="0"/><w:strike w:val="0"/><w:spacing w:val="0"/><w:u w:val="none"/>'
  test.each([
    ['in the style menu', '<w:qFormat/>'],
    ['that the style menu has not', '<w:semiHidden/>'],
  ])('typed over plain text into a style %s, and back: underline, capitals and spacing too', async (_, menu) => {
    const styles = `${PARTS.styles}<w:style w:type="paragraph" w:customStyle="1" w:styleId="C"><w:name w:val="Clause"/>${menu}<w:rPr>${CLAUSE}</w:rPr></w:style>`
    const clause = '<w:pStyle w:val="C"/>'
    const kinds = (s: string) => [...s.matchAll(/<w:(\w+)[^>]*>/g)].map((m) => m[0]).sort()
    for (const tracking of [false, true])
      for (const [body, want] of [[p('Term') + p('Clause', clause), OFF], [p('Term', clause) + p('plain'), CLAUSE]]) {
        const d = await file(body, { styles })
        d.ed.setTracking(tracking)
        typed('X', '0', 0, '1', 2)(d)
        const said = /<w:rPr>((?:(?!<\/w:rPr>).)*)<\/w:rPr><w:t[^>]*>X</.exec(await d.xml())?.[1] ?? ''
        expect(kinds(said)).toEqual(kinds(want))
        // (Clear formatting takes all of it away again)
        at(d, sel('0', 0, '0', 1))
        d.ed.clearFormat()
        expect(await d.xml()).toMatch(/<w:r>(<w:rPr\/>)?<w:t[^>]*>X/)
      }
  })

  test('typed over a heading whose style was changed just now: as that looks now', async () => {
    const d = await file(p('Term', HEAD) + p('plain'))
    d.ed.styled(await d.client.call('docx.styleSet', 'H1', { u: 'single' }))
    typed('X', '0', 0, '1', 2)(d)
    expect(await d.xml()).toMatch(/<w:u w:val="single"\/><\/w:rPr><w:t[^>]*>X</)
  })

  test('typed over an empty heading that is not bold itself: it is not', async () => {
    const d = await file(p('', `${HEAD}<w:rPr><w:b w:val="0"/></w:rPr>`) + p('plain'))
    typed('X', '0', 0, '1', 2)(d)
    expect(drawn(d)).toEqual([' Xain {X:16+ain:11}'])
  })

  test.each([
    ['yellow, superscript and struck', '<w:strike/><w:highlight w:val="yellow"/><w:vertAlign w:val="superscript"/>'],
    ['underlined, struck and spaced', '<w:strike/><w:spacing w:val="20"/><w:u w:val="single"/>'],
  ])('typed over text that is %s itself: so is that', async (_, more) => {
    const d = await file(p(r('Term', more), HEAD) + p('plain'))
    typed('X', '0', 0, '1', 2)(d)
    const said = /<w:rPr>((?:(?!<\/w:rPr>).)*)<\/w:rPr><w:t[^>]*>X</.exec(await d.xml())?.[1] ?? ''
    for (const el of more.match(/<[^>]*>/g)!) expect(said).toContain(el)
    expect(said).toContain('<w:b/>')
  })

  test('a cell emptied: what is typed in it then is like the paragraph that is left', async () => {
    const d = await file(cell(p(r('Term', '<w:color w:val="FF0000"/>'), HEAD) + p('plain')).replace('</w:tr>', `<w:tc><w:tcPr/>${p('k')}</w:tc></w:tr>`) + p('z'))
    opDelete(d.ed, at(d, sel('0.0.0.0', 0, '0.0.1.0', 1)))
    opInsert(d.ed, at(d, sel('0.0.0.0', 0)), 'x')
    await d.settle()
    expect(drawn(d)).toEqual(['[ x, ] {x:11|}', ' z {z:11}'])
  })

  test('the selection ends behind the second page break of a paragraph: it is that one still', async () => {
    const page = '<w:r><w:br w:type="page"/></w:r>'
    const d = await file(p('Term', HEAD) + p(r('one') + page + r('two') + page + r('three'), MID) + p('z'))
    await does(d, cut('0', 0, '3', 2), ['~ ree', ' z'])
  })

  test('typed over in a Markdown file: only the styles of its lines are saved', async () => {
    const d = await load(new Blob(['# Term\n\nplain\n']), 'a.md')
    open.push(d)
    typed('X', '0', 0, '1', 2)(d)
    await d.settle()
    expect(drawn(d)).toEqual([' Xain {Xain:11}'])
    expect(saveMarkdown((await d.client.call('plain.source')) as string, d.blocks).text).toBe('Xain\n')
  })

  test('typed over a heading with a color of the theme: it is that color still, not its value', async () => {
    const d = await file(p(r('Blue', '<w:color w:val="4472C4" w:themeColor="accent1"/>'), HEAD) + p('plain'))
    typed('X', '0', 0, '1', 2)(d)
    expect(await d.xml()).toContain('<w:p><w:r><w:rPr><w:b/><w:bCs/><w:color w:val="4472C4" w:themeColor="accent1"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>')
  })

  test('typed over text in the font and the color of its style, into a style with others, and back', async () => {
    const font = (n: string) => `<w:rFonts w:ascii="${n}" w:hAnsi="${n}"/>`
    const rPrDefault = `${font('Arial')}<w:color w:val="333333"/>`
    const styles = PARTS.styles!.replace('<w:b/>', `${font('Georgia')}<w:color w:val="FF0000"/><w:b/>`)
    for (const [body, want] of [
      [p('Term') + p('Heading', HEAD), ['Arial', '#333333', 'Georgia', '#ff0000']],
      [p('Term', HEAD) + p('plain'), ['Georgia', '#ff0000', 'Arial', '#333333']],
      [p(r('Term', font('Verdana')), HEAD) + p('plain'), ['Verdana', '#ff0000', 'Arial', '#333333']],
    ] as const) {
      const d = await file(body, { styles, rPrDefault })
      typed('X', '0', 0, '1', 2)(d)
      await d.settle()
      for (const it of [d, await d.reopen()]) expect((it.blocks[0] as Paragraph).runs.flatMap((x) => (x.t === 'text' ? [x.s.font?.match(/\w+/)?.[0], x.s.color] : []))).toEqual([...want])
    }
  })

  test('typed over text in the font of the document: nothing is said of that', async () => {
    const d = await file(p('Term', HEAD) + p('plain'), { rPrDefault: '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>' })
    typed('X', '0', 0, '1', 2)(d)
    expect(await d.xml()).toContain('<w:body><w:p><w:r><w:rPr><w:b/><w:bCs/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>')
  })

  test('from a line a page break was put in before, just now: the page starts at what is left', async () => {
    const d = await file(p('one') + p('Term', HEAD) + p('plain') + p('z'))
    at(d, sel('1', 0))
    d.ed.insertPageBreak()
    await d.settle()
    expect(looks(d)).toEqual([' one', 'H ', 'H^ Term', ' plain', ' z'])
    cut('2', 0, '3', 2)(d)
    await d.settle()
    for (const x of [d, await d.reopen()]) expect(looks(x)).toEqual([' one', 'H ', '^ ain', ' z'])
  })

  test('what is typed then is like the text there', async () => {
    const d = await file(p(r('Term', '<w:color w:val="FF0000"/>'), HEAD) + p('plain'))
    cut('0', 0, '1', 2)(d)
    opInsert(d.ed, at(d, d.ed.pendingSel ?? sel('0', 0)), 'x')
    await d.settle()
    expect(drawn(d)).toEqual([' xain {xain:11}'])
  })

  test('into an empty line that is hidden: the first one is left, a line that is seen', async () => {
    const d = await file(p('Term', HEAD) + p('', '<w:rPr><w:vanish/></w:rPr>') + p('End'))
    await does(d, cut('0', 0, '1', 0), ['H ', ' End'])
  })

  test('the mark of the second one is a change of the file: it still is, behind a page break too', async () => {
    const d = await file(p('Term', HEAD) + p(r('one') + '<w:r><w:br w:type="page"/></w:r>' + r('two'), mark('del', MID)) + p('z'))
    cut('0', 0, '2', 1)(d)
    await d.settle()
    expect(looks(d)).toEqual(['~ wo', ' z'])
    expect((d.blocks[0] as Paragraph).end?.k).toBe('del')
    d.ed.review(true, true)
    await d.settle()
    expect(looks(d)).toEqual([' woz'])
  })

  test('three lines pasted as text at the end of a heading: none of them is one', async () => {
    const d = await file(p('Term', HEAD) + p('End'))
    await does(d, (d) => opInsert(d.ed, at(d, sel('0', 4)), '1\n2\n3'), ['H Term1', ' 2', ' 3', ' End'])
  })

  // (the lines after a heading are not of its style, the rest of the heading is)
  for (const tracking of [false, true])
    test(`three lines pasted as text in the middle of a heading${tracking ? ', as a change' : ''}: what is behind them is one still`, async () => {
      const d = await file(p('Term', HEAD) + p('End'))
      d.ed.setTracking(tracking)
      await does(d, (d) => opInsert(d.ed, at(d, sel('0', 2)), '1\n2\n3'), ['H Te1', ' 2', 'H 3rm', ' End'])
      if (!tracking) return
      d.ed.review(false, true)
      await d.settle()
      expect(looks(d)).toEqual(['H Term', ' End'])
    })

  test('with a page break in the second one before the end of the selection', async () => {
    const d = await file(p('Term', HEAD) + p(r('one') + '<w:r><w:br w:type="page"/></w:r>' + r('two'), MID) + p('z'))
    await does(d, cut('0', 0, '2', 1), ['~ wo', ' z'])
  })
})

describe('a paragraph mark that goes in a review: the second one is what is left (#1533)', () => {
  // the mark deleted, accepted; the same file with it inserted, rejected
  const pairs: [string, string, string, string, string, string][] = [
    ['a heading and text', 'Head', HEAD, 'plain', '', ' Headplain'],
    ['text and a heading', 'plain', '', 'Head', HEAD, 'H plainHead'],
    ['an item and a centered line', 'one', ITEM, 'mid', MID, '~ onemid'],
    ['a line and an item', 'one', '', 'two', ITEM, '* onetwo'],
    ['one that starts a page and one that does not', 'one', PAGE + MID, 'two', '', ' onetwo'],
    ['one that does not and one that starts a page', 'one', '', 'two', PAGE, '^ onetwo'],
  ]
  for (const [name, a, aPr, b, bPr, want] of pairs) {
    for (const accept of [true, false]) {
      const body = (wrap: (s: string) => string) => p('first') + wrap(p(a, mark(accept ? 'del' : 'ins', aPr)) + p(b, bPr)) + p('last')
      // (an inserted mark at a paragraph that starts a page: Enter there leaves the break on the line it made)
      const says = !accept && aPr.includes(PAGE) ? want.replace(' ', '^ ') : want
      const label = `${name}, ${accept ? 'a deletion accepted' : 'an insertion rejected'}`
      test(`${label}: all at once`, async () => {
        const d = await file(body((s) => s))
        await does(d, (d) => d.ed.review(accept, true), [' first', says, ' last'])
      })
      test(`${label}: the one at the selection, and in a cell`, async () => {
        const d = await file(body((s) => cell(s)))
        at(d, sel('1.0.0.0', 1, '1.0.0.1', 1))
        await does(d, (d) => d.ed.review(accept), [' first', `[${says}]`, ' last'])
      })
    }
  }

  test('a line deleted whole: the one after it is written as it was', async () => {
    const next = `<w:p w:rsidR="00B1"><w:pPr>${MID}</w:pPr><w:proofErr w:type="spellStart"/>${r('ne')}<w:bookmarkStart w:id="5" w:name="k"/>${r('xt')}<w:bookmarkEnd w:id="5"/><w:proofErr w:type="spellEnd"/></w:p>`
    const d = await file(p(gone('gone'), mark('del', HEAD)) + next + p('z'))
    await does(d, (d) => d.ed.review(true, true), ['~ next', ' z'])
    expect(await d.xml()).toContain(next)
  })

  test('a chain of them: the last one', async () => {
    const d = await file(p('a', mark('del', HEAD)) + p('b', mark('del', ITEM)) + p('c', mark('del')) + p('d', QUOTE) + p('e'))
    await does(d, (d) => d.ed.review(true, true), ['Q abcd', ' e'])
  })

  test('the end of a section: it is of the next one', async () => {
    const d = await file(p('Head', mark('del', HEAD + SECT)) + p('plain') + p('z'))
    d.ed.review(true, true)
    await d.settle()
    expect(looks(d)).toEqual([' Headplain', ' z'])
    expect(looks(await d.reopen())).toEqual(looks(d))
  })

  // (`+` new text, `-` nothing: Enter in a heading gave the line after it a look that is no tracked change)
  test.each<[string, string, string, string]>([
    ['Head', '+new', 'H Head', 'text written behind a heading'],
    ['-', '+new', 'H ', 'text written behind an empty heading'],
    ['+new', '-', '~ ', 'text put in before an empty line'],
    ['+new', '+more', '~ ', 'text put in before a line that has only new text'],
  ])('an inserted end of a section rejected, %s and %s: %s, %s', async (one, two, want) => {
    const text = (t: string) => (t === '-' ? '' : t[0] === '+' ? `<w:ins ${by}>${r(t.slice(1))}</w:ins>` : r(t))
    const d = await file(p(text(one), mark('ins', HEAD) + SECT) + p(text(two), MID) + p('z'))
    await does(d, (d) => d.ed.review(false, true), [want, ' z'])
  })

  // (the text of each stays in the control it was in, and no more than that)
  test.each<[string, (a: string, b: string) => string, string]>([
    ['the second one in a content control', (a, b) => a + control(b), '<w:p>Head<w:sdt>plain</w:sdt></w:p>'],
    ['the first one in a content control', (a, b) => control(a) + b, '<w:p><w:sdt>Head</w:sdt>plain</w:p>'],
  ])('%s', async (_, around, want) => {
    const d = await file(around(p('Head', mark('del', HEAD)), p('plain')) + p('z'))
    await does(d, (d) => d.ed.review(true, true), [' Headplain', ' z'])
    expect(controls(await d.xml())).toStartWith(want)
    const again = await d.reopen()
    expect(d.blocks.map((b) => !!(b as Paragraph).cc)).toEqual(again.blocks.map((b) => !!(b as Paragraph).cc))
    again.close()
  })

  test('a line made just now before a content control: the text of that stays in it', async () => {
    const d = await file(p('one') + control(p('plain')) + p('z'))
    typed('two', '0', 3, '0', 3)(d)
    enter('0', 3, '0', 3)(d)
    await d.settle()
    d.ed.tracking = true
    del('1', 3)(d)
    await d.settle()
    d.ed.review(true, true)
    await d.settle()
    expect(looks(d)).toEqual([' one', ' twoplain', ' z'])
    expect(controls(await d.xml())).toStartWith('<w:p>one</w:p><w:p>two<w:sdt>plain</w:sdt></w:p>')
  })

  test('over a deleted table', async () => {
    const table = cell(p(gone('c'), mark('del'))).replace('<w:tr>', `<w:tr><w:trPr><w:del ${by}/></w:trPr>`)
    const d = await file(p('Head', mark('del', HEAD)) + table + p('plain') + p('z'))
    d.ed.review(true, true)
    await d.settle()
    expect(looks(d)).toEqual([' Headplain', ' z'])
    expect(looks(await d.reopen())).toEqual(looks(d))
  })

  // (`one` and `two` were one paragraph before the table was put in; where one of them starts a page, that one did)
  test.each([
    ['the first one', p('one', mark('ins', PAGE)), p('two')],
    ['the second one, which is new', p('one', mark('ins')), p(`<w:ins ${by}>${r('two')}</w:ins>`, PAGE)],
  ])('an inserted table goes: a page starts at what is left, as it did at %s', async (_, one, two) => {
    const table = cell(p('c')).replace('<w:tr>', `<w:tr><w:trPr><w:ins ${by}/></w:trPr>`)
    const d = await file(p('first') + one + table + two + p('z'))
    d.ed.review(false, true)
    await d.settle()
    expect(looks(d)).toEqual([' first', one.includes(PAGE) ? '^ onetwo' : '^ one', ' z'])
    expect(looks(await d.reopen())).toEqual(looks(d))
  })

  // (the parts a page break cuts a paragraph in are one: the text of all of them goes along, in its order)
  for (const accept of [true, false]) {
    const k = accept ? 'del' : 'ins'
    const cutUp = (pPr = '') => p(r('one') + '<w:r><w:br w:type="page"/></w:r>' + r('two'), pPr)
    const gone = cell(p('c')).replace('<w:tr>', `<w:tr><w:trPr><w:${k} ${by}/></w:trPr>`)
    const half = p(`<w:${k} ${by}>${accept ? r('one').replaceAll('w:t', 'w:delText') : r('one')}</w:${k}><w:r><w:br w:type="page"/></w:r>${r('two')}`, MID)
    const way = accept ? 'a deletion accepted' : 'an insertion rejected'
    test.each<[string, string, Sel | undefined, string[]]>([
      ['before one', cutUp(mark(k, HEAD)) + p('next', MID) + p('z'), undefined, ['~ one', '~^ twonext', ' z']],
      ['before a table that goes', cutUp(mark(k, HEAD)) + gone + p('next', MID) + p('z'), undefined, ['~ one', '~^ twonext', ' z']],
      ['after a table that goes', p('first', mark(k, HEAD)) + gone + cutUp(MID) + p('z'), undefined, ['~ firstone', '~^ two', ' z']],
      ['with a part of it selected', cutUp(mark(k, HEAD)) + p('next', MID) + p('z'), sel('1', 1, '2', 1), ['~ one', '~^ twonext', ' z']],
      ['after one, its first part new', p('first', mark(k, HEAD)) + half + p('z'), undefined, ['~ first', '~^ two', ' z']],
      ['after a table that goes, its first part new', p('first', mark(k, HEAD)) + gone + half + p('z'), undefined, ['~ first', '~^ two', ' z']],
      ['its first part selected, which is new', p('first', mark(k, HEAD)) + half + p('z'), sel('0', 2, '1', 1), ['~ firstne', '~^ two', ' z']],
      ['with a part of it selected, into a table', cutUp(mark(k, HEAD)) + p('next', MID) + cell(p('c')) + p('z'), sel('1', 1, '3.0.0.0', 1), ['~ one', '~^ twonext', '[ c]', ' z']],
      ['from a table into a part of it', p('a') + cell(p('c')) + p('first', mark(k, HEAD)) + cutUp(MID) + p('z'), sel('1.0.0.0', 0, '3', 1), [' a', '[ c]', '~ firstone', '~^ two', ' z']],
    ])(`one that a page break cuts, ${way}: %s`, async (_, body, s, want) => {
      const d = await file(body)
      if (s) at(d, s)
      await does(d, (d) => d.ed.review(accept, !s), want)
      // (still one paragraph in the file, and one here)
      const one = d.blocks.filter((b): b is Paragraph => b.t === 'p' && b.ps.align === 'center')
      expect(one.map((b) => b.pid)).toEqual([one[0].pid, one[0].pid])
      expect((await d.xml()).match(/<w:jc w:val="center"\/>/g)).toHaveLength(1)
    })
  }

  test('a moved line before one that a page break cuts: that one is one paragraph still', async () => {
    const moved = (k: 'From' | 'To', id: number, pPr: string) =>
      `<w:move${k}RangeStart w:id="${id}" w:author="Ann" w:date="2024-01-01T00:00:00Z" w:name="m"/><w:p><w:pPr>${pPr}<w:rPr><w:move${k} ${by}/></w:rPr></w:pPr><w:move${k} ${by}>${r('moved')}</w:move${k}></w:p><w:move${k}RangeEnd w:id="${id}"/>`
    // (its first part is new text, the second is not)
    const cutUp = p(`<w:ins ${by}>${r('one')}</w:ins><w:r><w:br w:type="page"/></w:r>${r('two')}`, MID)
    for (const [accept, from, to] of [[true, 'From', 'To'], [false, 'To', 'From']] as const) {
      const d = await file(p('a') + moved(from, 901, HEAD) + cutUp + p('b') + moved(to, 902, HEAD) + p('z'))
      at(d, sel('1', 2))
      await does(d, (d) => d.ed.review(accept), [' a', '~ one', '~^ two', ' b', 'H moved', ' z'])
      const parts = d.blocks.slice(1, 3) as Paragraph[]
      expect(parts[1].pid).toBe(parts[0].pid!)
      expect((await d.xml()).match(/<w:jc w:val="center"\/>/g)).toHaveLength(1)
    }
  })

  test('Enter at the end of a heading, taken back by Reject all: the heading is one', async () => {
    const d = await file(p('Head', HEAD) + p('z'))
    d.ed.setTracking(true)
    enter('0', 4, '0', 4)(d)
    await d.settle()
    d.ed.setPara({ style: 'N' }, {}, sel('1', 0))
    await d.settle()
    opInsert(d.ed, at(d, sel('1', 0)), 'new')
    await d.settle()
    d.ed.review(false, true)
    await d.settle()
    expect(looks(d)).toEqual(['H Head', ' z'])
    expect(looks(await d.reopen())).toEqual(looks(d))
  })

  test('in a header and in a note, which the page does not hold', async () => {
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const kind = (name: string, n: string) => ({
      rel: `<Relationship Id="r-${name}" Type="${REL}/${name}" Target="${n}.xml"/>`,
      type: `<Override PartName="/word/${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${name}+xml"/>`,
    })
    const [h, f] = [kind('header', 'header1'), kind('footnotes', 'footnotes')]
    const two = (k: 'del' | 'ins') => p('Head', mark(k, HEAD)) + p('plain', MID)
    for (const accept of [true, false]) {
      const inside = two(accept ? 'del' : 'ins')
      const d = await file(`${p('a')}<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="r-header"/></w:sectPr>`, {
        files: { ...PARTS.files, 'word/header1.xml': wordPart('hdr', inside), 'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1">${inside}</w:footnote>`) },
        rels: `${PARTS.rels ?? ''}${h.rel}${f.rel}`,
        types: `${PARTS.types ?? ''}${h.type}${f.type}`,
      })
      expect((await d.ed.reviewAll(accept)).left).toBe(0)
      await d.settle()
      const { ZipArchive } = await import('../src/core/zip')
      const { BlobSource } = await import('../src/core/source')
      const zip = await ZipArchive.open(new BlobSource(await d.save()))
      for (const path of ['word/header1.xml', 'word/footnotes.xml']) {
        const [only, ...more] = (await zip.text(path))!.match(/<w:p>.*?<\/w:p>/gs)!
        expect(more).toEqual([])
        expect(only).toContain(MID)
        expect(only).not.toContain('H1')
        expect(only.replace(/<[^>]*>/g, '')).toBe('Headplain')
      }
    }
  })

  test('a download as text reads the deletion as accepted', async () => {
    const d = await file(p('plain', mark('del')) + p('Head', HEAD) + p('Title', mark('del', HEAD)) + p('text'))
    const was = docxToMarkdown(d.blocks)
    d.ed.review(true, true)
    await d.settle()
    expect(docxToMarkdown(d.blocks)).toBe(was)
    expect(was.trim().split(/\n+/)).toEqual(['# plainHead', 'Titletext'])
  })
})

describe('a table and a paragraph pasted before text: the page shows what is saved (#1594)', () => {
  const source = p('Before') + cell(p('c')) + p(r('Notices') + r(' red', '<w:color w:val="FF0000"/>'), HEAD) + p('z')
  for (const [name, into, o] of [
    ['at the start', p('text here'), 0],
    ['in the middle', p('text here'), 5],
    ['at the end', p('text here'), 9],
    ['in a quote', p('text here', QUOTE), 0],
    ['in an empty one', p(''), 0],
  ] as const) {
    for (const tracking of [false, true]) {
      test(`${name}${tracking ? ', as a change' : ''}`, async () => {
        const d = await file(p('a') + into + source)
        d.ed.setTracking(tracking)
        const [kind] = look(d.blocks[1]).split(' ')
        await does(d, (d) => d.ed.pasteRich(at(d, sel('1', o)), copied(d, sel('3.0.0.0', 0, '4', 11))))
        // the look of the paragraph pasted into, and the color that is the text's own
        const line = drawn(d).find((x) => x.includes('Notices'))!
        const mark = tracking ? 'ins' : ''
        expect(line).toStartWith(`${kind} Notices red`)
        expect(line).toContain(into.includes('"Q"') ? `{Notices:i11${mark}+ red:i11#ff0000${mark}` : `{Notices:11${mark}+ red:11#ff0000${mark}`)
      })
    }
  }
})

/** a repeatable random number below `n` */
const dice = (seed: number) => (n: number) => {
  seed = (Math.imul(seed ^ (seed >>> 15), 0x2c1b3c6d) + 0x9e3779b9) | 0
  return ((seed ^ (seed >>> 13)) >>> 0) % n
}

test('made-up documents: joins of every kind, the page is the file, Undo and Redo bring all back', async () => {
  const KINDS = ['', '', HEAD, QUOTE, ITEM, MID, PAGE]
  let joins = 0
  for (let seed = 1; seed <= Number(process.env.SEEDS ?? 40); seed++) {
    const of = dice(seed)
    const line = (i: number) => p(of(4) ? r(`t${i}`) + (of(3) ? '' : r('red', '<w:color w:val="FF0000"/>')) : '', KINDS[of(KINDS.length)])
    const body = Array.from({ length: 4 + of(4) }, (_, i) => (!i || of(6) ? line(i) : cell(line(i) + line(i + 10)))).join('') + p('End')
    const d = await file(body + p('x', QUOTE) + cell(p('c', MID)) + p('Notes', HEAD) + p('y'))
    // (what is copied and pasted stands at the end)
    const steps: string[] = []
    const states = [drawn(d)]
    const check = async () => {
      await d.settle()
      const again = await d.reopen()
      expect([`seed ${seed}`, ...steps, ...drawn(again)]).toEqual([`seed ${seed}`, ...steps, ...drawn(d)])
      again.close()
    }
    for (let k = 0; k < 4; k++) {
      const src = d.blocks.length - 4
      const tops = d.blocks.slice(0, src - 1).flatMap((_, i) => (d.ed.para(String(i)) ? [i] : []))
      if (!tops.length) break
      const [i, j] = [tops[of(tops.length)], tops[of(tops.length)]].sort((a, b) => a - b)
      const len = (i: number) => (d.blocks[i] as Paragraph).runs.reduce((n, x) => n + (x.t === 'text' ? x.text.length : 1), 0)
      const [a, b] = [of(2) ? 0 : of(len(i) + 1), of(len(j) + 1)]
      const s = sel(String(i), i === j ? Math.min(a, b) : a, String(j), i === j ? Math.max(a, b) : b)
      const how = of(6)
      ;[
        () => opDelete(d.ed, at(d, s)),
        () => opInsert(d.ed, at(d, s), 'X'),
        () => opEnter(d.ed, at(d, s)),
        () => opBackspace(d.ed, at(d, sel(String(j), 0))),
        () => opDeleteForward(d.ed, at(d, sel(String(i), len(i)))),
        () => d.ed.pasteRich(at(d, s), copied(d, [sel(`${src}`, 0, `${src + 2}`, 5), sel(`${src + 1}.0.0.0`, 0, `${src + 2}`, 5), sel(`${src + 2}`, 0, `${src + 3}`, 1)][of(3)])),
      ][how]()
      if (i !== j) joins++
      steps.push(`${how} ${JSON.stringify(s)}`)
      await check()
      const now = drawn(d)
      if (now.join('\n') !== states.at(-1)!.join('\n')) states.push(now)
    }
    const last = states.at(-1)!
    while (d.ed.canUndo) d.ed.undo()
    await check()
    expect([`seed ${seed}`, ...drawn(d)]).toEqual([`seed ${seed}`, ...states[0]])
    while (d.ed.canRedo) d.ed.redo()
    await check()
    expect([`seed ${seed}`, ...drawn(d)]).toEqual([`seed ${seed}`, ...last])
    open.splice(0).forEach((d) => d.close())
  }
  expect(joins).toBeGreaterThan(60)
}, 60_000)

describe('in a room', () => {
  const shape = (blocks: Block[]) => blocks.map(look)
  const body = p('Term', HEAD) + p('All work is done.') + p('End')

  test('one deletes from the start of a heading into the text while another types in both', async () => {
    for (const first of [0, 1]) {
      const { a, b, shows } = await docxRoom(body, shape, PARTS)
      const acts = [() => opDelete(a.ed, sel('0', 0, '1', 3)), () => (opInsert(b.ed, sel('1', 17), ' Yes.'), opInsert(b.ed, sel('0', 2), 'QQ'))]
      for (const k of [first, 1 - first]) acts[k]()
      const now = (await shows()) as string[]
      // (what was typed in the heading is kept, and the line is the text)
      expect(now.join('|')).toMatch(/^ .*work is done\. Yes\.\| End$/)
      a.ed.undo()
      const undone = (await shows()) as string[]
      expect(undone.join('|')).toContain('work is done. Yes.')
      a.ed.redo()
      await shows()
    }
  })

  test('two join the same two paragraphs at once, each in a way of its own', async () => {
    for (const first of [0, 1]) {
      const { a, b, shows } = await docxRoom(body, shape, PARTS)
      const acts = [() => opDelete(a.ed, sel('0', 0, '1', 3)), () => opBackspace(b.ed, sel('1', 0))]
      for (const k of [first, 1 - first]) acts[k]()
      const now = (await shows()) as string[]
      expect(now.join('|')).toContain('work is done.')
      expect(now.at(-1)).toBe(' End')
      opInsert(b.ed, sel('0', 0), 'x')
      await shows()
    }
  })

  test('a table and a heading pasted by one, text typed behind it by the other', async () => {
    const { a, b, shows } = await docxRoom(p('one') + p('text here', QUOTE) + cell(p('c')) + p('Notices', HEAD) + p('z'), shape, PARTS)
    a.ed.pasteRich(sel('1', 0), copied(a, sel('2.0.0.0', 0, '3', 7)))
    opInsert(b.ed, sel('1', 9), '!')
    expect(await shows()).toEqual([' one', '[ c]', 'Q Noticestext here!', '[ c]', 'H Notices', ' z'])
    a.ed.undo()
    expect(await shows()).toEqual([' one', 'Q text here!', '[ c]', 'H Notices', ' z'])
  })

  test('one accepts all while the other types: the text is of the second paragraph for both, and saved so', async () => {
    const { a, b, shows } = await docxRoom(p('Head', mark('del', HEAD)) + p('plain') + p('End'), shape, PARTS)
    void a.ed.reviewAll(true)
    opInsert(b.ed, sel('1', 5), ' more')
    expect(((await shows()) as string[]).join('|')).toMatch(/^ Headplain( more)?\| End$/)
  })
})
