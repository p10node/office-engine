/**
 * Commands over long documents: twice the text may be twice the work, not four times. The time says that only on a quiet
 * machine, so what the code looks at in lists is counted instead.
 */
import { afterEach, expect, test } from 'bun:test'
import { paraSpec } from '../src/core/docx/spec'
import type { Block, EditResult, Inline, Paragraph } from '../src/core/docx/types'
import { opDelete, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import { docxToHtml, docxToMarkdown, docxToText } from '../src/react/file/text'
import { bareDocx, item, listParts, para, wordPart } from './docx-builder'
import { caret, load, textOf } from './docx-table-harness'

type Doc = Awaited<ReturnType<typeof load>>
const open: Doc[] = []
afterEach(() => open.splice(0).forEach((d) => d.close()))

/** how many things of lists `run` looks at or moves */
async function work(run: () => unknown): Promise<number> {
  let n = 0
  const back: (() => void)[] = []
  const put = (on: object, name: string, make: (own: (...a: any[]) => any) => (...a: any[]) => any) => {
    const own = Object.getOwnPropertyDescriptor(on, name)!
    Object.defineProperty(on, name, { ...own, value: make(own.value) })
    back.push(() => Object.defineProperty(on, name, own))
  }
  const { indexOf } = Array.prototype
  for (const name of ['find', 'findIndex', 'some', 'every', 'filter', 'map', 'flatMap', 'forEach'])
    put(Array.prototype, name, (own) => function (this: unknown[], f, ...rest) {
      return own.call(this, function (this: unknown, ...a: unknown[]) {
        n++
        return f.apply(this, a)
      }, ...rest)
    })
  for (const name of ['indexOf', 'includes'])
    put(Array.prototype, name, (own) => function (this: unknown[], x, from = 0) {
      const at = indexOf.call(this, x, from)
      n += (at < 0 ? this.length : at + 1) - from
      return own.call(this, x, from)
    })
  put(Array.prototype, 'unshift', (own) => function (this: unknown[], ...a) {
    n += this.length
    return own.apply(this, a)
  })
  put(Set.prototype, 'add', (own) => function (this: Set<unknown>, x) {
    n++
    return own.call(this, x)
  })
  put(Object, 'fromEntries', (own) => (of: Iterable<[string, unknown]>) => {
    const all = [...of]
    n += all.length
    return own(all)
  })
  try {
    await run()
  } finally {
    for (const b of back) b()
  }
  return n
}

const lines = (n: number, line: (i: number) => string) => Array.from({ length: n }, (_, i) => line(i)).join('')
const plain = (n: number) => bareDocx(lines(n, (i) => para(`line ${i}`)))
const list = (n: number) => bareDocx(lines(n, (i) => item(`line ${i}`, i % 7 === 3 ? 1 : 0)), listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>', '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2."/>'))
const FOOTNOTES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes'
const notes = (list: string, rels = '', types = '') => ({
  files: { 'word/footnotes.xml': wordPart('footnotes', list) },
  rels: `${rels}<Relationship Id="rIdFn" Type="${FOOTNOTES}" Target="footnotes.xml"/>`,
  types: `${types}<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>`,
})
const noteAt = (p: string, id: number) => p.replace('</w:p>', `<w:r><w:footnoteReference w:id="${id}"/></w:r></w:p>`)
const noted = (n: number) => bareDocx(lines(n, (i) => noteAt(para(`line ${i}`), i + 2)), notes(lines(n, (i) => `<w:footnote w:id="${i + 2}">${para(`note ${i}`)}</w:footnote>`)))
const empty = (n: number) => bareDocx(lines(n, () => para('', '<w:rPr><w:i/></w:rPr>')) + para('End'))
const all = (d: Doc) => (d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: String(d.blocks.length - 1), o: textOf(d.blocks[d.blocks.length - 1]).length } })

type Step = (d: Doc) => unknown
const undo: Step = (d) => d.ed.undo()
const redo: Step = (d) => d.ed.redo()
const upper: Step = (d) => (all(d), d.ed.setCase('upper'))
const replaced: Step = (d) => d.ed.replaceAll(d.blocks.map((_, i) => ({ pa: String(i), a: 0, b: 4 })), 'row')
const bold: Step = (d) => (all(d), d.ed.toggle('b'))
const deleted: Step = (d) => opDelete(d.ed, all(d))
const typed: Step = (d) => opInsert(d.ed, all(d), 'x')
const pasted: Step = (d) => opInsertRuns(d.ed, all(d), d.blocks.map((_, i) => [{ t: 'text', text: `new ${i}`, s: {}, d: {} } as Inline & { t: 'text' }]), { want: true })
const suggesting: Step = (d) => d.ed.setTracking(true)
const review = (accept: boolean, some = false): Step => (d) => (all(d), d.ed.review(accept, !some))

const CASES: [what: string, file: (n: number) => Promise<Blob>, before: Step[], step: Step][] = [
  ['a list in capitals', list, [], upper],
  ['Undo of a list in capitals', list, [upper], undo],
  ['Replace all in a list', list, [], replaced],
  ['Undo of Replace all in a list', list, [replaced], undo],
  ['bold for all of a text', plain, [], bold],
  ['Undo of bold for all of a text', plain, [bold], undo],
  ['bold for many empty lines', empty, [], bold],
  ['a text with footnotes centred', noted, [], (d) => (all(d), d.ed.setPara({ align: 'center' }))],
  ['a text deleted', plain, [], deleted],
  ['Undo of a text deleted', plain, [deleted], undo],
  ['Undo of a text with footnotes deleted', noted, [deleted], undo],
  ['lines pasted over a text', plain, [], pasted],
  ['Undo of lines pasted over a text', plain, [pasted], undo],
  ['Redo of lines pasted over a text', plain, [pasted, undo], redo],
  ['a text deleted as a tracked change', plain, [suggesting], deleted],
  ['a text typed over as a tracked change', plain, [suggesting], typed],
  ['lines pasted over a text as a tracked change', plain, [suggesting], pasted],
  ['a tracked deletion accepted', plain, [suggesting, deleted], review(true)],
  ['a tracked deletion rejected', plain, [suggesting, deleted], review(false)],
  ['a tracked deletion accepted for the selection', plain, [suggesting, deleted], review(true, true)],
  ['lines pasted as a tracked change accepted', plain, [suggesting, pasted], review(true)],
  ['lines pasted as a tracked change rejected', plain, [suggesting, pasted], review(false)],
]
for (const [what, file, before, step] of CASES) {
  test(`${what}: the work grows with the length, not with its square`, async () => {
    const [one, two] = [await done(200), await done(400)]
    async function done(n: number) {
      const d = await load(await file(n))
      open.push(d)
      d.ed.author = () => 'Me'
      d.ed.input.sel = () => d.ed.input.lastSel
      for (const s of before) (s(d), await d.settle())
      return work(async () => (step(d), await d.settle()))
    }
    expect(two / one).toBeLessThan(2.5)
  })
}

const struck = (n: number) => bareDocx(lines(n, (i) => `<w:p><w:pPr><w:rPr><w:del w:id="${2 * i + 1}" w:author="Ann"/></w:rPr></w:pPr><w:del w:id="${2 * i + 2}" w:author="Ann"><w:r><w:delText>line ${i}</w:delText></w:r></w:del></w:p>`) + para('End'))
for (const [what, write] of [['the plain text', docxToText], ['the Markdown', docxToMarkdown], ['the web page', docxToHtml]] as [string, (b: Block[]) => string][]) {
  test(`${what} of a document with many deleted lines: the work grows with their number, not with its square`, async () => {
    const [one, two] = [await done(200), await done(400)]
    async function done(n: number) {
      const d = await load(await struck(n))
      open.push(d)
      // (how often it is asked whether, and how, a piece of text is changed)
      let asked = 0
      for (const b of d.blocks) for (const r of (b as Paragraph).runs) {
        const { tc } = r
        Object.defineProperty(r, 'tc', { enumerable: true, get: () => (asked++, tc) })
      }
      const text = write(d.blocks)
      expect(text).toContain('End')
      expect(text).not.toContain('line')
      return asked
    }
    expect(two / one).toBeLessThan(2.5)
  })
}

/**
 * The lists of a document are not counted again for a paragraph written in its place that counts as it did: what still
 * has to count them.
 */
const LIST = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')
const numbers = (blocks: Block[]) => blocks.map((b) => `${b.t === 'p' && b.marker ? `${b.marker.text}${b.marker.s.b ? ' bold' : ''} ` : ''}${textOf(b)}`)
/** a list with a letter typed in its first item: its lists are counted */
async function counted(body: string, parts: Parameters<typeof bareDocx>[1] = LIST) {
  const d = await load(await bareDocx(body, parts))
  open.push(d)
  opInsert(d.ed, caret('0', 3), '!')
  await d.settle()
  return d
}
/** the paragraphs `list` in the place of `p`, as a copy of the document in a room has them written */
async function write(d: Doc, p: Block, list: Paragraph[]) {
  const { markers } = (await d.client.call('docx.edit', { anchor: (p as Paragraph).pid!, list: list.map((x) => paraSpec([x])) })) as EditResult
  for (const b of d.blocks) if (b.t === 'p' && markers[b.pid!] !== undefined) b.marker = markers[b.pid!] ?? undefined
}

test('an item given a style with a look of its own: its number has it, Undo and Redo', async () => {
  const d = await counted(item('one') + item('two') + item('six'), { ...LIST, styles: '<w:style w:type="paragraph" w:styleId="Loud"><w:name w:val="Loud"/><w:rPr><w:b/></w:rPr></w:style>' })
  for (const [step, now] of [[() => d.ed.setPara({ style: 'Loud' }, {}, caret('1')), '2. bold two'], [() => d.ed.undo(), '2. two'], [() => d.ed.redo(), '2. bold two']] as const) {
    step()
    await d.settle()
    expect(numbers(d.blocks)).toEqual(['1. one!', now, '3. six'])
  }
})

test('a hidden item that is shown takes a number, and those after it the next', async () => {
  const hidden = '<w:rPr><w:vanish/></w:rPr>'
  const d = await counted(item('one') + item('two', 0, hidden).replace('<w:r>', `<w:r>${hidden}`) + item('six'))
  expect(numbers(d.blocks)).toEqual(['1. one!', '', '2. six'])
  await write(d, d.blocks[1], [{ ...(d.blocks[1] as Paragraph), edited: true, runs: [{ t: 'text', text: 'two', s: {}, d: {} }] }])
  expect(numbers(d.blocks)).toEqual(['1. one!', '2. ', '3. six'])
})

test('an item without text that ends a section, typed in and emptied: the numbers are those of the file opened again', async () => {
  const section = `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr></w:p>`
  const d = await counted(item('one') + section + item('six'))
  for (const [to, text] of [[0, 'two'], [3, '']] as const) {
    opInsert(d.ed, { a: { pa: '1', o: 0 }, f: { pa: '1', o: to } }, text)
    await d.settle()
    const again = await d.reopen()
    open.push(again)
    expect(textOf(d.blocks[1])).toBe(text)
    expect(numbers(d.blocks)).toEqual(numbers(again.blocks))
  }
})

test('an item taken out on its own and brought back: those after it are counted again both times', async () => {
  const d = await counted(item('one') + item('two') + item('six'))
  const two = d.blocks[1] as Paragraph
  await write(d, two, [])
  expect(numbers(d.blocks)).toEqual(['1. one!', '2. two', '2. six'])
  await write(d, two, [two])
  expect(numbers(d.blocks)).toEqual(['1. one!', '2. two', '3. six'])
})

test('letters typed beside a text box with items of the list: an item in a note keeps its number', async () => {
  const box = `<w:r><w:pict><v:shape style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${item('in')}${item('it')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
  const note = `<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r></w:p>${item('of the note')}</w:footnote>`
  const d = await counted(item('one') + item('two').replace('</w:p>', `${box}</w:p>`) + noteAt(item('six'), 2), {
    ...notes(note, LIST.rels, LIST.types),
    files: { ...LIST.files, ...notes(note).files },
  })
  const inNote = async () => numbers((await d.client.call('docx.notes', true)).foot.get('2')!)[1]
  expect(await inNote()).toBe('6. of the note')
  for (let i = 0; i < 2; i++) {
    opInsert(d.ed, caret('1', 1), 'x')
    await d.settle()
    expect(await inNote()).toBe('6. of the note')
  }
})

test('lines at the end of a content control deleted as a tracked change: the item after them has its number in a download', async () => {
  const control = `<w:sdt><w:sdtPr><w:tag w:val="t"/></w:sdtPr><w:sdtContent>${para('in')}${para('at')}</w:sdtContent></w:sdt>`
  const d = await load(await bareDocx(control + item('two') + item('six'), LIST))
  open.push(d)
  d.ed.author = () => 'Me'
  opEnter(d.ed, caret('0', 2))
  await d.settle()
  d.ed.setTracking(true)
  opDelete(d.ed, { a: { pa: '1', o: 0 }, f: { pa: '3', o: 0 } })
  await d.settle()
  expect(docxToText(d.blocks)).toBe('in\n1.\ttwo\n2.\tsix\n')
})
