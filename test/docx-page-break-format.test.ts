/** A paragraph command after a page break inside a paragraph is one for the paragraph: every part of it, and the file (#168) */
import { expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import type { DocxEditor } from '../src/react/docx/DocxEditor'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { opBackspace, opEnter, opInsert } from '../src/react/edit/input'
import { docxRoom } from './docx-room'
import { caret, load, textOf } from './docx-table-harness'

const cut = (...texts: string[]) => `<w:p>${texts.map((t, i) => `${i ? '<w:r><w:br w:type="page"/></w:r>' : ''}<w:r><w:t>${t}</w:t></w:r>`).join('')}</w:p>`
const HEADING = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="right"/></w:pPr></w:style>'
const open = async (body: string) => load(await bareDocx(body, { styles: HEADING }))
type Opened = Awaited<ReturnType<typeof open>>
/** a command with the caret (or the selection) at `sel` */
const at = async (d: Opened, sel: Sel, fn: (ed: DocxEditor) => void) => {
  d.ed.input.lastSel = sel
  fn(d.ed)
  await d.settle()
}
const shown = (d: Opened, what: (p: Paragraph) => unknown) => d.blocks.map((b) => [textOf(b), b.t === 'p' ? what(b) : b.t])
const count = async (d: Opened, tag: string) => (await d.xml()).split(tag).length - 1

const body = para('Before') + cut('First', 'Second', 'Third') + para('After')
const align = (p: Paragraph) => p.ps.align ?? 'left'

for (const [part, name] of [['1', 'first'], ['2', 'second'], ['3', 'third']] as const)
  test(`alignment, a list, a style and the indent with the caret in the ${name} part`, async () => {
    const d = await open(body)
    await at(d, caret(part, 2), (ed) => ed.setPara({ align: 'center' }, { align: 'center' }))
    expect(shown(d, align)).toEqual([['Before', 'left'], ['First', 'center'], ['Second', 'center'], ['Third', 'center'], ['After', 'left']])
    expect(await count(d, '<w:jc w:val="center"/>')).toBe(1)
    await at(d, caret(part, 2), (ed) => ed.toggleList('bullet'))
    expect(await count(d, '<w:numPr>')).toBe(1)
    await at(d, caret(part, 2), (ed) => ed.toggleList('bullet'))
    expect(await count(d, '<w:numPr>')).toBe(0)
    await at(d, caret(part, 2), (ed) => ed.indent(1))
    expect(shown(d, (p) => p.ps.indL ?? 0)).toEqual([['Before', 0], ['First', 36], ['Second', 36], ['Third', 36], ['After', 0]])
    await at(d, caret(part, 2), (ed) => ed.setPara({ style: 'Heading1' }))
    expect(await count(d, '<w:pStyle w:val="Heading1"/>')).toBe(1)
    expect(shown(d, (p) => p.sid === 'Heading1')).toEqual([['Before', false], ['First', true], ['Second', true], ['Third', true], ['After', false]])
    // the page breaks are where they were, and the file reads as the page shows it
    expect(await count(d, '<w:br w:type="page"/>')).toBe(2)
    const again = await d.reopen()
    expect(shown(again, (p) => [align(p), p.ps.indL, p.sid, p.pb])).toEqual(shown(d, (p) => [align(p), p.ps.indL, p.sid, p.pb]))
    d.close(), again.close()
  })

test('it is one step to undo, and one to do again', async () => {
  const d = await open(body)
  const before = shown(d, align)
  await at(d, caret('2', 1), (ed) => ed.setPara({ align: 'center' }, { align: 'center' }))
  d.ed.undo()
  await d.settle()
  expect(shown(d, align)).toEqual(before)
  expect(d.ed.canUndo).toBe(false)
  expect(await count(d, '<w:jc')).toBe(0)
  d.ed.redo()
  await d.settle()
  expect(shown(d, align).map((x) => x[1])).toEqual(['left', 'center', 'center', 'center', 'left'])
  d.close()
})

test('a selection over several paragraphs takes the whole of those it begins and ends in, and no more', async () => {
  const d = await open(cut('a1', 'a2') + para('b') + cut('c1', 'c2') + para('d'))
  await at(d, { a: { pa: '1', o: 1 }, f: { pa: '3', o: 1 } }, (ed) => ed.setPara({ align: 'center' }, { align: 'center' }))
  expect(shown(d, align)).toEqual([['a1', 'center'], ['a2', 'center'], ['b', 'center'], ['c1', 'center'], ['c2', 'center'], ['d', 'left']])
  // (three clicks: the end at the start of the next paragraph takes nothing of it)
  await at(d, { a: { pa: '2', o: 0 }, f: { pa: '3', o: 0 } }, (ed) => ed.setPara({ align: 'right' }, { align: 'right' }))
  expect(shown(d, align).map((x) => x[1])).toEqual(['center', 'center', 'right', 'center', 'center', 'left'])
  d.close()
})

test('in the cell of a table', async () => {
  const d = await open(table([['x', 'y']]).replace(para('x'), cut('One', 'Two')) + para('z'))
  const parts = () => (d.blocks[0].t === 'tbl' ? d.blocks[0].rows[0].cells[0].blocks : []) as Paragraph[]
  // (the break does nothing there: one paragraph)
  expect(parts().map(textOf)).toEqual(['OneTwo'])
  await at(d, caret('0.0.0.0', 5), (ed) => ed.setPara({ align: 'center' }, { align: 'center' }))
  expect(parts().map(align)).toEqual(['center'])
  expect(await count(d, '<w:jc w:val="center"/>')).toBe(1)
  expect(await count(d, '<w:br w:type="page"/>')).toBe(1)
  d.close()
})

test('a list item of the file: its later part is in the list too, for the toolbar and for the commands', async () => {
  const d = await (async () => {
    const made = await open(cut('First', 'Second') + para('z'))
    await at(made, caret('0'), (ed) => ed.toggleList('number'))
    const again = await made.reopen()
    made.close()
    return again
  })()
  expect(d.ed.state(caret('1', 2))?.lst).toBe('number')
  expect(d.ed.state(caret('2'))?.lst).toBeUndefined()
  // Tab goes one level down, for both
  await at(d, caret('1', 6), (ed) => ed.tab(caret('1', 6), false))
  expect(await count(d, '<w:ilvl w:val="1"/>')).toBe(1)
  await at(d, caret('1', 6), (ed) => ed.setList('number'))
  expect(await count(d, '<w:ilvl w:val="1"/>')).toBe(1)
  await at(d, caret('1', 6), (ed) => ed.toggleList('number'))
  expect(await count(d, '<w:numPr>')).toBe(0)
  d.close()
})

test('Backspace at the start of a later part takes the page break, in a list item too', async () => {
  const d = await open(cut('First', 'Second') + para('z'))
  await at(d, caret('1'), (ed) => ed.toggleList('number'))
  await at(d, caret('1'), (ed) => opBackspace(ed, caret('1')))
  expect(shown(d, (p) => !!p.marker)).toEqual([['FirstSecond', true], ['z', false]])
  expect(await count(d, '<w:br w:type="page"/>')).toBe(0)
  d.close()
})

test('Enter in an empty later part of a list item makes a paragraph after it: the list stays', async () => {
  const d = await open('<w:p><w:r><w:t>First</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>' + para('z'))
  await at(d, caret('0'), (ed) => ed.toggleList('number'))
  const n = d.blocks.length
  await at(d, caret('1'), (ed) => opEnter(ed, caret('1')))
  expect(d.blocks.length).toBe(n + 1)
  expect((d.blocks[0] as Paragraph).marker).toBeTruthy()
  d.close()
})

test('in a room: the other copy shows and saves the same, also when both write in the paragraph at once', async () => {
  const { a, b, shows } = await docxRoom(body, (blocks) => blocks.map((x) => (x.t === 'p' ? [textOf(x), align(x), x.lst] : x.t)))
  a.ed.input.lastSel = caret('2', 1)
  a.ed.setPara({ align: 'center' }, { align: 'center' })
  opInsert(b.ed, caret('1', 5), '!')
  expect(await shows()).toEqual([['Before', 'left', undefined], ['First!', 'center', undefined], ['Second', 'center', undefined], ['Third', 'center', undefined], ['After', 'left', undefined]])
  // (an item is one by its first part)
  b.ed.input.lastSel = caret('3', 1)
  b.ed.toggleList('bullet')
  expect(await shows()).toEqual([['Before', 'left', undefined], ['First!', 'center', 'bullet'], ['Second', 'center', undefined], ['Third', 'center', undefined], ['After', 'left', undefined]])
  b.ed.undo()
  expect((await shows()) as unknown[]).toContainEqual(['First!', 'center', undefined])
})

test('the Paragraph dialog after a column break inside a paragraph: it shows and sets those of the paragraph', async () => {
  const col = '<w:p><w:pPr><w:spacing w:before="240"/><w:ind w:left="720" w:hanging="360"/></w:pPr><w:r><w:t>First</w:t></w:r><w:r><w:br w:type="column"/></w:r><w:r><w:t>Second</w:t></w:r></w:p>'
  const d = await open(col + para('z') + '<w:sectPr><w:cols w:num="2"/></w:sectPr>')
  expect(d.blocks.map(textOf)).toEqual(['First', 'Second', 'z'])
  for (const pa of ['0', '1']) expect(d.ed.paraShape(caret(pa))!.shape).toMatchObject({ before: 12, first: -18, left: 18 })
  await at(d, caret('1', 2), (ed) => ed.setShape(ed.paraShape()!.paras, { left: 54 }))
  expect(await count(d, '<w:ind w:left="1440" w:hanging="360"/>')).toBe(1)
  expect(d.ed.paraShape(caret('1'))!.shape).toMatchObject({ before: 12, first: -18, left: 54 })
  await at(d, caret('1', 2), (ed) => ed.toggleSpace('before'))
  expect(await count(d, 'w:before="0"')).toBe(1)
  d.close()
})
