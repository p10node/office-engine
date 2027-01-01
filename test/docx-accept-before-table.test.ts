/**
 * Accepting the deletion of a whole paragraph that stands before a table: Word takes the paragraph away, and the table
 * comes up. Here it stayed as an empty line, a heading in the outline and the table of contents.
 */
import { expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { bareDocx } from './docx-builder'
import { cellRoom } from './docx-cell-paste'
import { caret, load } from './docx-table-harness'

const by = (id: number) => `w:id="${id}" w:author="Ann" w:date="2024-01-01T00:00:00Z"`
const r = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const p = (inner: string, pPr = '') => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}${inner}</w:p>`
const HEAD = '<w:pStyle w:val="H1"/>'
/** a paragraph whose text and mark are deleted; `k`: or put in */
const gone = (t: string, pPr = '', around = ['', ''], k = 'del') =>
  p(`${around[0]}<w:${k} ${by(2)}><w:r><w:${k === 'del' ? 'delText' : 't'}>${t}</w:${k === 'del' ? 'delText' : 't'}></w:r></w:${k}>${around[1]}`, `${pPr}<w:rPr><w:${k} ${by(1)}/></w:rPr>`)
const tbl = (inner = p(r('cell'))) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${inner}</w:tc></w:tr></w:tbl>`
const STYLES = { styles: '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>' }

const look = (b: Block): string => (b.t === 'tbl' ? `[${b.rows.map((x) => x.cells.map((c) => c.blocks.map(look).join('/')).join(',')).join(';')}]` : b.t === 'p' ? (b.sid === 'H1' ? 'H ' : '') + b.runs.map((x) => (x.t === 'text' ? x.text : '?')).join('') : `<${b.t}>`)
const looks = (d: { blocks: Block[] }) => d.blocks.map(look)

/** what is left of `body` once all is decided (or what `act` decides): on the page, and in the file read again; and after Undo and Redo */
async function decided(body: string, accept = true, act?: (d: Awaited<ReturnType<typeof load>>) => unknown) {
  const d = await load(await bareDocx(body, STYLES))
  const before = looks(d)
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  await (act ? act(d) : d.ed.reviewAll(accept))
  await d.settle()
  const left = looks(d)
  const xml = await d.xml()
  const again = await d.reopen()
  expect(looks(again)).toEqual(left)
  again.close()
  d.ed.undo()
  await d.settle()
  expect(looks(d)).toEqual(before)
  d.ed.redo()
  await d.settle()
  expect(looks(d)).toEqual(left)
  expect(await d.xml()).toBe(xml)
  d.close()
  return { left, xml }
}

const A = p(r('a'))
const Z = p(r('z'))

test('the paragraph goes: one, several, at the start of the document, one that begins a page', async () => {
  expect((await decided(A + gone('Head', HEAD) + tbl() + Z)).left).toEqual(['a', '[cell]', 'z'])
  expect((await decided(A + gone('Head', HEAD) + gone('more') + tbl() + Z)).left).toEqual(['a', '[cell]', 'z'])
  expect((await decided(gone('Head', HEAD) + tbl() + Z)).left).toEqual(['[cell]', 'z'])
  expect((await decided(A + gone('Head', `${HEAD}<w:pageBreakBefore/>`) + tbl() + Z)).left).toEqual(['a', '[cell]', 'z'])
})

test('with the caret in it, or selected, as with Accept all', async () => {
  const body = A + gone('Head', HEAD) + tbl() + Z
  const one = (a: number, f: number) => (d: Awaited<ReturnType<typeof load>>) => {
    d.ed.input.lastSel = { a: { pa: '1', o: a }, f: { pa: '1', o: f } }
    d.ed.review(true)
  }
  // (the text alone is one change, its paragraph mark the next)
  expect((await decided(body, true, one(2, 2))).left).toEqual(['a', 'H ', '[cell]', 'z'])
  expect((await decided(body, true, (d) => d.ed.review(true, true))).left).toEqual(['a', '[cell]', 'z'])
})

test('it stays where its mark is not deleted, where text is left in it, and on Reject', async () => {
  const text = p(`<w:del ${by(2)}><w:r><w:delText>Head</w:delText></w:r></w:del>`, HEAD)
  expect((await decided(A + text + tbl() + Z)).left).toEqual(['a', 'H ', '[cell]', 'z'])
  const kept = p(`<w:del ${by(2)}><w:r><w:delText>He</w:delText></w:r></w:del>${r('ad')}`, `${HEAD}<w:rPr><w:del ${by(1)}/></w:rPr>`)
  expect((await decided(A + kept + tbl() + Z)).left).toEqual(['a', 'H ad', '[cell]', 'z'])
  expect((await decided(A + gone('Head', HEAD) + tbl() + Z, false)).left).toEqual(['a', 'H Head', '[cell]', 'z'])
})

test('between two tables one paragraph stays: they would be one table without it', async () => {
  expect((await decided(tbl() + gone('Head', HEAD) + tbl() + Z)).left).toEqual(['[cell]', 'H ', '[cell]', 'z'])
  expect((await decided(tbl() + gone('one') + gone('two') + tbl() + Z)).left.length).toBe(4)
  // (but not where another one is there)
  expect((await decided(tbl() + gone('one') + A + gone('two') + tbl() + Z)).left).toEqual(['[cell]', 'a', '[cell]', 'z'])
  expect((await decided(tbl() + A + gone('Head', HEAD) + tbl() + Z)).left).toEqual(['[cell]', 'a', '[cell]', 'z'])
  expect((await decided(tbl() + A + gone('new', HEAD, undefined, 'ins') + tbl() + Z, false)).left).toEqual(['[cell]', 'a', '[cell]', 'z'])
})

test('a bookmark around its text goes with it; one around more is around what is left', async () => {
  const [from, to] = ['<w:bookmarkStart w:id="7" w:name="_Toc1"/>', '<w:bookmarkEnd w:id="7"/>']
  const whole = await decided(A + gone('Head', HEAD, [from, to]) + tbl() + Z)
  expect(whole.left).toEqual(['a', '[cell]', 'z'])
  expect(whole.xml).not.toContain('bookmark')
  const begins = await decided(A + gone('Head', HEAD, [from, '']) + tbl() + p(r('in') + to + r('out')))
  expect(begins.left).toEqual(['a', '[cell]', 'inout'])
  expect(begins.xml).toMatch(/<w:bookmarkStart w:id="7" w:name="_Toc1"\/><w:r><w:t[^>]*>cell<[^]*>in<\/w:t><\/w:r><w:bookmarkEnd w:id="7"\/>/)
  const ends = await decided(p(from + r('in')) + gone('Head', HEAD, ['', to]) + tbl() + Z)
  expect(ends.left).toEqual(['in', '[cell]', 'z'])
  expect(ends.xml).toMatch(/>in<\/w:t><\/w:r><w:bookmarkEnd w:id="7"\/><\/w:p><w:tbl>/)
})

test('in a room it goes in every copy, also where another person adds a row to the table, and in one that joins from a snapshot', async () => {
  const room = await cellRoom(['Ann', 'Bob'], bareDocx(A + gone('Head', HEAD) + tbl() + gone('More') + tbl(p(r('two'))) + Z, STYLES))
  const [ann, bob] = room.copies
  bob.ed.input.sel = () => caret('2.0.0.0', 4)
  const all = ann.ed.reviewAll(true)
  bob.ed.tableOp('rowBelow')
  await all
  await room.same()
  const now = ['a', '[cell;]', '', '[two]', 'z']
  for (const c of room.copies) expect(looks({ blocks: c.st.blocks })).toEqual(now)
  await room.enter('Cyd', true)
  await room.same()
  expect(looks({ blocks: room.copies[2].st.blocks })).toEqual(now)
  ann.ed.undo()
  await room.same()
  expect(looks({ blocks: room.copies[2].st.blocks })).toEqual(['a', 'H Head', '[cell;]', 'More', '[two]', 'z'])
  room.close()
})
