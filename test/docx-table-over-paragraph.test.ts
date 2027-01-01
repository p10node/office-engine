/** A table pasted over paragraphs chosen with a triple click, whose selection ends at the start of the next one: that one stays as it is (#661) */
import { afterEach, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { bareDocx, item, listParts, para, table } from './docx-builder'
import { load } from './docx-table-harness'

type D = Awaited<ReturnType<typeof load>>
const docs: D[] = []
afterEach(() => docs.splice(0).forEach((d) => d.close()))

const T = '<table><tr><td>1</td><td>2</td></tr></table>'
const H = '<w:pStyle w:val="Heading1"/>'
const parts = { styles: '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/></w:rPr></w:style>', ...listParts('<w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>') }
const HEAD = para('a') + para('Head', H) + para('Next') + para('z')

/** each block: a table in brackets, `H:` a heading, `*` a list item, text struck in braces */
const show = (bs: Block[]): string =>
  bs.map((b) => (b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => show(c.blocks)).join('|')).join(';')}]` : b.t === 'p' ? `${b.sid === 'Heading1' ? 'H:' : ''}${b.lst ? '*' : ''}${(b as Paragraph).runs.map((r) => (r.t === 'text' ? (r.tc?.k === 'del' ? `{${r.text}}` : r.text) : r.t)).join('')}` : b.t)).join(' / ')

async function over(body: string, from: [string, number], to: [string, number], html = T, tracking = false) {
  const d = await load(await bareDocx(body, parts))
  docs.push(d)
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  d.ed.tracking = tracking
  const sel = (d.ed.input.lastSel = { a: { pa: from[0], o: from[1] }, f: { pa: to[0], o: to[1] } })
  d.ed.pasteRich(sel, { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
  await Bun.sleep(2)
  await d.settle()
  const now = show(d.st.blocks)
  // (the file says the same)
  const again = await d.reopen()
  docs.push(again)
  expect(show(again.blocks)).toBe(now)
  return Object.assign(d, { now, caret: `${d.ed.input.lastSel!.f.pa}:${d.ed.input.lastSel!.f.o}` })
}

test('over a heading: the table in its place, the next paragraph no heading, the caret in it; undone and done again', async () => {
  const d = await over(HEAD, ['1', 0], ['2', 0])
  expect([d.now, d.ed.pendingSel?.f]).toEqual(['a / [1|2] / Next / z', { pa: '2', o: 0 }])
  d.ed.undo()
  d.ed.undo()
  await d.settle()
  expect([show(d.st.blocks), d.ed.canUndo]).toEqual(['a / H:Head / Next / z', false])
  d.ed.redo()
  d.ed.redo()
  await d.settle()
  expect(show(d.st.blocks)).toBe('a / [1|2] / Next / z')
})

test('one cell, several paragraphs, the first of the document, selected upwards', async () => {
  expect((await over(HEAD, ['1', 0], ['2', 0], '<table><tr><td>1</td></tr></table>')).now).toBe('a / [1] / Next / z')
  expect((await over(HEAD, ['0', 0], ['2', 0])).now).toBe('[1|2] / Next / z')
  expect((await over(para('Head', H) + para('Next'), ['0', 0], ['1', 0])).now).toBe('[1|2] / Next')
  expect((await over(HEAD, ['2', 0], ['1', 0])).now).toBe('a / [1|2] / Next / z')
})

test('a list item: the next one stays an item, a plain paragraph stays plain; an empty one stays', async () => {
  expect((await over(para('a') + item('one', 0, '') + item('two', 0, ''), ['1', 0], ['2', 0])).now).toBe('a / [1|2] / *two')
  expect((await over(para('a') + item('one', 0, '') + para('z'), ['1', 0], ['2', 0])).now).toBe('a / [1|2] / z')
  expect((await over(para('a') + para('Head', H) + para('') + para('z'), ['1', 0], ['2', 0])).now).toBe('a / [1|2] /  / z')
})

test('from the middle of the heading: the rest of it above the table, the next paragraph below', async () => {
  expect((await over(HEAD, ['1', 2], ['2', 0])).now).toBe('a / H:He / [1|2] / Next / z')
})

test('text before and after the table', async () => {
  expect((await over(HEAD, ['1', 0], ['2', 0], `<p>t</p>${T}`)).now).toBe('a / H:t / [1|2] / Next / z')
  expect((await over(HEAD, ['1', 0], ['2', 0], `${T}<p>t</p>`)).now).toBe('a / [1|2] / H:t / Next / z')
  expect((await over(HEAD, ['1', 0], ['2', 0], `${T}<p>t</p>${T}`)).now).toBe('a / [1|2] / H:t / [1|2] / Next / z')
})

test('below another table a paragraph stays between the two', async () => {
  expect((await over(table([['x']]) + para('Head', H) + para('Next'), ['1', 0], ['2', 0])).now).toBe('[x] / H: / [1|2] / Next')
})

test('the last paragraph, and the text of the heading alone: it stays; up to the middle of the next: what is left of that is no heading (#1593)', async () => {
  expect((await over(para('a') + para('Head', H), ['1', 0], ['1', 4])).now).toBe('a / [1|2] / H:')
  expect((await over(HEAD, ['1', 0], ['1', 4])).now).toBe('a / [1|2] / H: / Next / z')
  expect((await over(HEAD, ['1', 0], ['2', 2])).now).toBe('a / [1|2] / xt / z')
})

test('while suggesting the heading is struck out; accepted it goes, and the next paragraph is no heading', async () => {
  const d = await over(HEAD, ['1', 0], ['2', 0], T, true)
  expect(d.now).toBe('a / [1|2] / H:{Head} / Next / z')
  d.ed.review(true, true)
  await d.settle()
  expect(show(d.st.blocks)).toBe('a / [1|2] / Next / z')
  const e = await over(HEAD, ['1', 0], ['2', 0], T, true)
  e.ed.review(false, true)
  await e.settle()
  expect(show(e.st.blocks)).toContain('H:Head / Next / z')
})
