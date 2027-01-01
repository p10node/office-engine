/** Text at a right tab stop past the right margin ends at the margin, in a document of Word 2013 and later (#1618) */
import { expect, test } from 'bun:test'
import { bareDocx, listParts, table, para, type DocxParts } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const mode = (n: number): DocxParts => ({ settings: `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${n}"/></w:compat>` })
const right = (...pos: number[]) => `<w:tabs>${pos.map((p) => `<w:tab w:val="right" w:pos="${p * 20}"/>`).join('')}</w:tabs>`
const tabbed = (pPr: string, ...parts: string[]) => `<w:p><w:pPr>${pPr}</w:pPr><w:r>${parts.map((t, i) => `${i ? '<w:tab/>' : ''}<w:t xml:space="preserve">${t}</w:t>`).join('')}</w:r></w:p>`
const open = async (body: string, parts: DocxParts) => {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 1000 } })
}

/** each paragraph with a tab, or a number: its lines, their text and where it ends (pt from the text margin) */
const read = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-page .de-tabchar, .de-page .de-marker')].map((t) => t.closest<HTMLElement>('.de-p')!).filter((p, i, all) => all.indexOf(p) === i).map((p) => {
      const page = p.closest<HTMLElement>('.de-page')!.getBoundingClientRect()
      const k = (page.width / 816) * (96 / 72)
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      const r = document.createRange()
      const out: [string, number, number][] = []
      for (let n = walker.nextNode(); n; n = walker.nextNode())
        for (let i = 0; i < n.nodeValue!.length; i++) {
          if (!n.nodeValue![i].trim()) continue
          r.setStart(n, i)
          r.setEnd(n, i + 1)
          const b = r.getBoundingClientRect()
          const last = out.at(-1)
          if (!last || Math.abs(last[2] - b.top) > 5) out.push(['', 0, b.top])
          out.at(-1)![0] += n.nodeValue![i]
          out.at(-1)![1] = Math.round((b.right - page.left) / k - 72)
        }
      return out.map(([s, x]) => [s, x])
    }))

test('it ends at the margin; in an older document where the stop is', async () => {
  const body = tabbed(right(500), 'Chapter 1', '15') + tabbed(right(600), 'Chapter 2', '16') + tabbed(right(480, 500), 'Chapter 3', '17') + tabbed(right(450) + '<w:ind w:right="720"/>', 'Chapter 4', '18') + tabbed(right(500) + '<w:ind w:right="720"/>', 'Chapter 5', '19')
  const v = await open(body, mode(15))
  expect(await read(v)).toEqual([[['Chapter115', 468]], [['Chapter216', 468]], [['Chapter317', 468]], [['Chapter418', 450]], [['Chapter519', 468]]])
  // typed in, it stays there
  await v.selectText('Chapter 1', 'end')
  await v.page.keyboard.type('0')
  await v.page.waitForTimeout(300)
  expect((await read(v))[0]).toEqual([['Chapter1015', 468]])
  expect(v.errors).toEqual([])
  for (const parts of [mode(14), {}]) expect((await read(await open(body, parts)))[0]).toEqual([['Chapter115', 500]])
})

test('text too long for its room: the words that fit end at the margin, the others are on the next line', async () => {
  const words = 'words of a text '.repeat(6).trim()
  const v = await open(tabbed(right(500), words, '31 December 2026') + tabbed(right(500), 'a', 'b', ''), mode(15))
  const [long, more] = await read(v)
  expect(long.map((l) => l[0])).toEqual([words.replaceAll(' ', '') + '31', 'December2026'])
  expect(long[0][1]).toBe(468)
  expect(more).toEqual([['ab', 468]])
  expect(v.errors).toEqual([])
})

test('in a table cell its edge is the margin', async () => {
  const cell = (n: number) => table([['x']], { widths: [4000] }).replace(para('x'), tabbed(right(n), 'a', '15'))
  const at = async (n: number, m: number) => (await read(await open(cell(n), mode(m))))[0]
  const inside = await at(180, 15)
  expect(await at(180, 14)).toEqual(inside)
  const [[text, end]] = await at(260, 15)
  expect(text).toBe('a15')
  expect(end).toBeGreaterThan(180)
  expect(end).toBeLessThanOrEqual(200)
})

test('the tab of a list number goes there as well', async () => {
  const item = (pPr: string, ...parts: string[]) => tabbed(`<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${pPr}`, ...parts)
  const ind = (n: number) => `<w:ind w:left="0" w:firstLine="340"${n ? ` w:right="${n}"` : ''}/>`
  const words = 'words of a text '.repeat(7).trim()
  const body = item(right(500) + ind(0), 'one') + item(right(500) + ind(540), 'two') + item(right(450) + ind(0), 'three') + item(right(500) + ind(0), words) + item(right(500) + ind(0), 'five', 'more')
  const list = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>')
  const v = await open(body, { ...list, ...mode(15) })
  const [one, two, three, long, five] = await read(v)
  expect([one, two, three]).toEqual([[['1.one', 468]], [['2.two', 468]], [['3.three', 450]]])
  expect(long.length).toBe(2)
  expect(five).toEqual([['5.five', 468], ['more', expect.any(Number)]])
  expect(v.errors).toEqual([])
  const old = await read(await open(body, { ...list, ...mode(14) }))
  // (the stop is past the line there: the text goes on behind the number)
  expect(old[0][0][1]).toBeLessThan(100)
})
