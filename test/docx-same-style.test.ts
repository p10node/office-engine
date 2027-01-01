/** "Don't add space between paragraphs of the same style" at the edges of table cells (#1625) */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'
import { testFont } from './font-builder'

const FONT = testFont({ family: 'Test Em', advance: 1000, space: 500 })
/** the styles: A and B leave the space out, C does not; N is the default one, which does where `plain` says so */
const style = (id: string, before: number, after: number, more = '', is = '') => `<w:style w:type="paragraph" ${is}w:styleId="${id}"><w:name w:val="${id}"/><w:pPr><w:spacing w:before="${before * 20}" w:after="${after * 20}"/>${more}</w:pPr></w:style>`
const OUT = '<w:contextualSpacing/>'
const styles = (plain = '') => style('N', 5, 9, plain, 'w:default="1" ') + style('A', 6, 10, OUT) + style('B', 8, 4, OUT) + style('C', 7, 3)
/** one page for all of it */
const TALL = '<w:pgSz w:w="12240" w:h="31000"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
const SPACE: Record<string, [number, number]> = { N: [5, 9], A: [6, 10], B: [8, 4], C: [7, 3] }

/** a paragraph of a style, by its text: `A1` is of style A, `N1` says none */
const p = (text: string, pPr = '') => `<w:p><w:pPr>${text[0] === 'N' ? '' : `<w:pStyle w:val="${text[0]}"/>`}${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
const tc = (body: string, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${tcPr}</w:tcPr>${body}</w:tc>`
const tr = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`
const hiddenRow = (...cells: string[]) => `<w:tr><w:trPr><w:hidden/></w:trPr>${cells.join('')}</w:tr>`
const tbl = (...rows: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>${rows.join('')}</w:tbl>`

/** the pages of the library's PDF layout (a line is 12 pt high; `tops`: of the line of each text, pt from the top margin) */
async function layout(body: string, plain = '') {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { rPrDefault: '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>', styles: styles(plain), sectPr: TALL }))))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  return docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Test Em', src: FONT }]), part: async () => null, onWarning: () => {} })
}
/** the top of the line whose text is drawn at `y`, `from` the start of what it stands in */
const top = (y: number, from = 0) => Math.round((y - from - 16 * 0.8) * 0.75 * 10) / 10 + 0
const tops = async (body: string, plain = ''): Promise<Record<string, number>> => Object.fromEntries((await layout(body, plain)).flatMap((page) => page.items.flatMap((i) => (i.t === 'text' ? [[i.text, top(i.y, 96)]] : []))))

describe('no space between paragraphs of one style, at the edges of cells (#1625)', () => {
  test('the last paragraph of the cell before and the first of the cell after count', async () => {
    // (the table of the issue: the first row is 12 + 12 + 6 pt high, the second one 6 + 12 + 10)
    const t = tbl(tr(tc(p('A1') + p('A2')), tc(p('A3') + p('A4')), tc(p('A5'))), tr(tc(p('A6')), tc(p('N1')), tc(p('A7'))))
    expect(await tops(t + p('A8') + p('A9') + p('N2'))).toEqual({ A1: 6, A2: 18, A3: 0, A4: 12, A5: 0, A6: 36, N1: 35, A7: 36, A8: 64, A9: 76, N2: 98 })
  })

  test('the paragraph before the table counts for the first cell, and the first cell for it', async () => {
    expect(await tops(p('A1') + tbl(tr(tc(p('A2')), tc(p('A3')))) + p('A4'))).toEqual({ A1: 6, A2: 18, A3: 18, A4: 46 })
    expect(await tops(p('A1') + tbl(tr(tc(p('B2')), tc(p('A3')))) + p('A4'))).toEqual({ A1: 6, B2: 36, A3: 34, A4: 62 })
  })

  test('a row ends with a mark in the default style', async () => {
    const t = (x: string) => tbl(tr(tc(p(`${x}1`)), tc(p(`${x}2`))), tr(tc(p(`${x}3`)), tc(p(`${x}4`)))) + p(`${x}5`)
    expect(await tops(t('N'), OUT)).toEqual({ N1: 5, N2: 0, N3: 17, N4: 17, N5: 29 })
    expect(await tops(t('A'), OUT)).toEqual({ A1: 6, A2: 0, A3: 28, A4: 22, A5: 50 })
  })

  test('a style without the setting keeps its space; so does automatic spacing', async () => {
    expect(await tops(tbl(tr(tc(p('C1')), tc(p('C2')))) + p('C3'))).toEqual({ C1: 7, C2: 7, C3: 29 })
    const auto = '<w:spacing w:beforeAutospacing="1" w:afterAutospacing="1"/><w:contextualSpacing w:val="0"/>'
    expect(await tops(tbl(tr(tc(p('A1', auto) + p('A2', auto)), tc(p('A3', auto)))))).toEqual({ A1: 0, A2: 26, A3: 0 })
  })

  test('hidden rows, and a table in a cell', async () => {
    expect(await tops(p('A1') + tbl(hiddenRow(tc(p('B1'))), tr(tc(p('A2')), tc(p('B3')))))).toEqual({ A1: 6, A2: 18, B3: 26 })
    const inner = tbl(tr(tc(p('A3')), tc(p('B4'))))
    // (the table begins with A3, which the paragraph before it goes by, and ends with a mark)
    expect(await tops(tbl(tr(tc(p('A1')), tc(p('A2') + inner + p('A5')))))).toEqual({ A1: 6, A2: 0, A3: 12, B4: 20, A5: 42 })
    expect(await tops(tbl(tr(tc(p('A1')), tc(inner + p('A5')))))).toEqual({ A1: 6, A3: 0, B4: 8, A5: 30 })
  })

  test('turned text, laid out again in the full height of a row that another cell makes higher', async () => {
    const turn = (body: string) => tc(body, '<w:textDirection w:val="btLr"/>')
    const t = (x: string) => tbl(tr(tc(p(`${x}1`) + p('B1').repeat(6)), turn(p('B2') + p('B3')), turn(p('A4') + p('B5'))))
    // (its lines go from the left of the cell to the right)
    const turned = async (body: string) => {
      const groups = (await layout(body)).flatMap((page) => page.items.flatMap((i) => (i.t === 'group' ? [i] : [])))
      return Object.fromEntries(groups.flatMap((g) => g.items.flatMap((i) => (i.t === 'text' ? [[i.text, top(i.y)]] : []))))
    }
    expect(await turned(t('A'))).toEqual({ B2: 0, B3: 12, A4: 6, B5: 28 })
  })

  test('beside a merged cell that goes on from the row above the space stays', async () => {
    const merged = (on?: boolean) => `<w:vMerge${on ? '' : ' w:val="restart"'}/>`
    const t = tbl(tr(tc(p('A1'), merged()), tc(p('A2')), tc(p('A3'))), tr(tc('<w:p/>', merged(true)), tc(p('A4')), tc(p('A5'))))
    expect(await tops(t)).toEqual({ A1: 6, A2: 0, A3: 0, A4: 28, A5: 22 })
  })

  test('random tables: the same as of the text in its order, each row with a mark behind it', async () => {
    let s = 7
    const rnd = (n: number) => (s = (s * 48271) % 2147483647) % n
    for (let k = 0; k < 60; k++) {
      const plain = k % 2 ? OUT : ''
      let n = 0
      const word = () => 'NAABC'[rnd(5)] + ++n
      type Row = string[][]
      const list: (string | Row[])[] = Array.from({ length: 3 + rnd(3) }, () => (rnd(2) ? word() : Array.from({ length: 1 + rnd(3) }, () => Array.from({ length: 1 + rnd(3) }, () => Array.from({ length: 1 + rnd(3) }, word)))))
      for (let i = list.length - 1; i > 0; i--) if (typeof list[i] !== 'string' && typeof list[i - 1] !== 'string') list.splice(i, 0, word())
      list.push(word())
      const flat = list.flatMap((x) => (typeof x === 'string' ? [x] : x.flatMap((row) => [...row.flat(), 'N'])))
      const leaves = (x: string) => x[0] === 'A' || x[0] === 'B' || (x[0] === 'N' && !!plain)
      const same = (x: string, d: 1 | -1) => leaves(x) && flat[flat.indexOf(x) + d]?.[0] === x[0]
      const after = (x: string) => (same(x, 1) ? 0 : SPACE[x[0]][1])
      /** the space above `x`, which comes after `prev` in the same cell (or the body) */
      const before = (x: string, prev: string | undefined) => (same(x, -1) ? 0 : Math.max(0, SPACE[x[0]][0] - (prev ? after(prev) : 0)))
      const want: Record<string, number> = {}
      const stack = (texts: string[], from: number) => texts.reduce((y, x, i) => ((want[x] = y + before(x, texts[i - 1])), want[x] + 12 + after(x)), from)
      let y = 0
      let prev: string | undefined
      for (const x of list) {
        if (typeof x === 'string') {
          want[x] = y + before(x, prev)
          y = want[x] + 12 + after(x)
          prev = x
        } else {
          for (const row of x) y = Math.max(...row.map((cell) => stack(cell, y)))
          prev = undefined
        }
      }
      const body = list.map((x) => (typeof x === 'string' ? p(x) : tbl(...x.map((row) => tr(...row.map((c) => tc(c.map((t) => p(t)).join('')))))))).join('')
      expect([k, await tops(body, plain)]).toEqual([k, want])
    }
  })
})
