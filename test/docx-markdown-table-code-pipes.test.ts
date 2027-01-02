import { expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { markdownParas } from '../src/core/plain'
import { docxToMarkdown } from '../src/react/file/text'

const para = (text: string, code = true): Paragraph => ({
  t: 'p',
  ps: {},
  runs: [{ t: 'text', text, s: code ? { font: 'Consolas' } : {} }],
})

const table = (...ps: Paragraph[]): Block =>
  ({ t: 'tbl', rows: [{ cells: ps.map((p) => ({ blocks: [p] })) }] }) as unknown as Block

const readBack = (md: string): string[] =>
  markdownParas(md).flatMap((p) =>
    (p.table?.rows ?? []).flatMap((row) =>
      row.map((c) => c.paras.map((q) => q.runs.map((r) => r.text).join('')).join('')),
    ),
  )

const slash = String.fromCharCode(92)
const tick = String.fromCharCode(96)

test('DOCX to Markdown keeps literal backslashes before pipes inside table code (#1948)', () => {
  const first = 'a' + slash + '|b'
  const md = docxToMarkdown([table(para(first), para('a|b'))])
  expect(md.split(String.fromCharCode(10))[0]).toBe(
    '| ' + tick + 'a' + slash + slash + '|b' + tick + ' | ' + tick + 'a' + slash + '|b' + tick + ' |',
  )
  expect(readBack(md)).toEqual([first, 'a|b'])
})

test('table code round-trips repeated backslashes, multiple fences and mixed text', () => {
  for (let n = 0; n <= 3; n++) {
    const value = 'a' + slash.repeat(n) + '|b'
    for (const code of [value, tick + value + tick]) {
      const mixed: Paragraph = {
        t: 'p',
        ps: {},
        runs: [
          { t: 'text', text: 'plain ' + slash + '| text ', s: {} },
          { t: 'text', text: code, s: { font: 'Consolas', b: true } },
          { t: 'text', text: ' end | text', s: {} },
        ],
      }
      const md = docxToMarkdown([table(para(code), mixed, para(value, false))])
      expect(readBack(md)).toEqual([code, 'plain ' + slash + '| text ' + code + ' end | text', value])
    }
  }
})

test('code outside tables and plain text inside tables keep their existing output', () => {
  const value = 'a' + slash + '|b'
  expect(docxToMarkdown([para(value)]).trim()).toBe(tick + value + tick)
  const md = docxToMarkdown([table(para(value, false), para('a|b', false))])
  expect(readBack(md)).toEqual([value, 'a|b'])
})
