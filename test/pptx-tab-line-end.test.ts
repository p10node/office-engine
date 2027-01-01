/** A tab whose stop is past the end of its line begins the next line, in a slide's PDF (#1792) */
import { expect, test } from 'bun:test'
import { layoutParagraphs, type ParaSpec } from '../src/core/draw/text'
import { FontBook } from '../src/core/font/book'

const style = { font: 'Arial', size: 16, color: { r: 0, g: 0, b: 0, a: 1 } }
const para = (text: string, over: Partial<ParaSpec> = {}): ParaSpec => ({
  runs: text.split('|').map((t) => (t === '\n' ? { text: '', style, br: true } : { text: t, style })), align: 'left', marL: 0, indent: 0, before: 0, after: 0, emptySize: 16, tabDef: 96, tabBreaks: true, ...over,
})
/** each line as its words with where they begin, `0` standing for ten digits (89 px) */
async function laid(text: string, over: Partial<ParaSpec> = {}, width = 280, wrap = true, breakAt?: number): Promise<string[]> {
  const out = await layoutParagraphs(new FontBook([]), [para(text.replace(/0/g, '0000000000'), over)], width, { wrap, breakAt })
  return out.lines!.map((l) => {
    const words: string[] = []
    for (const x of out.items.slice(l.start, l.end)) {
      if (x.t !== 'text') continue
      let at = x.x
      const pens = x.advances.map((w) => ((at += w), at - w))
      for (const m of x.text.matchAll(/\S+/g)) words.push(`${m[0].replace(/0{10}/g, '0')}@${Math.round(pens[x.clusters.indexOf(m.index)])}`)
    }
    return words.join(' ')
  })
}

test('the tab and the text after it go to the next line, to its first stop; the word before stays', async () => {
  expect(await laid('00\tb\tc')).toEqual(['00@0 b@192', 'c@96'])
  expect(await laid('a 00 0\tend', {}, 286)).toEqual(['a@0 00@13 0@196', 'end@96'])
  expect(await laid('00\t|b|\tc')).toEqual(['00@0 b@192', 'c@96'])
  // (one after the other: each to its stop)
  expect(await laid('000\t\tc')).toEqual(['000@0', 'c@192'])
  expect(await laid('00\tb\tc\td\te')).toEqual(['00@0 b@192', 'c@96 d@192', 'e@96'])
  // (without a break before it a long word is cut as before)
  expect((await laid('0000\tb'))[1]).toEndWith(' b@96')
})

test('its stops: one that is set, the indent of the other lines, a line at the right', async () => {
  const tabs = [{ pos: 40, a: 'left' as const }, { pos: 330, a: 'left' as const }]
  expect(await laid('00\tb', { tabs })).toEqual(['00@0', 'b@40'])
  expect(await laid('000\tb', { marL: 30 }, 300)).toEqual(['000@30', 'b@96'])
  const bullet = { text: '•', style }
  expect((await laid('000\tb', { marL: 24, indent: -24, bullet }, 294))[1]).toBe('b@96')
  expect(await laid('00\tb\tc', { align: 'right' })).toEqual(['00@79 b@271', 'c@272'])
})

test('a tab with no text after it makes no line; one that fits stays, and so does one at the start of a line', async () => {
  for (const end of ['\t', '\t\t', '\t ', ' \t']) expect(await laid(`00\tb${end}`)).toEqual(['00@0 b@192'])
  expect(await laid('00\tb\t|\n|c')).toEqual(['00@0 b@192', 'c@0'])
  // (the text after it does not fit: it alone goes to the next line)
  expect(await laid('00\t000')).toEqual(['00@0', '000@0'])
  expect(await laid('\tb', { tabDef: 400 })).toEqual(['', 'b@0'])
  expect(await laid('0\tb', { tabDef: 400 })).toEqual(['0@0', 'b@0'])
  // (a stop at the end of the line is on it)
  expect(await laid('00\tb', { tabDef: 280 })).toEqual(['00@0', 'b@0'])
  expect(await laid('00\tb', { tabDef: 280.4 })).toEqual(['00@0', 'b@0'])
})

test('a block as wide as its text has the lines of its box, aligned in itself', async () => {
  // (the tab behind the second word fits in the box, not in the block: it does not begin the next line)
  for (const width of [200, 280]) expect(await laid('00\tb\t00', { tabDef: 90 }, width, true, 280)).toEqual(['00@0 b@180', '00@0'])
  expect(await laid('00\tb\t00', { tabDef: 90, align: 'right' }, 200, true, 280)).toEqual(['00@11 b@191', '00@22'])
})

test('as before: right, centre and decimal stops, lines that do not wrap, text that is not a slide’s', async () => {
  for (const a of ['right', 'center', 'decimal'] as const) expect(await laid('00\tb', { tabs: [{ pos: 340, a }] })).toHaveLength(1)
  expect(await laid('00\tb\tc', {}, 280, false)).toEqual(['00@0 b@192 c@288'])
  expect(await laid('00\tb\tc', { tabBreaks: false })).toEqual(['00@0 b@192', 'c@0'])
})
