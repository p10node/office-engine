/** The lines a shape has no room for are left out where it says so (`vertOverflow`), in a PDF too (#1749) */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import type { DrawItem } from '../src/core/draw/types'
import { slidePage } from '../src/core/pptx/draw'
import { firstLead, wordEnds } from '../src/core/pptx/textframe'
import type { SlideEl, SlideModel, TextBody, TPara, TRun } from '../src/core/pptx/types'
import { testFont } from './font-builder'

// every character is as wide as the text is high, a space half as wide
const fonts = new FontBook([{ family: 'Test Em', src: testFont({ family: 'Test Em', advance: 1000, space: 500 }) }])
const PX = 16
const run = (text: string, more: Partial<TRun> = {}): TRun => ({ text, sz: PX * 0.75, font: '"Test Em"', ...more })
const para = (runs: TRun[], more: Partial<TPara> = {}): TPara => ({ algn: 'left', marL: 0, indent: 0, spcBef: 0, spcAft: 0, endSz: PX * 0.75, runs, ...more })
const LINE = PX * 1.2

const flat = (items: DrawItem[], dx = 0, dy = 0): { x: number; y: number; text: string }[] =>
  items.flatMap((i) => (i.t === 'group' ? flat(i.items, dx + (i.transform?.[4] ?? 0), dy + (i.transform?.[5] ?? 0)) : i.t === 'text' ? [{ x: dx + i.x, y: dy + i.y, text: i.text }] : []))
/** the lines drawn of a text in a box `w` × `h`, from the top (and in columns from the left) */
async function lines(body: Partial<TextBody>, w: number, h: number): Promise<string[]> {
  const text: TextBody = { anchor: 't', ins: [0, 0, 0, 0], wrap: true, paras: [], ...body }
  const el = { t: 'shape', geom: 'rect', box: { x: 0, y: 0, w, h }, text } as unknown as SlideEl
  const page = await slidePage({ w: 960, h: 540, els: [el] } as unknown as SlideModel, { fonts, part: async () => null })
  const rows = new Map<string, string>()
  const step = body.cols ? (w + body.cols.spc) / body.cols.n : Infinity
  for (const t of flat(page.items)) {
    const at = `${body.cols ? Math.floor(t.x / step) : 0} ${Math.round(t.y)}`
    rows.set(at, (rows.get(at) ?? '') + t.text)
  }
  return [...rows.values()].map((s) => s.trimEnd())
}
const BR = run('', { br: true })
const LONG = 'aaaa bbb cccc ddd eeee fff'

describe('in a PDF', () => {
  test('clip leaves the lines out, ellipsis ends the last one in a …', async () => {
    const paras = [para([run(LONG)])]
    const w = PX * 8
    expect(await lines({ paras }, w, LINE * 2)).toEqual(['aaaa bbb', 'cccc ddd', 'eeee fff'])
    expect(await lines({ paras, over: 'clip' }, w, LINE * 2)).toEqual(['aaaa bbb', 'cccc ddd'])
    // (the last word goes where the … has no room beside it)
    expect(await lines({ paras, over: 'ellipsis' }, w, LINE * 2)).toEqual(['aaaa bbb', 'cccc…'])
    // all of it has room, or the shape grows to it
    expect(await lines({ paras, over: 'ellipsis' }, w, LINE * 3)).toEqual(['aaaa bbb', 'cccc ddd', 'eeee fff'])
    expect(await lines({ paras, over: 'clip', autofit: 'shape' }, w, LINE * 2)).toHaveLength(3)
  })

  test('a line a quarter of which is below stays, and the first one always', async () => {
    const paras = [para([run(LONG)])]
    expect(await lines({ paras, over: 'clip' }, PX * 8, LINE * 1.76)).toHaveLength(2)
    expect(await lines({ paras, over: 'clip' }, PX * 8, LINE * 1.74)).toHaveLength(1)
    expect(await lines({ paras, over: 'clip' }, PX * 8, 4)).toEqual(['aaaa bbb'])
    expect(await lines({ paras, over: 'ellipsis' }, PX * 8, 4)).toEqual(['aaaa…'])
    // (a box without a height, or one lower than its insets)
    expect(await lines({ paras, over: 'clip' }, PX * 8, 0)).toEqual(['aaaa bbb'])
    expect(await lines({ paras, over: 'ellipsis', ins: [0, 5, 0, 5] }, PX * 8, 8)).toEqual(['aaaa…'])
    expect(await lines({ paras, over: 'clip', cols: { n: 2, spc: 0 } }, PX * 16, 0)).toEqual(['aaaa bbb', 'cccc ddd'])
  })

  test('of lines further apart a quarter of the text may be below, not of what is above it; the first line is where it is without clip', async () => {
    const paras = [para([run(LONG)], { lnPct: 2 })]
    // (the second line ends at two double ones, less what the first is higher by: see `firstLead`)
    const end = 4 * LINE + firstLead(2) * PX
    expect(await lines({ paras, over: 'clip' }, PX * 8, end - LINE * 0.24)).toHaveLength(2)
    expect(await lines({ paras, over: 'clip' }, PX * 8, end - LINE * 0.26)).toHaveLength(1)
    const first = async (over?: 'clip') => {
      const el = { t: 'shape', geom: 'rect', box: { x: 0, y: 0, w: PX * 8, h: LINE * 2 }, text: { anchor: 't', ins: [0, 0, 0, 0], wrap: true, paras, over } } as unknown as SlideEl
      return flat((await slidePage({ w: 960, h: 540, els: [el] } as unknown as SlideModel, { fonts, part: async () => null })).items)[0].y
    }
    expect(await first('clip')).toBeCloseTo(await first(), 5)
  })

  test('lines that go from left to right, and up: the first ones are kept', async () => {
    const paras = [para([run('aaaa bbb cccc ddd eeee')])]
    for (const vert of ['vert', 'vert270', 'mongolianVert', 'eaVert']) {
      const all = (await lines({ paras, vert, over: 'clip' }, LINE * 2, PX * 8)).join('')
      expect(all.replace(/ /g, ''), vert).toBe('aaaabbbccccddd')
      expect((await lines({ paras, vert, over: 'ellipsis' }, LINE * 2, PX * 8)).join('').replace(/ /g, ''), vert).toBe('aaaabbbcccc…')
    }
  })

  test('paragraphs, formats, breaks, an empty paragraph and one long word', async () => {
    const some = [para([run('aa')]), para([run('bb')]), para([run('cc')])]
    expect(await lines({ paras: some, over: 'ellipsis' }, PX * 8, LINE * 2)).toEqual(['aa', 'bb…'])
    const formats = [para([run('aa '), run('bbb', { b: true }), run('', { br: true }), run('ccc ddd')])]
    expect(await lines({ paras: formats, over: 'ellipsis' }, PX * 8, LINE)).toEqual(['aa bbb…'])
    expect(await lines({ paras: [para([run('aa')]), para([]), para([run('cc')])], over: 'ellipsis' }, PX * 8, LINE * 2)).toEqual(['aa', '…'])
    expect(await lines({ paras: [para([run('abcdefghijklmnop')])], over: 'ellipsis' }, PX * 8, LINE)).toEqual(['abcdefg…'])
    expect(await lines({ paras: some, over: 'ellipsis', wrap: false }, PX, LINE)).toEqual(['aa…'])
  })

  test('empty lines of breaks, and capitals that are more letters than the text has', async () => {
    const at = async (runs: TRun[][], h: number) => lines({ paras: runs.map((r) => para(r)), over: 'ellipsis' }, PX * 8, LINE * h)
    expect(await at([[run('one'), BR, BR, BR, run('two')]], 2)).toEqual(['one', '…'])
    expect(await at([[run('one'), BR, BR, BR, run('two')]], 4)).toEqual(['one', 'two'])
    expect(await at([[BR, BR, BR, run('two')]], 1)).toEqual(['…'])
    expect(await at([[BR, BR, BR, run('two')]], 3)).toEqual(['…'])
    expect(await at([[run('one')], [BR, BR, run('two')]], 2)).toEqual(['one', '…'])
    expect(await at([[run('one'), BR]], 1)).toEqual(['one…'])
    // (the last line begins inside a word, and has room for the … alone)
    expect(await lines({ paras: [para([run('dddd')])], over: 'ellipsis' }, PX * 1.5, LINE * 3)).toEqual(['d', 'd', '…'])
    expect(await at([[run('ßßß ßßß ßßß ßßß', { caps: true })]], 2)).toEqual(['SSSSSS', 'SSSSSS…'])
    expect(await at([[run('aß bß '), run('cß dß eß fß gß', { caps: true })]], 2)).toEqual(['aß bßCSS', 'DSS ESS…'])
  })

  test('columns are filled, and the last one ends', async () => {
    const paras = [para([run('aaa bbb ccc ddd eee fff')])]
    const cols = { n: 2, spc: PX }
    expect(await lines({ paras, cols, over: 'clip' }, PX * 9, LINE * 2)).toEqual(['aaa', 'bbb', 'ccc', 'ddd'])
    expect(await lines({ paras, cols, over: 'ellipsis' }, PX * 9, LINE * 2)).toEqual(['aaa', 'bbb', 'ccc', 'ddd…'])
  })

  test('at random: the lines of the whole text, as many as have room', async () => {
    let seed = 7
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    for (let i = 0; i < Number(process.env.OE_ROUNDS ?? 60); i++) {
      const word = () => 'abcdefg'.slice(rnd(3), 4 + rnd(4))
      const paras = Array.from({ length: 1 + rnd(4) }, () => para(Array.from({ length: 1 + rnd(3) }, () => run(Array.from({ length: rnd(6) }, word).join(' ') + ' ', { b: !rnd(2) })).flatMap((r) => (rnd(4) || !r.text.trim() ? [r] : [r, BR, run('h ')])), { algn: (['left', 'center', 'right', 'justify'] as const)[rnd(4)] }))
      const [w, h] = [PX * (9 + rnd(8)), LINE * (1 + rnd(5)) + rnd(4)]
      const whole = await lines({ paras }, w, h)
      // (an empty line is not drawn: counted by where the next one stands is not needed, texts here end in a space)
      if (paras.some((p) => !p.runs.some((r) => r.text.trim()))) continue
      const n = Math.max(1, Math.floor((h + LINE / 4) / LINE))
      expect(await lines({ paras, over: 'clip' }, w, h)).toEqual(whole.slice(0, n))
      const dots = await lines({ paras, over: 'ellipsis' }, w, h)
      if (whole.length <= n) expect(dots).toEqual(whole)
      else {
        expect(dots.slice(0, -1)).toEqual(whole.slice(0, n - 1))
        expect(dots).toHaveLength(n)
        const said = dots[n - 1].slice(0, -1)
        expect(dots[n - 1].endsWith('…')).toBe(true)
        expect(whole[n - 1].startsWith(said)).toBe(true)
        expect(['', ' ']).toContain(whole[n - 1].charAt(said.length))
      }
    }
  })

  test('at random, of any kind: it is drawn, and what is shown is the beginning of the text', async () => {
    let seed = Number(process.env.OE_SEED ?? 1) * 7919 + 13
    const rnd = (n: number) => Math.floor(((seed = (seed * 48271) % 2147483647) / 2147483647) * n)
    const words = ['a', 'bb', 'ccc', 'dddd', 'eeeeeeeeeeee', 'ß', 'ﬃ', '日本語日本語', 'é', '👍', 'x-y-z', '', ' ', '\t', 'İ']
    const bare = (rows: string[]) => rows.join('').replace(/\s/g, '')
    const piece = () => (rnd(6) ? run(Array.from({ length: rnd(6) }, () => words[rnd(words.length)]).join(rnd(5) ? ' ' : ''), { ...(rnd(4) ? {} : { caps: true }), ...(rnd(4) ? {} : { sz: 6 + rnd(14) }) }) : BR)
    for (let i = 0; i < Number(process.env.OE_ROUNDS ?? 150); i++) {
      const paras = Array.from({ length: 1 + rnd(4) }, () => para(Array.from({ length: rnd(5) }, piece), { algn: (['left', 'center', 'right', 'justify'] as const)[rnd(4)], spcBef: rnd(3) ? 0 : 6, marL: rnd(3) ? 0 : 20, indent: rnd(3) ? 0 : -10 }))
      const body: Partial<TextBody> = { paras, anchor: (['t', 'ctr', 'b'] as const)[rnd(3)], ...(rnd(5) ? {} : { cols: { n: 2, spc: 8 } }), ...(rnd(5) ? {} : { anchorCtr: true }), wrap: !!rnd(6) }
      const [w, h] = [PX * (4 + rnd(14)), 10 + rnd(100)]
      const [whole, clip, dots] = [await lines(body, w, h), await lines({ ...body, over: 'clip' }, w, h), await lines({ ...body, over: 'ellipsis' }, w, h)]
      if (body.cols) continue
      expect(clip).toEqual(whole.slice(0, clip.length))
      if (bare(dots) === bare(whole)) continue
      expect(bare(dots).endsWith('…')).toBe(true)
      expect(bare(whole).startsWith(bare(dots).slice(0, -1))).toBe(true)
    }
  })
})

test('the places a … can stand', () => {
  expect(wordEnds('ab cde  f ')).toEqual([9, 6, 2, 1])
  expect(wordEnds('ab 日本。')).toEqual([6, 5, 4, 2, 1])
  expect(wordEnds('   ')).toEqual([])
})
