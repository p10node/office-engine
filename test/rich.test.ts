import { describe, expect, test } from 'bun:test'
import { deleteRange, formatRange, insertText, normalize, prevBoundary, runsText, splitRuns, rebaseCuts, rebaseRuns, textDiff, type RRun } from '../src/react/edit/rich'

const t = (text: string, s: object = {}): RRun => ({ t: 'text', text, s })
const img: RRun = { t: 'img' }

describe('rich text ops', () => {
  test('insert inherits left style, objects count as one char', () => {
    const runs = [t('Hello ', { b: true }), img, t('world')]
    const r = insertText(runs, 6, 'big ')
    expect(runsText(r)).toBe('Hello big ￼world')
    expect(r[0]).toEqual(t('Hello big ', { b: true }))
    expect(runsText(insertText(runs, 7, '!'))).toBe('Hello ￼!world')
  })
  test('delete across runs merges equal neighbours', () => {
    const runs = [t('ab', { i: true }), t('cd'), t('ef', { i: true })]
    const r = deleteRange(runs, 1, 5)
    expect(r).toEqual([t('af', { i: true })])
  })
  test('format splits runs and records direct formatting', () => {
    const r = formatRange([t('abcdef')], 2, 4, { b: true }, { b: true })
    expect(r.map((x) => [x.text, (x.s as any).b ?? false])).toEqual([['ab', false], ['cd', true], ['ef', false]])
    expect(r[1].d).toEqual({ b: true })
  })
  test('split + normalize + graphemes', () => {
    const [l, r] = splitRuns([t('ab'), img, t('cd')], 3)
    expect([runsText(l), runsText(r)]).toEqual(['ab￼', 'cd'])
    expect(normalize([t(''), t('a'), t('b')])).toEqual([t('ab')])
    const s = 'café👍🏽'
    expect(prevBoundary(s, s.length)).toBe(4)
  })
})

describe('runs join only when they are alike in everything they hold', () => {
  const run = (text: string, more: object): RRun => ({ t: 'text', text, s: {}, ...more }) as RRun
  test('a deletion of text someone inserted does not join a plain deletion (an id left undefined does not stand for the insertion)', () => {
    const mine = { k: 'del', author: 'Ann', date: 'D', id: undefined }
    const ofTheirs = { k: 'del', author: 'Ann', date: 'D', ins: { k: 'ins', author: 'Bob', date: 'D' } }
    const out = normalize([run('This', { tc: mine }), run('ort', { tc: ofTheirs })])
    expect(out.map((r) => (r as { text: string }).text)).toEqual(['This', 'ort'])
    expect((out[1] as { tc?: { ins?: object } }).tc?.ins).toEqual({ k: 'ins', author: 'Bob', date: 'D' })
  })

  test('direct formatting: one key undefined on one side and another set on the other are not alike', () => {
    const out = normalize([run('a', { d: { b: true, i: undefined } }), run('b', { d: { b: true, u: 'single' } })])
    expect(out.length).toBe(2)
  })

  test('alike runs join, whatever object holds the same insertion, and an undefined key is no key', () => {
    const ins = () => ({ k: 'ins', author: 'Bob', date: 'D' })
    const out = normalize([run('a', { tc: { k: 'del', author: 'Ann', date: 'D', ins: ins() } }), run('b', { tc: { k: 'del', author: 'Ann', date: 'D', ins: ins(), id: undefined } })])
    expect(out.map((r) => (r as { text: string }).text)).toEqual(['ab'])
  })
})

describe('a change next to half of an emoji', () => {
  test('emoji that share a UTF-16 unit are replaced whole', () => {
    // 😀 and 😂 share the first unit, 😀 and 🨀 the last
    expect(textDiff('a😀b', 'a😂b')).toEqual({ at: 1, del: 2, ins: 2 })
    expect(textDiff('a😀b', 'a\u{1fa00}b')).toEqual({ at: 1, del: 2, ins: 2 })
    expect(textDiff('a😀b', 'a😂😀b')).toEqual({ at: 1, del: 0, ins: 2 })
    expect(textDiff('😀\n😀', '😀\n😂')).toEqual({ at: 3, del: 2, ins: 2 })
    expect(textDiff('', '😀')).toEqual({ at: 0, del: 0, ins: 2 })
  })
  test('undo after someone else made the text bold keeps the emoji in one run', () => {
    const r = rebaseRuns([t('a😂b', { b: true })], [t('a😂b')], [t('a😀b')])!
    expect(r.runs).toEqual([t('a', { b: true }), t('😀'), t('b', { b: true })])
  })
})

describe('a change made again in a paragraph someone else changed tells its objects apart', () => {
  const obj = (k: number, more: object = {}): RRun => ({ t: 'shape', src: [1, k], ...more }) as RRun
  const [b, i, s, e] = [obj(2, { fc: 'b' }), obj(3), obj(4, { fc: 's', link: 'https://a.b' }), obj(6, { fc: 'e' })]
  const pic = { t: 'img', target: 'word/media/1.png', src: [1, 5], w: 10, h: 10 } as RRun
  const off = [t('See '), pic, t(' now')]
  const on = [t('See '), b, i, s, pic, e, t(' now')]

  test('the marks of a field around a picture come back, and go again', () => {
    const before = (runs: RRun[]) => [t('ZSee '), ...runs.slice(1)]
    const after = (runs: RRun[]) => [...runs.slice(0, -1), t(' nowZ')]
    for (const [typed, at] of [[before, 5], [after, 4]] as const) {
      const back = rebaseRuns(typed(off), off, on)!
      expect(back).toEqual({ runs: typed(on), at: at + 5 })
      expect(rebaseRuns(back.runs, on, off)).toEqual({ runs: typed(off), at: at + 1 })
    }
  })
  test('a picture someone made larger is the same one, one put in its place is not', () => {
    const large = { ...pic, w: 20, h: 20, cm: ['1'] } as RRun
    // (it comes back as it was with the field)
    expect(rebaseRuns([t('See '), large, t(' now')], off, on)!.runs).toEqual(on)
    expect(rebaseRuns([t('See '), { ...pic, target: 'word/media/2.png' } as RRun, t(' now')], off, on)).toBeNull()
    // and a change of the picture itself is a change
    const other = [t('See '), { ...pic, target: 'word/media/2.png' } as RRun, t(' now')]
    expect(rebaseRuns([...other, t('Z')], other, off)!.runs).toEqual([...off.slice(0, -1), t(' nowZ')])
  })
  test('objects that come from no run of the file are told apart by what they show', () => {
    const put = (target: string) => ({ t: 'img', target }) as RRun
    const [x, y] = [put('word/media/x.png'), put('word/media/y.png')]
    expect(rebaseRuns([t('a'), x, y, t('bZ')], [t('a'), x, y, t('b')], [t('a'), y, t('b')])!.runs).toEqual([t('a'), y, t('bZ')])
    expect(rebaseRuns([t('a'), y, t('bZ')], [t('a'), y, t('b')], [t('a'), x, y, t('b')])!.runs).toEqual([t('a'), x, y, t('bZ')])
  })
  test('a change in several places: an object in place of another is one of them', () => {
    const [from, to] = [[t('one '), obj(2), t(' two')], [t('ONE '), obj(3), t(' two')]]
    const r = rebaseCuts([...from, t('Z')], from, to, [[0, 3, 3], [4, 1, 1]])!
    expect(r.runs).toEqual([t('ONE '), obj(3), t(' twoZ')])
    expect(r.cuts).toEqual([[0, 3, 3], [4, 1, 1]])
  })
  test('letters of the private use area are text; more objects than it has characters are no error', () => {
    const symbols = '\uE000\uE001\uE002'
    expect(rebaseRuns([t(symbols), pic, t('bZ')], [t(symbols), pic, t('b')], [t(symbols), b, pic, t('b')])!.runs).toEqual([t(symbols), b, pic, t('bZ')])
    const many = Array.from({ length: 7000 }, (_, k) => obj(10 + k))
    expect(rebaseRuns([t('Za'), ...many, t('b')], [t('a'), ...many, t('b')], [t('a'), ...many, t('c')])!.runs).toEqual([t('Za'), ...many, t('c')])
  })
})

describe('text put in at the edge of a link (#220)', () => {
  const link = (text: string, lk = 'r:1', more: object = {}): RRun => ({ t: 'text', text, href: 'https://a.b', lk, s: { color: '#0563c1', u: 'single' }, src: [0, 1], ...more })
  const parts = (runs: RRun[]) => runs.map((r) => `${r.lk ? '[' : ''}${r.text}${r.lk ? ']' : ''}`).join('|')
  test('after its end and before its start it is not in the link; inside, it is', () => {
    const runs = [t('see '), link('here')]
    expect(parts(insertText(runs, 8, ' now'))).toBe('see |[here]| now')
    expect(parts(insertText(runs, 6, 'XX'))).toBe('see |[heXXre]')
    expect(parts(insertText([link('here')], 0, 'go '))).toBe('go |[here]')
    // between two links, in neither; between two runs of one, in it
    expect(parts(insertText([link('a'), link('b', 'r:2')], 1, '-'))).toBe('[a]|-|[b]')
    expect(parts(insertText([link('a', 'r:1', { s: { b: true } }), link('b')], 1, '-'))).toBe('[a-]|[b]')
  })
  test('it goes on with what was typed after the link before', () => {
    const once = insertText([t('see '), link('here')], 8, ' n')
    expect(parts(insertText(once, 10, 'ow'))).toBe('see |[here]| now')
  })
  test('it has the look of the text beside the link, and what the author set', () => {
    const typed = insertText([t('see ', { color: '#112233', sz: 12 }), link('here', 'r:1', { s: { sz: 12, b: true, color: '#0563c1', u: 'single' }, d: { b: true } })], 8, '!').at(-1)!
    expect(typed.s).toEqual({ color: '#112233', sz: 12, b: true, u: undefined })
    expect(typed.d).toEqual({ b: true, link: null })
    expect((insertText([link('here')], 4, '!', { s: { color: '#ff0000' }, d: { color: 'FF0000' } }).at(-1)!.s as { color: string }).color).toBe('#ff0000')
  })
  test('text typed over a part of the link stays in it', () => {
    expect(parts(insertText([t('see '), link('he')], 6, 'llo', undefined, undefined, 'r:1'))).toBe('see |[hello]')
    expect(parts(insertText([t('see ')], 4, 'there', undefined, undefined, 'r:1'))).toBe('see there')
  })
})
