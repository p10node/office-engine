/** Lists and aligned text pasted into a slide keep their numbers, the kind of them, their marks and their alignment (#1786) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { PParaSpec, SlideModel, TextBody } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { stdChar } from '../src/core/draw/stdfont'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { slidePage } from '../src/core/pptx/draw'
import { plen } from '../src/react/edit/rich'
import { PptxEditor } from '../src/react/pptx/PptxEditor'
import { buildFont } from './font-tables'
import { assertPresentationValid } from './pptx-valid'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const para = (text = '', pPr = '') => `<a:p>${pPr}${text && `<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>`}</a:p>`
const box = (id: number, paras: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody></p:sp>`
const NUMBERED = '<a:pPr marL="342900" indent="-342900"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/></a:pPr>'
const DASHED = '<a:pPr marL="342900" indent="-342900"><a:buFont typeface="Arial"/><a:buChar char="–"/></a:pPr>'

/** the paragraphs as they are shown: alignment where it is not left, two spaces a level, bullet or number, text */
const lines = (t: TextBody) => t.paras.map((p) => `${p.algn === 'left' ? '' : `${p.algn}: `}${'  '.repeat(p.lvl ?? 0)}${p.bullet ? `${p.bullet.text} ` : ''}${p.runs.map((r) => (r.br ? '/' : r.text)).join('')}`)

type Data = Record<string, string>
const transfer = (data: Data) => ({ getData: (type: string) => data[type] ?? '', setData: (type: string, text: string) => void (data[type] = text) }) as unknown as DataTransfer

async function open(...boxes: string[]) {
  const z = { ...SAMPLE }
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(`${xml.slice(0, xml.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${boxes.map((b, i) => box(i + 2, b)).join('')}${xml.slice(xml.indexOf('</p:spTree>'))}`)
  const file = new Blob([zipSync(z) as BlobPart])
  const engine = new Engine(() => {})
  await engine.open(file, { name: 'a.pptx' })
  const body = async (id: number) => {
    const el = ((await engine.call('pptx.slide', [0])) as SlideModel).els.find((e) => e.t === 'shape' && e.sid === id)
    if (el?.t !== 'shape' || !el.text) throw new Error('no box')
    return el.text
  }
  const edit = async (id = 2) => {
    const editor = new PptxEditor({ call: (m: string, ...a: unknown[]) => engine.call(m as 'save', a) } as unknown as DocumentClient)
    editor.begin(0, id, await body(id))
    const end = () => ({ pa: String(editor.paras.length - 1), o: plen(editor.paras[editor.paras.length - 1].runs) })
    /** pastes in place of `from` to `to`; the text as the box shows it at once, which is what the slide says once written */
    const paste = async (data: Data | string, from = { pa: '0', o: 0 }, to = from) => {
      editor.input.lastSel = { a: from, f: to }
      expect(editor.pasteRich({ a: from, f: to }, transfer(typeof data === 'string' ? { 'text/html': data } : data))).toBe(true)
      // (the level of a line is only drawn there: its indent)
      const shown = () => lines(editor.text()!).map((l) => l.replace(/^(\w+: )? +/, '$1'))
      const at = shown()
      await editor.commit()
      expect(shown()).toEqual(at)
      const out = lines(await body(id))
      expect(out.map((l) => l.replace(/^(\w+: )? +/, '$1'))).toEqual(at)
      return out
    }
    const copy = (from = { pa: '0', o: 0 }, to = end()) => {
      const data: Data = {}
      editor.copy({ a: from, f: to }, transfer(data), false)
      return data
    }
    return { editor, paste, copy, end }
  }
  const save = async () => {
    const out = (await engine.call('save', [])) as Blob
    await assertPresentationValid(out, file)
    return strFromU8(unzipSync(new Uint8Array(await out.arrayBuffer()))['ppt/slides/slide1.xml'])
  }
  return { engine, body, edit, save }
}
/** what a box with one empty paragraph shows after the paste */
const pasted = async (html: string) => (await (await open(para())).edit()).paste(html)

const ISSUE = '<ol start="3"><li>three</li></ol><ol style="list-style-type:lower-alpha"><li>letter</li></ol><ol style="list-style-type:upper-roman"><li>roman</li></ol>'

describe('a pasted list', () => {
  test('the lists of the issue, on the slide and in the file', async () => {
    const s = await open(para())
    expect(await (await s.edit()).paste(ISSUE)).toEqual(['3. three', 'a. letter', 'I. roman'])
    const xml = await s.save()
    expect(xml.match(/<a:buAutoNum[^>]*>/g)).toEqual(['<a:buAutoNum type="arabicPeriod" startAt="3"/>', '<a:buAutoNum type="alphaLcPeriod"/>', '<a:buAutoNum type="romanUcPeriod"/>'])
  })

  test('goes on from its number; `value`, `type`, `reversed`, a class', async () => {
    expect(await pasted('<ol start="9"><li>a</li><li>b</li><li>c</li></ol>')).toEqual(['9. a', '10. b', '11. c'])
    expect(await pasted('<ol><li>a</li><li value="7">b</li><li>c</li></ol>')).toEqual(['1. a', '7. b', '8. c'])
    expect(await pasted('<ol type="A" start="4"><li>a</li><li>b</li></ol><ol type="i"><li>c</li><li>d</li></ol>')).toEqual(['D. a', 'E. b', 'i. c', 'ii. d'])
    expect(await pasted('<ol reversed><li>a</li><li>b</li><li>c</li></ol>')).toEqual(['3. a', '2. b', '1. c'])
    expect(await pasted('<ol reversed start="9"><li>a</li><li>b</li></ol>')).toEqual(['9. a', '8. b'])
    expect(await pasted('<html><head><style>.k{list-style-type:upper-alpha} .s{list-style:square inside}</style></head><body><ol class="k"><li>a</li></ol><ul class="s"><li>b</li></ul></body></html>')).toEqual(['A. a', '■ b'])
  })

  test('nested lists have the numbers and marks of the page', async () => {
    expect(await pasted('<ol start="2"><li>a<ol type="a"><li>b</li><li>c</li></ol></li><li>d<ol type="a" start="3"><li>e</li></ol></li></ol>')).toEqual(['2. a', '  a. b', '  b. c', '3. d', '  c. e'])
    expect(await pasted('<ul><li>a<ul><li>b<ul><li>c</li></ul></li></ul></li><li>d</li></ul>')).toEqual(['• a', '  ○ b', '    ■ c', '• d'])
    expect(await pasted('<ul style="list-style-type:circle"><li>a</li><li style="list-style-type:square">b</li><li type="disc">c</li></ul><ul style="list-style:none"><li>d</li></ul>')).toEqual(['○ a', '■ b', '• c', '• d'])
  })

  test('of Word: the number goes on after a paragraph between, and its marks', async () => {
    const item = (marker: string, text: string, level = 1) => `<p class=MsoListParagraph style='mso-list:l0 level${level} lfo1'><![if !supportLists]><span style='mso-list:Ignore'>${marker}<span>&nbsp; </span></span><![endif]>${text}</p>`
    expect(await pasted(item('1.', 'a') + item('2.', 'b') + '<p class=MsoNormal>between</p>' + item('3.', 'c') + item('a.', 'd', 2) + item('4.', 'e'))).toEqual(['1. a', '2. b', 'between', '3. c', '  a. d', '4. e'])
    expect(await pasted(item('·', 'a') + item('o', 'b', 2) + item('§', 'c', 3) + item('–', 'd', 2))).toEqual(['• a', '  ○ b', '    ■ c', '  • d'])
  })

  test('the ones that begin at 1 are as they were: they go on in the list they are pasted into', async () => {
    const d = await (await open(para('one', NUMBERED) + para('', NUMBERED) + para('last', NUMBERED))).edit()
    expect(await d.paste('<ol><li>a</li><li>b</li></ol>', { pa: '1', o: 0 })).toEqual(['1. one', '2. a', '3. b', '4. last'])
    // (one that begins at the number that comes next, too)
    const e = await (await open(para('one', NUMBERED) + para('two', NUMBERED) + para('', NUMBERED) + para('last', NUMBERED))).edit()
    expect(await e.paste('<ol start="3"><li>a</li><li>b</li></ol>', { pa: '2', o: 0 })).toEqual(['1. one', '2. two', '3. a', '4. b', '5. last'])
    const f = await (await open(para('one', NUMBERED) + para('two', NUMBERED) + para(''))).edit()
    expect(await f.paste('<ol start="8"><li>a</li><li>b</li></ol>', { pa: '2', o: 0 })).toEqual(['1. one', '2. two', '8. a', '9. b'])
    // (into the text of an item: the first joins it)
    const g = await (await open(para('one ', NUMBERED) + para('last', NUMBERED))).edit()
    expect(await g.paste('<ol><li>a</li><li>b</li></ol>', { pa: '0', o: 4 })).toEqual(['1. one a', '2. b', '3. last'])
    const h = await (await open(para('Steps: '))).edit()
    expect(await h.paste('<ol start="4"><li>a</li><li>b</li></ol>', { pa: '0', o: 7 })).toEqual(['Steps: a', '5. b'])
  })

  test('in a numbered list they are items of it, whatever they are on the page: the items after them go on', async () => {
    const SUB = NUMBERED.replace('<a:pPr', '<a:pPr lvl="1"').replace('arabicPeriod', 'alphaLcParenR')
    const three = para('n1', NUMBERED) + para('n2', NUMBERED) + para('n3', NUMBERED)
    const into = async (paras: string, html: string, pa: string, o: number) => {
      const d = await (await open(paras)).edit()
      return [lines(d.editor.text()!), await d.paste(html, { pa, o })]
    }
    const was = ['1. n1', '2. n2', '3. n3']
    // (at the end of an item)
    expect(await into(three, '<ol start="3"><li>x</li><li>y</li></ol>', '0', 2)).toEqual([was, ['1. n1x', '2. y', '3. n2', '4. n3']])
    // (on a new line after the second)
    const line = para('n1', NUMBERED) + para('n2', NUMBERED) + para('', NUMBERED) + para('n3', NUMBERED)
    for (const list of ['<ol start="3">', '<ol type="A" start="27">', '<ol type="i">', '<ol reversed>']) {
      expect(await into(line, `${list}<li>x</li><li>y</li></ol>`, '2', 0)).toEqual([['1. n1', '2. n2', '', '3. n3'], ['1. n1', '2. n2', '3. x', '4. y', '5. n3']])
    }
    // (lists of letters, and one below another)
    const nested = para('n1', NUMBERED) + para('s1', SUB) + para('s2', SUB) + para('n2', NUMBERED)
    const before = ['1. n1', '  a) s1', '  b) s2', '2. n2']
    expect(await into(nested, '<ol start="7"><li>x</li><li>y</li></ol>', '1', 2)).toEqual([before, ['1. n1', '  a) s1x', '2. y', '  a) s2', '3. n2']])
    expect(await into(nested, '<ol start="7"><li>x<ol start="5"><li>y</li></ol></li></ol>', '1', 2)).toEqual([before, ['1. n1', '  a) s1x', '  b) y', '  c) s2', '2. n2']])
    // (under a bullet of the list)
    const mixed = para('n1', NUMBERED) + para('b', DASHED.replace('<a:pPr', '<a:pPr lvl="1"')) + para('n2', NUMBERED)
    expect(await into(mixed, '<ol start="7"><li>x</li><li>y</li></ol>', '1', 1)).toEqual([['1. n1', '  – b', '2. n2'], ['1. n1', '  – bx', '2. y', '3. n2']])
  })

  test('a bulleted paragraph keeps the mark of its deck unless the page says another', async () => {
    const into = async (html: string) => (await (await open(para('', DASHED))).edit()).paste(html)
    expect(await into('<ul><li>a<ul><li>b</li></ul></li></ul>')).toEqual(['– a', '  – b'])
    expect(await into('<ul type="circle"><li>a</li></ul>')).toEqual(['○ a'])
  })

  test('is a list like any other then: Enter goes on in it, the button changes it, Undo takes the paste back', async () => {
    const s = await open(para('x'))
    const { editor, paste, end } = await s.edit()
    await paste('<ol start="3" type="a"><li>a</li></ol>', { pa: '0', o: 0 }, { pa: '0', o: 1 })
    const [left, right] = editor.split(editor.paras[0], editor.paras[0].runs, [])
    editor.replace(['0'], [left, right], { a: { pa: '1', o: 0 }, f: { pa: '1', o: 0 } })
    editor.input.lastSel = { a: end(), f: end() }
    editor.replace(['1'], [{ ...editor.paras[1], runs: [{ t: 'text', text: 'b' }] }], { a: end(), f: end() })
    await editor.commit()
    expect(lines(await s.body(2))).toEqual(['c. a', 'd. b'])
    editor.input.lastSel = { a: { pa: '0', o: 0 }, f: end() }
    editor.toggleBullet('bullet')
    await editor.commit()
    expect(lines(await s.body(2))).toEqual(['• a', '• b'])
    editor.toggleBullet('number')
    await editor.commit()
    expect(lines(await s.body(2))).toEqual(['1. a', '2. b'])
    while (editor.typed) editor.undo()
    await editor.commit()
    expect(lines(await s.body(2))).toEqual(['x'])
  })
})

describe('the alignment of pasted text', () => {
  test('of one paragraph and of several; words have none', async () => {
    const c = '<p style="text-align:center">middle</p>'
    expect(await pasted(c)).toEqual(['center: middle'])
    expect(await pasted(`<!--StartFragment--><span style="text-align:center">middle</span><!--EndFragment-->`)).toEqual(['middle'])
    expect(await pasted(`${c}<p>plain</p><p align="right">right</p><p style="text-align:justify">wide</p><ol start="2" style="text-align:center"><li>item</li></ol>`)).toEqual(['center: middle', 'plain', 'right: right', 'justify: wide', 'center: 2. item'])
    // (into text: that paragraph stays as it is)
    const d = await (await open(para('ab'))).edit()
    expect(await d.paste(c, { pa: '0', o: 1 })).toEqual(['amiddleb'])
    // (what says nothing goes as the paragraph it goes into)
    const e = await (await open(para('', '<a:pPr algn="ctr"/>'))).edit()
    expect(await e.paste('<p>a</p><p style="text-align:left">b</p>')).toEqual(['center: a', 'b'])
  })
})

test('of a mark that comes from elsewhere only one character that is seen is written', async () => {
  const s = await open(para('a'))
  const mark = async (mark: unknown) => {
    await s.engine.call('pptx.setText', [0, 2, [{ src: 0, bullet: 'bullet', mark, runs: [{ text: 'a' }] }] as unknown as PParaSpec[]])
    await s.save()
    return lines(await s.body(2))[0]
  }
  for (const m of ['○', '■', '–', '"', '<', '\u{1f600}']) expect(await mark(m)).toBe(`${m} a`)
  for (const m of ['', 'ab', '○'.repeat(5000), ' ', '\u00a0', '\u200b', '\u0001', '\n', '\ufffe', '\ud83d', '\uf0a7', '\u0301', '\u202e', 7, null, {}, ['○']]) expect(await mark(m)).toBe('• a')
})

describe('text of a deck in another box', () => {
  const LIST = '<a:pPr marL="342900" indent="-342900"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="alphaUcParenR" startAt="3"/></a:pPr>'
  test('its lists and what it is aligned by itself come along; a part of a list counts from where it begins', async () => {
    const s = await open(para('a', LIST) + para('b', LIST) + para('m', '<a:pPr algn="ctr"/>') + para('d', DASHED), para(), para('1', NUMBERED) + para('2', NUMBERED), para())
    const from = await s.edit(2)
    expect(await (await s.edit(3)).paste(from.copy())).toEqual(['C) a', 'D) b', 'center: m', '– d'])
    expect(await (await s.edit(5)).paste((await s.edit(4)).copy({ pa: '1', o: 0 }))).toEqual(['1. 2'])
  })

  test('the HTML other programs get says the kind of number', async () => {
    const s = await open(para('a', LIST) + para('b', LIST))
    expect((await s.edit()).copy()['text/html']).toMatch(/<ol type="A" start="3">.*a.*b/s)
  })

  test('a mark of a symbol font is the sign it shows; one that has no sign in other fonts is •', async () => {
    const symbol = (font: string, char: string) => `<a:pPr marL="342900" indent="-342900"><a:buFont typeface="${font}"/><a:buChar char="${char}"/></a:pPr>`
    const s = await open([para('box', symbol('Wingdings', '§')), para('tick', symbol('Wingdings', '\uf0fc')), para('ring', symbol('Courier New', 'o')), para('scissors', symbol('Wingdings', '\uf021')), para('unknown', symbol('Wingdings', '\uf024'))].join(''), para())
    const got = await (await s.edit(3)).paste((await s.edit(2)).copy())
    expect(got).toEqual([...lines(await s.body(2)).slice(0, 4), '• unknown'])
    expect(got.slice(0, 3)).toEqual(['▪ box', '✓ tick', 'o ring'])
    expect((await s.save()).match(/<a:buFont typeface="Arial"\/><a:buChar/g)).toHaveLength(5)
  })
})

test('in a PDF the marks are those of a font that has them, else ones Helvetica has: never a question mark', async () => {
  const s = await open(para())
  await (await s.edit()).paste('<ul type="circle"><li>ring</li></ul><ul type="square"><li>box</li></ul><ul><li>dot</li></ul>')
  const model = (await s.engine.call('pptx.slide', [0])) as SlideModel
  const marks = async (...files: { family: string; src: Uint8Array }[]) => {
    const { items } = await slidePage(model, { fonts: new FontBook(files), part: async () => new Uint8Array() })
    const texts: string[] = []
    const walk = (list: DrawItem[]) => list.forEach((i) => (i.t === 'group' ? walk(i.items) : i.t === 'text' && texts.push(typeof i.font === 'string' ? i.glyphs.map(stdChar).join('') : i.text)))
    walk(items)
    return texts.filter((t) => t.trim().length === 1)
  }
  expect(await marks()).toEqual(['o', '•', '•'])
  const src = buildFont({ advances: [500, 600, 600], chars: [[0x25cb, 1], [0x25a0, 2]] })
  expect((await marks({ family: 'Marks', src })).slice(0, 2)).toEqual(['○', '■'])
})

test('at random: every item has the number and the mark it has on the page', async () => {
  let seed = 1786
  const rnd = (n: number) => {
    seed = (seed + 0x6d2b79f5) | 0
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return Math.floor((((t ^ (t >>> 14)) >>> 0) / 4294967296) * n)
  }
  const letters = (n: number) => 'abcdefghijklmnopqrstuvwxyz'[n - 1]
  const roman = (n: number) => ['i', 'ii', 'iii', 'iv', 'v', 'vi', 'vii', 'viii', 'ix', 'x', 'xi', 'xii', 'xiii', 'xiv', 'xv', 'xvi', 'xvii', 'xviii', 'xix', 'xx', 'xxi', 'xxii'][n - 1]
  const KINDS: [string, string, (n: number) => string][] = [
    ['1', 'decimal', String], ['a', 'lower-alpha', letters], ['A', 'upper-latin', (n) => letters(n).toUpperCase()], ['i', 'lower-roman', roman], ['I', 'upper-roman', (n) => roman(n).toUpperCase()],
  ]
  const MARKS: [string, string][] = [['disc', '•'], ['circle', '○'], ['square', '■']]
  const rounds = Number(process.env.OE_ROUNDS) || 60
  let items = 0
  for (let round = 0; round < rounds; round++) {
    const want: string[] = []
    let word = 0
    /** what stood last at a level: a slide goes on counting in a list of the same kind right after, where a page begins anew */
    const list = (depth: number, not: string): { html: string; kind: string } => {
      const n = 1 + rnd(3)
      let html = ''
      if (rnd(3) === 0) {
        const said = rnd(2) ? MARKS[rnd(3)] : undefined
        for (let i = 0; i < n; i++) {
          want.push(`${'  '.repeat(depth)}${(said ?? MARKS[Math.min(2, depth)])[1]} w${word}`)
          html += `<li>w${word++}${depth < 3 && rnd(4) === 0 ? list(depth + 1, '').html : ''}</li>`
        }
        return { html: `<ul${said ? (rnd(2) ? ` type="${said[0]}"` : ` style="list-style-type:${said[0]}"`) : ''}>${html}</ul>`, kind: 'ul' }
      }
      let k = rnd(5)
      if (KINDS[k][0] === not) k = (k + 1) % 5
      const [type, css, text] = KINDS[k]
      const down = rnd(6) === 0
      const start = rnd(2) ? 4 + rnd(6) : undefined
      let num = start ?? (down ? n : 1)
      const had = new Set<number>()
      for (let i = 0; i < n; i++) {
        // (a slide cannot say the same number twice in one list: it goes on counting)
        const to = 14 + rnd(3)
        const value = rnd(8) === 0 && !had.has(to) ? to : undefined
        num = value ?? num
        had.add(num)
        want.push(`${'  '.repeat(depth)}${text(num)}. w${word}`)
        html += `<li${value ? ` value="${value}"` : ''}>w${word++}${depth < 3 && rnd(4) === 0 ? list(depth + 1, '').html : ''}</li>`
        num += down ? -1 : 1
      }
      return { html: `<ol${down ? ' reversed' : ''}${start ? ` start="${start}"` : ''}${k ? (rnd(2) ? ` type="${type}"` : ` style="list-style-type:${css}"`) : ''}>${html}</ol>`, kind: type }
    }
    let html = ''
    let last = ''
    for (let i = 0; i < 1 + rnd(4); i++) {
      if (rnd(4) === 0) {
        want.push(`w${word}`)
        html += `<p>w${word++}</p>`
        last = ''
      } else {
        const l = list(0, last)
        html += l.html
        last = l.kind
      }
    }
    const got = await pasted(html)
    if (JSON.stringify(got) !== JSON.stringify(want)) console.log(html)
    expect(got).toEqual(want)
    items += want.length
  }
  expect(items).toBeGreaterThan(rounds * 2)
}, 120_000)
