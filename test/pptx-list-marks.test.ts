/**
 * The marks of lists on a slide, as PowerPoint draws them: the letters of every numbering scheme (#1791), what a mark takes
 * from its text (#1783), where it stands (#1787) and that it does not move the lines (#1659)
 */
import { describe, expect, test } from 'bun:test'
import { createElement } from 'react'
import { renderToStaticMarkup } from 'react-dom/server'
import { FontBook } from '../src/core/font/book'
import { slidePage } from '../src/core/pptx/draw'
import { layoutParagraphs, type ParaSpec } from '../src/core/draw/text'
import type { DrawItem } from '../src/core/draw/types'
import { autoNum, plainNumber } from '../src/core/pptx/numbering'
import { scalePara } from '../src/core/pptx/textframe'
import type { SlideModel, TextBody } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { PptxEditor } from '../src/react/pptx/PptxEditor'
import { TextView } from '../src/react/pptx/Slide'
import { buildDeck } from './pptx-delete-deck'

const emu = (px: number) => Math.round(px * 9525)
const run = (text: string, attrs = '', kids = '') => `<a:r><a:rPr lang="en-US" sz="1500"${attrs}>${kids}<a:latin typeface="Arial"/></a:rPr><a:t>${text}</a:t></a:r>`
const NUM = '<a:buAutoNum type="arabicPeriod"/>'
const DOT = '<a:buFont typeface="Arial"/><a:buChar char="•"/>'
const item = (runs: string, mark = NUM, { marL = 40, indent = -40, a = '' } = {}) => `<a:p><a:pPr marL="${emu(marL)}" indent="${emu(indent)}" ${a}>${mark}</a:pPr>${runs}</a:p>`

async function slide(paras: string, lst = '', fit = '') {
  const shape = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(400)}" cy="${emu(300)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0">${fit}</a:bodyPr><a:lstStyle>${lst}</a:lstStyle>${paras}</p:txBody></p:sp>`
  const engine = new Engine(() => {})
  await engine.open(await buildDeck({ els: [[2, shape]], rels: [], parts: {}, types: {} }), {})
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const el = model.els.find((e) => e.t === 'shape' && e.sid === 2)
  if (el?.t !== 'shape' || !el.text) throw new Error('no text')
  return { engine, model, text: el.text }
}
/** b, i, s (struck through), the letter spacing and the font of each paragraph's mark */
const looks = async (paras: string, lst = '') =>
  (await slide(paras, lst)).text.paras.map(({ bullet: b }) => b && [b.b && 'b', b.i && 'i', b.strike && 's', b.spc, b.sz].filter(Boolean).join(' '))

/** the editor with all of the text selected */
async function editing(paras: string) {
  const { engine, text } = await slide(paras)
  const editor = new PptxEditor({ call: (m: string, ...a: unknown[]) => engine.call(m as 'save', a) } as unknown as DocumentClient)
  ;(editor as unknown as { adopt: () => void }).adopt = () => {}
  editor.begin(0, 2, text)
  const last = text.paras.length - 1
  editor.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: String(last), o: text.paras[last].runs.reduce((n, r) => n + (r.br ? 1 : r.text.length), 0) } }
  return { editor, marks: () => editor.text()!.paras.map((p) => [!!p.bullet!.b, !!p.bullet!.i, !!p.bullet!.strike]) }
}

/** what the PDF draws: each piece of text and each line, where it is on the page */
async function drawn(paras: string, fonts = new FontBook([]), fit = '') {
  const page = await slidePage((await slide(paras, '', fit)).model, { fonts, part: async () => null })
  const text: { s: string; x: number; y: number; font: string; size: number }[] = []
  const lines: { x: number; w: number }[] = []
  const walk = (items: DrawItem[]) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items)
      else if (it.t === 'text') text.push({ s: it.text, x: it.x, y: it.y, font: String(it.font), size: it.size })
      else if (it.t === 'path') {
        const xs = it.d.flatMap((s) => ('x' in s ? [s.x] : []))
        if (xs.length) lines.push({ x: Math.min(...xs), w: Math.max(...xs) - Math.min(...xs) })
      }
    }
  }
  walk(page.items)
  return { text, lines }
}

describe('the numbers of every scheme (#1791)', () => {
  const at = (type: string, ...n: number[]) => n.map((k) => autoNum(type, k)).join(' ')

  test('letters: each once, then doubled, then three times; Hebrew adds its last one', () => {
    expect(at('alphaLcPeriod', 1, 26, 27, 52, 53, 780, 781)).toBe(`a. z. aa. zz. aaa. ${'z'.repeat(30)}. a.`)
    expect(at('alphaUcParenBoth', 1, 28)).toBe('(A) (BB)')
    expect(at('thaiAlphaPeriod', 1, 2, 3, 40, 41, 42, 60)).toBe('ก. ข. ค. อ. ฮ. กก. ถถ.')
    expect(at('thaiAlphaParenR', 4)).toBe('ง)')
    expect(at('thaiAlphaParenBoth', 5)).toBe('(จ)')
    expect(at('hindiAlphaPeriod', 1, 2, 16, 17, 33)).toBe('अ. आ. औ. अअ. अअअ.')
    expect(at('hindiAlpha1Period', 1, 2, 34, 35, 60)).toBe('क. ख. ह. कक. यय.')
    expect(at('arabic1Minus', 1, 2, 3, 28, 29, 57, 393)).toBe('أ- ب- ت- ي- أأ- أأأ- أ-')
    expect(at('arabic2Minus', 1, 2, 3, 28, 29)).toBe('أ- ب- ج- ظ- أأ-')
    expect(at('hebrew2Minus', 1, 2, 22, 23, 24, 44, 45, 393)).toBe('א- ב- ת- את- בת- תת- אתת- א-')
  })

  test('East Asian numbers are written digit by digit from where PowerPoint does so, and ❶ begins again after ❿', () => {
    expect(at('ea1ChsPeriod', 1, 10, 11, 20, 99, 100, 120)).toBe('一. 十. 十一. 二十. 九十九. 一○○. 一二○.')
    expect(at('ea1ChtPlain', 10, 19, 20, 21, 101)).toBe('十 十九 二○ 二一 一○一')
    expect(at('ea1JpnKorPeriod', 9, 10, 11, 60)).toBe('九. 一○. 一一. 六○.')
    expect(at('ea1JpnChsDbPeriod', 10)).toBe('一○．')
    expect(at('circleNumWdBlackPlain', 1, 10, 11, 60)).toBe('❶ ❿ ❶ ❿')
    expect(at('circleNumWdWhitePlain', 10, 12)).toBe('⑩ ②')
    expect(at('circleNumDbPlain', 1, 20, 21)).toBe('① ⑳ 21')
    expect(at('romanUcPeriod', 3999, 4000, 5001, 32767)).toBe(`MMMCMXCIX. MMMM. MMMMMI. ${'M'.repeat(32)}DCCLXVII.`)
  })

  test('those that were right are as they were; a start number a file should not have is written in digits', () => {
    expect(at('arabicPeriod', 1, 60)).toBe('1. 60.')
    expect(at('romanUcParenR', 4, 60)).toBe('IV) LX)')
    expect(at('arabicDbPlain', 60)).toBe('６０')
    expect(at('thaiNumPeriod', 60)).toBe('๖๐.')
    expect(at('hindiNumParenR', 60)).toBe('६०)')
    expect(at('romanLcPeriod', 40_000)).toBe('40000.')
    for (const type of ['alphaLcPeriod', 'romanLcPeriod', 'ea1ChsPeriod', 'hebrew2Minus']) for (const n of [0, -3, 2 ** 31]) expect(autoNum(type, n).length).toBeLessThan(40)
    expect(at('ea1ChsPeriod', 0)).toBe('0.')
    expect(at('circleNumWdBlackPlain', 0, -3)).toBe('0 -3')
  })

  test('where no font has the letters, a PDF says the number they stand for', async () => {
    for (const type of ['thaiAlphaPeriod', 'hindiAlphaPeriod', 'hindiAlpha1Period', 'arabic1Minus', 'arabic2Minus', 'hebrew2Minus']) for (const n of [1, 2, 17, 45, 120]) expect([type, parseInt(plainNumber(autoNum(type, n), type))]).toEqual([type, n])
    for (const n of [1, 9, 10]) expect(plainNumber(autoNum('circleNumWdBlackPlain', n), 'circleNumWdBlackPlain')).toBe(String(n))
    const { text } = await drawn(item(run('x'), '<a:buAutoNum type="thaiAlphaParenBoth" startAt="43"/>') + item(run('x'), '<a:buAutoNum type="hebrew2Minus" startAt="3"/>'))
    expect(text.map((t) => t.s).filter((s) => s !== 'x')).toEqual(['(43)', '3-'])
  })
})

describe('what a mark takes from its text (#1783)', () => {
  test('a number is bold, slanted, struck through and spaced as the first text is; a character is struck through only', async () => {
    const all = ' b="1" i="1" strike="sngStrike" spc="300" u="sng" cap="all" baseline="30000"'
    expect(await looks(item(run('a', all)) + item(run('a', all), DOT) + item(run('a')))).toEqual(['b i s 3 15', 's 15', '15'])
    expect(await looks(item(run('a') + run('b', all)) + item(run('a', ' b="1"') + run('b')))).toEqual(['15', 'b 15'])
  })

  test('a run without characters decides nothing, a line break and a field do, and so does a style', async () => {
    const br = '<a:br><a:rPr lang="en-US" sz="1500" b="1"/></a:br>'
    const field = '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US" sz="1500" b="1"/><a:t>1</a:t></a:fld>'
    expect(await looks(item('<a:r><a:rPr lang="en-US" sz="4000" b="1"/><a:t></a:t></a:r>' + run('a')) + item(run('') + run('a', ' i="1"')) + item(br + run('a')) + item(field + run('a')))).toEqual(['15', 'i 15', 'b 15', 'b 15'])
    const lst = '<a:lvl1pPr><a:defRPr b="1" strike="sngStrike"/></a:lvl1pPr>'
    expect(await looks(item(run('a')) + item(run('a', ' b="0"')) + item(run('a'), DOT), lst)).toEqual(['b s 15', 's 15', 's 15'])
  })

  test('a number is in the font of its text, not in `buFont`, and what is said of the mark goes over the text', async () => {
    const red = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
    const { text } = await slide(item(run('a', ' b="1"', red), '<a:buClr><a:srgbClr val="00FF00"/></a:buClr><a:buSzPct val="200000"/><a:buFont typeface="Courier New"/>' + NUM) + item(run('', '', red) + run('a')) + item(run('a', '', red)))
    const [said, none, plain] = text.paras.map((p) => p.bullet!)
    expect(said).toMatchObject({ b: true, sz: 30, color: '#00ff00' })
    expect(said.font).toContain('Arial')
    expect(none.color).not.toBe('#ff0000')
    expect(plain.color).toBe('#ff0000')
  })

  test('while it is edited the number follows the text at once', async () => {
    const { editor, marks } = await editing(item(run('a')) + item(run('b'), DOT))
    editor.toggle('b')
    editor.toggle('strike')
    expect(marks()).toEqual([[true, false, true], [false, false, true]])
    editor.toggle('b')
    expect(marks()).toEqual([[false, false, true], [false, false, true]])
  })

  test('a number that is bold in the file is plain as soon as its text is; one before a line break looks as the break does', async () => {
    const bold = await editing(item(run('a', ' b="1" i="1"')))
    bold.editor.toggle('b')
    expect(bold.marks()).toEqual([[false, true, false]])
    const broken = await editing(item('<a:br><a:rPr lang="en-US" sz="1500" b="1"/></a:br>' + run('a')))
    expect(broken.marks()).toEqual([[true, false, false]])
  })

  test('an equation and a field that is empty decide too; the first text decides for a link', async () => {
    const math = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><a14:m><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><a:rPr lang="en-US" sz="2000" i="1"/><m:t>x</m:t></m:r></m:oMath></a14:m></mc:Choice><mc:Fallback><a:r><a:t>x</a:t></a:r></mc:Fallback></mc:AlternateContent>'
    const field = '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="other"><a:rPr lang="en-US" sz="2000" b="1"/><a:t></a:t></a:fld>'
    expect(await looks(item(math + run('a')) + item(field + run('a')))).toEqual(['i 20', 'b 20'])
  })

  test('`buClrTx` and `buFontTx` take back what the style says of the mark', async () => {
    const said = '<a:lvl1pPr><a:buClr><a:srgbClr val="00FF00"/></a:buClr><a:buFont typeface="Courier New"/><a:buChar char="x"/></a:lvl1pPr>'
    const red = run('a', '', '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>')
    const [back, kept] = (await slide(item(red, '<a:buClrTx/><a:buFontTx/>') + item(red, ''), said)).text.paras.map((p) => p.bullet!)
    expect([back.color, kept.color]).toEqual(['#ff0000', '#00ff00'])
    expect(back.font).toContain('Arial')
    expect(kept.font).toContain('Courier New')
  })

  test('the mark an empty item will have looks as the end of the paragraph', async () => {
    expect((await slide(item('<a:endParaRPr lang="en-US" sz="3000" b="1"/>'))).text.paras[0].emptyBullet).toMatchObject({ b: true, sz: 30 })
  })

  test('text that shrinks to fit takes along a mark of a percentage, not one of points', async () => {
    const { text } = await slide(item(run('a'), '<a:buSzPts val="3000"/>' + NUM) + item(run('a'), '<a:buSzPct val="200000"/>' + NUM), '', '<a:normAutofit fontScale="50000"/>')
    expect(text.paras.map((p) => [p.runs[0].sz, p.bullet!.sz])).toEqual([[7.5, 30], [7.5, 15]])
    expect(text.paras.map((p) => scalePara(p, 2, 1)).map((p) => [p.runs[0].sz, p.bullet!.sz])).toEqual([[15, 30], [15, 30]])
    // (an item with no text yet, too)
    const empty = await slide(['<a:buSzPts val="3000"/>', '<a:buSzPct val="200000"/>'].map((size) => item('<a:endParaRPr lang="en-US" sz="1500"/>', size + NUM)).join(''))
    expect(empty.text.paras.map((p) => scalePara(p, 2, 1).emptyBullet!.sz)).toEqual([30, 60])
  })

  test('the PDF draws it so, the line through the text over the gap too', async () => {
    const { text, lines } = await drawn(item(run('a', ' b="1" i="1" strike="sngStrike"')))
    expect(text[0].s).toBe('1.')
    expect(text[0].font).toBe('Helvetica-BoldOblique')
    expect(lines.some((l) => Math.abs(l.x) < 0.01 && Math.abs(l.w - 40) < 0.01)).toBe(true)
    const rtl = await drawn(item(run('a', ' strike="sngStrike"'), NUM, { a: 'algn="r" rtl="1"' }))
    expect(rtl.lines.some((l) => Math.abs(l.x - 360) < 0.01 && Math.abs(l.w - 40) < 0.01)).toBe(true)
    // (letters apart: a number too wide for its room moves the text)
    const wide = async (a: string) => (await drawn(item(run('a', a), '<a:buAutoNum type="arabicPeriod" startAt="100"/>', { marL: 10, indent: -10 }))).text.find((t) => t.s === 'a')!.x
    expect((await wide(' spc="3000"')) - (await wide(''))).toBeCloseTo(4 * 40, 1)
  })

  test('a font is asked for the digits of a script in the weight and slant they are drawn in', async () => {
    const asked: string[] = []
    const book = new FontBook([])
    const measure = book.measure.bind(book)
    book.measure = (r) => (r.text.includes('ก') && asked.push(`${r.weight} ${r.italic}`), measure(r))
    const thai = '<a:buAutoNum type="thaiAlphaPeriod"/>'
    await drawn(item(run('a', ' b="1" i="1"'), thai), book)
    await drawn(item(run('a'), thai), book)
    expect([...new Set(asked)]).toEqual(['700 true', '400 false'])
  })

  test('on the slide and while it is edited: letters apart, a line through a character but not through a picture', () => {
    const para = { algn: 'left', marL: 40, indent: -40, spcBef: 0, spcAft: 0, endSz: 15, k: 0, runs: [{ text: 'a', sz: 15 }] } as unknown as TextBody['paras'][0]
    const html = (p: Partial<TextBody['paras'][0]>, edit: boolean) =>
      renderToStaticMarkup(createElement(TextView, { text: { paras: [{ ...para, ...p }], ins: [0, 0, 0, 0], anchor: 't', wrap: true } as unknown as TextBody, ...(edit ? { edit: { root: { current: null } } as never } : {}) }))
    for (const edit of [false, true]) {
      const [spc, line] = edit ? ['--bul-spc:3pt', '--bul-line:'] : ['letter-spacing:3pt', 'border-block-end:']
      expect(html({ bullet: { text: '1.', sz: 15, spc: 3, strike: true } }, edit)).toContain(spc)
      expect(html({ bullet: { text: '1.', sz: 15, spc: 3, strike: true } }, edit)).toContain(line)
      expect(html({ bullet: { text: '•', sz: 15, img: 'ppt/media/a.png', strike: true } }, edit)).not.toContain(line)
      // where the first line begins: never outside the box, and at the margin where the text is further in
      const indent = (marL: number, by: number) => html({ marL, indent: by, bullet: { text: '•', sz: 15 } }, edit).match(/text-indent:([-\d]+)px/)?.[1]
      expect([indent(40, -40), indent(20, -60), indent(50, 30)]).toEqual(['-40', '-20', undefined])
      // the room of a mark is the indent's either way
      expect(html({ marL: 50, indent: 30, bullet: { text: '•', sz: 15 } }, edit)).toContain(edit ? '--bul-w:30px' : 'min-inline-size:30px')
    }
  })
})

describe('where a mark stands (#1787) in the PDF', () => {
  const places = async (opts: Parameters<typeof item>[2], mark = DOT) => {
    const { text } = await drawn(item(run('text'), mark, opts))
    const m = text.find((t) => t.s !== 'text')!
    return { mark: m.x, text: text.find((t) => t.s === 'text')!.x }
  }
  test('at the start of the indent, however the text is aligned', async () => {
    for (const algn of ['l', 'ctr', 'r', 'just', 'dist']) {
      const p = await places({ a: `algn="${algn}"` })
      expect([algn, p.text - p.mark]).toEqual([algn, expect.closeTo(40, 3)])
    }
    const width = 0.35 * 20
    for (const algn of ['l', 'ctr', 'r']) {
      const p = await places({ a: `algn="${algn}" rtl="1"` })
      const end = p.text + (0.278 * 2 + 0.556 + 0.5) * 20
      expect([algn, p.mark + width - end]).toEqual([algn, expect.closeTo(40, 0)])
    }
  })
  test('no indent leaves no gap, a first line further in has the mark at its margin, and none stands outside the box', async () => {
    const none = await places({ marL: 0, indent: 0 })
    expect([none.mark, none.text]).toEqual([0, expect.closeTo(7, 3)])
    expect(await places({ marL: 50, indent: 30 })).toEqual({ mark: 50, text: 80 })
    expect(await places({ marL: 20, indent: -60 })).toEqual({ mark: 0, text: 60 })
  })
})

test('the lines of a list are as high as those of its text, whatever the size of its marks (#1659)', async () => {
  const lines = async (mark: string, spacing = '') => (await drawn([1, 2, 3].map((n) => item(run(`t${n}`), spacing + mark)).join(''))).text.filter((t) => t.s[0] === 't').map((t) => +t.y.toFixed(3))
  for (const spacing of ['', '<a:lnSpc><a:spcPct val="80000"/></a:lnSpc>', '<a:lnSpc><a:spcPts val="2000"/></a:lnSpc>']) {
    const plain = await lines('<a:buNone/>', spacing)
    for (const size of ['<a:buSzPct val="25000"/>', '<a:buSzPct val="100000"/>', '<a:buSzPct val="400000"/>', '<a:buSzPts val="7200"/>']) for (const mark of [DOT, NUM]) expect(await lines(size + mark, spacing)).toEqual(plain)
  }
  // (one before a line with nothing but a break: that line is as high as the text of the break, and the mark stands in it)
  const broken = async (spacing: string, size: number) => (await drawn(item(`<a:br><a:rPr lang="en-US" sz="${size}"/></a:br>` + run('after'), spacing + DOT))).text.map((t) => [t.s, Math.round(t.y)])
  expect(await broken('', 1500)).toEqual([['•', 19], ['after', 43]])
  expect(await broken('', 3000)).toEqual([['•', 38], ['after', 67]])
  expect(await broken('<a:lnSpc><a:spcPts val="3000"/></a:lnSpc>', 1500)).toEqual([['•', 30], ['after', 70]])
  // (where a line of text of that size and spacing stands)
  const text = (await drawn(item(run('text') + run('after'), '<a:lnSpc><a:spcPts val="3000"/></a:lnSpc><a:buNone/>'))).text
  expect(Math.round(text[0].y)).toBe(30)
})

test('in the PDF too a size in points stays where the text is made smaller to fit', async () => {
  const sizes = async (size: string) => {
    const { text } = await drawn(item(run('text'), size + DOT).repeat(40), undefined, '<a:normAutofit/>')
    return [text.find((t) => t.s === '•')!.size, text.find((t) => t.s === 'text')!.size]
  }
  const [mark, text] = await sizes('<a:buSzPts val="1200"/>')
  expect([mark, text < 12]).toEqual([16, true])
  const [part, same] = await sizes('<a:buSzPct val="80000"/>')
  expect([part / same, same]).toEqual([expect.closeTo(0.8, 5), text])
})

test('a picture as the mark of a struck-through item is not struck through in the PDF', async () => {
  const size = { font: 'Arial', size: 20, color: { r: 0, g: 0, b: 0, a: 1 } }
  const paths = async (picture: boolean) => {
    const image = { w: 1, h: 1 } as never
    const p = { runs: [{ text: 'a', style: size }], align: 'left', marL: 40, indent: -40, before: 0, after: 0, emptySize: 20, bullet: { text: '•', style: { ...size, strike: true }, ...(picture ? { picture: { image, ratio: 1 } } : {}) } } as unknown as ParaSpec
    return (await layoutParagraphs(new FontBook([]), [p], 400)).items.filter((x) => x.t === 'path').length
  }
  expect([await paths(false), await paths(true)]).toEqual([1, 0])
})

test('the text of an item stands in a box of its own, so that no line ends behind its mark; while it is edited also that of an item without text', () => {
  const mark = { text: '•', sz: 15 }
  const html = (p: object, edit = false, wrap = true) => {
    const para = { algn: 'left', marL: 40, indent: -40, spcBef: 0, spcAft: 0, endSz: 15, k: 0, runs: [], ...p }
    return renderToStaticMarkup(createElement(TextView, { text: { paras: [para], ins: [0, 0, 0, 0], anchor: 't', wrap } as unknown as TextBody, ...(edit ? { edit: { root: () => {} } } : {}) }))
  }
  const boxed = /white-space:nowrap[^>]*>(?:<span class="de-bul"[^>]*>•<\/span>)?<span style="white-space:pre-wrap">/
  const runs = [{ text: 'a', sz: 15 }]
  for (const edit of [false, true]) {
    expect(html({ runs, bullet: mark }, edit)).toMatch(boxed)
    expect(html({ runs }, edit)).not.toMatch(boxed)
    expect(html({ runs, bullet: mark }, edit, false)).not.toMatch(boxed)
  }
  // (what is typed there is then in the same box as later)
  expect(html({ emptyBullet: mark }, true)).toMatch(boxed)
  expect(html({ bullet: mark }, true)).toMatch(boxed)
  expect(html({ emptyBullet: mark })).not.toMatch(boxed)
})
