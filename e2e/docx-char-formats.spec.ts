/** Rarer character formats: colored underlines, boxes, raised text, emphasis marks, effects and ruby (#326) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (runs: string) => `<w:p>${runs}</w:p>`
const BOX = '<w:bdr w:val="single" w:sz="8" w:space="0" w:color="00FF00"/>'
const RUBY = '<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="12"/><w:hpsRaise w:val="20"/><w:hpsBaseText w:val="22"/><w:lid w:val="ja-JP"/></w:rubyPr><w:rt><w:r><w:t>kana guide</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>BASE</w:t></w:r></w:rubyBase></w:ruby></w:r>'

const serve = async (body: string, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', zoom: 1, ...params })
}
const documentXml = async (v: Viewer) => new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([new Uint8Array((await v.save()).bytes)])))).text('word/document.xml')

/** the box of a text of the page (its first text node that holds it), px */
const box = (v: Viewer, text: string) =>
  v.page.evaluate((text) => {
    const w = document.createTreeWalker(document.querySelector('.de-page')!, NodeFilter.SHOW_TEXT)
    for (let n = w.nextNode(); n; n = w.nextNode()) {
      const i = n.nodeValue!.indexOf(text)
      if (i < 0) continue
      const r = document.createRange()
      r.setStart(n, i)
      r.setEnd(n, i + text.length)
      const b = r.getBoundingClientRect()
      return { x: b.left, r: b.right, y: b.top, b: b.bottom, w: b.width }
    }
  }, text).then((b) => b!)
/** the box of the guide text of the first ruby */
const guideBox = (v: Viewer) => v.page.evaluate(() => { const b = document.querySelector('.de-page rt')!.getBoundingClientRect(); return { x: b.left, r: b.right, y: b.top, b: b.bottom, w: b.width } })
const css = (v: Viewer, text: string, ...names: string[]) =>
  v.page.evaluate(([text, ...names]) => {
    const el = [...document.querySelectorAll('.de-page [data-o]')].find((e) => e.textContent === text)!
    return names.map((n) => getComputedStyle(el).getPropertyValue(n))
  }, [text, ...names])

test('underline color, box, raised text, marks and effects are drawn, and the text stands where it did (#326)', async () => {
  const words = (on: boolean) => p([['under', '<w:u w:val="single" w:color="FF0000"/>'], ['boxed', BOX], ['same', `${BOX}<w:i/>`], ['plain', ''], ['marks', '<w:em w:val="dot"/>'], ['shade', '<w:shadow/>']].map(([t, f]) => run(t, on ? f : f.includes('<w:i/>') ? '<w:i/>' : '')).join('') + run('up', on ? '<w:position w:val="12"/>' : ''))
  const v = await serve(words(true) + words(false))
  expect(await css(v, 'under', 'text-decoration-line', 'text-decoration-color')).toEqual(['underline', 'rgb(255, 0, 0)'])
  // (a mark at each letter, drawn by the style sheet: a browser's own make the line higher than Word has it)
  expect(await v.page.evaluate(() => [...document.querySelectorAll('.de-page .de-em')].map((el) => el.textContent! + getComputedStyle(el, '::before').content))).toEqual([...'marks'].map((c) => `${c}"•"`))
  expect((await css(v, 'shade', 'text-shadow'))[0]).not.toBe('none')
  // one box around the two runs that have it
  expect(await css(v, 'boxed', 'border-left-style', 'border-right-style', 'border-top-style')).toEqual(['solid', 'none', 'solid'])
  expect(await css(v, 'same', 'border-left-style', 'border-right-style', 'border-top-style')).toEqual(['none', 'solid', 'solid'])
  // nothing else of it moves the text beside it; raised text is 6 pt higher
  // (word by word: runs of one look are one span, so the plain paragraph has fewer of them)
  const at = await v.page.evaluate((words) => [...document.querySelectorAll('.de-page .de-p')].slice(0, 2).map((el) => words.map((word) => {
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
    // (letters with marks are texts of their own)
    let from = el.textContent!.indexOf(word)
    for (let n = w.nextNode(); n; n = w.nextNode()) {
      const size = n.nodeValue!.length
      if (from >= size) {
        from -= size
        continue
      }
      const r = document.createRange()
      r.setStart(n, from)
      r.setEnd(n, Math.min(size, from + word.length))
      const b = r.getBoundingClientRect()
      return [b.left, b.bottom]
    }
    return [NaN, NaN]
  })), ['under', 'boxed', 'same', 'plain', 'marks', 'shade', 'up'])
  const zoom = await v.page.evaluate(() => document.querySelector('.de-page')!.getBoundingClientRect().width / 816)
  // (but the box: 1 pt on each side)
  at[0].forEach(([x], i) => expect(Math.abs(x - at[1][i][0] - [0, 4 / 3, 4 / 3, 8 / 3, 8 / 3, 8 / 3, 8 / 3][i] * zoom)).toBeLessThan(1.5))
  expect((at[0][3][1] - at[0][6][1]) / zoom).toBeCloseTo(8, 0)
  expect(v.errors).toEqual([])
})

test('ruby: the guide text is over its base, the two are one object, and the file keeps them (#326)', async () => {
  const v = await serve(p(run('one ') + RUBY + run(' two')) + para('next'), { editable: true, onSave: true })
  const [base, guide] = [await box(v, 'BASE'), await guideBox(v)]
  expect(guide.b).toBeLessThanOrEqual(base.y + 0.5)
  expect(Math.abs((guide.x + guide.r) / 2 - (base.x + base.r) / 2)).toBeLessThan(1.5)
  expect(guide.w).toBeGreaterThan(15)
  // the end of the line, for the browser, is not that of the ruby (its own command: the End key does something else on a Mac)
  await v.selectText('one ', 'start')
  await v.page.evaluate(() => getSelection()!.modify('extend', 'forward', 'lineboundary'))
  await v.page.waitForTimeout(150)
  expect(await v.page.evaluate(() => getSelection()!.toString())).toBe('one BASE two')
  await v.selectText('one ', 'end')
  // (one step over it)
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.type('X')
  await v.page.waitForTimeout(200)
  const xml = await documentXml(v)
  expect(xml).toContain('<w:t>kana guide</w:t>')
  expect(xml.indexOf('X')).toBeGreaterThan(xml.indexOf('</w:ruby>'))
  await v.page.keyboard.press('Backspace')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForTimeout(200)
  expect(await v.page.locator('.de-page ruby').count()).toBe(0)
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(200)
  expect(await v.page.locator('.de-page rt').getAttribute('data-guide')).toBe('kana guide')
  expect(v.errors).toEqual([])
})

test('a line of an exact height keeps it, whatever is over or beside the letters in it (#326)', async () => {
  const looks = ['', '<w:position w:val="24"/>', BOX, '<w:em w:val="dot"/>', '<w:em w:val="underDot"/>']
  const exact = (runs: string) => `<w:p><w:pPr><w:spacing w:line="240" w:lineRule="exact"/></w:pPr>${run('text ')}${runs}</w:p>`
  const v = await serve([...looks.map((x) => exact(run('word', x))), exact(RUBY)].join(''))
  const lines = await v.page.evaluate(() => [...document.querySelectorAll('.de-page .de-p')].map((e) => Math.round(e.getBoundingClientRect().height)))
  expect(lines).toEqual(lines.map(() => lines[0]))
  // the guide text is over its base there too, and the letters with marks are on the line of the text before them
  const [base, guide] = [await box(v, 'BASE'), await guideBox(v)]
  expect(guide.b).toBeLessThanOrEqual(base.y + 6)
  const feet = await v.page.evaluate(() => [3, 4].map((i) => {
    const [a, b] = [...document.querySelectorAll('.de-page .de-p')[i].querySelectorAll('[data-o]')].map((e) => { const r = document.createRange(); let n: Node = e; while (n.firstChild) n = n.firstChild; r.selectNode(n); return r.getBoundingClientRect().bottom })
    return Math.abs(a - b)
  }))
  for (const d of feet) expect(d).toBeLessThan(1.5)
  expect(v.errors).toEqual([])
})

test('in a right-to-left paragraph a box over two runs is open between them, and tabs in one leave one box (#326)', async () => {
  const v = await serve(`<w:p><w:pPr><w:bidi/></w:pPr>${run('שלום', `${BOX}<w:rtl/>`)}${run('עולם', `${BOX}<w:rtl/><w:b/>`)}</w:p>` + `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="4000"/></w:tabs></w:pPr>${run('left\tright', BOX).replace('\t', '</w:t><w:tab/><w:t>')}</w:p>`)
  const edges = await v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].map((p) => [...p.querySelectorAll<HTMLElement>('[data-o]')].filter((e) => e.textContent).map((e) => { const s = getComputedStyle(e); return `${s.borderLeftStyle !== 'none' ? 'l' : ''}${s.borderRightStyle !== 'none' ? 'r' : ''}` })))
  // the first run stands at the right
  expect(edges[0]).toEqual(['r', 'l'])
  expect([edges[1][0], edges[1][edges[1].length - 1]]).toEqual(['l', 'r'])
  expect(edges[1].join('')).toBe('lr')
  expect(v.errors).toEqual([])
})

test('text of two scripts keeps its marks in a line of an exact height, and a guide text has the font of its script (#326)', async () => {
  const F = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="MS Mincho"/>'
  const v = await serve(`<w:p><w:pPr><w:spacing w:line="400" w:lineRule="exact"/></w:pPr>${run('ab\u6f22\u5b57 cd', `${F}<w:em w:val="dot"/>`)}</w:p>` + p(RUBY.replace('<w:r>', `<w:r><w:rPr>${F}</w:rPr>`).replace('kana guide', '\u304b\u3093\u3058')))
  const seen = await v.page.evaluate(() => {
    const marks = [...document.querySelectorAll('.de-page .de-em')]
    return [marks.map((e) => e.textContent).join(''), getComputedStyle(marks[2]).fontFamily.split(',')[0], getComputedStyle(document.querySelector('.de-page rt')!).fontFamily.split(',')[0]]
  })
  expect(seen).toEqual(['ab\u6f22\u5b57cd', '"MS Mincho"', '"MS Mincho"'])
  expect(v.errors).toEqual([])
})

test('raised text of a ruby has its guide over it, on screen as far as over other text (#326)', async () => {
  const v = await serve(p(run('a ') + RUBY) + p(run('a ') + RUBY.replaceAll('<w:r>', '<w:r><w:rPr><w:position w:val="12"/></w:rPr>') + run(' b ') + RUBY))
  const gaps = await v.page.evaluate(() => [...document.querySelectorAll('.de-page ruby')].map((e) => {
    const r = document.createRange()
    r.selectNode(document.createTreeWalker(e, NodeFilter.SHOW_TEXT).nextNode()!)
    return r.getBoundingClientRect().top - e.querySelector('rt')!.getBoundingClientRect().bottom
  }))
  for (const gap of gaps) expect(Math.abs(gap)).toBeLessThan(1)
  expect(v.errors).toEqual([])
})

test('copied or dragged text has the base of a ruby, not the guide over it (#326)', async () => {
  const cell = (runs: string) => `<w:tc><w:p>${runs}</w:p></w:tc>`
  const v = await serve(p(run('a ') + RUBY + run(' b')) + para('end') + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(run('left ') + RUBY)}${cell(run('right'))}</w:tr></w:tbl><w:p/>`, { editable: true, onSave: true })
  await v.page.context().grantPermissions(['clipboard-read', 'clipboard-write'])
  const select = async (from: string, to: string) => {
    await v.page.evaluate(([from, to]) => {
      const root = document.querySelector<HTMLElement>('.de-pages')!
      const at = (text: string) => { const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT); let n = w.nextNode(); while (n && n.nodeValue !== text) n = w.nextNode(); return n! }
      root.focus()
      const [r, end] = [document.createRange(), at(to)]
      r.setStart(at(from), 0)
      r.setEnd(end, end.nodeValue!.length)
      getSelection()!.removeAllRanges()
      getSelection()!.addRange(r)
    }, [from, to])
    await v.page.waitForTimeout(150)
  }
  const copied = async () => {
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.waitForTimeout(150)
    return v.page.evaluate(async () => {
      const [it] = await navigator.clipboard.read()
      const read = async (type: string) => (await it.getType(type)).text()
      return [await read('text/plain'), new DOMParser().parseFromString(await read('text/html'), 'text/html').body.textContent!.replace(/\n/g, '')]
    })
  }
  await select('a ', ' b')
  expect(await copied()).toEqual(['a BASE b', 'a BASE b'])
  await v.page.evaluate(() => document.addEventListener('dragstart', (e) => ((window as unknown as { dragged: string }).dragged = e.dataTransfer!.getData('text/plain')), { once: true }))
  const from = await box(v, 'BASE')
  await v.page.mouse.move((from.x + from.r) / 2, (from.y + from.b) / 2)
  await v.page.mouse.down()
  // (on a Mac a drag begins when the button has been held for a moment)
  await v.page.waitForTimeout(300)
  await v.page.mouse.move(from.x + 60, from.y + 40, { steps: 5 })
  expect(await v.page.evaluate(() => (window as unknown as { dragged?: string }).dragged)).toBe('a BASE b')
  await v.page.keyboard.press('Escape')
  await v.page.mouse.up()
  await v.selectText('end', 'end')
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForTimeout(300)
  expect(await v.page.locator('.de-page .de-p').nth(1).innerText()).toBe('enda BASE b')
  // (in the same document it is the ruby there was, guide and all, in the file too)
  expect(await v.page.locator('.de-page .de-p').nth(1).locator('rt').getAttribute('data-guide')).toBe('kana guide')
  expect((await documentXml(v)).split('<w:t>kana guide</w:t>')).toHaveLength(4)
  await select('left ', 'right')
  expect(await copied()).toEqual(['left BASE\tright', 'left BASEright'])
  expect(v.errors).toEqual([])
})

test('a line under and a line through the text are both drawn, and lines break where they do in plain text (#326)', async () => {
  const BOTH = '<w:u w:val="single" w:color="FF0000"/><w:strike/>'
  const EM = '<w:em w:val="dot"/>'
  const words = (f: string, bold = '<w:b/>') => run('alpha beta Hel', f) + run('lo', f + bold) + run(' gamma-delta ', f) + run('漢字、漢字', f) + run(` ${'long'.repeat(30)} end`, f)
  const at = (runs: string, exact: boolean, right: number) => `<w:p><w:pPr><w:keepLines/>${exact ? '<w:spacing w:line="300" w:lineRule="exact"/>' : ''}<w:ind w:right="${right}"/></w:pPr>${runs}</w:p>`
  const rights = Array.from({ length: 14 }, (_, i) => 5200 + i * 130)
  for (const [f, exact] of [[BOTH, false], [BOTH + EM, true], [EM, true]] as const) {
    const v = await serve(rights.flatMap((right) => [at(words(''), exact, right), at(words(f), exact, right)]).join(''))
    await v.page.setViewportSize({ width: 1200, height: 7000 })
    await v.page.waitForFunction((n) => document.querySelectorAll('.de-page .de-p').length >= n, rights.length * 2)
    /** the text of each line of each paragraph */
    const lines = await v.page.evaluate(() => [...document.querySelectorAll('.de-page .de-p')].map((p) => {
      const out: [number, string][] = []
      const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      for (let n = w.nextNode(); n; n = w.nextNode()) for (let i = 0; i < n.nodeValue!.length; i++) {
        const r = document.createRange()
        r.setStart(n, i)
        r.setEnd(n, i + 1)
        const y = r.getBoundingClientRect().bottom
        if (/\s/.test(n.nodeValue![i])) continue
        if (!out.length || y - out[out.length - 1][0] > 8) out.push([y, ''])
        out[out.length - 1][1] += n.nodeValue![i]
      }
      return out.map((l) => l[1])
    }))
    expect(lines.length).toBe(rights.length * 2)
    rights.forEach((right, i) => expect([right, ...lines[i * 2 + 1]]).toEqual([right, ...lines[i * 2]]))
    if (f === EM) continue
    // both lines are on elements the text is in, with nothing between that keeps a line out
    const drawn = await v.page.evaluate(() => [...document.querySelectorAll('.de-page [data-o]')].filter((e) => getComputedStyle(e).textDecorationLine === 'underline').slice(0, 400).map((e) => {
      let n: Node = e
      while (n.firstChild) n = n.firstChild
      const lines: string[] = []
      for (let x = n.parentElement!; ; x = x.parentElement!) {
        const s = getComputedStyle(x)
        if (s.display !== 'inline') lines.push(s.display)
        if (s.textDecorationLine !== 'none') lines.push(`${s.textDecorationLine} ${s.textDecorationColor}`)
        if (x === e) return lines.join(', ')
      }
    }))
    expect([...new Set(drawn)]).toEqual(['line-through rgb(0, 0, 0), underline rgb(255, 0, 0)'])
    expect(v.errors).toEqual([])
  }
})

test('a long paragraph with such text goes on on the next page as any other (#326)', async () => {
  const words = (f: string) => Array.from({ length: 80 }, (_, i) => run(`word${i} and some more words `, i % 2 ? '' : f)).join('')
  const first = async (f: string) => {
    const v = await serve(para('above').repeat(30) + p(words(f)) + para('below'))
    await v.page.setViewportSize({ width: 1200, height: 3000 })
    await v.page.waitForFunction(() => document.querySelectorAll('.de-page').length >= 2)
    return v.page.evaluate(() => document.querySelector('.de-page')!.textContent!.trim().slice(-60))
  }
  const plain = await first('')
  // (cut at the end of a line: after a whole word)
  expect(plain).toMatch(/(word\d+|and|some|more|words)$/)
  expect(await first('<w:u w:val="single" w:color="FF0000"/><w:strike/>')).toBe(plain)
})

test('in a cell with turned text the box has its four sides, and marks and guide text stand over the letters (#326)', async () => {
  const cell = (turn: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:textDirection w:val="${turn}"/></w:tcPr><w:p>${run('x ')}${run('boxed', BOX)}${run(' dots', '<w:em w:val="dot"/>')}${RUBY}</w:p></w:tc>`
  const v = await serve(`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell('btLr')}${cell('tbRl')}</w:tr></w:tbl><w:p/>`)
  const seen = await v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page td')].map((td) => {
    const of = (t: string) => [...td.querySelectorAll<HTMLElement>('[data-o]')].find((e) => e.textContent!.includes(t))!
    const box = getComputedStyle(of('boxed'))
    const [base, guide] = [of('BASE').querySelector('ruby')!.getBoundingClientRect(), of('BASE').querySelector('rt')!.getBoundingClientRect()]
    // (where the mark of a letter begins beside it, from its left)
    const mark = getComputedStyle(of('dots').querySelector('.de-em')!, '::before')
    const at = { left: parseFloat(mark.left) }
    return { sides: [box.borderTopStyle, box.borderRightStyle, box.borderBottomStyle, box.borderLeftStyle], marks: at.left > 0 ? 'right' : 'left', guide: guide.x < base.x ? 'left' : 'right' }
  }))
  const sides = ['solid', 'solid', 'solid', 'solid']
  expect(seen.map((x) => x.sides)).toEqual([sides, sides])
  // (upwards the top of the letters is at the left, downwards at the right)
  expect(seen.map((x) => [x.guide, x.marks])).toEqual([['left', 'left'], ['right', 'right']])
  expect(v.errors).toEqual([])
})
