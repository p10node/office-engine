/** Text at a right, centre or decimal tab stop past the edge of its paragraph stays on its line (#768) */
import { expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, item, listParts, para, table, type DocxParts } from '../test/docx-builder'
import { buildFont } from '../test/font-tables'
import { docxParas, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (body: string, parts: DocxParts = {}, params = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', onSave: true, ...params }, { viewport: { width: 1400, height: 1000 } })
}
const stops = (...t: [string, number][]) => `<w:tabs>${t.map(([a, pos]) => `<w:tab w:val="${a}" w:pos="${pos * 20}" w:leader="dot"/>`).join('')}</w:tabs>`
const tabbed = (pPr: string, ...parts: string[]) => `<w:p><w:pPr>${pPr}</w:pPr><w:r>${parts.map((t, i) => `${i ? '<w:tab/>' : ''}<w:t xml:space="preserve">${t}</w:t>`).join('')}</w:r></w:p>`
const indR = (pt: number) => `<w:ind w:right="${pt * 20}"/>`

/** each paragraph (`sel`): how many lines it has, and where each piece between its tabs ends (pt from its left edge) */
const read = (v: Viewer, sel = '.de-page .de-p') =>
  v.page.evaluate((sel) =>
    [...document.querySelectorAll<HTMLElement>(sel)].map((p) => {
      const pr = p.getBoundingClientRect()
      const k = (pr.width / p.offsetWidth) * (96 / 72)
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      const r = document.createRange()
      const tops = new Set<number>()
      const ends: number[] = []
      for (let n = walker.nextNode(); n; n = walker.nextNode()) {
        if (n.textContent === '\t' || !n.textContent!.trim()) continue
        r.selectNodeContents(n)
        const rects = [...r.getClientRects()].filter((x) => x.width)
        for (const x of rects) tops.add(Math.round(x.top))
        ends.push(Math.round((rects[rects.length - 1].right - pr.left) / k))
      }
      return { lines: tops.size, high: Math.round(p.offsetHeight / parseFloat(getComputedStyle(p).lineHeight)), ends }
    }), sel)

test('the page number stays on its line and ends at the stop, past the indent and in the margin (#768)', async () => {
  const right = (pos: number, pt = 0, ...parts: string[]) => tabbed(stops(['right', pos]) + indR(pt), ...(parts.length ? parts : ['Chapter 1', '15']))
  const long = 'Words of a title that is longer than one line '.repeat(3).trim()
  const v = await open([right(468), right(468, 36), right(470), right(500), right(468, 36, 'Chapter', 'page 15'), right(468, 72, long, '15')].join(''))
  const got = await read(v)
  expect(got.slice(0, 5).map((x) => [x.lines, x.high, x.ends.at(-1)])).toEqual([[1, 1, 468], [1, 1, 468], [1, 1, 470], [1, 1, 500], [1, 1, 468]])
  // (the title of several lines still ends at the indent; the number stands beside its last line)
  expect(got[5].lines).toBe(got[5].high)
  expect(got[5].ends.at(-1)).toBe(468)
  const widest = await v.page.evaluate(() => {
    const p = [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].at(-1)!
    const r = document.createRange()
    r.selectNodeContents(p.querySelector('[data-o]')!.firstChild!)
    const pr = p.getBoundingClientRect()
    return Math.max(...[...r.getClientRects()].map((x) => ((x.right - pr.left) / pr.width) * 468))
  })
  expect(widest).toBeLessThanOrEqual(396.5)
  expect(v.errors).toEqual([])
})

test('centre and decimal stops, several stops, a line break after them; in runs of their own (#768)', async () => {
  const two = `<w:p><w:pPr>${stops(['right', 440], ['right', 490])}${indR(36)}</w:pPr><w:r><w:t>a</w:t><w:tab/><w:t>one</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t><w:tab/><w:t>two</w:t></w:r></w:p>`
  const v = await open(
    tabbed(stops(['center', 440]) + indR(36), 'a', 'wwwwww') +
      tabbed(stops(['decimal', 440]) + indR(36), 'a', '1.25') +
      two +
      tabbed(stops(['right', 468]) + indR(36), 'a', '15').replace('</w:r></w:p>', '<w:br/><w:t>next line</w:t></w:r></w:p>') +
      para('end'),
  )
  const got = await read(v)
  expect(got.map((x) => x.lines)).toEqual([1, 1, 1, 2, 1])
  expect(got[0].ends[1]).toBeGreaterThan(445)
  expect(got[1].ends[1]).toBeGreaterThan(445)
  expect(got[2].ends.slice(-3)).toEqual([expect.any(Number), 440, 490])
  expect(got[3].ends[1]).toBe(468)
  expect(got[3].ends[2]).toBeLessThan(100)
  expect(v.errors).toEqual([])
})

test('as before in a table cell, beside a text column, off the page, and where the text has no room (#768)', async () => {
  const at = (pos: number, pt = 0) => tabbed(stops(['right', pos]) + indR(pt), 'a', '15')
  const cell = (p: string) => table([['x']], { widths: [4000] }).replace(para('x'), p)
  const cols = { sectPr: '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="2" w:space="720"/>' }
  let v = await open(cell(at(230)) + at(600) + cell(at(180, 36)))
  expect((await read(v)).map((x) => x.lines)).toEqual([2, 2, 1])
  v = await open(at(230) + at(200, 36), cols)
  expect((await read(v)).map((x) => x.lines)).toEqual([2, 1])
  expect(v.errors).toEqual([])
})

test('editing: typing before and after the tab, the indent taken away, undo; the file keeps its text (#768)', async () => {
  const v = await open(tabbed(stops(['right', 468]) + indR(36), 'Chapter', '15') + para('after'), {}, { editable: true })
  await v.selectText('Chapter', 'end')
  await v.page.keyboard.type(' one')
  await v.selectText('15', 'end')
  await v.page.keyboard.type('6')
  await v.page.waitForTimeout(300)
  let [first] = await read(v)
  expect([first.lines, first.ends.at(-1)]).toEqual([1, 468])
  expect(await v.page.evaluate(() => document.querySelector('.de-page .de-p')!.textContent)).toBe('Chapter one\t156')
  // the caret stands behind the number, where it is seen
  const caret = await v.page.evaluate(() => {
    const s = getSelection()!
    return { text: s.anchorNode!.textContent, at: s.anchorOffset }
  })
  expect(caret).toEqual({ text: '156', at: 3 })
  // the tab taken out: nothing stays moved
  await v.selectText('156', 'start')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForTimeout(300)
  ;[first] = await read(v)
  expect(first.ends.at(-1)).toBeLessThan(120)
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(300)
  ;[first] = await read(v)
  expect([first.lines, first.ends.at(-1)]).toEqual([1, 468])
  const blocks = await docxParas((await v.save()).bytes)
  expect(blocks.map((p) => p.runs.map((x) => ('text' in x ? x.text : '')).join(''))).toEqual(['Chapter one\t156', 'after'])
  expect(v.errors).toEqual([])
})

const inRuns = (pPr: string, text: string) =>
  `<w:p><w:pPr>${pPr}</w:pPr><w:r>${text.split(/([\t\n])/).filter(Boolean).map((t) => (t === '\t' ? '<w:tab/>' : t === '\n' ? '<w:br/>' : `<w:t xml:space="preserve">${t}</w:t>`)).join('')}</w:r></w:p>`
/** the lines of each paragraph: its texts and tabs ('~') with where they start and end, pt from the paragraph's left edge */
const lines = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].map((p) => {
      const pr = p.getBoundingClientRect()
      const k = (pr.width / p.offsetWidth) * (96 / 72)
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      const r = document.createRange()
      const out: { y: number; at: [string, number, number][] }[] = []
      for (let n = walker.nextNode(); n; n = walker.nextNode()) {
        const tab = n.textContent === '\t'
        const text = n.textContent!.trim()
        if (!tab && !text) continue
        r.selectNodeContents(n)
        const rects = tab ? [n.parentElement!.getBoundingClientRect()] : [...r.getClientRects()].filter((x) => x.width)
        for (const x of rects) {
          const y = (x.top + x.bottom) / 2
          let line = out.find((l) => Math.abs(l.y - y) < x.height / 2)
          if (!line) out.push((line = { y, at: [] }))
          line.at.push([tab ? '~' : text, (x.left - pr.left) / k, (x.right - pr.left) / k])
        }
      }
      return out.map((l) => l.at)
    }),
  )
type At = [string, number, number]
const near = (a: number, b: number, by = 1) => Math.abs(a - b) <= by || a

test('a tab on the line after such text goes by its own line: after a line break, and where the text wraps (#768)', async () => {
  const v = await open(
    inRuns(stops(['right', 500]), 'Chapter one\t15\nTwo\t16') +
      inRuns(stops(['left', 100], ['right', 500]), `${'a'.repeat(30)}\t15\nbb\tcd`) +
      inRuns(stops(['right', 500]), `One\t15\t${'words of a title that goes on '.repeat(4)}\tx`),
  )
  const [two, left, wrap] = await lines(v)
  // the dots begin where the text before them ends
  const [text, tab, num] = two[1] as At[]
  expect([text[0], near(tab[1], text[2]), near(num[2], 500)]).toEqual(['Two', true, true])
  expect(near(left[0].at(-1)![2], 500)).toBe(true)
  expect(left[1].map((x) => x[0])).toEqual(['bb', '~', 'cd'])
  expect(near(left[1][2][1], 100)).toBe(true)
  // (the title goes on over the lines after the first, each from the margin)
  expect(wrap[0].filter((x) => x[0] !== '~').map((x) => x[0])).toEqual(['One', '15'])
  expect(near(wrap[1][0][1], 0)).toBe(true)
  expect(near(wrap.at(-1)!.at(-1)![2], 500)).toBe(true)
  expect(v.errors).toEqual([])
})

test('centred, right-aligned and justified paragraphs: the number stands at the stop, the text at the margin (#768)', async () => {
  const jc = (a: string) => stops(['right', 468]) + indR(36) + `<w:jc w:val="${a}"/>`
  const title = 'words of a long title that goes on '.repeat(3).trim()
  const v = await open(['center', 'right', 'both'].map((a) => inRuns(jc(a), 'Chapter\t15') + inRuns(jc(a), `${title}\t15`)).join('') + inRuns(stops(['right', 300]) + '<w:jc w:val="center"/>', 'Chapter\t15'))
  const got = await lines(v)
  for (let k = 0; k < 3; k++) {
    const [one, two] = [got[2 * k], got[2 * k + 1]]
    expect([k, one.length, near(one[0][0][1], 0), near(one[0].at(-1)![2], 468)]).toEqual([k, 1, true, true])
    expect([k, near(two.at(-1)![0][1], 0), near(two.at(-1)!.at(-1)![2], 468)]).toEqual([k, true, true])
  }
  // (a line inside the edge is as wide as its stop, and centred as a whole, as in the PDF)
  const [line] = got[6]
  expect([near(line[0][1], 84), near(line.at(-1)![2], 384)]).toEqual([true, true])
  expect(v.errors).toEqual([])
})

test('a tab after such text that has no room ends the line; what follows it starts the next one (#768)', async () => {
  const v = await open(inRuns(stops(['center', 490], ['right', 500]) + indR(36), 'a\tbb\tc') + inRuns(stops(['right', 468]) + indR(36), 'a\tbb\tc'))
  for (const got of await lines(v)) {
    expect(got.map((l) => l.filter((x) => x[0] !== '~').map((x) => x[0]))).toEqual([['a', 'bb'], ['c']])
    expect(near(got[1].at(-1)![1], 0)).toBe(true)
  }
  expect(v.errors).toEqual([])
})

test('a link over the text, the tab and the number is one link (#768)', async () => {
  const link = (attr: string) => `<w:p><w:pPr>${stops(['right', 468])}${indR(36)}</w:pPr><w:hyperlink ${attr}><w:r><w:t>Chapter 1</w:t><w:tab/><w:t>15</w:t></w:r></w:hyperlink></w:p>`
  const v = await open(link('w:anchor="there"') + `<w:p><w:bookmarkStart w:id="1" w:name="there"/><w:r><w:t>there</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`)
  expect(await v.page.evaluate(() => [...document.querySelectorAll('.de-page a[data-anchor]')].map((a) => a.textContent))).toEqual(['Chapter 1\t15'])
  expect((await read(v))[0]).toMatchObject({ lines: 1 })
  expect((await read(v))[0].ends.at(-1)).toBe(468)
  expect(v.errors).toEqual([])
})

test('the lines of long contents are laid out together, not each by itself (#768)', async () => {
  const v = await viewer({ onSave: true }, { wait: false, viewport: { width: 1400, height: 1000 } })
  const b64 = Buffer.from(await (await bareDocx(Array.from({ length: 300 }, (_, i) => inRuns(stops(['right', 468]) + indR(36), `Chapter ${i + 1}\t${i + 1}`)).join(''))).arrayBuffer()).toString('base64')
  const cdp = await v.page.context().newCDPSession(v.page)
  await cdp.send('Performance.enable')
  const count = async () => (await cdp.send('Performance.getMetrics')).metrics.find((m) => m.name === 'LayoutCount')!.value
  const was = await count()
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'case.docx' }), b64)
  await v.ready('docx')
  // (one by one it is three for each of the 300)
  expect((await count()) - was).toBeLessThan(300)
  expect(v.errors).toEqual([])
})

test('text that ends at the edge stays on its line on any paper, at any zoom: a paragraph is not a whole number of pixels wide (#184)', async () => {
  const abs = (a: string, to = 'margin') => `<w:r><w:ptab w:relativeTo="${to}" w:alignment="${a}" w:leader="none"/></w:r>`
  const t = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`
  const three = (pPr = '', to?: string, words = ['Left', 'Center', 'Page 1']) => `<w:p><w:pPr>${pPr}</w:pPr>${t(words[0])}${abs('center', to)}${t(words[1])}${abs('right', to)}${t(words[2])}</w:p>`
  const cell = (w: number, p: string) => table([['x']], { widths: [w] }).replace(para('x'), p)
  const border = `<w:pBdr>${['left', 'right'].map((s) => `<w:${s} w:val="single" w:sz="6" w:space="4"/>`).join('')}</w:pBdr>`
  const v = await viewer({ onSave: true }, { wait: false, viewport: { width: 1600, height: 1000 } })
  for (const [wide, high, l, r, zoom, cols] of [[11906, 16838, 1440, 1440, 1], [11906, 16838, 1417, 1134, 1.1], [8391, 11906, 1000, 1001, 1.25], [16838, 11906, 1440, 1440, 0.9], [12240, 15840, 1440, 1440, 1.5], [11906, 16838, 1440, 1440, 1, 2]]) {
    const w = (wide - l - r - (cols ? 720 : 0)) / (cols ?? 1)
    const at = (pPr: string, past = 0, words = ['Left', 'Center', 'Right']) => tabbed(`<w:tabs><w:tab w:val="center" w:pos="${Math.round(w / 2)}"/><w:tab w:val="right" w:pos="${Math.round(w) + past}"/></w:tabs>${pPr}`, ...words)
    const hebrew = ['שלום', 'דוח', 'עמוד']
    const cases: Record<string, string> = {
      plain: three(), indented: three('<w:ind w:left="300" w:right="333"/>'), 'between the indents': three('<w:ind w:left="300" w:right="133"/>', 'indent'), 'indents below zero': three('<w:ind w:left="-333" w:right="-411"/>', 'indent'),
      bordered: three(border), 'bordered, between the indents': three(`${border}<w:ind w:left="100" w:right="101"/>`, 'indent'), stops: at(''), 'stops past the indent': at('<w:ind w:right="333"/>'), 'stops, justified': at('<w:jc w:val="both"/>'),
      'right to left': three('<w:bidi/>', 'margin', hebrew), 'right to left, Latin': three('<w:bidi/>'), 'right to left, stops': at('<w:bidi/>', 0, hebrew), 'right to left, a stop a hair past the edge': at('<w:bidi/>', 2, hebrew), 'left to right, Hebrew': three('', 'margin', hebrew),
      'in a cell': cell(3503, three()), 'in a cell, right to left': cell(3503, three('<w:bidi/>')),
    }
    const doc = await bareDocx(Object.values(cases).join(para('')), { sectPr: `<w:pgSz w:w="${wide}" w:h="${high}"/><w:pgMar w:top="720" w:right="${r}" w:bottom="720" w:left="${l}" w:header="720" w:footer="720" w:gutter="0"/>${cols ? `<w:cols w:num="${cols}" w:space="720"/>` : ''}` })
    await v.page.evaluate(([b, zoom]) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b as string), (c) => c.charCodeAt(0))]), name: 'case.docx', zoom: zoom as number }), [Buffer.from(await doc.arrayBuffer()).toString('base64'), zoom] as const)
    await v.ready('docx')
    await v.page.waitForTimeout(300)
    const got = await v.page.evaluate(() =>
      [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].filter((p) => p.querySelector('.de-tabchar')).map((p) => {
        const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        const r = document.createRange()
        const boxes: DOMRect[] = []
        for (let n = walker.nextNode(); n; n = walker.nextNode()) if (n.textContent!.trim()) r.selectNodeContents(n), boxes.push(r.getBoundingClientRect())
        const [a, b, c] = boxes.map((x) => (x.left + x.right) / 2)
        return `${new Set(boxes.map((x) => Math.round(x.top))).size} ${a < b && b < c ? 'to the right' : a > b && b > c ? 'to the left' : 'mixed'}`
      }))
    expect([wide, zoom, cols, Object.fromEntries(Object.keys(cases).map((k, i) => [k, got[i]]))]).toEqual([wide, zoom, cols, Object.fromEntries(Object.keys(cases).map((k) => [k, `1 to the ${/right to left/.test(k) ? 'left' : 'right'}`]))])
  }
  expect(v.errors).toEqual([])
}, 60_000)

test('a tab that has no room begins the next line, and the text before it stays whole (#1619)', async () => {
  const words = 'words of a text '.repeat(6) + 'longer'
  const v = await open(
    inRuns(stops(['center', 234], ['right', 468]), 'Annual report\tDraft\t31 December 2026\t') +
      inRuns(stops(['center', 234], ['right', 468]), 'Annual report\tDraft\t31 December 2026\tnext') +
      inRuns('<w:ind w:left="240" w:right="200"/>', `${words}\tnext\tand`) +
      inRuns('<w:ind w:left="720" w:hanging="720" w:right="200"/>', `${words}s\tnext`) +
      inRuns('<w:ind w:left="240" w:right="200"/><w:jc w:val="both"/>', `${words}\t\tnext`) +
      inRuns(stops(['left', 500]), `${words}\tnext`) +
      inRuns(stops(['right', 500]), 'Annual report\t') +
      inRuns(stops(['right', 500]), `${words}\t`),
    {},
    { editable: true },
  )
  const check = async () => {
    const [bare, header, text, hang, two, none, ...empty] = (await lines(v)).map((p) => p.map((l) => l.filter((x) => x[0] !== '~')) as At[][])
    const said = (p: At[][]) => p.map((l) => l.map((x) => x[0]))
    expect(said(bare)[0]).toEqual(['Annual report', 'Draft', '31 December 2026'])
    expect(near(bare[0][2][2], 468)).toBe(true)
    expect(said(header)).toEqual([['Annual report', 'Draft', '31 December 2026'], ['next']])
    expect(near((header[1][0][1] + header[1][0][2]) / 2, 234)).toBe(true)
    expect(said(text)).toEqual([[words], ['next', 'and']])
    expect([near(text[1][0][1], 36), near(text[1][1][1], 72)]).toEqual([true, true])
    expect(said(hang)).toEqual([[words + 's'], ['next']])
    expect(near(hang[1][0][1], 72)).toBe(true)
    expect(said(two)).toEqual([[words], ['next']])
    expect(near(two[1][0][1], 72)).toBe(true)
    // (a stop past the edge has no room on the next line either)
    expect(said(none)).toEqual([[words], ['next']])
    // (a tab with nothing behind it takes no word along)
    expect(empty.map(said)).toEqual([[['Annual report']], [[words]]])
  }
  await check()
  // typed before the tab and taken back, it is laid out anew
  await v.selectText('31 December 2026', 'end')
  await v.page.keyboard.type(' and more')
  await v.page.waitForTimeout(300)
  expect((await lines(v))[0].slice(0, 1).map((l) => l.filter((x) => x[0] !== '~').map((x) => x[0]))).toEqual([['Annual report', 'Draft', '31 December 2026 and more']])
  for (let i = 0; i < 9; i++) await v.page.keyboard.press('Backspace')
  await v.page.waitForTimeout(300)
  await check()
  expect(v.errors).toEqual([])
})

test('a small tab behind large text, and a large one behind small text, stay on their line (#1619)', async () => {
  const run = (sz: number, s: string) => `<w:r><w:rPr><w:sz w:val="${sz}"/></w:rPr>${s}</w:r>`
  const p = (text: number, tab: number) => `<w:p><w:pPr>${stops(['left', 200])}</w:pPr>${run(text, '<w:t>Title</w:t>')}${run(tab, '<w:tab/>')}${run(text, '<w:t>next</w:t>')}</w:p>`
  const v = await open(p(48, 8) + p(8, 48) + p(72, 2))
  expect((await read(v)).map((x) => [x.lines, x.ends.length])).toEqual(Array(3).fill([1, 2]))
  expect(await v.page.locator('.de-tabchar[data-turn]').count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('a tab in another size that begins the next line leaves the line before it as high as its text, as in the PDF (#1619)', async () => {
  const sized = (sz: number, s: string) => `<w:r><w:rPr><w:sz w:val="${sz * 2}"/></w:rPr>${s}</w:r>`
  const t = (s: string) => `<w:t xml:space="preserve">${s}</w:t>`
  const link = (s: string) => `<w:hyperlink w:anchor="there">${s}</w:hyperlink>`
  const words = (n: number) => sized(8, t('words of a text '.repeat(6).slice(0, n)))
  const SIZES = [8, 11, 28, 5]
  // (behind the tab: nothing, text in a run of its own, the same behind a link of the tab alone, more tabs; before it: a tab on the line)
  const cases = SIZES.flatMap((sz) => {
    const tab = sized(sz, '<w:tab/>')
    const next = sized(8, t('next'))
    return [...[tab, tab + next, link(tab) + next, tab + tab + next].map((x) => words(93) + x), words(77) + sized(8, `<w:tab/>${t('bbbbbbbb')}`) + tab + next]
  })
  const FONT = buildFont({ family: 'Courier New', advances: Array(96).fill(600), chars: Array.from({ length: 95 }, (_, i) => [0x20 + i, i + 1]), hhea: [930, -240, 0], win: [930, 240], typo: [930, -240, 0] })
  const v = await viewer({ onSave: true, fonts: JSON.stringify([{ family: 'Courier New', src: 'gen/case.ttf' }]) }, {
    wait: false,
    viewport: { width: 1400, height: 2400 },
    setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: Buffer.from(FONT), contentType: 'application/octet-stream' })),
  })
  /** of each case, px from the text before the paragraph: to its first line, and to the text behind it */
  const heights = (ts: [string, number][]) => {
    const out: [number, number][] = []
    for (let i = 1, from = ts[0][1]; i < ts.length; i++) {
      if (ts[i][0].startsWith('words')) out.push([ts[i][1] - from, 0])
      if (ts[i][0] === 'after') out[out.length - 1][1] = -from + (from = ts[i][1])
    }
    return out
  }
  for (const spacing of ['', '<w:spacing w:line="360" w:lineRule="auto"/>', '<w:spacing w:line="280" w:lineRule="exact"/>', '<w:spacing w:line="280" w:lineRule="atLeast"/>']) {
    const after = `<w:p>${sized(8, t('after'))}</w:p>`
    const blob = await bareDocx(after + cases.map((runs) => `<w:p><w:pPr>${stops(['left', 200], ['left', 400])}${spacing}${indR(6)}</w:pPr>${runs}</w:p>${after}`).join(''), {
      rPrDefault: '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/><w:sz w:val="16"/>',
      sectPr: '<w:pgSz w:w="12240" w:h="31680"/><w:pgMar w:top="720" w:right="1440" w:bottom="720" w:left="1440" w:header="300" w:footer="300" w:gutter="0"/>',
    })
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
    const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
    const [page] = await docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Courier New', src: FONT }]), part: async () => null })
    const pdf = heights(page.items.flatMap((i): [string, number][] => (i.t === 'text' ? [[i.text.trim(), i.y]] : [])))
    await v.page.evaluate((b) => (window as any).__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'case.docx' }), Buffer.from(await blob.arrayBuffer()).toString('base64'))
    await v.ready('docx')
    await v.page.waitForTimeout(300)
    const shown = heights(
      await v.page.evaluate(() => {
        const page = document.querySelector('.de-page')!
        const walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT)
        const r = document.createRange()
        const out: [string, number][] = []
        for (let n = walker.nextNode(); n; n = walker.nextNode()) {
          if (!n.textContent!.trim() || !n.parentElement!.closest('.de-p')) continue
          r.selectNodeContents(n)
          out.push([n.textContent!.trim(), (r.getClientRects()[0].top * 816) / page.getBoundingClientRect().width])
        }
        return out
      }),
    )
    expect([pdf.length, shown.length]).toEqual([cases.length, cases.length])
    const wrong = cases.flatMap((_, i) => {
      const [[line, all], [asked, total]] = [shown[i], pdf[i]]
      // (lines of an exact height: their text stands in the middle of them by its sizes. Of a least height: small type in the middle of it)
      const same = (spacing.includes('exact') || Math.abs(line - shown[0][0]) < 0.3) && Math.abs(asked - pdf[0][0]) < 0.3
      return same && (spacing.includes('atLeast') || Math.abs(all - total) < 1.5) ? [] : [[spacing, SIZES[Math.floor(i / 5)], i % 5, line, all, asked, total].join(' ')]
    })
    expect(wrong).toEqual([])
  }
  expect(v.errors).toEqual([])
})

/** a stop every half inch, up to the edge: as the default ones, but set */
const EVERY = stops(...Array.from({ length: 13 }, (_, i): [string, number] => ['left', 36 * (i + 1)])).replaceAll(' w:leader="dot"', '')

test('a tab goes to the stop right behind its text, also where less room than a space is left (#1619)', async () => {
  // (in Courier the space, the gap and the tab itself are pieces of their own for the browser)
  const v = await open(Array.from({ length: 30 }, (_, i) => inRuns(EVERY, `${'i'.repeat(i + 1)}\tnext`) + inRuns(`${EVERY}<w:jc w:val="both"/>`, `Word ${'i'.repeat(i + 1)}\tnext`)).join(''), { rPrDefault: '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:sz w:val="22"/>' })
  const wrong = (await lines(v)).flatMap((p) => {
    const [text, next] = p[0].filter((x) => x[0] !== '~') as At[]
    const stop = (Math.floor((text[2] + 0.5) / 36) + 1) * 36
    return p.length === 1 && near(next[1], stop) === true ? [] : [[text, next, stop]]
  })
  expect(wrong).toEqual([])
  expect(v.errors).toEqual([])
})

test('a stop at the end of the line with less room before it than a space: the tab ends its line (#1619)', async () => {
  const words = 'words of a text '.repeat(6)
  const v = await open(['', 'a', '.', 'm'].flatMap((x) => Array.from({ length: 8 }, (_, i) => inRuns(EVERY, `${words}${x}${'i'.repeat(i + 10)}\tnext`))).join(''))
  let close = 0
  const wrong = (await lines(v)).flatMap((p) => {
    const at = p.map((l) => l.filter((x) => x[0] !== '~')) as At[][]
    const end = at[0].at(-1)![2]
    if (at[0].length > 1 || end <= 432) return []
    if (end > 465.5 && end < 467.4) close++
    // (the last stop is the edge, 468 pt)
    return at.length === 2 && near(at[1][0][1], end < 467.5 ? 0 : 36) === true ? [] : [at]
  })
  expect(wrong).toEqual([])
  expect(close).toBeGreaterThan(0)
  expect(v.errors).toEqual([])
})

test('a page drawn again has its lines and tabs where they were (#1619)', async () => {
  const runs = (...parts: string[]) => parts.map((t) => `<w:r>${t === '\t' ? '<w:tab/>' : `<w:t xml:space="preserve">${t}</w:t>`}</w:r>`).join('')
  const v = await viewer({ onSave: true }, { wait: false, viewport: { width: 1400, height: 1000 } })
  const moved: string[] = []
  for (const t of [stops(['right', 501], ['right', 651]), stops(['left', 430]), stops(['right', 470]), EVERY, `${EVERY}<w:jc w:val="both"/>`]) {
    // (each the first of its page, with a list item below, whose number is laid out before the tabs are: the browser can keep lines from then)
    for (const last of [8, 9]) {
      const body = `<w:p><w:pPr>${t}<w:ind w:left="1800" w:right="540"/></w:pPr>${runs('k0k abcde abcdefg abc ab abcdefgh a abc abcdefgh ' + 'a'.repeat(last), '\t', 'abcdefghi ab', '\t', 'abcd', '\t', 'abcdef abcdefghi abc abcdefghi')}</w:p>${item('below')}`
      const blob = await bareDocx(body, { rPrDefault: '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:sz w:val="20"/>', ...listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>') })
      await v.page.evaluate((b) => (window as any).__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'case.docx' }), Buffer.from(await blob.arrayBuffer()).toString('base64'))
      await v.ready('docx')
      await v.page.waitForTimeout(150)
      const seen = [JSON.stringify(await lines(v))]
      for (let i = 0; i < 2; i++) {
        await v.page.evaluate((i) => (window as any).__setProps({ className: `again-${i}` }), i)
        await v.page.waitForTimeout(60)
        seen.push(JSON.stringify(await lines(v)))
      }
      // (and laid out from nothing)
      await v.page.evaluate(() => { const p = document.querySelector<HTMLElement>('.de-page .de-p')!; p.style.display = 'none'; void p.offsetHeight; p.style.display = '' })
      seen.push(JSON.stringify(await lines(v)))
      if (new Set(seen).size > 1) moved.push([t.slice(0, 60), last, ...new Set(seen)].join('\n'))
    }
  }
  expect(moved).toEqual([])
  expect(v.errors).toEqual([])
})
