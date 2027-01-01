/** The arrow keys over the page end that cuts a paragraph after a line break: as in the same paragraph on one page */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

// every line 12 pt (16 px): the text area of a letter page holds 54 of them
const EXACT = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>'
const run = (words: string[], rPr = '', last = false) => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}${words.map((w, i) => `<w:t xml:space="preserve">${w}</w:t>${last && i === words.length - 1 ? '' : '<w:br/>'}`).join('')}</w:r>`
/** one paragraph, a line break after each of its lines but the last */
const lines = (words: string[], pPr = '', rPr = '') => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}${run(words, rPr, true)}</w:p>`
/** the same with each line (and the break behind it) in a run of its own, every other one bold */
const byTurns = (words: string[]) => `<w:p>${words.map((w, i) => run([w], i % 2 ? '' : '<w:b/>', i === words.length - 1)).join('')}</w:p>`
const paras = (n: number, of: string) => Array.from({ length: n }, (_, i) => lines([`${of}${i + 1}`])).join('')
const tbl = (cells: string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="4000"/>'.repeat(cells.length)}</w:tblGrid><w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${c}</w:tc>`).join('')}</w:tr></w:tbl>`
const COUNT = ['one', 'two', 'three', 'four', 'five', 'six']
const HEBREW = ['אבג', 'דהו', 'זחט', 'יךכ', 'לםמ', 'ןנס']
const RTL = ['<w:bidi/>', '<w:rtl/>'] as const

const serve = async (body: string) => {
  const src = Buffer.from(await (await bareDocx(body, { pPrDefault: EXACT })).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${src}`, name: 'case.docx', editable: true }, { viewport: { width: 1100, height: 3600 } })
  await v.page.waitForTimeout(200)
  await v.edit()
  return v
}

/** the moving end of the selection: the line it is in, its place there, the page */
const spot = (v: Viewer) =>
  v.page.evaluate(() => {
    const s = getSelection()!
    const n = s.focusNode!
    const t = n.textContent!
    const a = t.lastIndexOf('\n', s.focusOffset - 1) + 1
    return `${t.slice(a).split('\n')[0]}:${s.focusOffset - a}@${(n.nodeType === 1 ? (n as Element) : n.parentElement!).closest<HTMLElement>('.de-page')!.dataset.page}`
  })
/** what `keys` do one after the other, from place `col` of the line `word` */
const through = async (v: Viewer, word: string, col: number, ...keys: string[]) => {
  await v.page.evaluate(
    ([word, col]) => {
      const root = document.querySelector<HTMLElement>('.de-pages')!
      const walk = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
      for (let n = walk.nextNode(); n; n = walk.nextNode()) {
        const at = `\n${n.textContent}\n`.indexOf(`\n${word}\n`)
        if (at < 0) continue
        root.focus()
        return getSelection()!.collapse(n, at + col)
      }
      throw new Error(`no line ${word}`)
    },
    [word, col] as const,
  )
  await v.page.waitForTimeout(60)
  const out: string[] = []
  for (const key of keys) {
    await v.page.keyboard.press(key)
    await v.page.waitForTimeout(60)
    out.push(await spot(v))
  }
  return out
}

test('right from the last line of a page, and back', async () => {
  const v = await serve(paras(51, 'p') + lines(COUNT) + lines(['after']))
  for (const shift of ['', 'Shift+']) {
    expect(await through(v, 'three', 4, `${shift}ArrowRight`, `${shift}ArrowRight`, `${shift}ArrowRight`)).toEqual(['three:5@1', 'four:0@2', 'four:1@2'])
    expect(await through(v, 'four', 1, `${shift}ArrowLeft`, `${shift}ArrowLeft`, `${shift}ArrowLeft`)).toEqual(['four:0@2', 'three:5@1', 'three:4@1'])
  }
  expect(v.errors).toEqual([])
})

test('a word back from the first line of a page', async () => {
  const word = process.platform === 'darwin' ? 'Alt' : 'Control'
  const v = await serve(paras(51, 'p') + lines(COUNT) + lines(['after']))
  expect(await through(v, 'four', 2, `${word}+ArrowLeft`, `${word}+ArrowLeft`)).toEqual(['four:0@2', expect.stringMatching(/^three:\d@1$/)])
  // (with Shift the selection grows, and is not gone)
  const back = Array(4).fill(`Shift+${word}+ArrowLeft`)
  const ends = (await through(v, 'four', 2, ...back)).map((x) => x.replace(/\d@/, '@'))
  expect(ends).toEqual(['four:@2', 'three:@1', expect.stringMatching(/^t(hree|wo):@1$/), expect.stringMatching(/^(two|one):@1$/)])
  expect(await v.page.evaluate(() => getSelection()!.toString().replace(/\s+/g, ' '))).toMatch(/three fo$/)
  expect(v.errors).toEqual([])
})

test('up from the first line of a page, and back', async () => {
  for (const [words, ...pr] of [[COUNT], [HEBREW, ...RTL]] as const) {
    const v = await serve(paras(51, 'p') + lines([...words], ...pr) + lines(['after']))
    for (const shift of ['', 'Shift+'])
      for (const col of [0, 1]) expect(await through(v, words[4], col, `${shift}ArrowUp`, `${shift}ArrowUp`, `${shift}ArrowUp`)).toEqual([`${words[3]}:${col}@2`, `${words[2]}:${col}@1`, `${words[1]}:${col}@1`])
    expect(await through(v, words[2], 1, 'ArrowDown', 'ArrowUp')).toEqual([`${words[3]}:1@2`, `${words[2]}:1@1`])
    expect(v.errors).toEqual([])
  }
})

test('up from the first line of a page with text selected goes up from its start', async () => {
  const v = await serve(paras(51, 'p') + lines(COUNT) + lines(['after']))
  expect(await through(v, 'four', 1, 'Shift+ArrowRight', 'Shift+ArrowRight', 'ArrowUp')).toEqual(['four:2@2', 'four:3@2', 'three:1@1'])
  expect(v.errors).toEqual([])
})

test('up from the first line of a page to the paragraph it goes on with, not into a table above that the page before begins with', async () => {
  const words = Array.from({ length: 900 }, (_, i) => `word${i}`).join(' ')
  for (const text of [[words], Array.from({ length: 60 }, (_, i) => `x${i + 1}`)]) {
    const v = await serve(paras(40, 'p') + tbl([lines(Array.from({ length: 20 }, (_, i) => `a${i + 1}`))]) + lines(text))
    const up = await v.page.evaluate(async () => {
      const el = [...document.querySelectorAll<HTMLElement>('.de-page[data-page="3"] [data-pa="41"]')][0]
      document.querySelector<HTMLElement>('.de-pages')!.focus()
      getSelection()!.collapse(document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!, 0)
      return el.dataset.from
    })
    expect(Number(up)).toBeGreaterThan(0)
    await v.page.waitForTimeout(60)
    await v.page.keyboard.press('ArrowUp')
    await v.page.waitForTimeout(60)
    expect(await v.page.evaluate(() => { const p = getSelection()!.focusNode!.parentElement!.closest<HTMLElement>('[data-pa]')!; return [p.dataset.pa, p.closest<HTMLElement>('.de-page')!.dataset.page] })).toEqual(['41', '2'])
    expect(v.errors).toEqual([])
  }
})

test('left and right in right-to-left text go the other way, at a page end too', async () => {
  const v = await serve(paras(51, 'p') + lines(HEBREW, ...RTL) + lines(['after']))
  expect(await through(v, HEBREW[2], 2, 'ArrowLeft', 'ArrowLeft', 'ArrowLeft')).toEqual([`${HEBREW[2]}:3@1`, `${HEBREW[3]}:0@2`, `${HEBREW[3]}:1@2`])
  expect(await through(v, HEBREW[3], 1, 'ArrowRight', 'ArrowRight', 'ArrowRight')).toEqual([`${HEBREW[3]}:0@2`, `${HEBREW[2]}:3@1`, `${HEBREW[2]}:2@1`])
  expect(v.errors).toEqual([])
})

test('up and down in a cut row of right-to-left text stay at the same place across', async () => {
  const v = await serve(paras(51, 'p') + tbl([lines(HEBREW, ...RTL), lines(['beside'])]) + lines(['after']))
  for (const col of [0, 1, 2, 3]) {
    expect(await through(v, HEBREW[3], col, 'ArrowUp')).toEqual([`${HEBREW[2]}:${col}@1`])
    expect(await through(v, HEBREW[2], col, 'ArrowDown')).toEqual([`${HEBREW[3]}:${col}@2`])
  }
  expect(v.errors).toEqual([])
})

test('up and down in a cut row after an edit at the start of a line that is formatted unlike the one above', async () => {
  const v = await serve(paras(51, 'p') + tbl([byTurns(COUNT), lines(['beside'])]) + lines(['after']))
  // (the caret is put at the end of the text before, which is behind its line break)
  expect(await through(v, 'five', 1, 'Backspace', 'ArrowUp')).toEqual([':0@2', 'four:0@2'])
  expect(await through(v, 'three', 1, 'Backspace', 'ArrowDown')).toEqual([':0@1', 'four:0@2'])
  expect(v.errors).toEqual([])
})
