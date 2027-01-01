/**
 * Justified text with tabs (#1950): only the spaces behind the last tab of a line are stretched, so what stands before
 * a tab, and the text at its stop, are where a line that is not justified has them. The page is compared with the PDF,
 * word by word; both set the text from one font, which is made here.
 */
import { beforeEach, describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, type DocxParts } from '../test/docx-builder'
import { buildFont } from '../test/font-tables'
import { EMU_CM, geom, shape } from '../test/shapes-fixtures'
import type { Page } from 'playwright-core'
import { useBrowser, viewer, type Viewer } from './harness'

// (headless Chromium on Linux hints fonts, which sets each glyph on a whole pixel: the PDF does not)
useBrowser({ args: ['--font-render-hinting=none'] })

const LATIN = Array.from({ length: 95 }, (_, i) => 0x20 + i)
const HEBREW = Array.from({ length: 27 }, (_, i) => 0x5d0 + i)
const HAN = Array.from({ length: 40 }, (_, i) => 0x4e00 + i)
const SIGNS = Array.from('●■①★', (c) => c.codePointAt(0)!)
const CODES = [...LATIN, ...HEBREW, ...HAN, ...SIGNS]
const FONT = buildFont({
  family: 'Tab Test',
  advances: [500, ...CODES.map((c) => (c === 32 ? 250 : c > 0x4000 ? 1000 : 380 + ((c * 67) % 290)))],
  chars: CODES.map((c, i) => [c, i + 1]),
  hhea: [930, -240, 90],
  win: [930, 240],
  typo: [930, -240, 90],
})

// (no word is there twice: each is found by its text; the same words whichever tests are run)
let count = 0
beforeEach(() => void (count = 0))
const word = (from = 'bdfgklmnprst', vowels = 'aeiou') => {
  let [n, out] = [count++, '']
  for (let k = 0; k < 2 || n; k++) (out += from[n % from.length] + vowels[(n + k) % vowels.length]), (n = Math.floor(n / from.length))
  return out + (count % 3 ? from[count % from.length] : '')
}
const say = (n: number) => Array.from({ length: n }, () => word()).join(' ')
const hebrew = (n: number) => Array.from({ length: n }, () => word('בגדהזחטלמנסעפצקרשת', 'אוי')).join(' ')

const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}${text.split(/([\t\n])/).map((t) => (t === '\t' ? '<w:tab/>' : t === '\n' ? '<w:br/>' : t && `<w:t xml:space="preserve">${t}</w:t>`)).join('')}</w:r>`
const rtl = (text: string) => run(text, '<w:rtl/>')
const just = (text: string, pPr = '') => `<w:p><w:pPr>${pPr}<w:jc w:val="both"/></w:pPr>${text.startsWith('<') ? text : run(text)}</w:p>`
const stops = (...list: [number, string][]) => `<w:tabs>${list.map(([pos, val]) => `<w:tab w:val="${val}" w:pos="${pos * 20}"/>`).join('')}</w:tabs>`

interface Word {
  text: string
  /** px of the page, from its left edge */
  x: number
}

/** the words of the PDF (in small letters, as capitals are on the page), and where each begins (right-to-left text: its left end) */
async function printed(blob: Blob): Promise<Word[][]> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const pages = await docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Tab Test', src: FONT }]), part: async () => null })
  const words = (items: DrawItem[]): Word[] =>
    items.flatMap((item) => {
      if (item.t === 'group') return words(item.items)
      if (item.t !== 'text') return []
      const at = new Map<number, number>()
      item.advances.reduce((x, adv, k) => (at.set(item.clusters[k], x), x + adv), item.x)
      return Array.from(item.text.matchAll(/\S+/g), (m) => ({ text: m[0].toLowerCase(), x: Math.min(...Array.from(at).flatMap(([c, x]) => (c >= m.index && c < m.index + m[0].length ? [x] : []))) }))
    })
  return pages.map((p) => words(p.items))
}

/** the same of the elements `selector` picks on a page of the browser: a word can be in several elements */
const shown = (page: Page, selector = '.de-pages .de-page-inner'): Promise<Word[][]> =>
  page.evaluate(
    (selector) =>
      Array.from(document.querySelectorAll<HTMLElement>(selector), (page) => {
        const box = page.getBoundingClientRect()
        const out: { text: string; x: number }[] = []
        for (const p of page.querySelectorAll<HTMLElement>('.de-p')) {
          const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
          const at: [Text, number][] = []
          let text = ''
          for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null) {
            if (n.parentElement!.closest('.de-p') !== p) continue
            for (let i = 0; i < n.length; i++) at.push([n, i])
            text += n.data
          }
          for (const m of text.matchAll(/[^\s\u200b]+/g)) {
            const range = document.createRange()
            range.setStart(...at[m.index])
            const [n, i] = at[m.index + m[0].length - 1]
            range.setEnd(n, i + 1)
            out.push({ text: m[0].toLowerCase(), x: ((range.getBoundingClientRect().left - box.left) * page.offsetWidth) / box.width })
          }
        }
        return out
      }),
    selector,
  )

async function open(blob: Blob, params: Record<string, string | boolean> = {}) {
  const bytes = Buffer.from(await blob.arrayBuffer())
  const v = await viewer(
    { src: 'gen/tab.docx', fonts: JSON.stringify([{ family: 'Tab Test', src: 'gen/tab.ttf' }]), ...params },
    {
      viewport: { width: 1200, height: 6000 },
      setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: route.request().url().endsWith('.ttf') ? Buffer.from(FONT) : bytes, contentType: 'application/octet-stream' })),
    },
  )
  await v.page.waitForTimeout(300)
  return v
}

const docx = (body: string, parts: DocxParts = {}) => bareDocx(body, { rPrDefault: '<w:rFonts w:ascii="Tab Test" w:hAnsi="Tab Test" w:eastAsia="Tab Test" w:cs="Tab Test"/><w:sz w:val="22"/>', pPrDefault: '<w:spacing w:after="80"/>', ...parts })

/** the words that do not stand on the page where the PDF has them */
function apart(page: Word[][], pdf: Word[][]): string[] {
  return pdf.flatMap((words, i) => {
    const at = new Map(page[i]?.map((w) => [w.text, w.x]))
    return words.flatMap(({ text, x }) => {
      const got = at.get(text)
      return got !== undefined && Math.abs(got - x) < 0.8 ? [] : [`${text}: ${got?.toFixed(1)} on page ${i + 1}, ${x.toFixed(1)} in the PDF`]
    })
  })
}

const same = async (v: Viewer, blob: Blob) => expect(apart(await shown(v.page), await printed(blob))).toEqual([])

describe('justified lines with tabs', () => {
  const kinds: Record<string, () => string> = {
    'a line that ends with a tab': () => just(`${say(15)}\tSupercalifragilisticexpialidocious ${say(12)}`),
    'text behind the tab': () => just(`${say(3)}:\t${say(6)} Supercalifragilisticexpialidocious ${say(12)}`),
    'several tabs': () => just(`${say(2)}\t${say(2)}\t${say(3)}\t${say(25)}`),
    'a tab on a later line': () => just(`${say(38)}\t${say(4)}\t${say(30)}`),
    'left, centre and right stops': () => just(`${say(2)}\t${say(2)}\t${say(2)}\t${say(2)}\t${say(25)}`, stops([100, 'left'], [200, 'center'], [330, 'right'])),
    'a decimal stop': () => just(`${say(2)}\t12.75 ${say(4)} Supercalifragilisticexpialidocious ${say(12)}`, stops([150, 'decimal'])),
    'a hanging indent': () => just(`${say(2)}\t${say(30)}`, '<w:ind w:left="1440" w:hanging="1440"/>'),
    'a first line that begins with a tab': () => just(`\t${say(30)}`),
    'right to left': () => just(rtl(`${hebrew(3)}\t${hebrew(32)}`), '<w:bidi/>'),
    'right to left, with a right stop': () => just(rtl(`${hebrew(2)}\t${hebrew(2)}\t${hebrew(28)}`), `<w:bidi/>${stops([200, 'right'])}`),
    'every line stretched': () => just(`${say(3)}\t${say(20)}`).replace('"both"', '"distribute"'),
    'after a line break': () => just(`${say(3)}\n${say(3)}\t${say(30)}`),
    'runs of several looks': () =>
      just([run(say(2), '<w:b/>'), run(` ${say(2)} `, '<w:sz w:val="32"/>'), run(say(2), '<w:position w:val="12"/>'), run(` ${say(2)}`, '<w:u w:val="single"/>'), run('\t'), run(say(28))].join('')),
    capitals: () => just([run(`${say(4)} `, '<w:caps/>'), run('\t'), run(say(30))].join('')),
    'East Asian letters before the tab': () => just(`${say(1)} ${String.fromCodePoint(...HAN.slice(0, 5))} ${say(1)}\t${say(30)}`),
    'a sign before the tab': () => ['●', '■', '①', `${say(2)}★`].map((sign) => just(`${sign}\t${say(30)}`, '<w:ind w:left="1440" w:hanging="1440"/>')).join(''),
    'a cell of a table': () =>
      `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid><w:tr>${[just(`${say(2)}\t${say(20)}`), just(`${say(2)}\t${say(20)}`, stops([120, 'left']))].map((p) => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${p}</w:tc>`).join('')}</w:tr></w:tbl>`,
  }
  for (const [name, body] of Object.entries(kinds))
    test(`${name}: each word is where the PDF has it`, async () => {
      // (the lines before a line break: as the browser has them, not stretched)
      const blob = await docx(body(), { settings: '<w:compat><w:doNotExpandShiftReturn/></w:compat>' })
      const v = await open(blob)
      expect((await printed(blob)).flat().length).toBeGreaterThan(10)
      await same(v, blob)
      expect(v.errors).toEqual([])
    })

  test('a paragraph cut by the end of a page after the line of the tab', async () => {
    const cut = `${say(22)}\t${say(5)} Supercalifragilisticexpialidocious ${say(60)}`
    const blob = await docx(Array.from({ length: 34 }, () => `<w:p>${run(say(2))}</w:p>`).join('') + just(cut))
    const pdf = await printed(blob)
    expect(pdf.map((words) => words.some((w) => w.text.startsWith('supercali')))).toEqual([false, true])
    expect(pdf[0].some((w) => w.text === cut.split('\t')[0].split(' ').at(-1))).toBe(true)
    const v = await open(blob)
    await same(v, blob)
    expect(v.errors).toEqual([])
  })

  test('text boxes that are turned, and text that runs down or up: each word is as far along its line as in the PDF', async () => {
    const text = just(`${say(13)}\t${say(12)}`, '<w:spacing w:after="0"/>')
    const turned = (rot: number, vert = 'horz') =>
      `<w:p>${shape(6 * EMU_CM, 6 * EMU_CM, `<a:xfrm rot="${rot * 60000}"/>${geom('rect')}`, `<wps:txbx><w:txbxContent>${text}</w:txbxContent></wps:txbx>`, `<wps:bodyPr vert="${vert}" lIns="0" tIns="0" rIns="0" bIns="0"/>`)}</w:p>`
    const blob = await docx([turned(0), turned(90), turned(270), turned(30), turned(0, 'vert'), turned(0, 'vert270')].join(''))
    const v = await open(blob)
    const along = await v.page.evaluate(() =>
      Array.from(document.querySelectorAll<HTMLElement>('.de-pages .de-tframe'), (frame) => {
        // (read upright)
        frame.style.transform = 'none'
        const p = frame.querySelector('.de-p')!
        const [box, runs] = [p.getBoundingClientRect(), getComputedStyle(p).writingMode]
        const zoom = frame.getBoundingClientRect().width / frame.offsetWidth
        const out: number[] = []
        const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        for (let n = walk.nextNode(); n; n = walk.nextNode())
          for (const m of n.textContent!.matchAll(/\S+/g)) {
            const range = document.createRange()
            range.setStart(n, m.index)
            range.setEnd(n, m.index + 1)
            const r = range.getBoundingClientRect()
            out.push((runs === 'vertical-rl' ? r.top - box.top : runs === 'sideways-lr' ? box.bottom - r.bottom : r.left - box.left) / zoom)
          }
        return out
      }).flat(),
    )
    const pdf = (await printed(blob)).flat()
    expect(along.length).toBe(6 * 25)
    expect(pdf.flatMap((w, i) => (Math.abs(w.x - along[i]) < 0.8 ? [] : [`${w.text} of box ${Math.floor(i / 25)}: ${along[i].toFixed(1)}, ${w.x.toFixed(1)} in the PDF`]))).toEqual([])
    expect(v.errors).toEqual([])
  })

  test('the web page does not part the words before the tab either, whatever the width of the window', async () => {
    const blob = await docx(just(`${say(4)}\t${say(5)} Supercalifragilisticexpialidocious ${say(30)}`))
    const v = await open(blob)
    const { text } = await v.downloadAs('Web page')
    const page = await v.ctx.newPage()
    await page.setContent(text)
    await page.addStyleTag({ content: `@font-face { font-family: 'Tab Test'; src: url(data:font/ttf;base64,${Buffer.from(FONT).toString('base64')}) }` })
    await page.evaluate(() => document.fonts.load('11pt "Tab Test"'))
    /** the words before the tab, from the first of them */
    const label = ([[first, ...words]]: Word[][]) => [words.slice(0, 3).map((w) => ({ ...w, x: w.x - first.x }))]
    for (const width of [1000, 420]) {
      await page.setViewportSize({ width, height: 800 })
      expect(apart(label(await shown(page, '.de-flow-section')), label(await printed(blob)))).toEqual([])
    }
    expect(v.errors).toEqual([])
  })

  test('the line is laid out anew with what is typed; the caret goes on in the text', async () => {
    const text = `${say(4)}\t${say(6)} Supercalifragilisticexpialidocious ${say(12)}`
    const [first, second] = text.split(' ')
    const v = await open(await docx(just(text) + just(say(40))), { editable: true, onSave: true })
    /** the text of the first paragraph before the caret */
    const before = () =>
      v.page.evaluate(() => {
        const s = getSelection()!
        const r = document.createRange()
        r.setStart(document.querySelector('.de-pages [data-pa]')!, 0)
        r.setEnd(s.focusNode!, s.focusOffset)
        return r.toString()
      })
    const saved = async () => new Blob([new Uint8Array((await v.save()).bytes)])
    await v.selectText(first, 'end')
    await v.page.keyboard.type(' and more of it')
    expect(await before()).toBe(`${first} and more of it`)
    await same(v, await saved())
    // a word is joined to the next one, and parted again
    await v.page.keyboard.press('ArrowRight')
    for (const _ of ' of it ') await v.page.keyboard.press('Backspace')
    await v.page.keyboard.type(' ')
    expect(await before()).toBe(`${first} and more `)
    await same(v, await saved())
    // each place of the caret once, over the words and the tab
    await v.selectText(first, 'start')
    const line = text.replace(' ', ' and more ').slice(0, 60)
    for (let i = 1; i <= line.length; i++) {
      await v.page.keyboard.press('ArrowRight')
      expect(await before()).toBe(line.slice(0, i))
    }
    // another tab, before the one there is; and both gone
    await v.selectText(second.split('\t')[0], 'start')
    await v.page.keyboard.type('a b')
    await v.page.keyboard.press('Tab')
    await same(v, await saved())
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.keyboard.press('ControlOrMeta+z')
    await same(v, await saved())
    // not justified any more, and again
    for (const key of ['l', 'j']) {
      await v.page.keyboard.press(`ControlOrMeta+${key}`)
      await same(v, await saved())
    }
    expect(v.errors).toEqual([])
  })
})
