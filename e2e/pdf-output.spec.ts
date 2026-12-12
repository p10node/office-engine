/**
 * PDF output without a browser (#44), checked against one: the SVG backend draws each slide's text where the viewer's
 * DOM lays it out (the same font file on both sides), and the PDF the engine writes is a file pdf.js reads, its fonts
 * embedded and its text extracted as the slides say.
 */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { Engine } from '../src/core/worker/engine'
import { testFont } from '../test/font-builder'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

// glyphs at their own widths: headless Chromium on Linux hints fonts fully and so sets each glyph on a whole pixel, an
// error that adds up along a line; without hinting it places them as on macOS, as the PDF does
useBrowser({ args: ['--font-render-hinting=none'] })

/** one font for every text: printable ASCII 0.45 em wide (no text overflows its box, so none is shrunk to fit), the space 0.25 (the sample's theme names Calibri) */
const FONT = testFont({ family: 'Box Sans', advance: 450, space: 250 })
const SAMPLE = new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`))

async function engine() {
  const e = new Engine(() => {})
  await e.open(new Blob([SAMPLE as BlobPart]), { name: 'sample.pptx' })
  await e.call('fonts.set', [[{ family: 'Calibri', src: FONT }]])
  return e
}

interface Glyph {
  c: string
  x: number
  /** the baseline (SVG), or the middle of the character's box (DOM) */
  y: number
  size: number
}

/** the characters of an SVG picture's text elements in the page, each at its start, in the picture's px, by element */
function svgTexts(v: Viewer, svg: string): Promise<Glyph[][]> {
  return v.page.evaluate((svg) => {
    const host = document.createElement('div')
    host.style.cssText = 'position:absolute;left:0;top:0;opacity:0;pointer-events:none'
    host.innerHTML = svg
    document.body.append(host)
    const root = host.querySelector('svg')!
    const out: { c: string; x: number; y: number; size: number }[][] = []
    for (const t of root.querySelectorAll('text')) {
      const m = t.getCTM()!
      const chars = [...(t.textContent ?? '')]
      const one: { c: string; x: number; y: number; size: number }[] = []
      // (each character one UTF-16 unit here)
      chars.forEach((c, i) => {
        const p = t.getStartPositionOfChar(i)
        one.push({ c, x: m.a * p.x + m.c * p.y + m.e, y: m.b * p.x + m.d * p.y + m.f, size: Number(t.getAttribute('font-size')) * Math.hypot(m.a, m.b) })
      })
      out.push(one)
    }
    host.remove()
    return out
  }, svg)
}

/** the characters the viewer shows on slide `n` (from 1), in slide px: each one's left and the middle of its box */
function domGlyphs(v: Viewer, n: number, slideW: number): Promise<Glyph[]> {
  return v.page.evaluate(
    ([n, slideW]) => {
      const frame = document.querySelector(`.de-slide-frame[data-slide="${n}"]`)!
      const box = frame.getBoundingClientRect()
      const k = box.width / slideW
      const out: { c: string; x: number; y: number; size: number }[] = []
      const walk = document.createTreeWalker(frame, NodeFilter.SHOW_TEXT)
      for (let t = walk.nextNode() as Text | null; t; t = walk.nextNode() as Text | null) {
        // (CSS px of the slide: the frame's scale is a transform, which the computed size does not have)
        const size = parseFloat(getComputedStyle(t.parentElement!).fontSize)
        for (let i = 0; i < t.data.length; i++) {
          if (/\s/.test(t.data[i])) continue
          const r = document.createRange()
          r.setStart(t, i)
          r.setEnd(t, i + 1)
          const rect = r.getBoundingClientRect()
          out.push({ c: t.data[i], x: (rect.left - box.left) / k, y: (rect.top + rect.height / 2 - box.top) / k, size })
        }
      }
      return out
    },
    [n, slideW] as const,
  )
}

test('the SVG backend draws each slide\'s text where the viewer lays it out', async () => {
  const e = await engine()
  const v = await viewer({ src: '' }, { wait: false })
  await v.page.evaluate((bytes) => window.__setProps({ src: 'samples/sample.pptx', fonts: [{ family: 'Calibri', src: new Uint8Array(bytes).buffer }] }), [...FONT])
  await v.ready()
  await v.page.waitForFunction(() => [...document.fonts].some((f) => f.family.replace(/"/g, '') === 'Calibri' && f.status === 'loaded'))
  await v.page.waitForTimeout(300)
  const slideW = 12191695 / 9525
  let compared = 0
  for (const n of [1, 2]) {
    await v.page.locator(`.de-slide-frame[data-slide="${n}"] .de-txt`).first().waitFor()
    const dom = await domGlyphs(v, n, slideW)
    const svg = await svgTexts(v, (await e.call('pptx.svg', [n - 1])) as string)
    expect(dom.length).toBeGreaterThan(5)
    // each text element of the SVG is found in the DOM's characters, in order (a chart's labels, a picture in the
    // viewer, are not); every character the DOM shows is drawn by one
    let at = 0
    for (const t of svg) {
      const ink = t.filter((g) => !/\s/.test(g.c))
      if (!ink.length) continue
      const word = ink.map((g) => g.c).join('')
      const doms = dom.slice(at).map((g) => g.c).join('')
      const found = doms.indexOf(word)
      if (found < 0) continue
      for (let i = 0; i < ink.length; i++) {
        const d = dom[at + found + i]
        const s = ink[i]
        // the left of each character within a pixel; the middle of its box (as the font's 0.8 em ascent and 0.2 em
        // descent put it about the baseline) within a pixel and a half; the same size
        expect([n, s.c, Math.abs(d.x - s.x) < 1]).toEqual([n, s.c, true])
        // (a bullet in a font no file serves is in Helvetica's metrics here, the browser's own Arial there)
        if (/[\x21-\x7e]/.test(s.c)) expect([n, s.c, Math.abs(d.y - (s.y - 0.3 * s.size)) < 1.5]).toEqual([n, s.c, true])
        expect([n, s.c, Math.abs(d.size - s.size) < 0.05]).toEqual([n, s.c, true])
        compared++
      }
      at += found + ink.length
    }
    expect(at).toBe(dom.length)
  }
  expect(compared).toBeGreaterThan(40)
  expect(v.errors).toEqual([])
})

test('the PDF the engine writes is read by pdf.js: its pages, its fonts embedded, its text extracted, its outline', async () => {
  const e = await engine()
  const pdf = new Uint8Array(await ((await e.call('pdf', [{ title: 'Sample', notes: true }])) as Blob).arrayBuffer())
  const v = await viewer({}, { wait: false })
  const read = await v.page.evaluate(async (bytes) => {
    const lib = await window.__pdfjs()
    const doc = await lib.getDocument({ data: new Uint8Array(bytes), isEvalSupported: false }).promise
    const meta = await doc.getMetadata()
    const outline = (await doc.getOutline()) ?? []
    const pages: { w: number; h: number; text: string; fonts: { name: string; embedded: boolean }[] }[] = []
    for (let i = 1; i <= doc.numPages; i++) {
      const page = await doc.getPage(i)
      const vp = page.getViewport({ scale: 1 })
      const text = (await page.getTextContent()).items.map((t) => ('str' in t ? t.str : '')).join(' ')
      const ops = await page.getOperatorList()
      const names = new Set<string>()
      ops.fnArray.forEach((fn, k) => fn === lib.OPS.setFont && names.add(ops.argsArray[k][0]))
      const fonts = [...names].map((n) => {
        const f = page.commonObjs.get(n) as { name: string; missingFile: boolean }
        return { name: f.name, embedded: !f.missingFile }
      })
      pages.push({ w: Math.round(vp.width), h: Math.round(vp.height), text, fonts })
    }
    return { count: doc.numPages, title: (meta.info as { Title?: string }).Title, outline: outline.map((o) => o.title), pages }
  }, [...pdf])
  expect(read.count).toBe(10)
  expect(read.title).toBe('Sample')
  expect(read.outline.slice(0, 3)).toEqual(['office-engine', 'Why it is fast', 'Shapes & images'])
  expect(read.pages[0]).toMatchObject({ w: 960, h: 540 })
  expect(read.pages[5]).toMatchObject({ w: 540, h: 720 })
  expect(read.pages[0].text.replace(/\s+/g, ' ')).toContain('office-engine')
  expect(read.pages[0].text.replace(/\s+/g, ' ')).toContain('Progressive Office viewer for the browser')
  // the notes page shows the slide's text too
  expect(read.pages[5].text.replace(/\s+/g, ' ')).toContain('office-engine')
  const fonts = read.pages.flatMap((p) => p.fonts)
  expect(fonts.length).toBeGreaterThan(0)
  expect(fonts.filter((f) => /TestEm|Box/.test(f.name)).every((f) => f.embedded)).toBe(true)
  expect(v.errors).toEqual([])
})
