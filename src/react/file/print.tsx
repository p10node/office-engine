import { Fragment, type ReactNode } from 'react'
import { createRoot } from 'react-dom/client'
import { StringsProvider, type Strings } from '../strings'
import { placeFloats } from '../docx/float'
import { stylesText } from '../injectStyles'
import { copyFonts } from '../common/fonts'
import { flowTabs, layoutTabs } from '../docx/tabs'
import type { SvgPages } from '../../core/worker/protocol'

/** Content laid out for paper: PDF / print and standalone HTML. */
export interface Printable {
  /** the pages (`.de-print-page` elements) or flowing content */
  node: ReactNode
  /** what a web page has after it and paper does not (a document's footnotes and endnotes) */
  after?: ReactNode
  /** what a web page opens from: 'rtl' for a sheet whose columns run from the right, so that column A is in view */
  dir?: 'rtl'
  /** CSS `@page` size: '612pt 792pt', 'landscape', 'auto' */
  size: string
  /** named `@page` sizes, for pages that set `page: <name>` (paper of several sizes) */
  named?: Record<string, string>
  /** CSS `@page` margin */
  margin: string
  /** shown to the user (e.g. output was truncated) */
  notice?: string
  /** the language of the text, when the document says it */
  lang?: string
  /** the title the document gives itself: the web page's, in place of the file's name */
  title?: string
  /** font files the content names by family, which the page printed from does not have */
  fonts?: SvgPages['fonts']
  /** a picture shown more than once is written into the web page once */
  sharePictures?: boolean
  /** content that reflows (a document's web page): its own CSS, and how wide it is on paper (px) */
  flow?: { css: string; width: number }
  /** pages that are SVG pictures, in place of `node`: added a few at a time, so that the tab answers */
  paper?: SvgPages['pages']
}

/** pictures of pages added to the print frame at a time */
const PAGES_A_TURN = 20

const PRINT_CSS = `
html, body { margin: 0; padding: 0; background: #fff; }
.de-print {
  color: #000;
  font: 13px/1.4 system-ui, -apple-system, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif;
  -webkit-print-color-adjust: exact;
  print-color-adjust: exact;
}
/* a heading is a heading element for what reads the structure, and looks as its paragraph does */
.de-print :where(h1, h2, h3, h4, h5, h6) { margin: 0; font-size: inherit; font-weight: inherit; }
.de-print *, .de-print *::before, .de-print *::after { box-sizing: border-box; }
.de-print img { max-width: none; }
/* the items of a list are in list elements (see listElements), and look as their paragraphs do */
.de-print-list, .de-print-list :where(ul, ol) { list-style: none; margin: 0; padding: 0; }
.de-print-list li { display: block; }
.de-print-page { position: relative; overflow: hidden; background: #fff; break-after: page; }
.de-print-page:last-child { break-after: auto; }
/* a page of a document taller than the sheet runs over several: the box shows all of it */
.de-print-tall { overflow: visible; }
.de-print-page > .de-page { left: 0; top: 0; box-shadow: none; }
/* (inline, a picture of a whole page would stand on a text baseline and run over its page) */
.de-print-page > svg { display: block; }
/* (hundreds of pictured pages are not laid out to be looked at, which nobody does: only for the paper) */
@media screen {
  .de-print-paper { content-visibility: auto; }
}
.de-print-sheet[dir='rtl'] td { direction: ltr; }
/* position: own paint layer, so clipping cells after layout (fitText) stays cheap */
.de-print-table { position: relative; border-collapse: collapse; table-layout: fixed; }
.de-print-table td { padding: 0 3px 1px; vertical-align: bottom; white-space: pre; }
.de-print-table.de-print-grid td { border: 1px solid #e2e4e7; }
.de-print-grid + .de-print-grid { margin-top: -1px; }
/* the link of a cell looks as its cell does; an address in a text is underlined, as in the grid */
:where(.de-print-table) a { color: inherit; text-decoration: none; }
.de-print-table { --de-sheet-link: #1155cc; }
/* what stands over the cells of a sheet, placed from the corner of the cell it starts in */
.de-print-table .de-print-drawing { position: absolute; font: 13px/1.4 system-ui, sans-serif; white-space: normal; text-align: start; text-decoration: none; color: #000;
  --de-text: #1f2328; --de-muted: #656d76; --de-border: #d0d7de; --de-chrome: #f6f8fa; --de-accent: #2563eb; pointer-events: none; }
.de-print-text { display: block; padding-bottom: 1px; }
.de-print-mark { position: absolute; top: 0; inset-inline-end: 0; width: 0; height: 0; border-top: 8px solid #f29900; border-inline-start: 8px solid transparent; }
/* (its sides are its own direction's: the corner towards the sheet's last column, whatever the cell reads) */
.de-print-sheet[dir='rtl'] .de-print-mark { direction: rtl; }
.de-print-notes { max-width: 640px; margin: 24px auto; padding: 0 16px 16px; background: #fff; }
.de-print-note { display: flex; gap: 8px; margin-top: 8px; }
.de-print-note > div { flex: 1; min-width: 0; }
@media screen {
  body { background: #e9ebee; }
  .de-print { padding: 24px 16px; }
  .de-print-page { margin: 0 auto 24px; box-shadow: 0 1px 3px rgba(15, 23, 42, 0.18); }
  .de-print-sheet { width: max-content; max-width: none; margin: 0 auto; padding: 16px; background: #fff; box-shadow: 0 1px 3px rgba(15, 23, 42, 0.18); }
}
@media print {
  .de-print-fit { zoom: var(--de-fit, 1); }
  .de-print-page a[href^="#note"] { color: inherit; text-decoration: none; }
}
`

/** a document's web page, which reflows (see docx/flow-doc.tsx) */
const FLOW_CSS = `
.de-flow-section { margin: 0 auto; box-sizing: border-box; display: flow-root; isolation: isolate; }
/* (a float of a header stays in it) */
.de-flow-header, .de-flow-footer { display: flow-root; }
/* a table, a formula: in a box that scrolls where it cannot be narrower */
.de-flow-scroll { display: block; max-width: 100%; overflow-x: auto; overflow-y: hidden; }
.de-flow .de-flow-scroll > .de-tbl-wrap { margin: 0; }
/* (no margin of the page to go out into from a cell, whose box cuts what stands out of it) */
.de-flow td { --de-side: 0px; --de-side-right: 0px; }
.de-flow .de-math { display: inline-block; max-width: 100%; overflow-x: auto; overflow-y: hidden; vertical-align: middle; }
.de-flow .de-math[data-display] { display: block; }
/* (clipped a little past its box: the browser counts what is in a scaled box at its size before scaling) */
.de-flow-fit { display: inline-block; position: relative; container-type: inline-size; vertical-align: bottom; text-indent: 0; overflow: clip; overflow-clip-margin: 6px; }
.de-flow-fit > span { display: block; position: absolute; left: 0; top: 0; transform-origin: 0 0; }
.de-flow-float { text-indent: 0; text-align: left; white-space: normal; max-width: 100%; }
.de-flow-side, .de-flow-block { display: block; }
/* (what it holds is as wide as it, a picture in the middle of a float that has the whole line) */
.de-flow-float > span { display: block; }
.de-flow-float > span:is(:has(> img), :has(> a > img)) { text-align: center; line-height: 0; }
.de-flow-float > :is(.de-flow-fit, .de-tbox) { display: block; margin-inline: auto; }
.de-flow-float.de-flow-row { display: flex; align-items: flex-end; justify-content: center; }
.de-flow-float.de-flow-row > span { flex: 0 1 auto; }
.de-flow-over, .de-flow-behind { position: absolute; display: block; }
.de-flow .de-p { position: relative; }
.de-flow-strut { width: 0; }
.de-flow-box { position: relative; max-width: 100%; }
.de-flow-back { position: absolute; inset: 0; container-type: size; }
.de-flow-back > .de-draw { display: block; }
/* WebKit (only it knows hanging punctuation) scrolls to a tab that hangs past the end of a line */
@supports (hanging-punctuation: first) {
  .de-flow .de-flow-tabbed { overflow-x: clip; }
}
/* the tabs, said for any width of line (see flowTabs) */
/* (a container takes no width from its text, and does not go round a float: under one that leaves it too little) */
.de-flow .de-p[data-flow-tabs] { container-type: inline-size; min-width: min(100%, 12em); }
.de-flow .de-tabchar[data-on]::before { letter-spacing: var(--docx-flow-gap, var(--docx-gap, 0px)); }
/* (where a line ends is another place on another width) */
.de-flow .de-p[data-flow-tabs] .de-tabchar[data-on][data-turn]::before { content: '\\200b\\a0'; white-space: inherit; }
.de-flow .de-p[data-flow-tabs] [data-ends]::after { content: none; }
/* (a drop cap is as wide as its letter, not as the column) */
.de-flow .de-p[data-cap] { width: max-content; }
.de-flow .de-print-notes { margin: 0 auto; background: transparent; padding-bottom: 24px; }
@media screen {
  .de-print.de-flow { padding: 0; }
}
/* (a break of a column only where there are columns: in one column it would start a column beside the page) */
@media screen and (min-width: 521px) {
  .de-flow .de-flow-cols .de-flow-column { break-before: column; }
}
/* (narrower than the paper: the columns of a table give way to what they hold) */
@media screen and (max-width: 700px) {
  .de-flow .de-tbl { table-layout: auto; }
}
@media print {
  .de-flow-section, .de-flow .de-print-notes { max-width: none !important; padding: 0 !important; }
  .de-flow-scroll { overflow: visible; }
  .de-flow .de-flow-page { break-before: page; }
  .de-flow .de-flow-column { break-before: column; }
}
`

const cssFor = (p: Printable) =>
  `${stylesText}\n${PRINT_CSS}\n${p.flow ? `${FLOW_CSS}\n${p.flow.css}\n` : ''}@page { size: ${p.size}; margin: ${p.margin}; }\n` + Object.entries(p.named ?? {}).map(([name, size]) => `@page ${name} { size: ${size}; margin: ${p.margin}; }\n`).join('')

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

/** waits until React and async media (slide pictures, fills) stop changing the DOM, then for images and fonts */
async function settle(doc: Document, host: HTMLElement) {
  await sleep(0)
  await new Promise<void>((resolve) => {
    let quiet: ReturnType<typeof setTimeout>
    const over = () => {
      mo.disconnect()
      clearTimeout(quiet)
      clearTimeout(end)
      resolve()
    }
    const end = setTimeout(over, 8000)
    // (a picture still being painted says so: quiet is not yet done then)
    const done = () => (host.querySelector('[data-de-painting]') ? (quiet = setTimeout(done, 250)) : over())
    const mo = new MutationObserver(() => {
      clearTimeout(quiet)
      quiet = setTimeout(done, 250)
    })
    mo.observe(host, { subtree: true, childList: true, attributes: true })
    quiet = setTimeout(done, 250)
  })
  const urls = new Set<string>()
  for (const el of host.querySelectorAll<HTMLElement>('[style*="url("]')) {
    // pictures of the document only (blob: / data:): nothing is requested from an address the document names
    for (const m of el.style.backgroundImage.matchAll(/url\(["']?([^"')]+)["']?\)/g)) if (/^(?:blob|data):/i.test(m[1])) urls.add(m[1])
  }
  // the pictures inside a page drawn as SVG
  for (const el of host.querySelectorAll('image')) {
    const href = el.getAttribute('href')
    if (href && /^(?:blob|data):/i.test(href)) urls.add(href)
  }
  const loads: Promise<unknown>[] = [...host.querySelectorAll('img')].map((img) =>
    img.complete ? null : new Promise((r) => ((img.onload = r), (img.onerror = r))),
  ) as Promise<unknown>[]
  for (const u of urls) {
    loads.push(
      new Promise((r) => {
        const img = new Image()
        img.onload = img.onerror = r
        img.src = u
      }),
    )
  }
  await Promise.race([Promise.all(loads), sleep(10_000)])
  await Promise.race([doc.fonts?.ready, sleep(3000)])
}

/** first index in [lo, hi) where `ok` holds (`ok` false then true), hi when none */
function search(lo: number, hi: number, ok: (i: number) => boolean) {
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (ok(mid)) hi = mid
    else lo = mid + 1
  }
  return lo
}

const RTL = /[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]/
/** how much wider a text may be in the font of who reads the web page */
const WIDER = 1.4

/**
 * Cuts the text of the elements marked `data-de-fit` to what fits inside them ("#" marks numbers: shown as ###; "runs" a
 * text in spans, which is clipped), and as many px past them as `data-de-over` says (under 0: to the left).
 * Cutting, not clipping: a clip (overflow: hidden) per spreadsheet cell makes Chrome's print layout superlinear in
 * their count — a 20,000-row sheet took minutes and crashed the print preview. Wrapped or right-to-left text is clipped,
 * and every text of a web page (`file`): nothing of it is missing there. One that fills most of its room is clipped there
 * too, as the page may be read with a wider font.
 */
function fitText(host: HTMLElement, file = false) {
  const view = host.ownerDocument.defaultView!
  const range = host.ownerDocument.createRange()
  const box = (text: Text, i: number) => {
    range.setStart(text, i)
    range.setEnd(text, i + 1)
    return range.getBoundingClientRect()
  }
  const cuts: [Text, string][] = []
  /** and how far past its cell a text may run */
  const clips: [HTMLElement, number][] = []
  const texts: [Element, string][] = []
  // a number at the two edges of its cell (a format with a fill), and between them the character it repeats, once
  for (const el of host.querySelectorAll('.de-spread')) {
    const [a, gap, b] = el.children
    const wide = a.getBoundingClientRect().width + b.getBoundingClientRect().width
    // (inside the cell's indent and borders)
    const room = el.getBoundingClientRect().width
    if (wide > room + 0.5) {
      texts.push([el, '#'.repeat(Math.max(1, Math.floor(room / (wide / (a.textContent!.length + b.textContent!.length)))))])
      continue
    }
    if (!gap.firstChild) continue
    range.selectNodeContents(gap)
    const one = range.getBoundingClientRect().width
    texts.push([a, a.textContent + gap.textContent!.repeat(one > 0 ? Math.min(1000, Math.floor((room - wide) / one + 1e-6)) : 0)], [gap, ''])
  }
  for (const el of host.querySelectorAll<HTMLElement>('[data-de-fit]')) {
    const number = el.dataset.deFit === '#'
    let node = el.firstChild
    // (a number that is a link)
    if (number && node?.nodeName === 'A' && !node.nextSibling) node = node.firstChild
    if (!node) continue
    /** clipped, whatever is in it; else cut: a text and nothing beside it */
    const whole = !number && (file || el.dataset.deFit === 'runs')
    if (!whole && (node.nodeType !== Node.TEXT_NODE || node.nextSibling)) continue
    const s = el.textContent!
    range.selectNodeContents(el)
    const t = range.getBoundingClientRect()
    const b = el.getBoundingClientRect()
    const over = Number(el.dataset.deOver ?? 0)
    // the padding box: what overflow: hidden would show
    const left = b.left + el.clientLeft + Math.min(0, over) - 0.5
    const right = b.left + el.clientLeft + el.clientWidth + Math.max(0, over) + 0.5
    const cs = view.getComputedStyle(el)
    const wraps = cs.whiteSpace !== 'pre' && cs.whiteSpace !== 'nowrap'
    if (t.left >= left && t.right <= right && !(file && !number && !wraps && t.width * WIDER > right - left)) continue
    if (number) {
      const room = el.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight)
      cuts.push([node as Text, '#'.repeat(Math.max(1, Math.floor(room / (t.width / s.length))))])
    } else if (whole || over < 0 || wraps || RTL.test(s)) {
      // characters out of visual order, or lines wrapped
      clips.push([el, over])
    } else {
      const text = node as Text
      const lines: string[] = []
      let start = 0
      for (const line of s.split('\n')) {
        const end = start + line.length
        // a line's characters run left to right: keep those inside the cell
        let i = search(start, end, (k) => box(text, k).left >= left)
        let j = search(i, end, (k) => box(text, k).right > right)
        if (/[\udc00-\udfff]/.test(s[i] ?? '')) i++
        if (/[\ud800-\udbff]/.test(s[j - 1] ?? '')) j--
        lines.push(s.slice(i, Math.max(i, j)))
        start = end + 1
      }
      cuts.push([text, lines.join('\n')])
    }
  }
  // writes after all reads: one layout
  for (const [text, s] of cuts) text.data = s
  for (const [el, over] of clips) {
    if (over) el.style.clipPath = over > 0 ? `inset(0 ${-over}px 0 0)` : `inset(0 0 0 ${over}px)`
    else el.style.overflow = 'hidden'
  }
  for (const [el, s] of texts) el.textContent = s
}

interface Mounted {
  frame: HTMLIFrameElement
  doc: Document
  host: HTMLElement
  dispose(): void
}

/**
 * The list items of a document (`data-li`: level and kind) that stand one after another, each in a list element of its
 * own around its paragraph, which keeps its look; a deeper level is a list in the item above it. (On the screen, where
 * the text is edited, no element can be added: a screen reader is told by roles there.)
 */
function listElements(host: HTMLElement) {
  const doc = host.ownerDocument
  const items = [...host.querySelectorAll<HTMLElement>('[data-li]')]
  let open: { level: number; kind: string; list: HTMLElement }[] = []
  let next: Element | null = null
  for (const el of items) {
    const [level, kind] = el.dataset.li!.split(' ')
    const depth = Number(level)
    // (an item that does not follow the one before it starts lists of its own)
    if (el !== next) open = []
    next = el.nextElementSibling
    while (open.length && open[open.length - 1].level > depth) open.pop()
    if (open.length && open[open.length - 1].level === depth && open[open.length - 1].kind !== kind) open.pop()
    const li = doc.createElement('li')
    if (!open.length || open[open.length - 1].level < depth) {
      const list = doc.createElement(kind)
      const above = open[open.length - 1]?.list.lastElementChild
      if (above) above.append(list)
      else {
        list.className = 'de-print-list'
        el.before(list)
      }
      open.push({ level: depth, kind, list })
    }
    open[open.length - 1].list.append(li)
    li.append(el)
    el.removeAttribute('data-li')
  }
}

/** an id is once in a page: of a bookmark the file has twice, the first */
function oneOfEach(host: HTMLElement) {
  const seen = new Set<string>()
  for (const el of host.querySelectorAll('a[id]:empty')) {
    if (seen.has(el.id)) el.remove()
    else seen.add(el.id)
  }
}

/** adds the content's own font files to the frame, and reads them before it is laid out */
async function addFonts(doc: Document, fonts: NonNullable<Printable['fonts']>) {
  const { FontFace: Face } = doc.defaultView as Window & typeof globalThis
  await Promise.all(
    fonts.map(async (f) => {
      try {
        const face = new Face(f.family, f.bytes as Uint8Array<ArrayBuffer>, { weight: String(f.weight), style: f.italic ? 'italic' : 'normal' })
        doc.fonts.add(face)
        await face.load()
      } catch (e) {
        // a file the browser refuses: its text is drawn in another font
        console.warn(`[office-engine] a font of the printed pages could not be read: ${(e as Error).message}`)
      }
    }),
  )
}

/** renders the printable into an off-screen same-origin iframe (keeps host page CSS out) */
async function mount(p: Printable, title: string, strings: Strings, { signal, file = false }: { signal?: AbortSignal; file?: boolean } = {}): Promise<Mounted> {
  const frame = document.createElement('iframe')
  frame.setAttribute('aria-hidden', 'true')
  frame.tabIndex = -1
  frame.style.cssText = 'position:fixed;left:-20000px;top:0;width:1100px;height:800px;border:0;visibility:hidden'
  document.body.appendChild(frame)
  const doc = frame.contentDocument!
  doc.open()
  doc.write('<!doctype html><html><head><meta charset="utf-8"></head><body></body></html>')
  doc.close()
  doc.title = title
  if (p.lang) doc.documentElement.lang = p.lang
  const style = doc.createElement('style')
  style.textContent = cssFor(p)
  doc.head.appendChild(style)
  const host = doc.createElement('div')
  host.className = p.flow ? 'de-print de-flow' : 'de-print'
  // (laid out as wide as the paper: the tabs are measured on lines of the document's width)
  if (p.flow) frame.style.width = `${Math.ceil(p.flow.width) + 40}px`
  doc.body.appendChild(host)
  // (pictured pages are written as they are: React, rendering into the host later, would take them out again)
  const root = p.paper ? undefined : createRoot(host)
  root?.render(<StringsProvider strings={strings}>{p.node}</StringsProvider>)
  let disposed = false
  const dispose = () => {
    if (disposed) return
    disposed = true
    root?.unmount()
    frame.remove()
  }
  try {
    // the host's fonts, as the pages were laid out with them (waited for with the document's own fonts)
    copyFonts(doc)
    if (p.fonts?.length) await addFonts(doc, p.fonts)
    for (let i = 0; i < (p.paper?.length ?? 0); i += PAGES_A_TURN) {
      signal?.throwIfAborted()
      host.insertAdjacentHTML('beforeend', p.paper!.slice(i, i + PAGES_A_TURN).map((s) => `<div class="de-print-page de-print-paper" style="width:${s.w}px;height:${s.h}px">${s.svg}</div>`).join(''))
      await sleep(0)
    }
    await settle(doc, host)
    fitText(host, file)
    // (the tab stops of a Word document: as on the screen)
    layoutTabs(host)
    if (p.flow) flowTabs(host)
    listElements(host)
    // (the floats of a Word document's pages: where the pages stand now, with their pictures and fonts in)
    placeFloats(host)
    oneOfEach(host)
    signal?.throwIfAborted()
  } catch (e) {
    dispose()
    throw e
  }
  return { frame, doc, host, dispose }
}

let printing: Mounted | null = null

/** Opens the browser print dialog for the content (choose "Save as PDF" there). */
export async function printDocument(p: Printable, title: string, strings: Strings, signal?: AbortSignal): Promise<void> {
  printing?.dispose()
  const m = await mount(p, title, strings, { signal })
  printing = m
  // (notes at the feet of their pages: a PDF made of this leads from a mark to its note and back)
  linkNotes(m.host)
  const w = m.frame.contentWindow!
  const cleanup = () => {
    if (printing === m) printing = null
    // give the print pipeline a moment before the frame goes away
    setTimeout(() => m.dispose(), 1000)
  }
  w.addEventListener('afterprint', cleanup, { once: true })
  setTimeout(cleanup, 10 * 60_000)
  // the PDF file name proposed by "Save as PDF" comes from the top document's title in some browsers
  const prev = document.title
  document.title = title
  try {
    w.focus()
    // Safari prints the whole page with frame.print(); execCommand prints the frame there
    let ok = false
    try {
      ok = w.document.execCommand('print', false)
    } catch {
      ok = false
    }
    if (!ok) w.print()
  } finally {
    document.title = prev
  }
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

function toDataUrl(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader()
    r.onload = () => resolve(r.result as string)
    r.onerror = () => reject(r.error)
    r.readAsDataURL(blob)
  })
}

/** each reference to a note listed leads there, and the note back to the first of them */
function linkNotes(host: HTMLElement) {
  for (const ref of host.querySelectorAll<HTMLElement>('[data-note]')) {
    const key = ref.dataset.note!
    if (!host.querySelector(`[id="${CSS.escape(`note-${key}`)}"]`)) continue
    const link = host.ownerDocument.createElement('a')
    link.href = `#note-${key}`
    if (!host.querySelector(`[id="${CSS.escape(`noteref-${key}`)}"]`)) link.id = `noteref-${key}`
    link.append(...ref.childNodes)
    ref.append(link)
  }
}

/**
 * Each picture (`<img>`) shown more than once becomes an element of its size whose background is the picture, named by a
 * class: the rules returned hold each address once.
 */
function sharedPictures(host: HTMLElement): string {
  const by = new Map<string, HTMLImageElement[]>()
  for (const img of host.querySelectorAll('img')) {
    const src = img.getAttribute('src')
    // (an SVG picture has a data: URL from the start; a very short one costs less than the rule would)
    if (!src || !(src.startsWith('blob:') || (src.length > 1000 && /^data:image\/[\w+.-]+;base64,[\w+/=]*$/.test(src)))) continue
    const had = by.get(src)
    if (had) had.push(img)
    else by.set(src, [img])
  }
  let rules = ''
  let n = 0
  for (const [src, all] of by) {
    if (all.length < 2) continue
    const name = `de-shared-${++n}`
    rules += `.${name} { background: url("${src}") 0 0 / 100% 100% no-repeat; }\n`
    for (const img of all) {
      const span = host.ownerDocument.createElement('span')
      for (const a of img.attributes) if (a.name !== 'src' && a.name !== 'alt' && a.name !== 'draggable') span.setAttribute(a.name, a.value)
      span.classList.add(name)
      if (img.alt) (span.setAttribute('role', 'img'), span.setAttribute('aria-label', img.alt))
      img.replaceWith(span)
    }
  }
  return rules
}

/** Standalone web page of the content (pictures embedded). */
export async function exportHtml(p: Printable, title: string, strings: Strings): Promise<Blob> {
  title = p.title ?? title
  const m = await mount(p.after ? { ...p, node: [p.node, <Fragment key="after">{p.after}</Fragment>] } : p, title, strings, { file: true })
  try {
    linkNotes(m.host)
    let shared = p.sharePictures ? sharedPictures(m.host) : ''
    let body = m.host.outerHTML.replace(/ contenteditable="(?:true|false)"| data-de-(?:fit="(?:#|runs)?"|over="-?[\d.]+")/g, '')
    const blobs = new Set((body + shared).match(/blob:[^"'()\s&]+/g) ?? [])
    for (const url of blobs) {
      try {
        const data = await toDataUrl(await (await fetch(url)).blob())
        body = body.split(url).join(data)
        shared = shared.split(url).join(data)
      } catch {
        // revoked: the picture is left out
      }
    }
    const html =
      `<!doctype html>\n<html${p.lang ? ` lang="${esc(p.lang).replace(/"/g, '&quot;')}"` : ''}${p.dir ? ` dir="${p.dir}"` : ''}><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">` +
      `<title>${esc(title)}</title><style>${cssFor(p)}${shared}</style></head><body>${body}</body></html>\n`
    return new Blob([html], { type: 'text/html;charset=utf-8' })
  } finally {
    m.dispose()
  }
}
