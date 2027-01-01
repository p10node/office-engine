/**
 * How a sheet is printed, as Excel reads it: the paper and its margins, the scale or the pages to fit it to, the cells
 * printed (print areas), the rows and columns repeated on each page (print titles), manual page breaks, the order of
 * the pages, the header and footer, gridlines and headings. Read from the sheet's `<pageSetup>`, `<printOptions>`,
 * `<pageMargins>`, `<sheetPr><pageSetUpPr>`, `<headerFooter>`, `<rowBreaks>` / `<colBreaks>` (kept by the sheet's
 * reader as `PageRaw`) and the workbook's `_xlnm.Print_Area` / `_xlnm.Print_Titles` names.
 */
import { dict } from '../dict'
import { kid, kids, type XEl } from '../xml'
import type { Shift } from './follow'
import { MAX_COL, MAX_ROWS } from './limits'
import type { Merge } from './types'

/** the elements of a sheet that say how it is printed, as the sheet's reader keeps them */
export interface PageRaw {
  setup?: Record<string, string>
  options?: Record<string, string>
  margins?: Record<string, string>
  /** `<sheetPr><pageSetUpPr>` (fitToPage) */
  pr?: Record<string, string>
  /** `<headerFooter>`: its attributes (`a`) and the text of its headers and footers by element name */
  hf?: { a?: Record<string, string>; [part: string]: string | Record<string, string> | undefined }
  /** manual breaks: the first row / column (from 0) of a new page */
  rowBreaks?: number[]
  colBreaks?: number[]
}

export interface HeaderFooterSet {
  header?: string
  footer?: string
}

export interface PageSetup {
  /** the paper, px (portrait: w < h, whatever the orientation) */
  paperW: number
  paperH: number
  landscape: boolean
  /** px */
  margins: { left: number; right: number; top: number; bottom: number; header: number; footer: number }
  /** percent (10-400): the scale when the sheet is not fitted to pages */
  scale: number
  /** fitted to so many pages wide and tall (0: as many as it takes) */
  fit?: { w: number; h: number }
  hCenter: boolean
  vCenter: boolean
  gridLines: boolean
  headings: boolean
  /** printed without colours: no fills, text and lines black */
  blackAndWhite: boolean
  /** what a cell with an error prints: the error, nothing, "--" or "#N/A" */
  errors: 'displayed' | 'blank' | 'dash' | 'NA'
  /** 'down' (down, then over: Excel's default) or 'over' (over, then down) */
  order: 'down' | 'over'
  /** the number of the first page, when the sheet sets it */
  firstPage?: number
  /** the header and footer of odd (all) pages, even pages and the first page */
  odd: HeaderFooterSet
  even?: HeaderFooterSet
  first?: HeaderFooterSet
  /** the header and footer are scaled with the sheet (default) */
  scaleHf: boolean
  /** their left and right parts line up with the page's margins (default), not with the paper's edge at the header's margin */
  alignHf: boolean
  rowBreaks: number[]
  colBreaks: number[]
}

const IN = 96
const MM = 96 / 25.4

/** paper sizes by the code of `<pageSetup paperSize>` (the Windows DMPAPER codes): width and height, px */
const PAPER: Record<number, [number, number]> = (() => {
  const inch = (w: number, h: number): [number, number] => [w * IN, h * IN]
  const mm = (w: number, h: number): [number, number] => [w * MM, h * MM]
  return {
    1: inch(8.5, 11), 2: inch(8.5, 11), 3: inch(11, 17), 4: inch(17, 11), 5: inch(8.5, 14), 6: inch(5.5, 8.5), 7: inch(7.25, 10.5),
    8: mm(297, 420), 9: mm(210, 297), 10: mm(210, 297), 11: mm(148, 210), 12: mm(257, 364), 13: mm(182, 257), 14: inch(8.5, 13),
    15: mm(215, 275), 16: inch(10, 14), 17: inch(11, 17), 18: inch(8.5, 11), 19: inch(3.875, 8.875), 20: inch(4.125, 9.5),
    21: inch(4.5, 10.375), 22: inch(4.75, 11), 23: inch(5, 11.5), 24: inch(17, 22), 25: inch(22, 34), 26: inch(34, 44),
    27: mm(110, 220), 28: mm(162, 229), 29: mm(324, 458), 30: mm(229, 324), 31: mm(114, 162), 32: mm(114, 229), 33: mm(250, 353),
    34: mm(176, 250), 35: mm(176, 125), 36: mm(110, 230), 37: inch(3.875, 7.5), 38: inch(3.625, 6.5), 39: inch(14.875, 11),
    40: inch(8.5, 12), 41: inch(8.5, 13), 42: mm(250, 353), 43: mm(100, 148), 44: inch(9, 11), 45: inch(10, 11), 46: inch(15, 11),
    47: mm(220, 220), 50: inch(9.5, 12), 51: inch(9.5, 15), 52: inch(11.69, 18), 53: mm(236, 322), 54: inch(8.5, 11), 55: mm(210, 297),
    56: inch(9.5, 12), 57: mm(227, 356), 58: mm(305, 487), 59: inch(8.5, 12.69), 60: mm(210, 330), 61: mm(148, 210), 62: mm(182, 257),
    63: mm(322, 445), 64: mm(174, 235), 65: mm(201, 276), 66: mm(420, 594), 67: mm(297, 420), 68: mm(322, 445), 69: mm(200, 148),
    70: mm(105, 148),
  }
})()

/** `210mm`, `8.5in`, `21cm`: a length of `paperWidth` / `paperHeight`, px */
function length(v: string | undefined): number | undefined {
  const m = v && /^\s*([\d.]+)\s*(mm|cm|in)\s*$/i.exec(v)
  if (!m) return undefined
  const n = Number(m[1])
  if (!(n > 0) || n > 10_000) return undefined
  const unit = m[2].toLowerCase()
  return unit === 'in' ? n * IN : unit === 'cm' ? n * 10 * MM : n * MM
}

const on = (v: string | undefined) => v === '1' || v === 'true'
const off = (v: string | undefined) => v === '0' || v === 'false'

function number(v: string | undefined, dflt: number, min: number, max: number): number {
  if (v === undefined) return dflt
  const n = Number(v)
  return Number.isFinite(n) ? Math.min(max, Math.max(min, n)) : dflt
}

/** what a sheet says of how it is printed, its rows and columns moved since it was read where `shifts` moved them */
export function pageSetup(raw: PageRaw | undefined, shifts: Shift[] = []): PageSetup {
  const s = raw?.setup ?? {}
  const o = raw?.options ?? {}
  const m = raw?.margins
  let [paperW, paperH] = PAPER[number(s.paperSize, 1, 0, 1000)] ?? PAPER[1]
  const w = length(s.paperWidth)
  const h = length(s.paperHeight)
  if (w && h) [paperW, paperH] = [w, h]
  // (the margins Excel gives a new sheet: Normal)
  const margin = (k: string, dflt: number) => number(m?.[k], dflt, 0, 50) * IN
  const fitToPage = on(raw?.pr?.fitToPage)
  const hfa = raw?.hf?.a ?? {}
  const text = (k: string) => {
    const v = raw?.hf?.[k]
    return typeof v === 'string' && v ? v : undefined
  }
  const set = (h: string, f: string): HeaderFooterSet => ({ ...(text(h) ? { header: text(h) } : {}), ...(text(f) ? { footer: text(f) } : {}) })
  const firstPage = on(s.useFirstPageNumber) && s.firstPageNumber !== undefined ? Math.trunc(number(s.firstPageNumber, 1, -32768, 32767)) : undefined
  return {
    paperW,
    paperH,
    landscape: s.orientation === 'landscape',
    margins: { left: margin('left', 0.7), right: margin('right', 0.7), top: margin('top', 0.75), bottom: margin('bottom', 0.75), header: margin('header', 0.3), footer: margin('footer', 0.3) },
    scale: Math.round(number(s.scale, 100, 10, 400)),
    ...(fitToPage ? { fit: { w: Math.round(number(s.fitToWidth, 1, 0, 32767)), h: Math.round(number(s.fitToHeight, 1, 0, 32767)) } } : {}),
    hCenter: on(o.horizontalCentered),
    vCenter: on(o.verticalCentered),
    gridLines: on(o.gridLines),
    headings: on(o.headings),
    blackAndWhite: on(s.blackAndWhite),
    errors: s.errors === 'blank' || s.errors === 'dash' || s.errors === 'NA' ? s.errors : 'displayed',
    order: s.pageOrder === 'overThenDown' ? 'over' : 'down',
    ...(firstPage !== undefined ? { firstPage } : {}),
    odd: set('oddHeader', 'oddFooter'),
    ...(on(hfa.differentOddEven) ? { even: set('evenHeader', 'evenFooter') } : {}),
    ...(on(hfa.differentFirst) ? { first: set('firstHeader', 'firstFooter') } : {}),
    scaleHf: !off(hfa.scaleWithDoc),
    alignHf: !off(hfa.alignWithMargins),
    rowBreaks: shiftBreaks(raw?.rowBreaks ?? [], shifts, 'row', MAX_ROWS),
    colBreaks: shiftBreaks(raw?.colBreaks ?? [], shifts, 'col', MAX_COL),
  }
}

/** breaks where the rows / columns inserted and deleted since the sheet was read put them, in order, each once */
function shiftBreaks(breaks: number[], shifts: Shift[], axis: 'row' | 'col', max: number): number[] {
  let out = breaks
  for (const sh of shifts) {
    if (sh.axis !== axis) continue
    out = out.flatMap((b) => {
      if (b < sh.at) return [b]
      // a deleted row that started a page: the page starts at the row after it
      if (sh.delta < 0 && b < sh.at - sh.delta) return [sh.at]
      return [b + sh.delta]
    })
  }
  return [...new Set(out.filter((b) => b > 0 && b < max))].sort((a, b) => a - b)
}

// ------------------------------------------------------------------------------------------ print areas and titles

export interface PrintNames {
  /** the cells printed: one or more areas, each printed on pages of its own */
  areas?: Merge[]
  /** rows repeated at the top of each page, and columns at its left */
  titleRows?: [number, number]
  titleCols?: [number, number]
}

/** areas of a print area read, at most: each is printed on pages of its own */
export const MAX_PRINT_AREAS = 1000

/**
 * A defined name's areas: `'Sheet 1'!$A$1:$D$9,Sheet1!$F:$G,$3:$4` (whole columns and rows reach the sheet's edge), the
 * first `MAX_PRINT_AREAS` of them
 */
export function nameAreas(text: string): Merge[] {
  const out: Merge[] = []
  for (const part of splitTop(text)) {
    if (out.length >= MAX_PRINT_AREAS) break
    // the sheet's name before the last "!" outside quotes
    const ref = part.replace(/^.*!/, '').replace(/\$/g, '').trim()
    const a = areaOf(ref)
    if (a) out.push(a)
  }
  return out
}

/** an address as a print area is written with, its sheet before it or not (a space in its name without quotes too); any other text is a formula (`OFFSET(…)`, a name) */
const ADDRESS = /^(?:(?:'(?:[^']|'')*'|[^'!(),":]*)!)?\$?(?:[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|[A-Z]{1,3}:\$?[A-Z]{1,3}|\d+:\$?\d+)$/i

/** the parts of a list separated by commas, not those inside quotes */
function splitTop(text: string): string[] {
  const out: string[] = []
  let cur = ''
  let quoted = false
  for (const ch of text) {
    if (ch === "'") quoted = !quoted
    if (ch === ',' && !quoted) {
      out.push(cur)
      cur = ''
    } else cur += ch
  }
  out.push(cur)
  return out.map((s) => s.trim()).filter(Boolean)
}

function colOf(s: string): number {
  let c = 0
  for (const ch of s.toUpperCase()) c = c * 26 + (ch.charCodeAt(0) - 64)
  return c - 1
}

/** `A1:D9`, `A1`, `A:B`, `3:4` as an area (from 0); undefined when it is none of those or off the sheet */
function areaOf(ref: string): Merge | undefined {
  const [a, b = a] = ref.split(':')
  const cell = /^([A-Za-z]{1,3})(\d{1,7})$/
  const ca = cell.exec(a)
  const cb = cell.exec(b)
  let area: Merge | undefined
  if (ca && cb) area = { r0: Number(ca[2]) - 1, c0: colOf(ca[1]), r1: Number(cb[2]) - 1, c1: colOf(cb[1]) }
  else if (/^[A-Za-z]{1,3}$/.test(a) && /^[A-Za-z]{1,3}$/.test(b)) area = { r0: 0, c0: colOf(a), r1: MAX_ROWS - 1, c1: colOf(b) }
  else if (/^\d{1,7}$/.test(a) && /^\d{1,7}$/.test(b)) area = { r0: Number(a) - 1, c0: 0, r1: Number(b) - 1, c1: MAX_COL - 1 }
  if (!area) return undefined
  const r0 = Math.min(area.r0, area.r1)
  const r1 = Math.max(area.r0, area.r1)
  const c0 = Math.min(area.c0, area.c1)
  const c1 = Math.max(area.c0, area.c1)
  if (r0 < 0 || c0 < 0 || r1 >= MAX_ROWS || c1 >= MAX_COL) return undefined
  return { r0, c0, r1, c1 }
}

/**
 * The print area and titles of a sheet, from the workbook's `<definedNames>`. `localSheetId` counts every sheet the
 * workbook lists (chart sheets too), so the sheet is found by its name among them. `areasOf`: the cells a formula
 * gives now, for an area that grows with the sheet (`OFFSET(…,COUNTA(…),…)`); undefined where it cannot be read.
 */
export async function printNames(workbook: XEl | undefined, sheetName: string, areasOf?: (formula: string) => Promise<Merge[] | undefined>): Promise<PrintNames> {
  const listed = kids(kid(workbook, 'sheets'), 'sheet').map((s) => (s.a.name ?? '').toLowerCase())
  const at = listed.indexOf(sheetName.toLowerCase())
  const out: PrintNames = {}
  if (at < 0) return out
  for (const n of kids(kid(workbook, 'definedNames'), 'definedName')) {
    if (n.a.localSheetId === undefined || Number(n.a.localSheetId) !== at) continue
    const name = (n.a.name ?? '').toLowerCase()
    if (name !== '_xlnm.print_area' && name !== '_xlnm.print_titles') continue
    const text = n.t.trim()
    // a name that no longer points anywhere (#REF!) prints nothing of its own
    if (!text || /#REF!/i.test(text)) continue
    const formula = !splitTop(text).every((part) => ADDRESS.test(part))
    const areas = (formula && (await areasOf?.(text))) || nameAreas(text)
    if (name === '_xlnm.print_area') {
      if (areas.length) out.areas = areas.slice(0, MAX_PRINT_AREAS)
    } else {
      for (const a of areas) {
        if (a.c0 === 0 && a.c1 === MAX_COL - 1) out.titleRows = [a.r0, a.r1]
        else if (a.r0 === 0 && a.r1 === MAX_ROWS - 1) out.titleCols = [a.c0, a.c1]
      }
    }
  }
  return out
}

// ------------------------------------------------------------------------------------------ header and footer

/** a piece of a header or footer: text with its font, or a field filled in when the page is drawn */
export interface HfRun {
  text: string
  /** a field: the page's number, the number of pages, the date, the time, the sheet's name, the file's name */
  field?: 'page' | 'pages' | 'date' | 'time' | 'sheet' | 'file' | 'path'
  /** added to the page's number (`&P+1`) */
  add?: number
  font?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  /** pt */
  size?: number
  /** #rrggbb */
  color?: string
  va?: 'superscript' | 'subscript'
}

export interface HfParts {
  left: HfRun[]
  center: HfRun[]
  right: HfRun[]
}

/**
 * A header or footer as Excel writes it: `&L`, `&C`, `&R` start its left, centre and right parts; `&P` the page's
 * number (`&P+2`), `&N` the pages, `&D` / `&T` the date and time, `&A` the sheet's name, `&F` / `&Z` the file's name
 * and path; `&"Font,Bold Italic"`, `&12`, `&B`, `&I`, `&U`, `&E`, `&S`, `&X`, `&Y`, `&Krrggbb` its font; `&&` an "&".
 * Pictures (`&G`) are not drawn.
 */
export function parseHeaderFooter(text: string): HfParts {
  const parts: HfParts = { left: [], center: [], right: [] }
  let side: keyof HfParts = 'center'
  let st: Omit<HfRun, 'text' | 'field' | 'add'> = {}
  const push = (run: HfRun) => {
    const list = parts[side]
    const last = list[list.length - 1]
    if (!run.field && last && !last.field && sameStyle(last, run)) last.text += run.text
    else list.push(run)
  }
  let i = 0
  while (i < text.length) {
    const ch = text[i]
    if (ch !== '&' || i + 1 >= text.length) {
      push({ ...st, text: ch })
      i++
      continue
    }
    const code = text[i + 1]
    i += 2
    switch (code) {
      case '&':
        push({ ...st, text: '&' })
        break
      case 'L':
      case 'C':
      case 'R':
        side = code === 'L' ? 'left' : code === 'C' ? 'center' : 'right'
        // each part starts in the default font
        st = {}
        break
      case 'P':
      case 'N': {
        const run: HfRun = { ...st, text: '', field: code === 'P' ? 'page' : 'pages' }
        if (code === 'P') {
          const m = /^([+-])(\d{1,5})/.exec(text.slice(i))
          if (m) {
            run.add = (m[1] === '-' ? -1 : 1) * Number(m[2])
            i += m[0].length
          }
        }
        push(run)
        break
      }
      case 'D':
        push({ ...st, text: '', field: 'date' })
        break
      case 'T':
        push({ ...st, text: '', field: 'time' })
        break
      case 'A':
        push({ ...st, text: '', field: 'sheet' })
        break
      case 'F':
        push({ ...st, text: '', field: 'file' })
        break
      case 'Z':
        push({ ...st, text: '', field: 'path' })
        break
      case 'B':
        st = { ...st, bold: !st.bold }
        break
      case 'I':
        st = { ...st, italic: !st.italic }
        break
      case 'U':
      case 'E':
        st = { ...st, underline: !st.underline }
        break
      case 'S':
        st = { ...st, strike: !st.strike }
        break
      case 'X':
        st = { ...st, va: st.va === 'superscript' ? undefined : 'superscript' }
        break
      case 'Y':
        st = { ...st, va: st.va === 'subscript' ? undefined : 'subscript' }
        break
      case 'K': {
        const m = /^[0-9A-Fa-f]{6}/.exec(text.slice(i))
        if (m) {
          st = { ...st, color: '#' + m[0].toLowerCase() }
          i += 6
        } else {
          // a theme color (`&K01+000`): its digits, not drawn
          const t = /^\d\d[+-]\d{3}/.exec(text.slice(i))
          if (t) i += t[0].length
        }
        break
      }
      case '"': {
        const end = text.indexOf('"', i)
        const spec = end < 0 ? text.slice(i) : text.slice(i, end)
        i = end < 0 ? text.length : end + 1
        const [font, style = ''] = spec.split(',')
        const next = { ...st }
        if (font && font !== '-') next.font = font.trim()
        if (style) {
          const low = style.toLowerCase()
          next.bold = /bold|fett|gras|negrita|grassetto/.test(low)
          next.italic = /italic|kursiv|italique|cursiva|corsivo|oblique/.test(low)
        }
        st = next
        break
      }
      case 'G':
      case 'O':
      case 'H':
        break
      default:
        if (/\d/.test(code)) {
          const m = /^\d*/.exec(text.slice(i))!
          const size = Number(code + m[0])
          i += m[0].length
          if (size > 0 && size <= 409) st = { ...st, size }
        } else push({ ...st, text: code })
    }
  }
  return parts
}

/**
 * The parts of a header or footer cut to `max` characters of text each (a field counts for 32): true when one was cut.
 */
export function limitHeaderFooter(parts: HfParts, max: number): boolean {
  let cut = false
  for (const side of ['left', 'center', 'right'] as const) {
    let room = max
    const kept: HfRun[] = []
    for (const run of parts[side]) {
      const need = run.field ? 32 : run.text.length
      if (need <= room) {
        kept.push(run)
        room -= need
      } else {
        cut = true
        if (!run.field && room > 0) kept.push({ ...run, text: run.text.slice(0, room) })
        break
      }
    }
    parts[side] = kept
  }
  return cut
}

function sameStyle(a: HfRun, b: HfRun): boolean {
  return a.font === b.font && a.bold === b.bold && a.italic === b.italic && a.underline === b.underline && a.strike === b.strike && a.size === b.size && a.color === b.color && a.va === b.va
}

/** the header and footer of a page: the first page's, an even page's, or the odd pages' (all of them by default) */
export function hfFor(setup: PageSetup, nth: number, number: number): HeaderFooterSet {
  if (nth === 0 && setup.first) return setup.first
  if (setup.even && number % 2 === 0) return setup.even
  return setup.odd
}

/** the paper's width and height as the page is turned, px */
export const pageSize = (s: PageSetup): { w: number; h: number } => {
  const a = Math.min(s.paperW, s.paperH)
  const b = Math.max(s.paperW, s.paperH)
  // (a paper given wider than tall keeps that when portrait: it is the custom size asked for)
  if (s.paperW > s.paperH) return s.landscape ? { w: s.paperH, h: s.paperW } : { w: s.paperW, h: s.paperH }
  return s.landscape ? { w: b, h: a } : { w: a, h: b }
}

export const PAPER_NAMES: Record<string, number> = dict({ letter: 1, legal: 5, a3: 8, a4: 9, a5: 11, tabloid: 3, ledger: 4, executive: 7 })
