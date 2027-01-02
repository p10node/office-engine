import { hex } from '../../core/html'
import { declaredBy, type Declared } from '../../core/htmlcss'
import { safeHref } from '../../core/url'
import { parseTsv, tsvCell } from '../../core/xlsx/clip'
import { isDateFormat, isPercentFormat, numberShown, POINT, type ShownSigns } from '../../core/xlsx/numfmt'
import type { CellCss, PastedSheetCell } from '../../core/xlsx/types'

/** the attribute of the HTML a copy puts on the clipboard: which copy it is */
const COPY = 'data-office-engine-copy'
/** past this many cells, all that a paste takes here, a copy writes no table: it is told by its text */
const HTML_CELLS = 100_000

/** an id no other copy has, of this viewer or another */
export const newCopyId = () => `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`

/** HTML that shows nothing and says which copy is on its way: put on the clipboard while its cells are being read */
export const copyMark = (id: string) => `<span ${COPY}="${id}"></span>`

/** a copied cell besides its words: how it looks and reads, for the programs that take HTML */
export interface CopiedCell {
  css?: CellCss
  numFmt?: string
  /** its value is text: not to be read as a number where it is pasted */
  text?: boolean
  /** its value, where it is a number (a date as its serial from 1900) or a truth value */
  value?: number | boolean
  /** [rows, columns] of the copy it is merged over */
  span?: [number, number]
}

/** in place of a format's code: a date as the settings of whoever reads it have it (the built-in format 14) */
export const SHORT_DATE = 'Short Date'

const VALIGN: Record<string, string> = { 'flex-start': 'top', center: 'middle', 'flex-end': 'bottom' }

const attr = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

/** the formats LibreOffice has of its own, besides those of percentages */
const LIBRE = new Set(['0', '0.00', '#,##0', '#,##0.00', '0.00E+00', '# ?/?', '# ??/??', 'MM/DD/YYYY', 'YYYY-MM-DD', 'MM/DD/YYYY HH:MM:SS', 'YYYY-MM-DD HH:MM:SS', 'HH:MM', 'HH:MM:SS', 'HH:MM AM/PM', 'HH:MM:SS AM/PM', '[HH]:MM:SS', 'MM:SS.00'])

/**
 * The format of its own LibreOffice is told for a number of the format `code` ('': General). It knows no other one in
 * what it pastes (25.8): with a code it does not have, a date shows as the number of its day. So a date gets the form
 * that is read alike everywhere, and a number the one with as many digits, or all it has.
 */
export function libreFormat(code: string | undefined): string {
  if (!code || /^general$/i.test(code) || code === '@') return code === '@' ? '@' : ''
  if (code === SHORT_DATE) return 'YYYY-MM-DD'
  const bare = code.split(';')[0].replace(/"[^"]*"|\\.|[_*].|\[(?!(?:h+|m+|s+)\])[^\]]*\]/gi, '').trim()
  const own = bare.toUpperCase()
  if (LIBRE.has(own)) return own
  if (isDateFormat(code)) {
    if (bare.includes('[')) return '[HH]:MM:SS'
    const hours = /[hs]/i.test(bare)
    if (!hours || /[dy]|mmm/i.test(bare)) return hours ? 'YYYY-MM-DD HH:MM:SS' : 'YYYY-MM-DD'
    return (/s/i.test(bare) ? 'HH:MM:SS' : 'HH:MM') + (/am\/pm|a\/p/i.test(bare) ? ' AM/PM' : '')
  }
  const decimals = /\.([0#?]*)/.exec(bare)?.[1].length ?? 0
  if (isPercentFormat(code)) return decimals ? '0.00%' : '0%'
  if (/E[-+]/i.test(bare)) return '0.00E+00'
  // (thousands and millions left out of what is shown, parts, no digits at all, or more of them than it has a format for)
  if (/[0#?],+(?![0#?,])|\//.test(bare) || !/[0#?]/.test(bare) || decimals > 2) return ''
  return (/[0#],[0#]/.test(bare) ? '#,##0' : '0') + (decimals ? '.00' : '')
}

/** `v` in JSON without a decimal point, all its digits: LibreOffice reads the number by the signs of its language, and 0.33 as 0 where that is a comma */
function wholeJson(v: number): string {
  const [, sign, whole, part = '', e = '0'] = /^(-?)(\d+)(?:\.(\d+))?(?:e([-+]\d+))?$/.exec(String(v))!
  const exponent = Number(e) - part.length
  return sign + ((whole + part).replace(/^0+(?=\d)/, '') + (exponent ? `e${exponent}` : ''))
}

/**
 * What the cell holds, in the marks each program reads: `x:` Excel, `sdval` and `sdnum` LibreOffice in a table. It reads
 * `data-sheets-` alone in a cell that is no table, as Google Sheets writes one (`alone`), and takes some formats of
 * numbers there for amounts of money: a number has none.
 */
function marksOf({ text, value, numFmt }: CopiedCell, words: string, alone: boolean): string {
  const sheets = (kind: number, v: string, format?: string) => ` data-sheets-root="1" data-sheets-value="${attr(`{"1":${kind},"${kind}":${v}}`)}"${format ? ` data-sheets-numberformat="${attr(`{"1":2,"2":"${format}","3":1}`)}"` : ''}`
  if (text) return ' x:str' + (alone ? sheets(2, JSON.stringify(words)) : /^[^\p{L}]*\d|^(?:true|false)$/iu.test(words) ? ' sdnum="1033;0;@"' : '')
  if (typeof value === 'number') {
    const format = libreFormat(numFmt)
    if (alone) return ` x:num="${value}"${sheets(3, wholeJson(value), /[HY:]/.test(format) ? format : 'General')}`
    return ` x:num="${value}" sdval="${value}" sdnum="1033;${format && `${format.endsWith('%') ? 1033 : 0};${format}`}"`
  }
  if (value === undefined) return ''
  return ` x:bool="${value ? 'TRUE' : 'FALSE'}"${alone ? '' : ` sdval="${value ? 1 : 0}" sdnum="1033;1033;BOOLEAN"`}`
}

/** the declarations of a copied cell that shows `words`, and the marks the programs read its number format and its value by */
function dressed(cell: CopiedCell | undefined, words: string, alone = false): { style: string; marks: string } {
  const css = cell?.css ?? {}
  const out = ['white-space:pre-wrap']
  const say = (property: string, value: string | number | undefined) => value !== undefined && value !== '' && out.push(`${property}:${value}`)
  say('font-weight', css.fontWeight)
  say('font-style', css.fontStyle)
  say('text-decoration', css.textDecoration)
  say('font-size', css.fontSize)
  say('color', css.color)
  // (a gradient or a pattern is no colour another program takes)
  if (/^(#|rgb)/.test(String(css.background ?? ''))) say('background', css.background)
  say('text-align', css.textAlign)
  say('vertical-align', VALIGN[css.alignItems as string])
  say('border-top', css.borderTop)
  say('border-right', css.borderRight)
  say('border-bottom', css.borderBottom)
  say('border-left', css.borderLeft)
  if (css.whiteSpace) out.push('word-wrap:break-word')
  // (every sign escaped, as Excel writes a format in its CSS; the date of whoever reads it has a name)
  if (cell?.numFmt === SHORT_DATE) out.push(`mso-number-format:"${SHORT_DATE}"`)
  // (a number that has none says so: `0.983278426` is then no other number than the one beside it)
  else if (!cell?.numFmt || cell.numFmt === 'General') typeof cell?.value === 'number' && out.push('mso-number-format:General')
  else out.push(`mso-number-format:"${cell.numFmt.replace(/[\r\n]+/g, ' ').replace(/[^A-Za-z0-9\u0080-\uffff]/g, '\\$&')}"`)
  return { style: attr(out.join(';')), marks: cell ? marksOf(cell, words, alone) : '' }
}

/** the signs numbers are written with, as Excel says them: it reads the text by those of its own computer otherwise */
const separators = (signs: Pick<ShownSigns, 'decimal' | 'group'>) => {
  const css = (s: string) => `"${s.replace(/[^A-Za-z0-9]/g, (c) => (c > '\u007f' ? `\\${c.codePointAt(0)!.toString(16).toUpperCase().padStart(4, '0')}` : `\\${c}`))}"`
  return `mso-displayed-decimal-separator:${css(signs.decimal)};mso-displayed-thousand-separator:${css(signs.group)}`
}

/**
 * The HTML that goes on the clipboard with the text of copied cells: the cells as a table, one cell as plain words, which
 * a text takes in where the caret is. Excel reads the value and the format of a cell in a table only: it gets one, in
 * the comment the others pass over (Word too, which knows that it is not Excel). With their formats where `look` tells them ('covered': a place a merged cell lies over), marked with the id of the
 * copy. `signs`: those the numbers of the text are written with. Null: nothing to write, or too many cells for a table.
 */
export function copyHtml(id: string, text: string, look?: (row: number, col: number) => CopiedCell | 'covered' | undefined, signs: Pick<ShownSigns, 'decimal' | 'group'> = POINT): string | null {
  if (!text) return null
  // (counted before the text is read cell by cell: a column of a million cells is not)
  for (let i = 0, n = 1; i < text.length; i++) if ((text[i] === '\t' || text[i] === '\n') && ++n > HTML_CELLS) return null
  const rows = parseTsv(text)
  const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\r\n?|\n/g, '<br style="mso-data-placement:same-cell">')
  if (rows.length === 1 && rows[0].length === 1) {
    const cell = look?.(0, 0)
    const one = cell === 'covered' ? undefined : cell
    const words = esc(rows[0][0])
    const { style, marks } = dressed(one, rows[0][0], true)
    const span = `<span ${COPY}="${id}"${marks} style="${style};${attr(separators(signs))}">${words}</span>`
    if (!one) return page(span)
    const said = dressed(one, rows[0][0])
    return page(`<!--[if excel]><table><tr><td${said.marks} style="${said.style}">${words.replace(/--/g, '-&#45;')}</td></tr></table><![endif]--><![if !excel]>${span}<![endif]>`, `<style>table{${separators(signs)}}</style>`)
  }
  const td = (v: string, r: number, c: number) => {
    const cell = look?.(r, c)
    if (cell === 'covered') return ''
    const { style, marks } = dressed(cell, v)
    const [down, across] = cell?.span ?? [1, 1]
    return `<td${across > 1 ? ` colspan="${across}"` : ''}${down > 1 ? ` rowspan="${down}"` : ''}${marks} style="${style}">${esc(v)}</td>`
  }
  const body = rows.map((r, i) => `<tr>${r.map((v, c) => td(v, i, c)).join('')}</tr>`).join('')
  return page(`<table ${COPY}="${id}"><tbody>${body}</tbody></table>`, `<style>table{${separators(signs)}}</style>`)
}

/** a page of the clipboard: Excel reads `x:` where it knows the letter, and on a Mac merged cells and looks between the two marks alone */
const page = (what: string, head = '') => `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta charset="utf-8">${head}</head><body><!--StartFragment-->${what}<!--EndFragment--></body></html>`

/** the copy the HTML of a clipboard is marked with */
export const copyIdOf = (html: string) => new RegExp(`${COPY}="([a-z0-9-]+)"`).exec(html)?.[1]

/** the last copy of this viewer, as far as telling it on the clipboard goes */
export interface CopyOnClipboard {
  id: string
  /** what went to the clipboard as text; null until the cells are read */
  text: string | null
  /** its id went there too, where a paste can count on finding it */
  marked: boolean
}

/**
 * Whether the clipboard still holds this copy. By the id where there is one: another id is another copy. Without one:
 * not, when the copy put it there and the HTML of the clipboard could be looked at (`html` undefined: it could not,
 * only the text was read); else by the text.
 */
export function holdsCopy(copy: CopyOnClipboard, text: string, html: string | undefined): boolean {
  const id = html ? copyIdOf(html) : undefined
  if (id) return id === copy.id
  if (copy.marked && html !== undefined) return false
  return sameText(copy, text)
}

/** whether `text` is the text of this copy, as the clipboard of any system gives it back */
export function sameText(copy: Pick<CopyOnClipboard, 'text'>, text: string): boolean {
  const norm = (t: string) => t.replace(/\r\n?/g, '\n').replace(/\n$/, '')
  return copy.text !== null && norm(text) === norm(copy.text)
}

/**
 * Puts the text of a copy and its HTML on the clipboard, outside a copy event. A browser that takes no HTML from a
 * page gets the text alone.
 */
export async function writeCopy(text: string, id: string, look?: Parameters<typeof copyHtml>[2], signs?: ShownSigns): Promise<void> {
  const html = copyHtml(id, text, look, signs)
  if (html && typeof ClipboardItem !== 'undefined' && navigator.clipboard.write) {
    try {
      return await navigator.clipboard.write([new ClipboardItem({ 'text/plain': new Blob([text], { type: 'text/plain' }), 'text/html': new Blob([html], { type: 'text/html' }) })])
    } catch {
      // (refused or not supported: the text alone, which says why if that is refused too)
    }
  }
  await navigator.clipboard.writeText(text)
}

/** a copy whose cells are read after its event: `write` puts them on the clipboard, `drop` leaves the clipboard as it is */
export interface LaterCopy {
  id: string
  write(text: string, look?: Parameters<typeof copyHtml>[2], signs?: ShownSigns): Promise<void>
  drop(): void
}

/**
 * In a copy event, for cells that are not there yet. The clipboard gets the mark of the copy at once, so that it never
 * holds on to what was copied before (a paste here waits for the cells); and a write is begun in the event, its parts
 * to come, which browsers that ask for a gesture of the user still allow however long the reading takes. Where there
 * is none to begin, or it is refused, `writeCopy` tries when the cells are there.
 */
export function laterCopy(data: DataTransfer): LaterCopy {
  const id = newCopyId()
  data.setData('text/plain', '')
  data.setData('text/html', copyMark(id))
  let give: (parts: [string, string] | null) => void = () => {}
  const got = new Promise<[string, string]>((ok, no) => (give = (parts) => (parts ? ok(parts) : no(new Error('no copy')))))
  got.catch(() => {})
  let early: Promise<boolean> | undefined
  try {
    const part = (i: 0 | 1, type: string) => {
      const blob = got.then((parts) => new Blob([parts[i]], { type }))
      blob.catch(() => {})
      return blob
    }
    early = navigator.clipboard.write([new ClipboardItem({ 'text/plain': part(0, 'text/plain'), 'text/html': part(1, 'text/html') })]).then(() => true, () => false)
  } catch {
    // (no such thing here)
  }
  return {
    id,
    drop: () => give(null),
    async write(text, look, signs) {
      const html = copyHtml(id, text, look, signs)
      give(html ? [text, html] : null)
      if (!(html && early && (await early))) await writeCopy(text, id, look, signs)
    },
  }
}

/** the text and the HTML of the clipboard, asked for outside a paste event (undefined: the browser gives the text only) */
export async function readClipboard(): Promise<{ text: string; html: string | undefined }> {
  const clipboard = navigator.clipboard
  if (clipboard.read) {
    try {
      // (a browser that cleans the HTML it gives takes Excel's rules out of it, and its signs with them)
      const items = await (clipboard.read as (options?: { unsanitized: string[] }) => Promise<ClipboardItems>).call(clipboard, { unsanitized: ['text/html'] })
      const of = async (type: string) => {
        const item = items.find((x) => x.types.includes(type))
        return item ? (await item.getType(type)).text() : ''
      }
      return { text: await of('text/plain'), html: await of('text/html') }
    } catch (e) {
      if ((e as Error).name === 'NotAllowedError') throw e
    }
  }
  return { text: await clipboard.readText(), html: undefined }
}

/** the elements that stand on lines of their own */
const BLOCKS = new Set(
  'ADDRESS ARTICLE ASIDE BLOCKQUOTE CAPTION CENTER DD DETAILS DIALOG DIV DL DT FIELDSET FIGCAPTION FIGURE FOOTER FORM H1 H2 H3 H4 H5 H6 HEADER HR LEGEND LI MAIN MENU NAV OL P PRE SECTION SUMMARY TABLE TR UL'.split(' '),
)

/** whether the line breaks written in a text count there (`<pre>`, `white-space: pre-wrap`): elsewhere they are spaces */
function keepsBreaks(text: Node): boolean {
  const by = text.parentElement?.closest<HTMLElement>('pre, textarea, [style*="white-space" i]')
  if (!by) return false
  const how = by.style.whiteSpace
  return how ? /^(pre|break-spaces)/.test(how) : by.matches('pre, textarea')
}

/**
 * The lines of text in an element: one for each block in it (a paragraph, an item of a list), more where it has
 * `<br>`. An empty line is one only where something stands on it (`<p><br></p>`, `<p>&nbsp;</p>`), and none at the ends.
 */
function linesIn(el: Element): string[] {
  const lines: string[] = []
  let line = ''
  const end = () => {
    lines.push(line.replace(/[ \t\r\f\u00a0]+/g, ' ').trim())
    line = ''
  }
  // (what is only the white space between two blocks is no line)
  const edge = (n: Node) => {
    if (!BLOCKS.has(n.nodeName)) return
    if (/[^ \t\r\n\f]/.test(line)) end()
    else line = ''
  }
  // (step by step, not by a call for each level: the depth is the page's)
  let n: Node = el
  walk: for (;;) {
    let into: Node | null = null
    if (n.nodeType === 3) {
      const text = n.nodeValue ?? ''
      if (!text.includes('\n')) line += text
      else if (!keepsBreaks(n)) line += text.replace(/\n/g, ' ')
      else
        text.split('\n').forEach((part, i) => {
          if (i) end()
          line += part
        })
    } else if (n.nodeName === 'BR') end()
    else if (n.nodeName !== 'STYLE' && n.nodeName !== 'SCRIPT') {
      if (n !== el) edge(n)
      // (the cells of a table in a cell are words apart)
      if (n !== el && (n.nodeName === 'TD' || n.nodeName === 'TH')) line += ' '
      into = n.firstChild
    }
    if (into) {
      n = into
      continue
    }
    // (its end, and that of all it is the last of)
    while (n !== el) {
      edge(n)
      if (n.nextSibling) {
        n = n.nextSibling
        continue walk
      }
      n = n.parentNode!
    }
    break
  }
  end()
  let [from, to] = [0, lines.length]
  while (from < to && !lines[from]) from++
  while (to > from && !lines[to - 1]) to--
  return lines.slice(from, to)
}

/** the first table of an HTML clipboard as tab separated text (the page's lines when it has none, each a row) */
export function htmlToTsv(html: string): string {
  // an inert document: nothing in it runs or loads
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const table = doc.querySelector('table')
  if (!table) return linesIn(doc.body).map(tsvCell).join('\n')
  const lines: string[] = []
  /** rows below the one being read that a cell above still covers, by column */
  const covered: number[] = []
  for (const tr of Array.from(table.rows)) {
    const vals: string[] = []
    // (a cell over several rows keeps its column in those below: without this the cells after it stood a column left)
    const under = () => {
      while (covered[vals.length] > 0) {
        covered[vals.length]--
        vals.push('')
      }
    }
    for (const td of Array.from(tr.cells)) {
      under()
      const at = vals.length
      const across = Math.min(100, td.colSpan || 1)
      vals.push(tsvCell(linesIn(td).join('\n')))
      for (let i = 1; i < across; i++) vals.push('')
      const down = Math.min(10_000, td.rowSpan || 1)
      if (down > 1) for (let i = 0; i < across; i++) covered[at + i] = down - 1
    }
    under()
    lines.push(vals.join('\t'))
  }
  return lines.join('\n')
}

/** a table of more cells than this is pasted as its text */
const TABLE_CELLS = 100_000

/** the colors other programs name */
const NAMED: Record<string, string> = {
  black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff', yellow: '#ffff00', gray: '#808080',
  grey: '#808080', silver: '#c0c0c0', maroon: '#800000', olive: '#808000', navy: '#000080', teal: '#008080', purple: '#800080',
  fuchsia: '#ff00ff', lime: '#00ff00', aqua: '#00ffff', orange: '#ffa500', windowtext: '#000000', window: '#ffffff',
}

/** the color a value names (`background` may say more beside it: the name of a picture is no color) */
function colorIn(value: string | undefined): string | undefined {
  for (const [word] of value?.replace(/url\((?:"[^"]*"|'[^']*'|[^()]*)\)/gi, ' ').matchAll(/#[0-9a-f]+|rgba?\([^)]*\)|[a-z-]+/gi) ?? []) {
    const c = hex(word) ?? NAMED[word.toLowerCase()]
    if (c) return c
  }
  return undefined
}

/** a CSS string as its text: without its quotes, `\#` and `\0022` as what they stand for */
const unescapeCss = (v: string) =>
  v.replace(/^(["'])([\s\S]*)\1$/, '$2').replace(/\\(?:([0-9a-f]{1,6}) ?|([\s\S]))/gi, (_, code: string | undefined, c: string) => (code ? String.fromCodePoint(Math.min(parseInt(code, 16), 0x10ffff)) : c))

/** what Excel calls its own formats in `mso-number-format` */
const MSO_FORMATS: Record<string, string> = {
  general: 'General', fixed: '0.00', standard: '#,##0.00', percent: '0.00%', scientific: '0.00E+00', 'short date': 'm/d/yyyy',
  'medium date': 'd-mmm-yy', 'long date': 'dddd, mmmm d, yyyy', 'short time': 'h:mm', 'medium time': 'h:mm AM/PM',
  'long time': 'h:mm:ss AM/PM', 'general date': 'm/d/yyyy h:mm',
}

/** an attribute that holds JSON with numbered keys (Google Sheets) */
function json(el: Element, name: string): Record<string, unknown> | undefined {
  try {
    const v: unknown = JSON.parse(el.getAttribute(name) ?? 'null')
    return v && typeof v === 'object' ? (v as Record<string, unknown>) : undefined
  } catch {
    return undefined
  }
}

/** the signs a table says its numbers are written with (Excel: those of the computer it was copied on) */
function signsOf(css: Map<string, Declared>): ShownSigns | undefined {
  const [decimal, group] = ['decimal', 'thousand'].map((x) => css.get(`mso-displayed-${x}-separator`)).map((x) => x && unescapeCss(x.value))
  return decimal && /^[^\w\s]$/.test(decimal) && group !== undefined && /^\W?$/.test(group) && group !== decimal ? { decimal, group } : undefined
}

/** the number `text` is, written in `signs` and with no more than a sign around it */
function plainNumber(text: string, { decimal, group }: ShownSigns): number | undefined {
  let t = text.replace(/\s/g, ' ').trim()
  const g = /\s/.test(group) ? ' ' : group
  if (g && t.includes(g)) {
    // (between thousands only, or lakhs: the point of `1.25` or `1.2.3` groups nothing where the decimal sign is a comma)
    const at = g.replace(/[\\^$.*+?()[\]{}|/-]/g, '\\$&')
    const [whole, ...rest] = t.split(decimal)
    if (!new RegExp(`^[-+(]?\\d{1,3}(?:${at}\\d{2,3})*${at}\\d{3}[)%]*$`).test(whole) || rest.join('').includes(g)) return undefined
    t = t.split(g).join('')
  }
  if (decimal !== '.') t = t.includes('.') ? '' : t.replace(decimal, '.')
  const m = /^([-+(]?)(\d+(?:\.\d*)?|\.\d+)(e[-+]?\d+)?(%?)(\)?)$/i.exec(t)
  if (!m || (m[1] === '(') !== !!m[5]) return undefined
  const n = Number(m[2] + (m[3] ?? '')) * (m[1] === '-' || m[1] === '(' ? -1 : 1)
  return m[4] ? Number((n / 100).toPrecision(15)) : n || 0
}

/**
 * The value of a cell that shows `text` in the format `code` on a computer with `signs`. A number in no format of its own
 * has no signs between its thousands: what looks like one there is text. Undefined: `text` is read as if it was typed.
 */
export function writtenIn(text: string, code: string | undefined, signs: ShownSigns): number | string | undefined {
  if (!text || /^(?:true|false|#.*)$/i.test(text)) return undefined
  const n = numberShown(text, code, signs)
  if (n !== undefined) return n
  if (!code) return /[%()]/.test(text) || (signs.group && text.includes(signs.group)) ? text : (plainNumber(text, { ...signs, group: '' }) ?? text)
  // (a date is one that is read as a date or none: without its signs `01.02.` would be 102; `/` in a format is what
  // parts a date on that computer)
  if (isDateFormat(code)) return code.includes('/') && !text.includes('/') ? numberShown(text.replace(/[-.]/g, '/'), code, signs) : undefined
  return plainNumber(text, signs)
}

/** what a cell holds and how it shows, where the clipboard says (Google Sheets, Excel); `css`: its declarations; `signs`: see `signsOf` */
function valueOf(td: Element, text: string, css: Map<string, Declared>, signs?: ShownSigns): Pick<PastedSheetCell, 'v' | 'numFmt'> {
  const out: Pick<PastedSheetCell, 'v' | 'numFmt'> = {}
  const mso = css.get('mso-number-format')?.value
  let ofReader = false
  if (mso) {
    const code = unescapeCss(mso)
    const named = MSO_FORMATS[code.toLowerCase()]
    ofReader = !!named && /date/i.test(code)
    // (a name of Excel's that is not one of these says nothing a code could: "Currency")
    if (named || !/^[a-z ]+$/i.test(code) || /^[dmyhs]+$/i.test(code)) out.numFmt = named ?? code
  }
  // (Excel's name of a format goes before what stands there for LibreOffice: a cell copied here has both)
  const google = mso ? undefined : json(td, 'data-sheets-numberformat')
  if (google) out.numFmt = google['1'] === 1 ? '@' : typeof google['2'] === 'string' ? google['2'] : out.numFmt
  const general = out.numFmt === 'General' && !css.get('mso-number-format')?.byTag
  if (out.numFmt === 'General') delete out.numFmt
  const value = json(td, 'data-sheets-value')
  if (value?.['1'] === 2 && typeof value['2'] === 'string') out.v = value['2']
  // (LibreOffice 25.8 writes the number without its decimals here, 0 for 0.33: it is whole in its own `sdval`)
  else if (value?.['1'] === 3 && typeof value['3'] === 'number' && !td.hasAttribute('sdval')) out.v = value['3']
  else if (value?.['1'] === 4) out.v = !!value['4']
  else if (td.hasAttribute('x:str')) {
    const s = td.getAttribute('x:str')!
    // (an apostrophe in front marks text, as typed)
    out.v = s === '' || s === `'${text}` ? text : s
  } else if (td.hasAttribute('x:num')) {
    const n = Number(td.getAttribute('x:num') || text || NaN)
    if (Number.isFinite(n)) out.v = n
  } else if (td.hasAttribute('x:bool')) out.v = /^true$/i.test(td.getAttribute('x:bool') || text)
  // LibreOffice: `sdval` is the value, `sdnum` "language;language of the code;code"
  const [lang, of, ...rest] = td.getAttribute('sdnum')?.split(';') ?? []
  const code = rest.join(';')
  const sdval = td.getAttribute('sdval')
  if (out.v === undefined && sdval !== null) {
    const n = Number(sdval || NaN)
    if (Number.isFinite(n)) out.v = code === 'BOOLEAN' ? n !== 0 : n
  }
  // (what is said of LibreOffice's formats beside `x:` is the nearest it has)
  const excel = td.hasAttribute('x:str') || td.hasAttribute('x:num')
  // (a code of another language than en-US is written in its signs and letters: not one to take as it is)
  if (!excel && !out.numFmt && code && code !== 'BOOLEAN' && (code === '@' || (of === '0' ? lang : of) === '1033')) out.numFmt = code
  if (out.numFmt === 'General') delete out.numFmt
  // (a cell that says itself that its number has no format: not to be given one by its text, `1E+21`)
  if (general && typeof out.v === 'number') out.numFmt = 'General'
  // (Excel's Text cells)
  if (out.numFmt === '@' && out.v === undefined && text !== '') out.v = text
  // (a date in the order of that computer, which it does not say, is read in the order of this one)
  if (signs && out.v === undefined && !ofReader) {
    const v = writtenIn(text, out.numFmt, signs)
    if (v !== undefined) out.v = v
  }
  return out
}

/** a line of a border as `.5pt solid windowtext` says it */
function borderLine(value: string): NonNullable<PastedSheetCell['borders']>['top'] {
  if (/\b(?:none|hidden)\b/i.test(value)) return undefined
  const kind = /\b(solid|dashed|dotted|double)\b/i.exec(value)?.[1].toLowerCase()
  if (!kind) return undefined
  const m = /(\d*\.?\d+)(pt|px)/i.exec(value)
  // (Excel writes thin .5pt, medium 1pt, thick 1.5pt; a browser 1, 2, 3 px)
  const pt = m ? Number(m[1]) * (m[2].toLowerCase() === 'px' ? 0.5 : 1) : 0.5
  if (m && !Number(m[1])) return undefined
  const style = kind === 'solid' ? (pt < 0.9 ? 'thin' : pt < 1.4 ? 'medium' : 'thick') : (kind as 'dashed' | 'dotted' | 'double')
  return [style, colorIn(value.replace(/\b(solid|dashed|dotted|double)\b/i, '')) ?? '#000000']
}

/** the elements from a cell down to where its text is: each the only one that holds text in the one above (Word ends each paragraph with an empty `<o:p>`) */
function wrappers(td: Element): Element[] {
  const out = [td]
  for (let el = td; ; ) {
    const parts = Array.from(el.childNodes).filter((n) => (n.nodeType === 3 ? /\S/.test(n.nodeValue ?? '') : n.nodeType === 1 && n.nodeName !== 'BR'))
    // (one alone may be empty; of several, those with text count)
    const [only, more] = parts.length > 1 ? parts.filter((n) => /[^\s\u00a0]/.test(n.textContent ?? '')) : parts
    if (only?.nodeType !== 1 || more) return out
    out.push((el = only as Element))
  }
}

/** how a cell looks, as far as it says: what every program shows anyway (black on white, at the bottom) is nothing said */
function lookOf(td: Element, declared: (el: Element) => Map<string, Declared>): Pick<PastedSheetCell, 'look' | 'borders' | 'link'> {
  const look: NonNullable<PastedSheetCell['look']> = {}
  const borders: NonNullable<PastedSheetCell['borders']> = {}
  let link: string | undefined
  const apply = (el: Element, css: Map<string, Declared>) => {
    const said = (prop: string) => css.get(prop)?.value.toLowerCase()
    const tag = el.tagName
    const weight = said('font-weight')
    if (tag === 'B' || tag === 'STRONG' || tag === 'TH') look.b = true
    if (weight) look.b = /^(?:bold|bolder)$/.test(weight) || Number(weight) >= 600
    if (tag === 'I' || tag === 'EM' || said('font-style') === 'italic') look.i = true
    const deco = said('text-decoration') ?? said('text-decoration-line') ?? ''
    if (tag === 'U' || tag === 'INS' || deco.includes('underline')) look.u = true
    if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL' || deco.includes('line-through')) look.strike = true
    const color = colorIn(said('color') ?? (tag === 'FONT' ? (el.getAttribute('color') ?? undefined) : undefined))
    if (color && color !== '#000000') look.color = color
    const fill = colorIn(said('background-color') ?? said('background') ?? el.getAttribute('bgcolor') ?? undefined)
    if (fill && fill !== '#ffffff') look.fill = fill
    const align = said('text-align') ?? el.getAttribute('align')?.toLowerCase() ?? (tag === 'TH' ? 'center' : undefined)
    if (align === 'left' || align === 'center' || align === 'right') look.align = align
    const valign = said('vertical-align') ?? el.getAttribute('valign')?.toLowerCase()
    if (valign === 'top') look.valign = 'top'
    else if (valign === 'middle') look.valign = 'center'
    if (said('white-space') === 'normal' || said('word-wrap') === 'break-word') look.wrap = true
    if (tag === 'A') link ??= safeHref(el.getAttribute('href')?.trim()) || undefined
  }
  // (what the row says holds for its cells)
  if (td.parentElement) apply(td.parentElement, declared(td.parentElement))
  const own = declared(td)
  for (const el of wrappers(td)) apply(el, el === td ? own : declared(el))
  for (const side of ['top', 'bottom', 'left', 'right'] as const) {
    const said = own.get(`border-${side}`)
    // (a rule for every cell of a page draws its grid, not lines of the cells)
    const line = said && !said.byTag ? borderLine(said.value) : undefined
    if (line) borders[side] = line
  }
  link ??= safeHref(td.querySelector('a[href]')?.getAttribute('href')?.trim()) || undefined
  return { ...(Object.keys(look).length ? { look } : {}), ...(Object.keys(borders).length ? { borders } : {}), ...(link ? { link } : {}) }
}

/** whether an element shows words of its own outside the tables in it, and outside `cell` */
function wordsOutside(body: Element, cell?: Element): boolean {
  const walk = body.ownerDocument.createTreeWalker(body, 4 /* text */)
  for (let n = walk.nextNode(); n; n = walk.nextNode()) if (/\S/.test(n.nodeValue ?? '') && !n.parentElement?.closest('table, style, script') && !cell?.contains(n)) return true
  return false
}

/** `readTable` of one cell that is no table */
function readOne(doc: Document, text: string): PastedSheetCell[][] | null {
  const el = doc.querySelector(`[data-sheets-root], [${COPY}]`)
  const words = el ? linesIn(el).join('\n') : ''
  if (!el || !words || wordsOutside(doc.body, el)) return null
  const typed = text ? parseTsv(text) : []
  const shown = typed.length === 1 && typed[0].length === 1 ? typed[0][0] : words
  const declared = declaredBy([])
  const css = declared(el)
  return [[{ text: shown, ...valueOf(el, shown, css, signsOf(css)), ...lookOf(el, declared) }]]
}

/**
 * The table an HTML clipboard holds, as cells with their values, looks and merges, a line per row. Null: it has none,
 * or more beside it than the table would bring (`text`: the clipboard's text, '' for none), or too large a one.
 * One cell, which a copy here and Google Sheets write as words that say what they are, is a table of one.
 * Where the text of the clipboard is laid out as the table is, its words are the cells' text: HTML runs spaces together.
 */
export function readTable(html: string, text: string): (PastedSheetCell | null)[][] | null {
  if (!/<table|data-sheets-root|data-office-engine-copy/i.test(html)) return null
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const table = doc.querySelector('table')
  if (!doc.body) return null
  if (!table) return readOne(doc, text)
  if (text && (doc.querySelectorAll('table').length !== 1 || wordsOutside(doc.body))) return null
  const declared = declaredBy(Array.from(doc.querySelectorAll('style'), (s) => s.textContent ?? ''))
  const signs = signsOf(declared(table))
  const out: (PastedSheetCell | null)[][] = []
  /** the places cells above and to the left cover, by row */
  const covered: Set<number>[] = []
  const trs = Array.from(table.rows)
  let count = 0
  for (let r = 0; r < trs.length; r++) {
    const line = (out[r] = [] as (PastedSheetCell | null)[])
    const skip = () => {
      while (covered[r]?.has(line.length)) line.push(null)
    }
    for (const td of Array.from(trs[r].cells)) {
      skip()
      const across = Math.min(100, td.colSpan || 1)
      const down = Math.min(trs.length - r, td.rowSpan || 1)
      if ((count += across * down) > TABLE_CELLS) return null
      const at = line.length
      const words = linesIn(td).join('\n')
      line.push({ text: words, ...valueOf(td, words, declared(td), signs), ...lookOf(td, declared), ...(across > 1 || down > 1 ? { span: [down, across] as [number, number] } : {}) })
      for (let k = 1; k < across; k++) line.push(null)
      for (let k = 1; k < down; k++) for (let x = 0; x < across; x++) (covered[r + k] ??= new Set()).add(at + x)
    }
    skip()
  }
  if (!count) return null
  const typed = text ? parseTsv(text) : []
  if (typed.length === out.length && out.every((line, r) => typed[r].length === Math.max(1, line.length))) {
    out.forEach((line, r) => line.forEach((cell, c) => cell && (cell.text = typed[r][c])))
  }
  return out
}
