/**
 * The little of CSS the HTML reader takes besides an element's look (see html.ts): what a browser would not show, where
 * a paragraph of a file stands, which rules of a style sheet are for an element of a paste, and the colors of functions.
 */
import { hslToRgb, rgbToHex } from './color'

/** what the reading needs of an element */
export interface Styled {
  readonly tagName: string
  getAttribute(name: string): string | null
  readonly childNodes?: ArrayLike<{ readonly nodeType: number }>
}

const PROPS = /display|visibility/i

/** one compound selector of a tag, classes and ids: `p`, `.a`, `#b`, `div.a.b` */
const SIMPLE = /^(\*|[A-Za-z][\w-]*)?((?:[.#][\w-]+)*)$/

/** what says whether an element is shown (`mso-hide` does not: Outlook alone goes by it, and mails put it on what all others are to show) */
type Prop = 'display' | 'visibility'

/** a value of one of them, and how much it counts against another: `!important`, the style attribute, the selector, the place */
interface Said {
  prop: Prop
  value: string
  weight: number
}

const IMPORTANT = 1e12
const INLINE = 1e11

function declarations(css: string, weight: number): Said[] {
  const out: Said[] = []
  if (!PROPS.test(css)) return out
  for (const d of css.split(';')) {
    const m = /^\s*(display|visibility)\s*:\s*([\w-]+)[^!]*(!\s*important)?\s*$/i.exec(d)
    if (m) out.push({ prop: m[1].toLowerCase() as Prop, value: m[2].toLowerCase(), weight: weight + (m[3] ? IMPORTANT : 0) })
  }
  return out
}

/** whether the value takes an element off the page */
const off = (x: Said) => x.value === (x.prop === 'display' ? 'none' : 'hidden')

interface Rule {
  tag?: string
  parts: string[]
  said: Said[]
}

/** the rules of a style sheet, and whether each stands in an `@` rule (a `@media` query: on some screens only) */
function rulesOf(css: string, each: (selectors: string, body: string, inAt: boolean) => void): void {
  const text = css.replace(/\/\*[\s\S]*?(?:\*\/|$)|<!--|-->/g, ' ')
  let depth = 0
  let at = 0
  /** the depth an `@` rule was opened at; -1: in none */
  let inside = -1
  let head = ''
  for (let i = 0; i < text.length; i++) {
    const c = text[i]
    if (c === '{') {
      head = text.slice(at, i).trim()
      if (inside < 0 && head.startsWith('@')) inside = depth
      depth++
      at = i + 1
    } else if (c === '}') {
      if (head && !head.startsWith('@')) each(head, text.slice(at, i), inside >= 0)
      head = ''
      depth--
      if (depth <= inside) inside = -1
      at = i + 1
    } else if (c === ';' && !head) at = i + 1 // `@import …;`
  }
}

/** how exact a selector of one element is, before its place in the page: ids, then classes, then the tag */
const exact = (tag: string | undefined, parts: string[]) => parts.reduce((n, p) => n + (p[0] === '#' ? 1e8 : 1e6), tag ? 1e5 : 0)

/** a selector of one element, with its specificity; undefined for any other */
function simple(selector: string): { tag?: string; parts: string[]; spec: number } | undefined {
  const text = selector.trim()
  const s = text ? SIMPLE.exec(text) : null
  if (!s) return undefined
  const tag = s[1] && s[1] !== '*' ? s[1].toUpperCase() : undefined
  const parts = s[2].match(/[.#][\w-]+/g) ?? []
  return { tag, parts, spec: exact(tag, parts) }
}

/** what a declaration says, and whether a rule for a tag alone says it (a page's look for all its tables) */
export interface Declared {
  value: string
  byTag: boolean
}

/** `css` at its semicolons, those in quotes and escaped ones (a number format in `mso-number-format`) left in */
const DECLARATION = /(?:"(?:\\.|[^"\\])*"?|'(?:\\.|[^'\\])*'?|\\.|[^;"'\\])+/g

/** the declarations of a rule or a `style` attribute, `border` said of each side */
function allDeclared(css: string, each: (prop: string, value: string, important: boolean) => void): void {
  for (const d of css.match(DECLARATION) ?? []) {
    const colon = d.indexOf(':')
    if (colon < 0) continue
    const prop = d.slice(0, colon).trim().toLowerCase()
    let value = d.slice(colon + 1).trim()
    const important = /!\s*important$/i.test(value)
    if (important) value = value.slice(0, value.lastIndexOf('!')).trim()
    if (prop === 'border') for (const side of ['top', 'right', 'bottom', 'left']) each(`border-${side}`, value, important)
    else each(prop, value, important)
  }
}

/** a CSS string as its text: without its quotes, `\#` and `\0022` as what they stand for */
export const unescapeCss = (v: string) =>
  v.replace(/^(["'])([\s\S]*)\1$/, '$2').replace(/\\(?:([0-9a-f]{1,6}) ?|([\s\S]))/gi, (_, code: string | undefined, c: string) => (code ? String.fromCodePoint(Math.min(parseInt(code, 16), 0x10ffff)) : c))

/** the element before or after whose content the selector says something (`q::before`); '': it says something else */
function besides(selector: string, side: string): string {
  const at = selector.search(new RegExp(`::?${side}\\s*$`, 'i'))
  return at < 0 ? '' : selector.slice(0, at).trim() || '*'
}

/**
 * Every declaration that holds for an element, by the page's style sheets and its `style` attribute: rules of one
 * element (a tag, classes, ids) weighed as a browser weighs them. Other selectors and `@media` rules say nothing.
 * `side`: what holds for what the page puts before or after what the element holds (`q::before`).
 */
export function declaredBy(sheets: string[], side?: 'before' | 'after'): (el: Styled) => Map<string, Declared> {
  type Said = Declared & { weight: number }
  interface Rule { tag?: string; parts: string[]; said: [string, Said][] }
  const rules = new Map<string, Rule[]>()
  let order = 0
  for (const css of sheets) {
    rulesOf(css, (selectors, body, inAt) => {
      if (inAt) return
      order++
      for (const selector of selectors.split(',')) {
        const s = simple(side ? besides(selector, side) : selector)
        if (!s) continue
        const said: [string, Said][] = []
        allDeclared(body, (prop, value, important) => said.push([prop, { value, byTag: !s.parts.length, weight: (important ? IMPORTANT : 0) + s.spec + order }]))
        const key = s.parts[0] ?? s.tag ?? ''
        const had = rules.get(key)
        const rule = { tag: s.tag, parts: s.parts, said }
        if (had) had.push(rule)
        else rules.set(key, [rule])
      }
    })
  }
  const take = (out: Map<string, Said>, prop: string, x: Said) => {
    const had = out.get(prop)
    if (!had || x.weight >= had.weight) out.set(prop, x)
  }
  // (the cells of a table are many and their classes few)
  const known = new Map<string, Map<string, Said>>()
  return (el) => {
    const names = `${el.tagName} ${el.getAttribute('class') ?? ''} ${el.getAttribute('id') ?? ''}`
    let ruled = known.get(names)
    if (!ruled) {
      known.set(names, (ruled = new Map()))
      const has = new Set([el.tagName, ''])
      for (const c of (el.getAttribute('class') ?? '').split(/\s+/)) if (c) has.add('.' + c)
      const id = el.getAttribute('id')
      if (id) has.add('#' + id)
      for (const key of has) for (const r of rules.get(key) ?? []) if ((!r.tag || r.tag === el.tagName) && r.parts.every((p) => has.has(p))) for (const [prop, x] of r.said) take(ruled, prop, x)
    }
    const style = side ? null : el.getAttribute('style')
    if (!style) return ruled
    const out = new Map(ruled)
    allDeclared(style, (prop, value, important) => take(out, prop, { value, byTag: false, weight: (important ? IMPORTANT : 0) + INLINE }))
    return out
  }
}

/** what an element is found by: its id, a class, or its tag */
const keyOf = (compound: string): string | undefined => /[.#][\w-]+/.exec(compound)?.[0] ?? /^[A-Za-z][\w-]*/.exec(compound)?.[0].toUpperCase()

/** what the selectors of one element can find an element by: its tag, '' (any), its classes and its id */
function keys(el: Styled): string[] {
  const out = [el.tagName, '']
  for (const c of (el.getAttribute('class') ?? '').split(/\s+/)) if (c) out.push('.' + c)
  const id = el.getAttribute('id')
  if (id) out.push('#' + id)
  return out
}

/**
 * The rules of a paste's style sheets that are for an element, by tag, classes and id: what they say (the text between
 * the braces), the one that counts most last. Undefined when the sheets hold no such rule. Those in a `@` rule, and
 * those whose selector asks more than the element itself can answer, are left out.
 */
export function rulesFor(sheets: string[]): ((el: Styled) => string[]) | undefined {
  const rules = new Map<string, { tag?: string; parts: string[]; body: string; weight: number }[]>()
  let order = 0
  for (const css of sheets) {
    rulesOf(css, (selectors, body, inAt) => {
      if (inAt || !body.trim()) return
      order++
      for (const selector of selectors.split(',')) {
        const text = selector.trim()
        const s = SIMPLE.exec(text)
        if (!s || !text) continue
        const tag = s[1] && s[1] !== '*' ? s[1].toUpperCase() : undefined
        const parts = s[2].match(/[.#][\w-]+/g) ?? []
        const key = parts[0] ?? tag ?? ''
        const rule = { tag, parts, body, weight: exact(tag, parts) + order }
        const had = rules.get(key)
        if (had) had.push(rule)
        else rules.set(key, [rule])
      }
    })
  }
  if (!rules.size) return undefined
  return (el) => {
    const has = new Set(keys(el))
    const found = [...has].flatMap((key) => (rules.get(key) ?? []).filter((r) => (!r.tag || r.tag === el.tagName) && r.parts.every((p) => has.has(p))))
    return found.sort((a, b) => a.weight - b.weight).map((r) => r.body)
  }
}

/**
 * Whether an element of the page is shown, by its attributes and the page's style sheets: what is surely not shown is
 * said so. A rule that cannot be judged here (a selector with more than one element in it, a `@media` query) hides
 * nothing, and what it may show is shown.
 */
export function hiddenBy(sheets: string[]): (el: Styled) => boolean | 'unseen' {
  const rules = new Map<string, Rule[]>()
  /** what rules that cannot be judged may show, by what the elements they are for are found by ('': any) */
  const may = new Map<string, Said[]>()
  const add = <T>(map: Map<string, T[]>, key: string, value: T) => {
    const had = map.get(key)
    if (had) had.push(value)
    else map.set(key, [value])
  }
  let order = 0
  for (const css of sheets) {
    rulesOf(css, (selectors, body, inAt) => {
      const said = declarations(body, 0)
      if (!said.length) return
      order++
      for (const selector of selectors.split(',')) {
        const text = selector.trim()
        const s = simple(text)
        if (s && !inAt) {
          add(rules, s.parts[0] ?? s.tag ?? '', { tag: s.tag, parts: s.parts, said: said.map((x) => ({ ...x, weight: x.weight + s.spec + order })) })
          continue
        }
        const shows = said.filter((x) => !off(x))
        const key = keyOf(text.split(/[\s>+~]+/).at(-1)!.replace(/::?[\w-]+(?:\([^)]*\))?|\[[^\]]*\]/g, '')) ?? ''
        for (const x of shows) add(may, key, x)
      }
    })
  }
  /** what each property comes to for the element */
  const styleOf = (el: Styled): Map<Prop, Said> => {
    const out = new Map<Prop, Said>()
    const take = (x: Said) => {
      const had = out.get(x.prop)
      if (!had || x.weight >= had.weight) out.set(x.prop, x)
    }
    if (el.getAttribute('hidden') !== null) take({ prop: 'display', value: 'none', weight: -1 })
    if (rules.size) {
      const has = new Set(keys(el))
      for (const key of has) for (const r of rules.get(key) ?? []) if ((!r.tag || r.tag === el.tagName) && r.parts.every((p) => has.has(p))) r.said.forEach(take)
    }
    const style = el.getAttribute('style')
    if (style) declarations(style, INLINE).forEach(take)
    return out
  }
  const mayShow = (el: Styled, was: Said) =>
    !!may.size && keys(el).some((key) => may.get(key)?.some((x) => x.prop === was.prop && (x.weight >= IMPORTANT || was.weight < INLINE)))
  /** whether something in an element that is not visible makes itself so again */
  const seen = new WeakMap<Styled, boolean>()
  const showsAgain = (el: Styled): boolean => {
    let found = seen.get(el)
    if (found === undefined) {
      found = Array.from(el.childNodes ?? []).some((k) => {
        if (k.nodeType !== 1) return false
        const child = k as unknown as Styled
        const v = styleOf(child).get('visibility')
        return v?.value === 'visible' || (!v && showsAgain(child))
      })
      seen.set(el, found)
    }
    return found
  }
  return (el) => {
    // (a page hides its body until a script has run: what it holds is what there is to read)
    if (el.tagName === 'BODY' || el.tagName === 'HTML') return false
    // ('unseen': not visible, and still where it is: see `shownRows`)
    let unseen = false
    for (const x of styleOf(el).values()) {
      if (!off(x) || mayShow(el, x)) continue
      if (x.prop !== 'visibility') return true
      if (showsAgain(el)) continue
      if (x.value !== 'hidden') return true
      unseen = true
    }
    return unseen && 'unseen'
  }
}

export type Align = 'left' | 'center' | 'right' | 'justify'

/** where a block stands: how its lines are aligned ('' as they come), how far in, in points, and which way its text runs */
export interface Place {
  align: Align | ''
  /** at the side its lines begin at */
  indent: number
  /** at the other side: that of a block in it whose text runs the other way */
  end?: number
  /** right to left */
  rtl?: boolean
}

export const NOWHERE: Place = { align: '', indent: 0 }

/** elements whose margin is not the text's indent: a list's and a quote's are theirs */
const NO_INDENT = new Set(['BODY', 'HTML', 'UL', 'OL', 'LI', 'TABLE', 'TBODY', 'THEAD', 'TFOOT', 'TR', 'TD', 'TH', 'BLOCKQUOTE'])

const PT: Record<string, number> = { pt: 1, px: 0.75, in: 72, cm: 28.35, mm: 2.835, pc: 12, em: 11, rem: 12, '': 0.75 }

/** which way an element says its text runs, right to left or not: `direction` counts before `dir`; undefined: it does not say */
export function runsLeft(direction: string | null | undefined, dir: string | null): boolean | undefined {
  const css = direction?.trim().toLowerCase()
  const said = css === 'rtl' || css === 'ltr' ? css : dir?.toLowerCase()
  return said === 'rtl' ? true : said === 'ltr' ? false : undefined
}

/** the place an element gives what it holds, inside `outer` */
export function placeOf(el: Styled, outer: Place): Place {
  const style = el.getAttribute('style') ?? ''
  const rtl = runsLeft(/(?:^|;)\s*direction\s*:\s*(rtl|ltr)\b/i.exec(style)?.[1], el.getAttribute('dir')) ?? !!outer.rtl
  // (of the page itself only the direction is read)
  const said = /^(?:BODY|HTML)$/.test(el.tagName) ? undefined : (/(?:^|;)\s*text-align\s*:\s*(left|center|right|justify|start|end)\b/i.exec(style)?.[1] ?? (el.tagName === 'CENTER' ? 'center' : /^(?:left|center|right|justify)$/i.exec(el.getAttribute('align') ?? '')?.[0]))?.toLowerCase()
  // (a table's `align` moves the table, not its text)
  const align = said && el.tagName !== 'TABLE' ? (said === 'start' || said === 'end' ? ((said === 'end') === rtl ? 'left' : 'right') : (said as Align)) : outer.align
  let [indent, end = 0] = rtl === !!outer.rtl ? [outer.indent, outer.end] : [outer.end ?? 0, outer.indent]
  if (!NO_INDENT.has(el.tagName) && /margin|padding/i.test(style)) {
    const of = (side: string) => {
      let n = 0
      for (const what of ['margin', 'padding']) {
        const v = new RegExp(`(?:^|;)\\s*${what}-${side}\\s*:\\s*(\\d*\\.?\\d+)(pt|px|in|cm|mm|pc|em|rem)?`, 'i').exec(style)
        if (v) n += Number(v[1]) * PT[(v[2] ?? '').toLowerCase()]
      }
      return n
    }
    indent += of(rtl ? 'right' : 'left')
    end += of(rtl ? 'left' : 'right')
  }
  if (align === outer.align && indent === outer.indent && end === (outer.end ?? 0) && rtl === !!outer.rtl) return outer
  return { align, indent, ...(end ? { end } : {}), ...(rtl ? { rtl } : {}) }
}

/** a number of `rgb()` or `hsl()`: a percentage is so many hundredths of `whole`, a bare one counts in steps of `one` */
function amount(v: string, whole: number, one = 1): number {
  const m = /^([-+]?(?:\d+(?:\.\d*)?|\.\d+))(%|deg)?$/.exec(v)
  return !m ? NaN : m[2] === '%' ? (Number(m[1]) / 100) * whole : Number(m[1]) * one
}

/**
 * `rgb()` and `hsl()` as CSS lets them be written (`rgb(100% 0% 0%)`, `hsl(0, 100%, 50%)`), as '#rrggbb'. One that is
 * partly see-through is not said (what is behind it would count), but as `rgba(1, 2, 3, .5)`: that is read as `rgb(1, 2, 3)`.
 */
export function functionColor(css: string): string | undefined {
  const m = /^(rgb|hsl)a?\(([^()]*)\)/.exec(css)
  const v = m?.[2].trim().split(/\s*[,/]\s*|\s+/) ?? []
  const seen = v.length === 4 ? amount(v[3], 1) : 1
  if (v.length < 3 || v.length > 4 || !(seen >= 1 || (seen > 0 && /^rgba?\(\d+,\s*\d+,\s*\d+,\s*[\d.]+\)/.test(css)))) return undefined
  const [x, y, z] = m![1] === 'rgb' ? v.slice(0, 3).map((n) => amount(n, 255)) : [amount(v[0], NaN), amount(v[1], 1, 0.01), amount(v[2], 1, 0.01)]
  if (![x, y, z].every(Number.isFinite)) return undefined
  const part = (n: number) => Math.max(0, Math.min(1, n))
  return rgbToHex(m![1] === 'rgb' ? [x, y, z] : hslToRgb([(((x % 360) + 360) % 360) / 360, part(y), part(z)]))
}
