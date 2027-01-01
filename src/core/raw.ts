/**
 * Byte-faithful XML tree: keeps qualified names, raw attribute text and raw
 * (still-escaped) text, so untouched parts serialize back exactly as read.
 */
import { choiceUnderstood, lineEnds, MAX_XML_DEPTH, tooDeep } from './xml'

export interface RNode {
  q: string
  a: string
  c: RChild[]
  self: boolean
}
export type RChild = RNode | string

export const isNode = (x: RChild | undefined): x is RNode => typeof x === 'object' && x !== null

export function parseRaw(xml: string): RChild[] {
  const root: RChild[] = []
  const stack: RNode[] = []
  const push = (x: RChild) => (stack.length ? stack[stack.length - 1].c : root).push(x)
  let i = 0
  const n = xml.length
  while (i < n) {
    const lt = xml.indexOf('<', i)
    if (lt < 0) {
      push(xml.slice(i))
      break
    }
    if (lt > i) push(xml.slice(i, lt))
    const c = xml[lt + 1]
    if (c === '!' || c === '?') {
      // (one with no end runs to the end of the text: not found is -1, which the lengths added would hide)
      const to = (close: string) => {
        const k = xml.indexOf(close, lt)
        return k < 0 ? n : k + close.length
      }
      let end: number
      if (xml.startsWith('<!--', lt)) end = to('-->')
      else if (xml.startsWith('<![CDATA[', lt)) end = to(']]>')
      else if (c === '?') end = to('?>')
      else end = to('>')
      push(xml.slice(lt, end))
      i = end
      continue
    }
    if (c === '/') {
      const gt = xml.indexOf('>', lt)
      stack.pop()
      i = gt < 0 ? n : gt + 1
      continue
    }
    let gt = -1
    let q = ''
    for (let j = lt + 1; j < n; j++) {
      const ch = xml[j]
      if (q) {
        if (ch === q) q = ''
      } else if (ch === '"' || ch === "'") q = ch
      else if (ch === '>') {
        gt = j
        break
      }
    }
    if (gt < 0) gt = n - 1
    let body = xml.slice(lt + 1, gt)
    const self = body.endsWith('/')
    if (self) body = body.slice(0, -1)
    const m = /^[^\s/>]+/.exec(body)
    const qn = m ? m[0] : body
    const node: RNode = { q: qn, a: body.slice(qn.length), c: [], self }
    push(node)
    if (!self) {
      // `serialize` and the edits walk the tree by calling themselves
      if (stack.length >= MAX_XML_DEPTH) throw tooDeep()
      stack.push(node)
    }
    i = gt + 1
  }
  return root
}

export function serialize(x: RChild | RChild[]): string {
  if (Array.isArray(x)) {
    let s = ''
    for (const c of x) s += serialize(c)
    return s
  }
  if (typeof x === 'string') return x
  if (x.self && !x.c.length) return `<${x.q}${x.a}/>`
  return `<${x.q}${x.a}>${serialize(x.c)}</${x.q}>`
}

export const local = (q: string) => q.slice(q.indexOf(':') + 1)
export const prefixOf = (q: string) => (q.includes(':') ? q.slice(0, q.indexOf(':') + 1) : '')

export function rootEl(nodes: RChild[]): RNode | undefined {
  return nodes.find(isNode)
}

/** whether a part is in the strict form of Open XML, as the namespaces of its root say: it has percentages with their sign */
export const isStrict = (nodes: RChild[]): boolean => !!rootEl(nodes)?.a.includes('http://purl.oclc.org/ooxml/')

export function kidsOf(n: RNode | undefined, loc?: string): RNode[] {
  if (!n) return []
  return n.c.filter((c): c is RNode => isNode(c) && (!loc || local(c.q) === loc))
}

export function kidOf(n: RNode | undefined, loc: string): RNode | undefined {
  if (!n) return undefined
  for (const c of n.c) if (isNode(c) && local(c.q) === loc) return c
  return undefined
}

const ATTR_RE = /([^\s=]+)\s*=\s*("([^"]*)"|'([^']*)')/g

/** Attribute value by exact qualified name, or by local name when `loose`. */
export function getAttr(n: RNode, name: string, loose = false): string | undefined {
  ATTR_RE.lastIndex = 0
  let m: RegExpExecArray | null
  while ((m = ATTR_RE.exec(n.a))) {
    if (m[1] === name || (loose && local(m[1]) === name)) return attrText(m[3] ?? m[4] ?? '')
  }
  return undefined
}

export function setAttr(n: RNode, name: string, value: string | undefined): void {
  ATTR_RE.lastIndex = 0
  let m: RegExpExecArray | null
  while ((m = ATTR_RE.exec(n.a))) {
    if (m[1] === name) {
      if (value !== undefined) n.a = n.a.slice(0, m.index) + `${name}="${escAttr(value)}"` + n.a.slice(m.index + m[0].length)
      else {
        // the attribute with the white space before it (what was done to all of the attributes squeezed the spaces
        // inside the values of the others: "a  b" became "a b")
        let from = m.index
        while (from > 0 && /\s/.test(n.a[from - 1])) from--
        n.a = (n.a.slice(0, from) + n.a.slice(m.index + m[0].length)).replace(/\s+$/, '')
      }
      return
    }
  }
  if (value !== undefined) n.a = `${n.a.replace(/\s+$/, '')} ${name}="${escAttr(value)}"`
}

export function el(q: string, attrs: Record<string, string | undefined> = {}, children: RChild[] = []): RNode {
  let a = ''
  for (const [k, v] of Object.entries(attrs)) if (v !== undefined) a += ` ${k}="${escAttr(v)}"`
  return { q, a, c: children, self: children.length === 0 }
}

export function clone<T extends RChild>(x: T): T {
  if (typeof x === 'string') return x
  const n = x as RNode
  return { q: n.q, a: n.a, self: n.self, c: n.c.map(clone) } as T
}

export function removeKids(n: RNode, loc: string | ((l: string) => boolean)): void {
  const test = typeof loc === 'string' ? (l: string) => l === loc : loc
  n.c = n.c.filter((c) => !(isNode(c) && test(local(c.q))))
}

/**
 * Replaces (or inserts) the child with local name `loc`, keeping schema order:
 * the new child goes before the first existing sibling that comes later in `order`.
 */
export function setOrdered(parent: RNode, child: RNode | undefined, loc: string, order: string[]): void {
  const idx = parent.c.findIndex((c) => isNode(c) && local(c.q) === loc)
  if (idx >= 0) {
    if (child) parent.c[idx] = child
    else parent.c.splice(idx, 1)
    parent.self = parent.c.length === 0
    return
  }
  if (!child) return
  const rank = order.indexOf(loc)
  let at = parent.c.length
  for (let i = 0; i < parent.c.length; i++) {
    const c = parent.c[i]
    if (!isNode(c)) continue
    const r = order.indexOf(local(c.q))
    if (r > rank) {
      at = i
      break
    }
  }
  parent.c.splice(at, 0, child)
  parent.self = false
}

/**
 * What a root made anew says for the pieces of other parts it is given (`roots`: the attribute text of their roots):
 * the namespaces they are written in and what of them a reader may pass over. `own`: the prefixes it declares itself.
 */
export function keptNamespaces(roots: Iterable<string>, own: readonly string[] = []): string {
  const spaces = new Map<string, string>()
  const ignorable = new Set<string>()
  for (const a of roots) {
    // (`matchAll` begins where the last reader of the shared pattern stopped)
    ATTR_RE.lastIndex = 0
    for (const [, name, value] of a.matchAll(ATTR_RE)) {
      if (name.startsWith('xmlns:') && !own.includes(name.slice(6)) && !spaces.has(name.slice(6))) spaces.set(name.slice(6), value)
      else if (name.endsWith(':Ignorable')) for (const p of value.slice(1, -1).split(/\s+/)) ignorable.add(p)
    }
  }
  const skip = [...ignorable].filter((p) => spaces.has(p) || own.includes(p))
  if (skip.length && !spaces.has('mc') && !own.includes('mc')) spaces.set('mc', '"http://schemas.openxmlformats.org/markup-compatibility/2006"')
  const out = [...spaces].map(([p, value]) => ` xmlns:${p}=${value}`).join('')
  return skip.length ? `${out} mc:Ignorable="${skip.join(' ')}"` : out
}

export function escText(s: string): string {
  // strip characters that are illegal in XML 1.0 (a return written as itself would be read as a line feed: `lineEnds`)
  return s.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\uFFFE\uFFFF]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\r/g, '&#13;')
}

/** the text of a cell or a formula as an XLSX file holds it (ST_Xstring, ECMA-376 §22.4.2.4): a literal _xHHHH_ is escaped, what XML cannot hold is written _xHHHH_ (reading decodes both) */
export function xText(s: string): string {
  return s.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_').replace(/[\u0000-\u0008\u000b-\u001f\uFFFE\uFFFF]/g, (ch) => `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`)
}

/**
 * Text as the value of an attribute. A tab, a line feed and a carriage return are written as character references:
 * a parser turns them raw in an attribute value into spaces (XML 1.0 §3.3.3, attribute-value normalization), so a
 * filter value, an alt text or a note author with a line break in it would read back with a space instead.
 */
export function escAttr(s: string): string {
  return escText(s).replace(/"/g, '&quot;').replace(/\t/g, '&#9;').replace(/\n/g, '&#10;')
}

/** an attribute value as written as what it stands for: tab, line feed and carriage return as written are spaces (see `attrValue` in xml.ts) */
export function attrText(raw: string): string {
  return unescape(/[\t\n\r]/.test(raw) ? raw.replace(/\r\n|[\t\n\r]/g, ' ') : raw)
}

function unescape(s: string): string {
  return s.indexOf('&') < 0 ? s : s.replace(/&(lt|gt|amp|quot|apos|#\d+|#x[0-9a-fA-F]+);/g, (m, e: string) => {
    switch (e) {
      case 'lt': return '<'
      case 'gt': return '>'
      case 'amp': return '&'
      case 'quot': return '"'
      case 'apos': return "'"
    }
    const code = e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)
    // (a number past the last character is no character: left as written, not an error that ends the edit)
    return Number.isFinite(code) && code <= 0x10ffff ? String.fromCodePoint(code) : m
  })
}

export function textContent(n: RChild): string {
  if (typeof n === 'string') return n.startsWith('<') ? '' : unescape(lineEnds(n))
  return n.c.map(textContent).join('')
}

/** the branch of an `mc:AlternateContent` a reader takes, as TreeBuilder does: a Choice it understands, else the Fallback */
export function takenBranch(alt: RNode, understood: ReadonlySet<string>): RNode | undefined {
  const branch = (name: string, ok: (x: RNode) => boolean) => alt.c.find((x): x is RNode => isNode(x) && local(x.q) === name && ok(x))
  return branch('Choice', (x) => choiceUnderstood(getAttr(x, 'Requires'), understood)) ?? branch('Fallback', () => true)
}

/** the children of `n` as TreeBuilder has them: in place of an `mc:AlternateContent` what its branch holds */
export function kidsRead(n: RNode, understood: ReadonlySet<string>): readonly RChild[] {
  if (!n.c.some((c) => isNode(c) && local(c.q) === 'AlternateContent')) return n.c
  return n.c.flatMap((c) => {
    if (!isNode(c) || local(c.q) !== 'AlternateContent') return [c]
    const branch = takenBranch(c, understood)
    return branch ? kidsRead(branch, understood) : []
  })
}

/**
 * Preorder walk mirroring TreeBuilder semantics: mc:Fallback skipped, only the first
 * mc:Choice of an mc:AlternateContent is visited. `visit` returns true to stop descending.
 */
export function walkOoxml(n: RNode, visit: (node: RNode, parent: RNode, index: number) => boolean | void, understood?: ReadonlySet<string>): void {
  const rec = (node: RNode) => {
    let choiceSeen = false
    const isAlt = local(node.q) === 'AlternateContent'
    // with `understood`, as TreeBuilder: the first choice whose requirements are understood, else the fallback
    const taken = isAlt && understood ? takenBranch(node, understood) : undefined
    for (let i = 0; i < node.c.length; i++) {
      const c = node.c[i]
      if (!isNode(c)) continue
      const l = local(c.q)
      if (l === 'Fallback') {
        if (isAlt && understood && c === taken) rec(c)
        continue
      }
      if (isAlt && l === 'Choice') {
        if (understood ? c !== taken : choiceSeen) continue
        choiceSeen = true
        rec(c)
        continue
      }
      if (l === 'AlternateContent') {
        rec(c)
        continue
      }
      if (visit(c, node, i)) continue
      rec(c)
    }
  }
  rec(n)
}

const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

/** attributes for an `r:id`-style reference that are valid whatever prefixes the root declared */
export function relIdAttrs(root: RNode, local = 'id', value: string): Record<string, string> {
  const m = new RegExp(`xmlns:([\\w.-]+)="${REL_NS.replace(/[.]/g, '\\.')}"`).exec(root.a)
  if (m) return { [`${m[1]}:${local}`]: value }
  return { 'xmlns:r': REL_NS, [`r:${local}`]: value }
}

/**
 * The start tag `tag` of a part's root with the namespace `ns` declared as `prefix` and named ignorable (Markup
 * Compatibility), as Word wants one it may not know. What the tag says stays as it is written: it may quote with `'`,
 * and may have another prefix than `mc` for Markup Compatibility, or `mc` for something else.
 */
export function declareIgnorable(tag: string, prefix: string, ns: string): string {
  const mcNs = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
  const add = (attr: string) => (tag = tag.replace(/\s*\/?>$/, (end) => ` ${attr}${end}`))
  if (!new RegExp(`\\sxmlns:${prefix}\\s*=`).test(tag)) add(`xmlns:${prefix}="${ns}"`)
  let mc = new RegExp(`\\sxmlns:([\\w.-]+)\\s*=\\s*["']${mcNs.replace(/[.]/g, '\\.')}["']`).exec(tag)?.[1]
  if (!mc) {
    mc = /\sxmlns:mc\s*=/.test(tag) ? 'mce' : 'mc'
    add(`xmlns:${mc}="${mcNs}"`)
  }
  const ign = new RegExp(`\\s${mc}:Ignorable\\s*=\\s*["']([^"']*)["']`).exec(tag)
  if (!ign) add(`${mc}:Ignorable="${prefix}"`)
  else if (!ign[1].split(/\s+/).includes(prefix)) tag = tag.replace(ign[0], ` ${mc}:Ignorable="${`${ign[1]} ${prefix}`.trim()}"`)
  return tag
}
