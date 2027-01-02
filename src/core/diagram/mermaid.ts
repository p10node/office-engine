/**
 * Mermaid: flowchart / graph, sequenceDiagram, classDiagram, stateDiagram, erDiagram, pie, gantt and mindmap.
 * https://mermaid.js.org/intro/syntax-reference.html
 */
import { MAX_TASKS, type GanttTask, type TreeNode } from './charts'
import { GraphBuilder, memberSection, type Dir, type GEdge, type GNode, type Graph, type Head, type Member, type NodeStyle, type Rendered, type Section, type Shape } from './graph'
import { renderModel, type Model } from './model'
import { SequenceBuilder, type MsgHead, type PKind, type SeqEvent } from './sequence'
import { color, DiagramError, labelText, replaceBetween, unMarkdown } from './svg'
import { Undrawn } from './undrawn'
import { dict } from '../dict'

/**
 * How long a Mermaid text, and one statement of it, may be. The statements are read with patterns, many of which
 * take the square of a long run of spaces or dashes to say it is not theirs: a megabyte on one line kept the worker
 * for hours. (Mermaid itself stops at 50 000 characters of text.)
 */
const MAX_TEXT = 500_000
const MAX_STATEMENT = 4000

/** Lines without comments and directives; the front matter title. */
function prepare(src: string): { lines: string[]; nums: number[]; title?: string } {
  if (src.length > MAX_TEXT) throw new DiagramError('The diagram is too large to draw')
  let text = src.replace(/^\ufeff/, '').replace(/\r\n?/g, '\n')
  let title: string | undefined
  const nl = (m: string) => m.replace(/[^\n]/g, '')
  const fm = /^\s*---\n([\s\S]*?)\n---[ \t]*(\n|$)/.exec(text)
  if (fm) {
    title = /^title:\s*(.+)$/m.exec(fm[1])?.[1].trim().replace(/^(["'])(.*)\1$/, '$2')
    text = nl(fm[0]) + text.slice(fm[0].length)
  }
  text = replaceBetween(text, '%%{', '}%%', nl)
  // `nums`: the 1-based line of the source each kept line came from (for error messages)
  const lines: string[] = []
  const nums: number[] = []
  text.split('\n').forEach((l, k) => {
    if (/^\s*%%/.test(l)) return
    if (l.length > MAX_STATEMENT) throw tooLong(k + 1, l)
    lines.push(l)
    nums.push(k + 1)
  })
  return { lines, nums, title }
}

const tooLong = (line: number, what: string) => new DiagramError(`Mermaid, line ${line}: too long to read (${what.length} characters, ${MAX_STATEMENT} at most)`)

/** a statement the reader cannot make sense of */
const bad = (kind: string, line: number, what: string, why = 'cannot read') => new DiagramError(`Mermaid ${kind}, line ${line}: ${why} “${what.replace(/\s+/g, ' ').trim().slice(0, 60)}”`)

/** `l` without a `%%` comment at its end: one after white space, outside quotes */
function uncommented(l: string): string {
  for (let at = l.indexOf('%%'), from = 0, open = false; at >= 0; at = l.indexOf('%%', at + 1)) {
    for (; from < at; from++) if (l[from] === '"') open = !open
    if (!open && at && /\s/.test(l[at - 1])) return l.slice(0, at)
  }
  return l
}

/**
 * Mermaid reads the keywords of these diagrams in any case: `Loop x` and `End` are `loop x` and `end`. Returns the line
 * with the one of `words` it begins with written as the readers look for it. A name that only looks like one (`End` of
 * an ER diagram, `Alt->>B: x`) is left to the caller to tell apart.
 */
function keyword(words: string[]): (l: string) => string {
  const re = new RegExp(`^(?:${words.join('|')})(?![\\w.-])(?=\\s*$|\\s+[^\\s{:<-])`, 'i')
  return (l) => l.replace(re, (w) => words.find((x) => x.toLowerCase() === w.toLowerCase())!)
}

/**
 * The statements of a diagram that is read line by line, each with its line: trimmed, without a comment or a `;` at its
 * end, and without `accTitle` / `accDescr`, which describe the diagram and are no part of the picture. Every one that
 * is left is read by its reader, or is on its list of what changes nothing, or is named under the drawing.
 */
function statements(body: string[], nums: number[], left: Undrawn): { l: string; line: number }[] {
  const out: { l: string; line: number }[] = []
  let inDescr = false
  const trimmed = body.map((raw) => {
    const l = uncommented(raw).trim()
    // (the `;` of `#59;` and `&amp;` is the text's)
    return l.endsWith(';') && !/[#&]#?\w{1,10};$/.test(l) ? l.slice(0, -1).trim() : l
  })
  // (looked for once: no `accDescr {` after it is closed)
  let close = trimmed.length - 1
  while (close >= 0 && !trimmed[close].endsWith('}')) close--
  trimmed.forEach((l, k) => {
    if (inDescr) inDescr = !l.endsWith('}')
    // (one that is never closed takes nothing with it: named, and what follows is read)
    else if (/^accDescr\s*\{/.test(l)) {
      if (l.endsWith('}')) return
      if (k < close) inDescr = true
      else left.unclosed(nums[k], l)
    } else if (l && !/^(?:accTitle|accDescr)\s*:/.test(l)) out.push({ l, line: nums[k] })
  })
  return out
}

/** joins the lines of a quoted string or a `@{ … }` block that goes on over several lines (the line numbers of the joined ones are kept) */
function joinOpen(lines: string[], nums: number[], kind: string): { lines: string[]; nums: number[] } {
  const out: string[] = []
  const on: number[] = []
  for (let k = 0; k < lines.length; k++) {
    let l = lines[k]
    const start = nums[k]
    // (each line read once: what is open after it is what was open before, and what the line opens and closes)
    let q = false
    let brace = 0
    const read = (t: string) => {
      for (let i = 0; i < t.length; i++) {
        if (t[i] === '"') q = !q
        else if (!q && t[i] === '@' && t[i + 1] === '{') brace++
        else if (!q && t[i] === '}' && brace) brace--
      }
    }
    read(l)
    while (q || brace > 0) {
      if (++k >= lines.length) throw bad(kind, start, l, 'unterminated string or block in')
      l += '\n' + lines[k]
      if (l.length > MAX_STATEMENT) throw tooLong(start, l)
      read('\n' + lines[k])
    }
    out.push(l)
    on.push(start)
  }
  return { lines: out, nums: on }
}

export function parseMermaid(src: string): Model {
  const { lines, nums, title } = prepare(src)
  const k = lines.findIndex((l) => l.trim())
  if (k < 0) throw new DiagramError('The diagram is empty')
  const head = lines[k].trim()
  const kw = /^[\w-]+/.exec(head)?.[0] ?? head
  const body = lines.slice(k + 1)
  const bodyNums = nums.slice(k + 1)
  const left = new Undrawn('Mermaid')
  switch (kw) {
    case 'graph':
    case 'flowchart':
    case 'flowchart-elk':
      return { t: 'graph', graph: flowchart(head, body, bodyNums, left, title), left }
    case 'sequenceDiagram':
      return { t: 'sequence', seq: sequence(body, bodyNums, left, title), left }
    case 'classDiagram':
    case 'classDiagram-v2':
      return { t: 'graph', graph: classDiagram(body, bodyNums, left, title), left }
    case 'stateDiagram':
    case 'stateDiagram-v2':
      return { t: 'graph', graph: stateDiagram(body, bodyNums, left, title), left }
    case 'erDiagram':
      return { t: 'graph', graph: erDiagram(body, bodyNums, left, title), left }
    case 'pie':
      return { t: 'pie', pie: pie(head, body, bodyNums, left, title), left }
    case 'gantt':
      return { t: 'gantt', gantt: gantt(body, bodyNums, left, title), left }
    case 'mindmap':
      return { t: 'tree', root: mindmap(body, bodyNums, left), title, left }
    default:
      throw new DiagramError(`Mermaid “${kw}” diagrams are not supported yet`)
  }
}

export const renderMermaid = (src: string): Rendered => renderModel(parseMermaid(src))

// ---------------------------------------------------------------- shared

const DIRS: Record<string, Dir> = dict({ TB: 'TB', TD: 'TB', BT: 'BT', LR: 'LR', RL: 'RL' })

/** Mermaid label text: quotes, markdown strings, icons, entities and <br> */
export function mText(raw: string): string {
  let s = raw.trim()
  if (/^".*"$/s.test(s)) s = s.slice(1, -1)
  if (/^`.*`$/s.test(s)) s = unMarkdown(s.slice(1, -1))
  s = s.replace(/\bfa[bkrs]?:fa-[\w-]+\s*/g, '')
  return labelText(s).trim()
}

/** `fill:#f9f,stroke:#333,stroke-width:4px,color:#fff,stroke-dasharray: 5 5` */
function cssStyle(s: string): NodeStyle {
  const st: NodeStyle = {}
  for (const decl of s.split(/,(?![^(]*\))/)) {
    const k = decl.indexOf(':')
    if (k < 0) continue
    const prop = decl.slice(0, k).trim().toLowerCase()
    const v = decl.slice(k + 1).trim().replace(/;$/, '')
    if (prop === 'fill' || prop === 'background') st.fill = color(v)
    else if (prop === 'stroke') st.stroke = color(v)
    else if (prop === 'color') st.color = color(v)
    else if (prop === 'stroke-width') st.sw = Math.min(8, parseFloat(v) || 1)
    else if (prop === 'stroke-dasharray') st.dash = /^[\d.\s]+$/.test(v) ? v : '5 5'
    else if (prop === 'font-weight') st.bold = /bold|[6-9]00/.test(v)
    else if (prop === 'font-style') st.italic = v === 'italic'
  }
  return st
}

const merge = (a: NodeStyle | undefined, b: NodeStyle): NodeStyle => {
  const out: NodeStyle = { ...a }
  for (const [k, v] of Object.entries(b)) if (v !== undefined) (out as Record<string, unknown>)[k] = v
  return out
}

/** the label of a link: |text|, |"a text with | in it"| */
const PIPED = /\|(?:\s*"[^"]*"\s*|[^|]*)\|/y

/** splits at `sep` outside quotes and brackets */
function splitTop(s: string, sep: string, pipes = false): string[] {
  const out: string[] = []
  let depth = 0
  let q = ''
  let cur = ''
  // (`pipes`: the label of a link, |…|, is one thing too; a pipe no other one follows is a character)
  let label = -1
  for (let i = 0; i < s.length; i++) {
    const ch = s[i]
    if (i < label) {
      cur += ch
      continue
    }
    if (q) {
      if (ch === q) q = ''
    } else if (ch === '"' || ch === '`') q = ch
    else if ('([{'.includes(ch)) depth++
    else if (')]}'.includes(ch)) depth = Math.max(0, depth - 1)
    else if (pipes && ch === '|' && !depth) {
      PIPED.lastIndex = i
      if (PIPED.test(s)) label = PIPED.lastIndex
    } else if (ch === sep && !depth) {
      out.push(cur)
      cur = ''
      continue
    }
    cur += ch
  }
  out.push(cur)
  return out
}

// ---------------------------------------------------------------- flowchart

const OPENERS: [string, string[], Shape[]][] = [
  ['(((', [')))'], ['doublecircle']],
  ['((', ['))'], ['circle']],
  ['([', ['])'], ['stadium']],
  ['[[', [']]'], ['subroutine']],
  ['[(', [')]'], ['cylinder']],
  ['{{', ['}}'], ['hexagon']],
  ['[/', ['/]', '\\]'], ['lean-r', 'trap-b']],
  ['[\\', ['\\]', '/]'], ['lean-l', 'trap-t']],
  ['[', [']'], ['rect']],
  ['(', [')'], ['round']],
  ['{', ['}'], ['diamond']],
  ['>', [']'], ['flag']],
]

const NEW_SHAPES: Record<string, Shape> = dict({
  rect: 'rect', rectangle: 'rect', proc: 'rect', process: 'rect', rounded: 'round', event: 'round', stadium: 'stadium', pill: 'stadium', terminal: 'stadium',
  subproc: 'subroutine', subprocess: 'subroutine', subroutine: 'subroutine', 'fr-rect': 'subroutine', cyl: 'cylinder', cylinder: 'cylinder', database: 'cylinder', db: 'cylinder',
  circle: 'circle', circ: 'circle', 'dbl-circ': 'doublecircle', 'double-circle': 'doublecircle', diam: 'diamond', diamond: 'diamond', decision: 'diamond', question: 'diamond',
  hex: 'hexagon', hexagon: 'hexagon', prepare: 'hexagon', 'lean-r': 'lean-r', 'lean-right': 'lean-r', 'in-out': 'lean-r', 'lean-l': 'lean-l', 'lean-left': 'lean-l', 'out-in': 'lean-l',
  'trap-b': 'trap-b', trapezoid: 'trap-b', priority: 'trap-b', 'trap-t': 'trap-t', 'inv-trapezoid': 'trap-t', manual: 'trap-t', odd: 'flag', flag: 'flag', doc: 'note', document: 'note',
  'sm-circ': 'start', start: 'start', 'small-circle': 'start', 'fr-circ': 'end', stop: 'end', 'framed-circle': 'end', fork: 'bar', join: 'bar', text: 'none', 'notch-rect': 'note', card: 'note',
  'f-circ': 'point', junction: 'point',
})

interface FlowCtx {
  b: GraphBuilder
  clusters: string[]
  classes: Map<string, string[]>
  defs: Map<string, NodeStyle>
}

/**
 * What a node id is made of, as mermaid's own lexer has it: no white space, bracket or quote, and nothing that begins
 * an arrow (`--`, `-.`, `->`, `==`), a class (`:::`) or a comment (`%%`). `src/a-b.ts` and `com.example.Foo` are ids.
 */
const ID_PART = String.raw`(?:[\p{L}\p{M}\p{N}_$!#'*+,.?\\/&\x60]|:(?!::)|%(?!%)|-(?=[^>.-]))`
const ID = new RegExp(`^${ID_PART}+`, 'u')
/** `click a.js "https://…"`: a node is named; an arrow or a list (`click & b --> c`) after the word, and the word is the id of one */
const CLICK = new RegExp(String.raw`^(?:click|callback|link)\s+(?!&\s)${ID_PART}`, 'u')
/** the text of a link and the arrow after it, once begun: `text -->`; what follows is a node */
// (the spaces around the text are taken at once: a text ends in none, and after \s+(?!\s) there is one way to go on,
// so `A --` and thousands of spaces is given up at once, not after every split of them)
const linkText = (begin: string, end: string) => new RegExp(String.raw`^\s*([<ox]?)${begin}("[^"]*"|(?:.*?\S)??)(?<!\s(?=\s))\s*(${end})([>ox]?)(?=[\s"]|${ID_PART}|$)`, 'u')
const LINK_TEXTS = [
  // -- text -->, == text ==>, -. text .->: ended by an arrow of its own kind, so `-- a == b -->` is one link
  // (a quoted text may hold any of them, and |)
  linkText(String.raw`--\s+(?!\s)`, '-{2,}'),
  linkText(String.raw`==\s+(?!\s)`, '={2,}'),
  linkText(String.raw`-\.\s+(?!\s)`, String.raw`\.+-`),
  // --text-->, ==text==>, -.text.->: ended by an arrow of its kind that is one for certain, as `A--B--C` are two links.
  // (--x and --o begin an arrow, not a text)
  linkText('--(?![->xo])', '-{3,}|--(?=[>xo])'),
  linkText('==(?![=>xo])', '={3,}|==(?=[>xo])'),
  linkText(String.raw`-\.(?![-.])`, String.raw`\.+-`),
]

/** reads a node at `i`: id, shape and text, `:::class`, `@{…}`; returns its id and the next index */
function readNode(s: string, i: number, ctx: FlowCtx): [string, number] | null {
  while (s[i] === ' ' || s[i] === '\t') i++
  const m = ID.exec(s.slice(i))
  if (!m) return null
  const id = m[0]
  i += id.length
  let patch: Partial<GNode> = {}
  if (s.startsWith('@{', i)) {
    const end = s.indexOf('}', i)
    if (end > 0) {
      const body = s.slice(i + 2, end)
      const shape = /shape\s*:\s*["']?([\w-]+)/.exec(body)?.[1]
      const label = /label\s*:\s*("([^"]*)"|'([^']*)'|[^,]+)/.exec(body)
      if (shape && NEW_SHAPES[shape]) patch.shape = NEW_SHAPES[shape]
      if (label) patch.label = mText(label[2] ?? label[3] ?? label[1])
      i = end + 1
    }
  } else {
    for (const [open, closes, shapes] of OPENERS) {
      if (!s.startsWith(open, i)) continue
      let j = i + open.length
      let text = ''
      while (s[j] === ' ') j++
      if (s[j] === '"') {
        const e = s.indexOf('"', j + 1)
        if (e < 0) break
        text = s.slice(j, e + 1)
        j = e + 1
        while (s[j] === ' ') j++
      }
      let best = -1
      let which = 0
      closes.forEach((c, k) => {
        const at = s.indexOf(c, j)
        if (at >= 0 && (best < 0 || at < best)) {
          best = at
          which = k
        }
      })
      if (best < 0) break
      if (!text) text = s.slice(j, best)
      patch = { label: mText(text), shape: shapes[which] }
      i = best + closes[which].length
      break
    }
  }
  // (`A:::done-->B`: the arrow is none of its name)
  const cls = /^:::(\w+(?:-\w+)*)/.exec(s.slice(i))
  if (cls) {
    ctx.classes.set(id, [...(ctx.classes.get(id) ?? []), cls[1]])
    i += cls[0].length
  }
  if (!ctx.b.isCluster(id)) {
    const n = ctx.b.node(id, patch)
    const cur = ctx.clusters[ctx.clusters.length - 1]
    if (cur !== undefined && cur !== id && (n.cluster === undefined || ctx.clusters.includes(n.cluster))) n.cluster = cur
  }
  return [id, i]
}

const HEAD: Record<string, Head> = dict({ '>': 'arrow', o: 'circle', x: 'cross' })

/** reads an edge at `i` */
function readEdge(s: string, i: number): [Omit<GEdge, 'from' | 'to'> & { id?: string }, number] | null {
  // an edge id: `A e1@--> B`
  const idm = /^\s*([\p{L}\p{N}_-]+)@(?=[-=.~<ox])/u.exec(s.slice(i))
  if (idm) i += idm[0].length
  const rest = s.slice(i)
  let m: RegExpExecArray | null = null
  for (const re of LINK_TEXTS) if ((m = re.exec(rest))) break
  let text: string | undefined
  let tail = ''
  let run = ''
  let head = ''
  if (m) {
    ;[, tail, text, run, head] = m
  } else {
    m = /^\s*(~{3,})/.exec(rest)
    if (m) return [{ line: 'hidden', minlen: 1 }, i + m[0].length]
    // (after a `>` whatever a name begins with may follow: `A-->-b`)
    m = /^\s*([<ox]?)(-{2,}|={2,}|-\.+-)(>|[ox]?(?![-=]))/.exec(rest)
    if (!m) return null
    ;[, tail, run, head] = m
  }
  const dotted = run.includes('.')
  let len = m[0].length
  const pipe = /^\s*\|(?:\s*("[^"]*")\s*|([^|]*))\|/.exec(rest.slice(len))
  if (pipe) {
    text = pipe[1] ?? pipe[2]
    len += pipe[0].length
  }
  // `x` / `o` starting the next node name: only a head when followed by a space or the end
  if ((head === 'x' || head === 'o') && /^[\p{L}\p{N}_]/u.test(rest.slice(len)) && !pipe) {
    head = ''
    len--
  }
  const thick = run.includes('=')
  // the longer the arrow, the more ranks it spans: --> / --- / -.-> are one
  const extra = dotted ? (run.match(/\./g)?.length ?? 1) - 1 : run.length - (head ? 2 : 3)
  return [
    {
      id: idm?.[1],
      label: text !== undefined && text.trim() ? mText(text) : undefined,
      head: HEAD[head] ?? 'none',
      tail: tail === '<' ? 'arrow' : tail === 'o' ? 'circle' : tail === 'x' ? 'cross' : 'none',
      line: thick ? 'thick' : dotted ? 'dashed' : 'solid',
      minlen: 1 + Math.max(0, Math.min(extra, 6)),
    },
    i + len,
  ]
}

function flowchart(head: string, body0: string[], nums0: number[], left: Undrawn, title?: string): Graph {
  left.what = 'Mermaid flowchart'
  const { lines: body, nums } = joinOpen(body0, nums0, 'flowchart')
  const d = /^\w+\s+(\w+)/.exec(head)?.[1]?.toUpperCase()
  const b = new GraphBuilder(DIRS[d ?? 'TB'] ?? 'TB', 'rect')
  const ctx: FlowCtx = { b, clusters: [], classes: new Map(), defs: new Map() }
  const linkStyles: [string, NodeStyle][] = []
  const edgeIds = new Set<string>()
  const statements = body.flatMap((l, k) => splitTop(l, ';', true).map((t) => ({ st: t.trim(), line: nums[k] }))).filter((x) => x.st)
  // a header written on one line: "graph LR; A --> B"
  const inline = splitTop(head, ';', true).slice(1).map((t) => ({ st: t.trim(), line: (nums0[0] ?? 2) - 1 })).filter((x) => x.st)
  let inDescr = false
  const all = [...inline, ...statements]
  let close = all.length - 1
  while (close >= 0 && !all[close].st.endsWith('}')) close--
  for (const [at, { st, line }] of all.entries()) {
    let m: RegExpExecArray | null
    // `accDescr { … }` block: free text
    if (inDescr) {
      if (st.endsWith('}')) inDescr = false
      continue
    }
    if (/^accDescr\s*\{/.test(st)) {
      if (!st.endsWith('}') && at >= close) left.unclosed(line, st)
      else inDescr = !st.endsWith('}')
      continue
    }
    // `e1@{ animate: true }`: properties of an edge id, not drawn
    if ((m = /^([\p{L}\p{N}_-]+)@\{/u.exec(st)) && edgeIds.has(m[1])) continue
    if ((m = /^subgraph\s+([\s\S]*)$/.exec(st))) {
      const rest = m[1].trim()
      let id = rest
      let label = rest
      const br = /^([^\s[]+)\s*\[([\s\S]*)\]$/.exec(rest)
      if (br) {
        id = br[1]
        label = br[2]
      }
      label = mText(label.replace(/^'([\s\S]*)'$/, '$1'))
      id = id.replace(/^(["'])([\s\S]*)\1$/, '$2')
      const parent = ctx.clusters[ctx.clusters.length - 1]
      b.cluster(id, label, parent)
      ctx.clusters.push(id)
      continue
    }
    if (st === 'end') {
      ctx.clusters.pop()
      continue
    }
    if (/^direction\s+\w+$/.test(st)) continue
    if ((m = /^classDef\s+([\w,-]+)\s+(.+)$/.exec(st))) {
      for (const name of m[1].split(',')) ctx.defs.set(name.trim(), merge(ctx.defs.get(name.trim()), cssStyle(m[2])))
      continue
    }
    if ((m = /^class\s+([^\s]+)\s+([\w-]+)$/.exec(st))) {
      for (const id of m[1].split(',')) ctx.classes.set(id.trim(), [...(ctx.classes.get(id.trim()) ?? []), m[2]])
      continue
    }
    if ((m = /^style\s+([^\s]+)\s+(.+)$/.exec(st))) {
      const st2 = cssStyle(m[2])
      for (const id of m[1].split(',')) {
        if (b.isCluster(id)) {
          const c = b.g.clusters.find((x) => x.id === id)!
          c.style = merge(c.style, st2)
        } else b.node(id).style = merge(b.get(id)?.style, st2)
      }
      continue
    }
    if ((m = /^linkStyle\s+([\d,\s]+|default)\s+(.+)$/.exec(st))) {
      linkStyles.push([m[1].trim(), cssStyle(m[2])])
      continue
    }
    // (statements that are not drawn: by their keyword and what follows it, a node that is called `link` is a node)
    if (/^(?:accTitle\s*:|accDescr\b\s*[:{]|(?:click|callback|link)\s+["'])/.test(st) || CLICK.test(st)) continue
    // chain: nodes (& nodes) (edge nodes)*
    let i = 0
    let prev: string[] = []
    let pending: Omit<GEdge, 'from' | 'to'> | null = null
    for (;;) {
      const group: string[] = []
      for (;;) {
        const r = readNode(st, i, ctx)
        if (!r) break
        group.push(r[0])
        i = r[1]
        const amp = /^\s*&\s*/.exec(st.slice(i))
        if (!amp) break
        i += amp[0].length
      }
      // not a node where one must be: a statement that is not understood, or an edge without a target
      if (!group.length) throw bad('flowchart', line, st)
      if (pending) for (const a of prev) for (const z of group) b.edge({ ...pending, from: a, to: z })
      prev = group
      const e = readEdge(st, i)
      if (!e) {
        const left = st.slice(i).trim()
        if (left && !left.startsWith('%%')) throw bad('flowchart', line, left)
        break
      }
      if (e[0].id) edgeIds.add(e[0].id)
      pending = e[0]
      i = e[1]
    }
  }
  // classes
  const def = ctx.defs.get('default')
  for (const n of b.g.nodes) {
    let st = def ? merge(undefined, def) : n.style
    if (def && n.style) st = merge(st, n.style)
    for (const c of ctx.classes.get(n.id) ?? []) st = merge(st, ctx.defs.get(c) ?? {})
    if (st) n.style = st
  }
  for (const c of b.g.clusters) for (const k of ctx.classes.get(c.id) ?? []) c.style = merge(c.style, ctx.defs.get(k) ?? {})
  for (const [which, st] of linkStyles) {
    const ids = which === 'default' ? b.g.edges.map((_, k) => k) : which.split(',').map((x) => Number(x.trim()))
    for (const k of ids) {
      const e = b.g.edges[k]
      if (!e) continue
      if (st.stroke) e.color = st.stroke
      if (st.sw) e.sw = st.sw
      if (st.dash) e.line = 'dashed'
    }
  }
  b.g.title = title
  return b.g
}

// ---------------------------------------------------------------- sequence

const SEQ_ARROWS: [string, boolean, MsgHead, boolean][] = [
  ['<<-->>', true, 'filled', true],
  ['<<->>', false, 'filled', true],
  ['-->>', true, 'filled', false],
  ['->>', false, 'filled', false],
  ['--x', true, 'cross', false],
  ['-x', false, 'cross', false],
  ['--)', true, 'open', false],
  ['-)', false, 'open', false],
  ['-->', true, 'none', false],
  ['->', false, 'none', false],
]

const CSS_COLORS = new Set('aqua black blue brown coral cyan fuchsia gold gray grey green indigo ivory khaki lavender lime magenta maroon navy olive orange orchid pink plum purple red salmon silver tan teal tomato turquoise violet wheat white yellow transparent lightblue lightgreen lightgrey lightgray lightyellow lightpink darkblue darkgreen darkred darkgray darkgrey skyblue steelblue crimson beige azure'.split(' '))

const P_KIND: Record<string, PKind> = dict({ participant: 'participant', actor: 'actor', boundary: 'boundary', control: 'control', entity: 'entity', database: 'database', collections: 'collections', queue: 'queue' })

function sequence(body: string[], nums: number[], left: Undrawn, title?: string) {
  left.what = 'Mermaid sequence diagram'
  const b = new SequenceBuilder()
  b.s.title = title
  /** the blocks that are open, each with the line that opened it */
  const blocks: { box: boolean; line: number; l: string }[] = []
  // the arrow ends the sender's name; what follows it is read by hand (patterns for it take the square of its spaces)
  const arrowRe = new RegExp(`^(.+?)(${SEQ_ARROWS.map(([a]) => a.replace(/[()|]/g, '\\$&')).join('|')})(.*)$`)
  // (a keyword is one only as a word of its own: `opt-api->>DB` is a message)
  const word = (names: string) => new RegExp(`^(${names})(?![\\w.-])\\s*(.*)$`)
  const BLOCK = word('loop|alt|opt|par|par_over|critical|break|rect')
  const ELSE = word('else|and|option')
  const keyed = keyword(['participant', 'actor', 'create', 'destroy', 'autonumber', 'title', 'activate', 'deactivate', 'note', 'box', 'loop', 'alt', 'opt', 'par_over', 'par', 'critical', 'break', 'rect', 'else', 'and', 'option', 'end', 'links', 'link', 'properties', 'details'])
  /** `destroy X`, told before the message that ends X: held back until that message is drawn */
  const ending = new Map<string, { line: number; l: string }>()
  for (const { l: written, line } of statements(body, nums, left)) {
    let m: RegExpExecArray | null
    const l = arrowRe.test(written) ? written : keyed(written)
    // (`#` begins a comment)
    if (l.startsWith('#')) continue
    // links of an actor's menu and the like: nothing a picture shows
    if (/^(?:links?|properties|details)\s+[^:>]+:/.test(l)) continue
    if ((m = /^(create\s+)?(participant|actor)\s+(.+?)(?:@\{(.*)\})?(?:\s+as\s+(.+))?$/.exec(l))) {
      const id = m[3].trim()
      const typ = m[4] ? /"type"\s*:\s*"(\w+)"/.exec(m[4])?.[1] : undefined
      // (mermaid refuses to create what is there: it stays as it is, and the line is named)
      if (m[1] && b.has(id)) {
        left.add(line, written)
        continue
      }
      b.participant(id, { kind: P_KIND[typ ?? m[2]] ?? 'participant', label: m[5] ? mText(m[5]) : id })
      if (m[1]) b.create(id, () => left.add(line, written))
      continue
    }
    if ((m = /^destroy\s+(.+)$/.exec(l))) {
      ending.set(m[1].trim(), { line, l: written })
      continue
    }
    if ((m = /^autonumber(?:\s+(off)|(?:\s+(\d+(?:\.\d+)?))?(?:\s+(\d+(?:\.\d+)?))?)$/.exec(l))) {
      if (m[1]) b.autonumber('stop')
      else b.autonumber('start', { start: m[2], step: m[3] ? Number(m[3]) : undefined })
      continue
    }
    if ((m = /^title(?![\w.-])\s*:?\s*(.+)$/.exec(l))) {
      b.s.title = mText(m[1])
      continue
    }
    if ((m = /^(activate|deactivate)\s+(.+)$/.exec(l))) {
      b.push({ t: 'act', who: m[2].trim(), on: m[1] === 'activate' })
      continue
    }
    if ((m = /^note\s+(left of|right of|over)\s+([^:]+):(.*)$/i.exec(l))) {
      const pos = m[1].toLowerCase().startsWith('left') ? 'left' : m[1].toLowerCase().startsWith('right') ? 'right' : 'over'
      b.push({ t: 'note', pos, who: m[2].split(',').map((x) => x.trim()), text: mText(m[3]) })
      continue
    }
    if ((m = word('box').exec(l))) {
      blocks.push({ box: true, line, l: written })
      // `box Aqua Title`, `box rgb(1,2,3) Title`, `box transparent Title`, `box Title`
      const c = /^(rgba?\([^)]*\)|#[0-9a-fA-F]{3,8}|[A-Za-z]+)(?:\s+(.*)|$)/.exec(m[2].trim())
      const fill = c && (/^(?:rgb|#)/i.test(c[1]) || CSS_COLORS.has(c[1].toLowerCase())) ? color(c[1]) : undefined
      b.beginBox(mText(fill !== undefined && c ? c[2] ?? '' : m[2]), fill)
      continue
    }
    if ((m = BLOCK.exec(l))) {
      blocks.push({ box: false, line, l: written })
      const kind = m[1] === 'par_over' ? 'par' : m[1]
      b.push({ t: 'block', kind, label: kind === 'rect' ? '' : mText(m[2]), fill: kind === 'rect' ? color(m[2]) : undefined })
      continue
    }
    if ((m = ELSE.exec(l))) {
      // (outside a block there is nothing for it to part)
      if (!blocks.some((x) => !x.box)) left.add(line, written)
      else b.push({ t: 'else', label: mText(m[2]) })
      continue
    }
    if (l === 'end') {
      const open = blocks.pop()
      // (one `end` too many: mermaid refuses the text, here it closes nothing and is named)
      if (!open) left.add(line, written)
      else if (open.box) b.endBox()
      else b.push({ t: 'end' })
      continue
    }
    if ((m = arrowRe.exec(l))) {
      const arrow = SEQ_ARROWS.find(([a]) => a === m![2])!
      let rest = m[3].trim()
      const sign = rest[0] === '+' || rest[0] === '-' ? rest[0] : ''
      if (sign) rest = rest.slice(1).trim()
      const colon = rest.indexOf(':')
      const to = (colon < 0 ? rest : rest.slice(0, colon)).trim()
      if (to && to[0] !== '>') {
        const e: SeqEvent = {
          t: 'msg',
          from: m[1].trim(),
          to,
          text: mText(colon < 0 ? '' : rest.slice(colon + 1).replace(/^\s*(?:no)?wrap:/, '')),
          dashed: arrow[1],
          head: arrow[2],
          both: arrow[3],
          activate: sign === '+',
          deactivate: sign === '-',
        }
        b.push(e)
        // The next message is the one that creates or destroys: mermaid refuses a text where it is another's. (Between
        // `destroy X` and its message there may be one that creates.)
        b.settle()
        for (const who of [e.from, to]) if (ending.delete(who)) b.push({ t: 'destroy', who })
        if (!e.creates) {
          for (const at of ending.values()) left.add(at.line, at.l)
          ending.clear()
        }
        continue
      }
    }
    left.add(line, written)
  }
  b.settle()
  for (const x of ending.values()) left.add(x.line, x.l)
  for (const x of blocks) left.unclosed(x.line, x.l)
  return b.s
}

// ---------------------------------------------------------------- class diagram

interface ClassInfo {
  label?: string
  stereo?: string
  attrs: Member[]
  methods: Member[]
}

/** `List~int~` → `List<int>`, `Map~String, List~int~~` → `Map<String, List<int>>`; a `~` with no pair stays */
function generic(s: string): string {
  const at: number[] = []
  for (let i = s.indexOf('~'); i >= 0; i = s.indexOf('~', i + 1)) at.push(i)
  if (at.length < 2) return s
  const open: number[] = []
  const out = [...s]
  // (positions of characters, not of code units)
  const index = (i: number) => (/[\ud800-\udfff]/.test(s) ? [...s.slice(0, i)].length : i)
  at.forEach((i, k) => {
    // opens: nothing is open, or a name follows and enough marks are left to close all
    const opens = /[\p{L}\p{N}_>\]]/u.test(s[i - 1] ?? '') && /[\p{L}\p{N}_\[\x60]/u.test(s[i + 1] ?? '') && (!open.length || at.length - k - 1 >= open.length + 1)
    if (opens) open.push(i)
    else if (open.length) {
      out[index(open.pop()!)] = '<'
      out[index(i)] = '>'
    }
  })
  return out.join('')
}

const MARK: Record<string, Head> = dict({ '<|': 'triangle', '|>': 'triangle', '*': 'diamond', o: 'odiamond', '<': 'open', '>': 'open', '()': 'ocircle' })

/** a class as a relation or a member names it: `Duck`, `List~int~`, `` `My Class` `` */
const bare = (name: string) => name.replace(/^`([^`]*)`/, '$1')
const classId = (name: string) => bare(name.replace(/:::[\w-]+$/, '')).replace(/~.*~$/, '')

// (in these, what may be left out takes the white space after it: a run of spaces is shared out one way only)
const CLASS_LINE = /^class\s+(`[^`]*`|[^\s\[\]{}~:<`"]+)(~[^{\[]*~)?\s*(?:\["([^"]*)"\]\s*)?(?::::[\w-]+\s*)?(?:<<([^<>]*)>>\s*)?(\{.*)?$/u
const RELATION = /^(`[^`]*`(?:~[^\s~`"]*~)?|[^\s"`]+?)\s*(?:"([^"]*)"\s*)?(<\||\*|o|<|\(\))?(--|\.\.)(\|>|\*|o|>|\(\))?\s*(?:"([^"]*)"\s*)?(`[^`]*`(?:~[^\s~`"]*~)?(?::::[\w-]+)?|[^\s":`]+(?::::[\w-]+)?)\s*(?::\s*(.*))?$/
const MEMBER_OF = /^(`[^`]*`|[^\s:`"]+)\s*:\s*(.+)$/

function classDiagram(body: string[], nums: number[], left: Undrawn, title?: string) {
  left.what = 'Mermaid class diagram'
  const b = new GraphBuilder('TB', 'rect')
  const info = new Map<string, ClassInfo>()
  const ns: string[] = []
  /** the lines that opened the namespaces, and the body, that are not closed yet */
  const opened: { line: number; l: string }[] = []
  let bodyAt = { line: 0, l: '' }
  const cls = (name: string) => {
    const id = classId(name)
    if (!info.has(id)) info.set(id, { attrs: [], methods: [], label: /~.*~/.test(name) ? generic(bare(name.replace(/:::[\w-]+$/, ''))) : undefined })
    b.node(id, {}, ns[ns.length - 1])
    return info.get(id)!
  }
  const member = (c: ClassInfo, raw: string) => {
    const t = generic(raw.trim())
    if (!t) return
    const st = /^<<(.+)>>$/.exec(t)
    if (st) c.stereo = st[1]
    else {
      // `$` says static, `*` abstract: at the end of the line, of a method also right after its brackets (others are
      // of a type or a name)
      const method = t.includes('(')
      const after = method ? t.lastIndexOf(')') + 1 : 0
      const at = after && /[$*]/.test(t[after] ?? '') ? after : /[$*]$/.test(t) ? t.length - 1 : -1
      const text = at < 0 ? t : (t.slice(0, at) + t.slice(at + 1)).trim()
      ;(method ? c.methods : c.attrs).push({ text, italic: t[at] === '*', underline: t[at] === '$' })
    }
  }
  let inBody: ClassInfo | null = null
  let notes = 0
  for (const { l, line } of statements(body, nums, left)) {
    if (inBody) {
      if (l === '}') inBody = null
      else member(inBody, l)
      continue
    }
    let m: RegExpExecArray | null
    if ((m = /^direction\s+(\w+)$/.exec(l))) {
      b.g.dir = DIRS[m[1].toUpperCase()] ?? 'TB'
      continue
    }
    if ((m = /^namespace\s+([^\s\[{]+)\s*(?:\["([^"]*)"\]\s*)?(?::::[\w-]+\s*)?\{\s*(\})?$/.exec(l))) {
      b.cluster(m[1], m[2] ?? m[1], ns[ns.length - 1])
      if (!m[3]) {
        ns.push(m[1])
        opened.push({ line, l })
      }
      continue
    }
    if (l === '}' && ns.length) {
      ns.pop()
      opened.pop()
      continue
    }
    if ((m = CLASS_LINE.exec(l))) {
      const c = cls(m[1] + (m[2] ?? ''))
      if (m[3]) c.label = m[3]
      if (m[4]) c.stereo = m[4]
      if (m[5]) {
        // `{ +quack() }` on the line, or a body the lines after it fill
        const whole = m[5].endsWith('}')
        member(c, m[5].slice(1, whole ? -1 : undefined))
        if (!whole) {
          inBody = c
          bodyAt = { line, l }
        }
      }
      continue
    }
    if ((m = /^<<([^<>]+)>>\s*(`[^`]*`|\S+)$/.exec(l))) {
      cls(m[2]).stereo = m[1]
      continue
    }
    if ((m = /^note\s+(?:for\s+(`[^`]*`|\S+)\s+)?"(.*)"$/s.exec(l))) {
      const id = `__note${notes++}`
      b.node(id, { label: mText(m[2]), shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } })
      if (m[1]) b.edge({ from: id, to: classId(m[1]), line: 'dashed', head: 'none' })
      continue
    }
    // styles and links of classes: not drawn (a class of such a name is followed by its arrow or its `:`)
    if (/^(?:classDef|cssClass|click|callback|link|style)\s+(?![-.<*|:(]|o[-.])/.test(l)) continue
    if ((m = RELATION.exec(l))) {
      const [, a, la, ma, kind, mb, lb, z, label] = m
      cls(a)
      cls(z)
      b.edge({
        from: classId(a),
        to: classId(z),
        tail: ma ? MARK[ma] : 'none',
        head: mb ? MARK[mb] : 'none',
        line: kind === '..' ? 'dashed' : 'solid',
        label: label ? mText(label) : undefined,
        tailLabel: la || undefined,
        headLabel: lb || undefined,
      })
      continue
    }
    if ((m = MEMBER_OF.exec(l))) {
      member(cls(m[1]), m[2])
      continue
    }
    left.add(line, l)
  }
  for (const x of inBody ? [...opened, bodyAt] : opened) left.unclosed(x.line, x.l)
  for (const n of b.g.nodes) {
    const c = info.get(n.id)
    if (!c) continue
    const header: string[][] = []
    if (c.stereo) header.push([`«${c.stereo}»`])
    header.push([c.label ?? n.id])
    const sections: Section[] = [{ rows: header, bold: true, center: true }]
    if (c.attrs.length || c.methods.length) sections.push(memberSection(c.attrs), memberSection(c.methods))
    n.sections = sections
  }
  b.g.title = title
  return b.g
}

// ---------------------------------------------------------------- state diagram

function stateDiagram(body: string[], nums: number[], left: Undrawn, title?: string) {
  left.what = 'Mermaid state diagram'
  const b = new GraphBuilder('TB', 'round')
  const scope: string[] = []
  /** the lines that opened the composite states in `scope` */
  const opened: { line: number; l: string }[] = []
  /** the line that began the note being read */
  let noteAt = { line: 0, l: '' }
  let at0 = { line: 0, l: '' }
  const desc = new Map<string, string[]>()
  const defs = new Map<string, NodeStyle>()
  const classes = new Map<string, string[]>()
  const styles = new Map<string, NodeStyle>()
  let notes = 0
  let noteLines: string[] | null = null
  let noteFor: string | undefined
  let declared: string | undefined
  /** what a new state is in */
  const cur = () => b.inside(scope[scope.length - 1])
  const state = (raw: string, asTarget: boolean): string => {
    let id = raw.trim()
    const cls = /:::([\w-]+)$/.exec(id)
    if (cls) {
      id = id.slice(0, cls.index).trim()
      classes.set(id, [...(classes.get(id) ?? []), cls[1]])
    }
    if (id === '[*]') {
      const sid = `${cur() ?? ''}__${asTarget ? 'end' : 'start'}`
      b.node(sid, { label: '', shape: asTarget ? 'end' : 'start' }, cur())
      return sid
    }
    if (!b.isCluster(id)) b.node(id, {}, cur())
    return id
  }
  const composite = (id: string, label: string) => {
    b.cluster(id, label, cur())
    scope.push(id)
    opened.push(at0)
  }
  const region = () => {
    const c = scope[scope.length - 1]
    // (outside a composite state there is nothing to part)
    if (c !== undefined) b.part(c)
    else left.add(at0.line, at0.l)
  }
  const note = (text: string, of: string | undefined, id = `__note${notes++}`) => {
    b.node(id, { label: text, shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } }, cur())
    if (of !== undefined) b.edge({ from: of, to: id, line: 'dashed', head: 'none' })
  }
  // (the text of a note keeps what looks like a comment or an end of a statement)
  // (by their line: searching the statements again for each line took the square of a long text)
  const keyed = keyword(['state', 'note', 'direction', 'classDef', 'class', 'style', 'hide', 'scale', 'click'])
  const read = new Map(statements(body, nums, left).map((x) => [x.line, x.l.includes('-->') ? x.l : keyed(x.l)]))
  for (let k = 0; k < body.length; k++) {
    if (noteLines) {
      const t = body[k].trim()
      if (/^end\s*note$/i.test(t)) {
        note(noteLines.join('\n'), noteFor)
        noteLines = null
      } else noteLines.push(t)
      continue
    }
    const line = nums[k]
    const l = read.get(line)
    if (l === undefined) continue
    at0 = { line, l }
    let m: RegExpExecArray | null
    // (`#` begins a comment)
    if (l.startsWith('#')) continue
    if (l === '--') {
      region()
      continue
    }
    if (l === '{' && declared !== undefined) {
      composite(declared, b.named(declared) ?? declared)
      declared = undefined
      continue
    }
    declared = undefined
    if ((m = /^direction\s+(\w+)$/.exec(l))) {
      // (the direction of one composite state is not drawn)
      if (!scope.length) b.g.dir = DIRS[m[1].toUpperCase()] ?? 'TB'
      continue
    }
    // what only tunes mermaid's own drawing
    if (/^hide empty description$|^scale\s+\d+\s+width$|^click\s/i.test(l)) continue
    if ((m = /^state\s+(?:"([^"]*)"\s+as\s+)?([^\s{}"<:\[]+)\s*(?:(?:<<|\[\[)(fork|join|choice)(?:>>|\]\])\s*)?(?::::([\w-]+)\s*)?(?:(\{)\s*)?(\})?$/.exec(l))) {
      const [, label, id, kind, cls, open, shut] = m
      if (cls) classes.set(id, [...(classes.get(id) ?? []), cls])
      if (open) {
        composite(id, label ? mText(label) : (b.named(id) ?? id))
        if (shut) {
          scope.pop()
          opened.pop()
        }
        continue
      }
      if (b.isCluster(id)) {
        // (named after what is in it was told)
        if (label) b.cluster(id, mText(label))
      } else b.node(id, kind === 'fork' || kind === 'join' ? { shape: 'bar', label: '' } : kind === 'choice' ? { shape: 'diamond', label: '' } : label ? { label: mText(label) } : {}, cur())
      declared = id
      continue
    }
    // `state A : text`, as `A : text`
    if ((m = /^state\s+([^\s{}"<:\[]+)\s*:(?!:)\s*(.+)$/.exec(l))) {
      const id = state(m[1], false)
      desc.set(id, [...(desc.get(id) ?? []), mText(m[2])])
      continue
    }
    // `state "Long name" { … }`: the name is the id too
    if ((m = /^state\s+"([^"]+)"\s*(\{)?$/.exec(l))) {
      if (m[2]) composite(m[1], mText(m[1]))
      else state(m[1], false)
      continue
    }
    if (l === '}') {
      // (one too many: named, as it closes nothing)
      if (scope.pop() === undefined) left.add(line, l)
      opened.pop()
      continue
    }
    if ((m = /^note\s+(left of|right of|over)\s+([^\s:]+)\s*(?::\s*(.*))?$/i.exec(l))) {
      const of = state(m[2], false)
      if (m[3] !== undefined) note(mText(m[3]), of)
      else {
        noteLines = []
        noteFor = of
        noteAt = { line, l }
      }
      continue
    }
    // a note on its own: `note "text" as N`
    if ((m = /^note\s+"([^"]*)"\s+as\s+(\S+)$/i.exec(l))) {
      note(mText(m[1]), undefined, m[2])
      continue
    }
    if ((m = /^classDef\s+([\w,-]+)\s+(.+)$/.exec(l))) {
      for (const name of m[1].split(',')) defs.set(name, merge(defs.get(name), cssStyle(m[2])))
      continue
    }
    if ((m = /^style\s+([^\s]+)\s+(.+)$/.exec(l))) {
      for (const id of m[1].split(',')) styles.set(id, cssStyle(m[2]))
      continue
    }
    const arrow = l.indexOf('-->')
    // (a `:` before the arrow, but for `:::`, begins a description that holds it)
    if (arrow > 0 && !/(?<!:):(?!:)/.test(l.slice(0, arrow))) {
      const rest = l.slice(arrow + 3)
      const colon = /(?<!:):(?!:)/.exec(rest)
      const to = (colon ? rest.slice(0, colon.index) : rest).trim()
      if (to) {
        const a = state(l.slice(0, arrow), false)
        const z = state(to, true)
        const label = colon ? rest.slice(colon.index + 1).trim() : ''
        b.edge({ from: a, to: z, head: 'arrow', label: label ? mText(label) : undefined })
        continue
      }
    }
    if ((m = /^([^\s:]+(?::::[\w-]+)?)\s*:(?!:)\s*(.+)$/.exec(l))) {
      const id = state(m[1], false)
      desc.set(id, [...(desc.get(id) ?? []), mText(m[2])])
      continue
    }
    if ((m = /^class\s+([^\s,]+(?:\s*,\s*[^\s,]+)*)\s+([\w-]+)$/.exec(l))) {
      for (const id of m[1].split(',')) classes.set(id.trim(), [...(classes.get(id.trim()) ?? []), m[2]])
      continue
    }
    if (/^(?:\[\*\]|[^\s:{}"<>\[\]]+)(?::::[\w-]+)?$/.test(l)) {
      state(l, false)
      continue
    }
    left.add(line, l)
  }
  // (the lines of a note that no `end note` closes are in no drawing)
  for (const x of noteLines ? [...opened, noteAt] : opened) left.unclosed(x.line, x.l)
  // a composite state with nothing in it is a state (the innermost first; an empty region of one stays a region)
  for (const c of [...b.g.clusters].reverse()) if (!c.id.includes('\u0000')) b.dissolve(c.id, 'round')
  const styled = (id: string, old: NodeStyle | undefined) => {
    let out = old
    for (const c of classes.get(id) ?? []) out = merge(out, defs.get(c) ?? {})
    const own = styles.get(id)
    return own ? merge(out, own) : out
  }
  for (const n of b.g.nodes) {
    const d = desc.get(n.id)
    if (d && n.shape === 'round') n.sections = [{ rows: [[n.label]], bold: true, center: true }, { rows: d.map((x) => [x]) }]
    n.style = styled(n.id, n.style)
  }
  for (const c of b.g.clusters) {
    // (a composite state described: the description is its title, or stands under the name it was given)
    const d = desc.get(c.id)
    if (d) c.label = [...(b.named(c.id) ? [c.label] : []), ...d].join('\n')
    c.style = styled(c.id, c.style)
  }
  b.g.title = title
  return b.g
}

// ---------------------------------------------------------------- ER diagram

const CARD: Record<string, Head> = dict({ '|o': 'zero-one', 'o|': 'zero-one', '||': 'one', '}o': 'zero-many', 'o{': 'zero-many', '}|': 'one-many', '|{': 'one-many' })
const CARD_WORDS: Record<string, Head> = dict({
  'one or zero': 'zero-one', 'zero or one': 'zero-one', 'one or more': 'one-many', 'one or many': 'one-many', 'many(1)': 'one-many', '1+': 'one-many',
  'zero or more': 'zero-many', 'zero or many': 'zero-many', 'many(0)': 'zero-many', '0+': 'zero-many', 'only one': 'one', '1': 'one',
})

/**
 * An entity where a relation or a block names it: `"Order Item"`, `LINE-ITEM`, `p[Person]`, `PERSON:::big`. A bare
 * name holds no `--` or `..`, which are the relation's (`A||--o{B` needs no space).
 */
const ENTITY = String.raw`(?:"[^"]*"|(?:[\p{L}\p{M}\p{N}_*]|-(?!-)|\.(?![.\-]))+)(?:\[[^\]]*\])?(?::::[\w,-]+)?`

function erDiagram(body: string[], nums: number[], left: Undrawn, title?: string) {
  left.what = 'Mermaid ER diagram'
  /** the lines that opened the subgraphs, and the entity, that are not closed yet */
  const opened: { line: number; l: string }[] = []
  let entityAt = { line: 0, l: '' }
  const b = new GraphBuilder('TB', 'rect')
  const attrs = new Map<string, string[][]>()
  const labels = new Map<string, string>()
  const groups: string[] = []
  let inEntity: string | null = null
  const entity = (raw: string) => {
    let t = raw.trim().replace(/:::[\w,-]+$/, '')
    const alias = /\[\s*"?([^"\]]*)"?\s*\]$/.exec(t)
    if (alias) t = t.slice(0, alias.index).trim()
    const id = t.replace(/^"(.*)"$/, '$1')
    // (a subgraph, which relations may name)
    if (b.isCluster(id)) return id
    if (alias?.[1]) labels.set(id, alias[1])
    b.node(id, {}, groups[groups.length - 1])
    if (!attrs.has(id)) attrs.set(id, [])
    return id
  }
  const words = Object.keys(CARD_WORDS)
    .concat('many', 'one')
    .sort((x, y) => y.length - x.length)
    .map((w) => w.replace(/[()+]/g, '\\$&'))
    .join('|')
  const card = (w: string): Head => CARD_WORDS[w.toLowerCase()] ?? (w.toLowerCase() === 'many' ? 'zero-many' : 'one')
  const symRe = new RegExp(String.raw`^(${ENTITY})\s*(\|o|o\||\|\||\}o|o\{|\}\||\|\{)(--|\.\.|\.-|-\.)(\|o|o\||\|\||\}o|o\{|\}\||\|\{)\s*(${ENTITY})\s*(?::\s*(.*))?$`, 'u')
  const wordRe = new RegExp(String.raw`^(${ENTITY})\s+(${words})\s+(to|optionally to)\s+(${words})\s+(${ENTITY})\s*(?::\s*(.*))?$`, 'iu')
  const alone = new RegExp(`^${ENTITY}$`, 'u')
  /** an attribute: type, name, keys, comment */
  const attribute = (l: string): boolean => {
    // (the spaces after a key are read with the comma or with what follows, never either way: `PK  PK  PK … x`
    // was tried in every split of its spaces)
    const m = /^(\S+)\s+(\S+)((?:(?:\s+|(?<=,))(?:PK|FK|UK)(?:\s*,)?)*)\s*(?:"(.*)")?$/.exec(l)
    if (m) attrs.get(inEntity!)!.push([generic(m[1]), m[2], m[3].replace(/\s*,\s*/g, ', ').replace(/\s+/g, ' ').trim(), m[4] ?? ''])
    return !!m
  }
  const keyed = keyword(['direction', 'subgraph', 'end'])
  for (const { l: written, line } of statements(body, nums, left)) {
    let m: RegExpExecArray | null
    // (`End` is an entity where no subgraph is open)
    const l = inEntity !== null || (!groups.length && /^end$/i.test(written)) ? written : keyed(written)
    if (inEntity !== null) {
      if (l === '}') inEntity = null
      else if (!attribute(l)) left.add(line, l)
      continue
    }
    if ((m = /^direction\s+(\w+)$/.exec(l))) {
      // (the direction of one subgraph is not drawn)
      if (!groups.length) b.g.dir = DIRS[m[1].toUpperCase()] ?? 'TB'
      continue
    }
    // colors and classes of entities: not drawn
    if (/^(?:style|classDef|class)\s+[\w,-]+\s+[^\s|{}]/.test(l) && !wordRe.test(l)) continue
    if (/^click\s/.test(l)) continue
    if ((m = /^subgraph\s+(?:"([^"]*)"|([^\s\[]+))\s*(?:\[\s*"?([^"\]]*)"?\s*\])?$/.exec(l))) {
      const id = m[1] ?? m[2]
      b.cluster(id, mText(m[3] ?? id), groups[groups.length - 1])
      groups.push(id)
      opened.push({ line, l })
      continue
    }
    if (l === 'end' && groups.length) {
      groups.pop()
      opened.pop()
      continue
    }
    if ((m = symRe.exec(l))) {
      const a = entity(m[1])
      const z = entity(m[5])
      b.edge({ from: a, to: z, tail: CARD[m[2]], head: CARD[m[4]], line: m[3] === '--' ? 'solid' : 'dashed', label: (m[6] && mText(m[6])) || undefined })
      continue
    }
    if ((m = wordRe.exec(l))) {
      const a = entity(m[1])
      const z = entity(m[5])
      b.edge({ from: a, to: z, tail: card(m[2]), head: card(m[4]), line: m[3].toLowerCase() === 'to' ? 'solid' : 'dashed', label: (m[6] && mText(m[6])) || undefined })
      continue
    }
    // `CAR {`, its attributes on lines of their own, or all on this one
    const open = l.indexOf('{')
    if (open > 0 && alone.test(l.slice(0, open).trim())) {
      inEntity = entity(l.slice(0, open))
      entityAt = { line, l }
      const rest = l.slice(open + 1).trim()
      const whole = rest.endsWith('}')
      const one = (whole ? rest.slice(0, -1) : rest).trim()
      if (one && !attribute(one)) left.add(line, l)
      if (whole) inEntity = null
      continue
    }
    if (alone.test(l)) {
      entity(l)
      continue
    }
    left.add(line, l)
  }
  for (const x of inEntity !== null ? [...opened, entityAt] : opened) left.unclosed(x.line, x.l)
  for (const n of b.g.nodes) {
    const rows = attrs.get(n.id) ?? []
    const shown = rows.map((r) => r.filter((c, k) => k < 2 || c))
    n.sections = [{ rows: [[labels.get(n.id) ?? n.id]], bold: true, center: true }]
    if (rows.length) n.sections.push({ rows: shown })
  }
  b.g.title = title
  return b.g
}

// ---------------------------------------------------------------- pie

function pie(head: string, body: string[], nums: number[], left: Undrawn, title?: string) {
  left.what = 'Mermaid pie chart'
  let showData = /\bshowData\b/.test(head)
  let t = /\btitle\s+(.+)$/.exec(head)?.[1] ?? title
  const slices: { label: string; value: number }[] = []
  for (const { l, line } of statements(body, nums, left)) {
    let m: RegExpExecArray | null
    if ((m = /^title\s+(.+)$/.exec(l))) t = m[1]
    else if (l === 'showData') showData = true
    else if ((m = /^(["'])((?:(?!\1).)*)\1\s*:\s*([-\d.eE+]+)$/.exec(l))) slices.push({ label: mText(m[2]), value: Number(m[3]) })
    else left.add(line, l)
  }
  return { title: t ? mText(t) : undefined, showData, slices }
}

// ---------------------------------------------------------------- gantt

const UNIT: Record<string, number> = dict({ ms: 1, s: 1e3, m: 60e3, h: 3600e3, d: 864e5, w: 7 * 864e5, M: 30 * 864e5, y: 365 * 864e5 })

/** `n` units after `at`: whole months and years by the calendar, the 31st to the last day of a shorter month */
function later(at: number, n: number, unit: string): number {
  if (!/[My]/.test(unit) || !Number.isInteger(n)) return at + n * UNIT[unit]
  const d = new Date(at)
  const day = d.getUTCDate()
  d.setUTCMonth(d.getUTCMonth() + n * (unit === 'y' ? 12 : 1), 1)
  const last = new Date(d)
  last.setUTCMonth(d.getUTCMonth() + 1, 0)
  return d.setUTCDate(Math.min(day, last.getUTCDate()))
}

const MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december']
/** the month a word names, from 0, whole or by three letters (`Sept` too); -1: none */
const monthOf = (w: string): number => (/^(?:[a-z]{3}|sept|[a-z]{4,})$/.test(w) ? MONTHS.findIndex((m) => m === w || m.slice(0, 3) === w || (w === 'sept' && m === 'september')) : -1)
/** the zones of America that have a name in a date, in hours from UTC in winter */
const ZONES: Record<string, number> = dict({ e: -5, c: -6, m: -7, p: -8 })

/**
 * A date in another form than the chart's, which mermaid leaves to the browser: `2024-01-05 10:00`, `5 Jan 2024`,
 * `1/5/2024`. It is read as Chrome reads it, but here and not by the browser: Safari takes no `Jan 5` and no
 * `05.01.2024`, and the picture is to be the same in every copy of a document. One that names no time zone is UTC like
 * all the others, one without a year (`Jan 5`) is in 2001; a word with a number is none (Chrome takes `a1` for January).
 */
function otherDate(s: string): number | undefined {
  // (one space for many: a search for the time from each of them took seconds)
  let rest = s.toLowerCase().replace(/\s+/g, ' ').replace(/ ?\([^()]*\)$/, '')
  let off = 0
  const zone = /(?:(?<=\d)\s*z|(?<=[\d\s])(?:utc|gmt)(?:([+-])(\d{1,2}):?(\d{2})?)?|(?<=[\d\s])([ecmp])([sd])t|(?<=:\d{2}(?:\.\d+)?)\s*([+-])(\d{2}):?(\d{2}))$/.exec(rest)
  if (zone) {
    const sign = zone[1] ?? zone[6]
    off = zone[4] ? ZONES[zone[4]] * 60 + (zone[5] === 'd' ? 60 : 0) : (sign === '-' ? -1 : 1) * (Number(zone[2] ?? zone[7] ?? 0) * 60 + Number(zone[3] ?? zone[8] ?? 0))
    rest = rest.slice(0, zone.index).trimEnd()
  }
  let [h, mi, sec, ms] = [0, 0, 0, 0]
  const time = /(?:(?<=\d)t|[\s,]+)(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3})\d*)?)?(?:\s*([ap])m)?$/.exec(rest)
  if (time) {
    ;[h, mi, sec, ms] = [Number(time[1]), Number(time[2]), Number(time[3] ?? 0), Number((time[4] ?? '').padEnd(3, '0'))]
    if (time[5]) {
      if (h < 1 || h > 12) return undefined
      h = (h % 12) + (time[5] === 'p' ? 12 : 0)
    }
    if (h > 24 || mi > 59 || sec > 59) return undefined
    rest = rest.slice(0, time.index)
  }
  rest = rest.replace(/^(?:sun|mon|tue|wed|thu|fri|sat)[a-z]*[\s,.]+/, '')
  let m: RegExpExecArray | null
  let [y, mo, d] = [2001, 0, 1]
  if ((m = /^(\d{4})(?:[-/.](\d{1,2})(?:[-/.](\d{1,2}))?)?$/.exec(rest))) [y, mo, d] = [Number(m[1]), Number(m[2] ?? 1) - 1, Number(m[3] ?? 1)]
  else if ((m = /^(\d{1,2})[-/.](\d{1,2})(?:[-/.](\d{4}|\d{2}))?$/.exec(rest))) [mo, d, y] = [Number(m[1]) - 1, Number(m[2]), year(m[3])]
  else {
    // a month by its name, a day and a year, or one of the two
    const words = rest.split(/[\s,./'-]+/).filter(Boolean)
    const at = words.findIndex((w) => monthOf(w) >= 0)
    const numbers = words.filter((_, k) => k !== at)
    if (at < 0 || !numbers.length || numbers.length > 2 || !numbers.every((w) => /^(?:\d{1,2}|\d{4})$/.test(w))) return undefined
    mo = monthOf(words[at])
    if (numbers[0].length === 4) numbers.reverse()
    const [one, two] = numbers
    if (one.length === 4) y = Number(one)
    else [d, y] = [Number(one), year(two)]
  }
  if (mo < 0 || mo > 11 || d < 1 || d > 31) return undefined
  return utc(y, mo, d, h, mi, sec, ms) - off * 60e3
}

/** `Date.UTC`, which takes the years 0 to 99 for those of 1900, with the year as it is given */
const utc = (y: number, mo: number, d: number, ...time: number[]): number => new Date(0).setUTCFullYear(y, mo, d) + Date.UTC(1970, 0, 1, ...time)

/** the year two or four digits stand for: 49 is 2049, 50 is 1950 */
const year = (s: string | undefined): number => (s === undefined ? 2001 : s.length > 2 ? Number(s) : Number(s) + (Number(s) < 50 ? 2000 : 1900))

const MONTH_NAME = `(${MONTHS.map((m) => `${m.slice(0, 3)}(?:${m.slice(3)})?`).join('|')}|sept)`
const DAY_NAME = '((?:sun|mon|tue(?:s)?|wed(?:nes)?|thu(?:rs)?|fri|sat(?:ur)?)(?:day)?)'
/** the tokens a form of a date may have: each is there once at most in a real one, and a pattern of hundreds takes for ever */
const MAX_TOKENS = 12
/** what a token of `dateFormat` stands for in a date; one that is not here is a letter like any other */
const TOKENS: Record<string, string> = dict({
  ...{ YYYY: '(\\d{4})', YY: '(\\d{2})', Q: '([1-4])', MMMM: MONTH_NAME, MMM: MONTH_NAME, MM: '(\\d{2})', M: '(\\d{1,2})' },
  ...{ DDDD: '(\\d{3})', DDD: '(\\d{1,3})', DD: '(\\d{2})', Do: '(\\d{1,2})(?:st|nd|rd|th)', D: '(\\d{1,2})', dddd: DAY_NAME, ddd: DAY_NAME },
  ...{ HH: '(\\d{2})', H: '(\\d{1,2})', hh: '(\\d{1,2})', h: '(\\d{1,2})', A: '([ap]m)', a: '([ap]m)', mm: '(\\d{2})', m: '(\\d{1,2})' },
  ...{ ss: '(\\d{2})', s: '(\\d{1,2})', SSS: '(\\d{3})', SS: '(\\d{2})', S: '(\\d)' },
})

/** a date in `fmt` (the tokens of mermaid's `dateFormat` but the offset `Z`, which `otherDate` reads; what stands in `[ ]` is no token), UTC */
export function parseDate(s: string, fmt: string): number | undefined {
  s = s.trim()
  if (/^x$/i.test(fmt)) return /^-?\d+(\.\d+)?$/.test(s) ? Number(s) * (fmt === 'X' ? 1000 : 1) : undefined
  const order: string[] = []
  const re = fmt.replace(/\[([^\]]*)\]|YYYY|YY|Q|M{1,4}|Do|D{1,4}|d{3,4}|HH?|hh?|A|a|mm?|ss?|S{1,3}|[.*+?^${}()|[\]\\]/g, (t, literal?: string) => {
    if (literal !== undefined) return literal.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    if (!TOKENS[t]) return '\\' + t
    order.push(t)
    return TOKENS[t]
  })
  const m = order.length > MAX_TOKENS ? null : new RegExp(`^${re}$`, 'i').exec(s)
  if (!m) return otherDate(s)
  // (the value of each token by its first letter: a day of the year is one of January that goes on)
  const v: Record<string, number> = {}
  let pm: boolean | undefined
  order.forEach((t, k) => {
    const w = m[k + 1].toLowerCase()
    if (/^a$/i.test(t)) pm = w === 'pm'
    else if (/^MMM/.test(t)) v.M = monthOf(w) + 1
    else if (t[0] === 'S') v.S = Number(w.padEnd(3, '0'))
    else v[t[0]] = Number(w)
  })
  if (pm !== undefined && (v.h < 1 || v.h > 12)) return otherDate(s)
  // (without AM or PM an hour is the one written, also by `hh`; with it also one by `HH` is of the half of the day it says)
  let hour = v.h ?? v.H ?? 0
  if (pm && hour < 12) hour += 12
  else if (pm === false && hour === 12) hour = 0
  // (a month by its name without a year is in 2001, in the chart's form as in another)
  const year = v.Y !== undefined ? (order.includes('YY') ? 2000 + v.Y : v.Y) : order.some((t) => /^MMM/.test(t)) ? 2001 : 1970
  const month = v.M !== undefined ? v.M - 1 : v.Q !== undefined ? 3 * v.Q - 3 : 0
  return utc(year, month, v.D ?? 1, hour, v.m ?? 0, v.s ?? 0, v.S ?? 0)
}

/** the days of the week as `excludes` names them, from Sunday (as `getUTCDay` counts) */
const WEEKDAYS = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday']
/** the days all the tasks of a chart may step over, one by one, for `excludes` */
const MAX_EXCLUDED = 500_000

/** the tasks `after a b` or `until a b` names */
const ids = (s: string | undefined, word: string): string[] => (s?.startsWith(word) && /^\s/.test(s.slice(word.length)) ? [...new Set(s.slice(word.length).trim().split(/\s+/))] : [])

/** what must be known first: a time of a task, and the id by which it is named (`after a`, `until b`) when it is */
type Wait = { on: number; id?: string }

/** the steps that may be walked round circles of tasks: one of a hundred tasks takes some hundreds */
const MAX_CIRCLED = 2_000_000

/**
 * Calls `known` for each of `waits`, those it waits for before it. Where they wait for one another in a circle, `cut`
 * takes out one that names a task, the first of them in the text. (Walked without calls in calls: a chart may be one
 * chain of thousands of tasks.)
 */
function inOrder(waits: Wait[][], known: (n: number) => void, cut: (n: number, w: Wait) => void) {
  const done = new Set<number>()
  let steps = 0
  waits.forEach((_, first) => {
    const path = [first]
    const at = new Map([[first, 0]])
    while (path.length) {
      const n = path[path.length - 1]
      const next = done.has(n) ? undefined : waits[n].find((w) => !done.has(w.on))
      if (!next) {
        if (!done.has(n)) known(n)
        done.add(n)
        at.delete(path.pop()!)
      } else if (at.has(next.on)) {
        const circle = path.slice(at.get(next.on)).map((x) => ({ x, w: waits[x].find((w) => !done.has(w.on))! }))
        if ((steps += path.length) > MAX_CIRCLED) throw new DiagramError('The Gantt chart is too large to draw (too many tasks that wait for one another)')
        const named = circle.filter(({ w }) => w.id !== undefined).reduce((a, b) => (b.x < a.x ? b : a))
        cut(named.x, named.w)
        while (path[path.length - 1] !== named.x) at.delete(path.pop()!)
      } else {
        at.set(next.on, path.length)
        path.push(next.on)
      }
    }
  })
}

/** the first Monday a Date counts from */
const MONDAY = Date.UTC(1970, 0, 5)

function gantt(body: string[], nums: number[], left: Undrawn, title?: string) {
  left.what = 'Mermaid Gantt chart'
  let fmt = 'YYYY-MM-DD'
  let t = title
  const sections: { name: string; tasks: GanttTask[] }[] = []
  const read: { task: GanttTask; data: string; line: number }[] = []
  // `excludes` / `includes`: days of the week, `weekends`, dates
  const excluded = new Set<string>()
  const included = new Set<string>()
  let weekend = 6
  let inclusive = false
  const off = (at: number) => {
    const day = new Date(at).getUTCDay()
    const date = Math.floor(at / 864e5)
    if (included.has(`d${date}`)) return false
    return excluded.has(WEEKDAYS[day]) || excluded.has(`d${date}`) || (excluded.has('weekends') && (day === weekend % 7 || day === (weekend + 1) % 7))
  }
  let stepped = 0
  /**
   * Where a duration from `start` to `end` ends when the days left out do not count, as mermaid reckons it: each such
   * day in it adds a day. `shown` is where its bar stops, before the days left out that follow it.
   */
  const skip = (start: number, end: number): { end: number; shown: number } => {
    let shown = end
    let out = false
    for (let at = start + 864e5; at <= end; at += 864e5) {
      if (++stepped > MAX_EXCLUDED) throw new DiagramError('The Gantt chart is too large to draw (too many excluded days)')
      if (!out) shown = end
      out = off(at)
      if (out) end += 864e5
    }
    // (the bar stays where it was when days left out moved the end over to the next day that counts)
    return { end, shown }
  }
  const days = (list: string, into: Set<string>) => {
    for (const w of list.toLowerCase().split(/[\s,]+/)) {
      const date = /^\d/.test(w) ? parseDate(w, fmt.toLowerCase() === 'yyyy-mm-dd' ? 'YYYY-MM-DD' : fmt) : undefined
      if (date !== undefined) into.add(`d${Math.floor(date / 864e5)}`)
      else if (w) into.add(w)
    }
  }
  const keyed = keyword(['dateFormat', 'title', 'excludes', 'includes', 'weekend', 'inclusiveEndDates', 'section'])
  for (const { l: written, line } of statements(body, nums, left)) {
    let m: RegExpExecArray | null
    // (with a colon, a line written in another case stays the task it was drawn as)
    const l = written.includes(':') ? written : keyed(written)
    if ((m = /^dateFormat\s+(.+)$/.exec(l))) fmt = m[1].trim()
    else if ((m = /^title\s+(.+)$/.exec(l))) t = m[1]
    else if ((m = /^(excludes|includes)\s+(.+)$/.exec(l))) days(m[2], m[1] === 'excludes' ? excluded : included)
    else if ((m = /^weekend\s+(friday|saturday)$/.exec(l))) weekend = m[1] === 'friday' ? 5 : 6
    else if (l === 'inclusiveEndDates') inclusive = true
    // how mermaid draws its axis and its today line, and what answers a click: keywords to mermaid before the text of
    // a task is looked for, whatever they hold (`todayMarker stroke-width:5px,…` is no task)
    else if (/^(?:(?:axisFormat|tickInterval|todayMarker|displayMode)(?:\s|$)|weekday\s+\w+day$|topAxis$|click\s+\S+\s+(?:href|call)\s)/i.test(l)) continue
    else if ((m = /^section\s+(.*)$/.exec(l))) sections.push({ name: mText(m[1]), tasks: [] })
    else if ((m = /^([^:]+?)\s*:\s*(.+)$/.exec(l))) {
      const name = mText(m[1])
      const task: GanttTask = { name, start: 0, end: 0 }
      if (!sections.length) sections.push({ name: '', tasks: [] })
      sections[sections.length - 1].tasks.push(task)
      read.push({ task, data: m[2], line })
    } else left.add(line, written)
  }
  if (read.length > MAX_TASKS) throw new DiagramError(`The Gantt chart is too large to draw (${read.length} tasks)`)
  // what each task says, once all are read: it may name one that is written below it
  const plans = read.map(({ task, data, line }) => {
    const parts = data.split(',').map((x) => x.trim()).filter(Boolean)
    let vert = false
    while (parts.length && /^(done|active|crit|milestone|vert)$/.test(parts[0])) {
      const tag = parts.shift() as 'done' | 'active' | 'crit' | 'milestone' | 'vert'
      // (a `vert` marker is drawn as a milestone)
      task[tag === 'vert' ? 'milestone' : tag] = true
      vert ||= tag === 'vert'
    }
    let id = parts.length >= 3 ? parts.shift() : undefined
    let [start, end]: (string | undefined)[] = parts.length >= 2 ? parts : [undefined, parts[0]]
    // "id, duration": an id is a word that is not a duration, a date or a dependency
    if (start && id === undefined && !/^\d|\s/.test(start) && parseDate(start, fmt) === undefined) [id, start] = [start, undefined]
    const until = ids(end, 'until')
    const dur = end === undefined ? null : /^([\d.]+)\s*(ms|s|m|h|d|w|M|y)$/.exec(end)
    const day = end === undefined || dur || until.length ? undefined : parseDate(end, fmt)
    const date = start === undefined ? undefined : parseDate(start, fmt)
    const after = ids(start, 'after')
    // (where one of them says nothing, the task stands without it)
    if (start && date === undefined && !after.length) left.add(line, start)
    if (end && !dur && !until.length && day === undefined) left.add(line, end)
    return { task, line, vert, id, end, dur, day, date, after, until }
  })
  // The day of a task that says none and has none before it. In mermaid it is today; the picture is part of a document,
  // which is to be the same tomorrow and in every copy, so it is the first day the chart names. One that names no date
  // begins on a Monday (`excludes weekends`), and its axis counts from there. (With times of day, seconds or milliseconds
  // there is one day only, the first.)
  const dated = /[YMD]/.test(fmt)
  const dates = plans.flatMap(({ date, day }) => [date, day]).filter((x) => x !== undefined)
  const fromStart = dated && !dates.length
  const first = fromStart ? MONDAY : dated ? Math.floor(dates.reduce((a, b) => Math.min(a, b), Infinity) / 864e5) * 864e5 : 0
  // (of two tasks with one id the later, as in mermaid)
  const byId = new Map(plans.flatMap((p, k) => (p.id === undefined ? [] : [[p.id, k] as const])))
  // the start of task k is 2k, its end 2k + 1
  const waits: Wait[][] = []
  /** the start of a task that has no other: the end of the one before it */
  const follow = (k: number) => {
    if (k && plans[k].date === undefined && !waits[2 * k].length) waits[2 * k].push({ on: 2 * k - 1 })
  }
  plans.forEach((p, k) => {
    // (a task cannot wait for itself)
    const there = (x: string) => byId.has(x) && byId.get(x) !== k
    const named = (all: string[], word: string, at: 0 | 1): Wait[] => {
      const lost = all.filter((x) => !there(x))
      if (lost.length) left.add(p.line, `${word} ${lost.join(' ')}`)
      return all.filter(there).map((id) => ({ on: 2 * byId.get(id)! + at, id }))
    }
    waits.push(named(p.after, 'after', 1), [{ on: 2 * k }, ...named(p.until, 'until', 0)])
    follow(k)
  })
  const time = ({ on }: Wait) => (on % 2 ? plans[on >> 1].task.end : plans[on >> 1].task.start)
  const known = (n: number) => {
    const { task, date, end, dur, day, until, vert } = plans[n >> 1]
    if (n % 2 === 0) {
      // (the latest end of those it comes after)
      task.start = date ?? (waits[n].length ? waits[n].map(time).reduce((a, b) => Math.max(a, b)) : first)
      return
    }
    // (the earliest start of those it goes on until)
    if (until.length) task.end = waits[n].length > 1 ? waits[n].slice(1).map(time).reduce((a, b) => Math.min(a, b)) : task.start
    else if (dur) task.end = later(task.start, Number(dur[1]), dur[2])
    else if (day !== undefined) task.end = inclusive ? day + 864e5 : day
    else task.end = task.start + (task.milestone ? 0 : 864e5)
    // (a task that ends on a date written YYYY-MM-DD ends there; mermaid counts the days of any other)
    if (!/^\d{4}-\d{2}-\d{2}$/.test(end ?? '') && excluded.size && Math.abs(task.end) <= 8.64e15) Object.assign(task, skip(task.start, task.end))
    if (task.milestone) task.shown = vert ? task.start : task.end
  }
  inOrder(waits, known, (n, w) => {
    waits[n] = waits[n].filter((x) => x !== w)
    left.add(plans[n >> 1].line, `${n % 2 ? 'until' : 'after'} ${w.id}`)
    if (n % 2 === 0) follow(n >> 1)
  })
  // times of day only, or seconds counted from the beginning (those of a real date are 1970 only on its first day): the
  // axis names no date
  const counted = /^x$/i.test(fmt)
  const timesOnly = counted ? sections.every((s) => s.tasks.every((x) => x.start >= 0 && x.start < 864e5)) : !/[YMD]/.test(fmt)
  return { title: t ? mText(t) : undefined, sections, timesOnly, fromStart }
}

// ---------------------------------------------------------------- mindmap

/** the signs round a label: how it opens, how it closes, its shape */
const TREE_SIGNS: [string, string, TreeNode['shape']][] = [
  ['((', '))', 'circle'],
  ['))', '((', 'cloud'],
  [')', '(', 'cloud'],
  ['{{', '}}', 'hexagon'],
  ['[', ']', 'rect'],
  ['(', ')', 'round'],
]
/** an id, as it stands before the signs */
const TREE_ID = /^[\p{L}\p{N}_.-]*$/u
/** what may stand after them */
const TREE_TAIL = /^[ \t]*(?::::[\w \t-]+|%%.*)?$/

/**
 * The label in signs that begins on line `k`, and its last line. One in quotes goes on to the next quote, over as many
 * lines as it takes, and one without to the sign that closes it, as long as no other bracket comes first. Where the
 * sign is missing the lines are nodes of their own, and `open` says so.
 */
function signed(lines: string[], k: number): { label?: string; shape?: TreeNode['shape']; last: number; open?: boolean } {
  const line = lines[k].trim()
  const at = line.search(/[()[{]/)
  const signs = at < 0 ? undefined : TREE_SIGNS.find(([open]) => line.startsWith(open, at))
  if (!signs) return { last: k }
  const [open, close, shape] = signs
  const begin = at + open.length
  const named = TREE_ID.test(line.slice(0, at))
  const quoted = /^\s*"/.exec(line.slice(begin))
  /** the text from `begin` to the first of `stop`, and what is after it on its line */
  const upTo = (stop: RegExp, from: number) => {
    let text = line
    let last = k
    for (let look = from; ; ) {
      const n = text.slice(look).search(stop)
      if (n >= 0) return { text: text.slice(from, look + n), after: text.slice(look + n), last }
      if (++last >= lines.length) return undefined
      look = text.length
      text += '\n' + lines[last].trim()
    }
  }
  if (quoted) {
    const from = begin + quoted[0].length
    const m = upTo(/"/, from)
    // (the quote and its sign may stand on two lines)
    let after = m?.after.slice(1).trim()
    let last = m?.last ?? k
    if (after === '' && lines[last + 1]?.trim().startsWith(close)) after = lines[++last].trim()
    if (m && after!.startsWith(close) && TREE_TAIL.test(after!.slice(close.length))) return { label: `"${m.text}"`, shape, last }
  }
  // on one line, whatever brackets stand in it
  const one = line.replace(/:::[\w\s-]+$/, '').replace(/(?<=[\])}([])\s+%%.*$/, '').trimEnd()
  if (named && one.endsWith(close)) {
    const label = one.slice(begin, -close.length)
    // (`main()` is a text: brackets with nothing in them hold no label)
    return label.trim() || !at ? { label, shape, last: k } : { last: k }
  }
  // (a round bracket after a text of several words is one of the text: `Costs (see` … `below)`, `:(` … `:)`)
  const m = named || /^[[{]/.test(open) ? upTo(/[()[\]{}]/, begin) : undefined
  if (m && m.last > k && m.after.startsWith(close) && TREE_TAIL.test(m.after.slice(close.length))) return { label: m.text, shape, last: m.last }
  return { last: k, open: named && open[0] !== ')' && !line.includes(close, begin) }
}

function mindmap(body: string[], nums: number[], left: Undrawn): TreeNode {
  left.what = 'Mermaid mind map'
  const stack: { indent: number; n: TreeNode }[] = []
  let root: TreeNode | undefined
  for (let k = 0; k < body.length; k++) {
    const raw = body[k]
    if (!raw.trim()) continue
    const text = raw.trim().replace(/:::[\w\s-]+$/, '').trim()
    if (/^::icon\(/.test(text) || !text) continue
    const indent = raw.replace(/\t/g, '    ').search(/\S/)
    const { label = text, shape, last, open } = signed(body, k)
    if (open) left.unclosed(nums[k], text)
    k = last
    // (every label of a mind map is a markdown string, with backticks or without)
    const node: TreeNode = { label: unMarkdown(mText(label)), shape, children: [] }
    if (!root) {
      root = node
      stack.push({ indent, n: node })
      continue
    }
    while (stack.length > 1 && stack[stack.length - 1].indent >= indent) stack.pop()
    stack[stack.length - 1].n.children.push(node)
    stack.push({ indent, n: node })
  }
  if (!root) throw new DiagramError('The mind map is empty')
  return root
}
