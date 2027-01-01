/**
 * PlantUML: sequence, class / object, use case, component / deployment, state and activity diagrams, mind maps and
 * work breakdown structures; @startdot hands over to the Graphviz reader. A file may hold several diagrams.
 * https://plantuml.com
 */
import type { TreeNode } from './charts'
import { parseDot } from './dot'
import { GraphBuilder, memberSection, type GEdge, type Head, type Member, type Rendered, type Section, type Shape } from './graph'
import { renderModel, type Model } from './model'
import { SequenceBuilder, type MsgHead, type PKind } from './sequence'
import { color, DiagramError, entities, guillemets } from './svg'
import { Undrawn } from './undrawn'
import { dict } from '../dict'

/** the diagrams of a file: the text of each @startX … @endX block (the whole text when there is none) */
export function plantUmlBlocks(src: string): { kind: string; lines: string[]; at: number }[] {
  const text = src.replace(/^﻿/, '').replace(/\r\n?/g, '\n')
  const out: { kind: string; lines: string[]; at: number }[] = []
  const lines = text.split('\n')
  // Read line by line: the pattern `@start(\w+)…[\s\S]*?@end\1` reads on to the end of the text from every
  // @start that no @end closes (20 000 of them took seconds, 200 000 would take minutes). As it did, a block is of
  // the longest beginning of its word that an @end below names (`@startumlx … @enduml` is a block of uml).
  const ends = new Map<string, number[]>()
  for (const [k, l] of lines.entries()) {
    const word = /^[ \t]*@end(\w+)/.exec(l)?.[1]
    if (!word) continue
    const at = ends.get(word)
    if (at) at.push(k)
    else ends.set(word, [k])
  }
  const lengths = [...new Set([...ends.keys()].map((w) => w.length))].sort((a, b) => b - a)
  /** the first of the lines (in order) after line `i` */
  const after = (at: number[] | undefined, i: number): number => {
    if (!at || at[at.length - 1] <= i) return -1
    let lo = 0
    let hi = at.length - 1
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (at[mid] > i) hi = mid
      else lo = mid + 1
    }
    return at[lo]
  }
  for (let i = 0; i + 1 < lines.length; i++) {
    const word = /^[ \t]*@start(\w+)/.exec(lines[i])?.[1]
    if (!word) continue
    for (const len of lengths) {
      if (len > word.length) continue
      const end = after(ends.get(word.slice(0, len)), i)
      if (end < 0) continue
      // (as the text between the two lines splits: an empty line after its last)
      out.push({ kind: word.slice(0, len).toLowerCase(), lines: [...lines.slice(i + 1, end), ''], at: i + 2 })
      i = end
      break
    }
  }
  if (!out.length) out.push({ kind: 'uml', lines: text.split('\n'), at: 1 })
  return out
}

export function parsePlantUml(src: string): Model[] {
  const blocks = plantUmlBlocks(src)
  let size = 0
  for (const b of blocks) if (b.kind !== 'dot') for (const l of b.lines) size += l.length + 1
  if (size > MAX_TEXT) throw new DiagramError('The diagram is too large to draw')
  return blocks.map(({ kind, lines, at }) => parseBlock(kind, lines, at))
}

export const renderPlantUml = (src: string): Rendered[] => parsePlantUml(src).map(renderModel)

/**
 * How long a PlantUML text, and one line of it, may be. The lines are read with patterns, many of which take the
 * square of a long run of spaces or dashes to say it is not theirs: a megabyte on one line kept the worker for hours.
 */
const MAX_TEXT = 500_000
const MAX_LINE = 4000
const tooLong = (line: string) => new DiagramError(`PlantUML: a line is too long to read (${line.length} characters, ${MAX_LINE} at most): “${line.trim().slice(0, 40)}…”`)
const checked = (lines: string[]): string[] => {
  for (const l of lines) if (l.length > MAX_LINE) throw tooLong(l)
  return lines
}

/** the lines of a text being read, each with its number in the file */
interface Lines {
  lines: string[]
  nums: number[]
}

/** those lines for a reader of one kind of diagram, which names in `left` what it does not take */
type Read = Lines & { left: Undrawn }

function parseBlock(kind: string, raw: string[], at: number): Model {
  // (DOT is read character by character, and written on one line as often as not)
  if (kind === 'dot') return { t: 'graph', graph: parseDot(raw.join('\n'))[0] }
  const left = new Undrawn('PlantUML', (line) => raw[line - at])
  const expanded = preprocess({ lines: checked(raw), nums: raw.map((_, k) => at + k) }, left)
  checked(expanded.lines)
  const { lines, nums, title, dir, separator, elements, footer } = clean(expanded, left)
  const read = { lines, nums, left }
  // kinds PlantUML writes inside @startuml: they would otherwise be read as a description diagram and come out empty or bogus
  const inner =
    lines.find((l) => /^(nwdiag|blockdiag|actdiag|packetdiag|rackdiag|seqdiag)\s*\{/.test(l))?.match(/^\w+/)?.[0] ??
    (lines.some((l) => /^(robust|concise|clock|binary|analog)\s+("|\w+\s+(as|with)\b)/.test(l)) ? 'timing' : '')
  if (kind === 'uml' && inner) throw new DiagramError(`PlantUML “${inner}” diagrams are not supported yet`)
  switch (kind) {
    case 'uml':
      break
    case 'mindmap':
    case 'wbs':
      return { t: 'tree', root: tree(read, kind === 'wbs'), title, left }
    default:
      throw new DiagramError(`PlantUML “${kind}” diagrams are not supported yet`)
  }
  switch (umlKind(withoutNotes(lines), elements)) {
    case 'activity':
      return { t: 'graph', graph: { ...activity(read), title }, left }
    case 'sequence':
      return { t: 'sequence', seq: { ...sequence(read), title, footer }, left }
    case 'state':
      return { t: 'graph', graph: { ...state(read, dir), title }, left }
    default: {
      // (the pages are drawn as one)
      const pages = expanded.nums.filter((_, k) => /^\s*newpage\b/i.test(expanded.lines[k]))
      return { t: 'graph', graph: { ...description(read, dir, separator, pages), title }, left }
    }
  }
}

/** a quoted / bracketed text without its delimiters */
const unwrap = (s: string) => s.trim().replace(/^"(.*)"$/s, '$1').replace(/^\((.*)\)$|^\[(.*)\]$|^:(.*):$/s, '$1$2$3')

/**
 * `Guest as g`, `"Guest User" as g`, `g as "Guest User"`, `(Use) as UC`: the quoted / bracketed side is the name; with two plain
 * words the first is the name and the last the alias (as in the official examples). Alone, the text is both.
 */
function nameAlias(rest: string): { id: string; label: string } {
  const m = /^("[^"]*"|\([^)]*\)|\[[^\]]*\]|:[^:]*:|\S+)\s+as\s+(.+)$/.exec(rest.trim())
  if (!m) {
    const v = unwrap(rest)
    return { id: v, label: v }
  }
  const [x, y] = [m[1], m[2].trim()]
  if (y.startsWith('"') && !/^["([:]/.test(x)) return { id: unwrap(x), label: unwrap(y) }
  return { id: unwrap(y), label: unwrap(x) }
}

const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')

/** characters the definitions of a text may put into it, in all */
const MAX_EXPANDED = 2_000_000

/** `!define`, `!$var`, `!undef`, `!if` / `!ifdef` / `!ifndef` / `!else` / `!endif`: expanded in place (other `!` lines are left for `clean`) */
function preprocess({ lines: raw, nums }: Lines, left: Undrawn): Lines {
  if (!raw.some((l) => l.trimStart().startsWith('!'))) return { lines: raw, nums }
  const defs = new Map<string, { params?: string[]; body: string }>()
  const stack: { on: boolean; taken: boolean; open?: boolean }[] = []
  // the conditions that no `!endif` closes: they take nothing with them, what follows them is read
  const pending: number[] = []
  raw.forEach((line, k) => {
    const t = line.trim()
    if (/^!(?:if|ifdef|ifndef)\s/i.test(t)) pending.push(k)
    else if (/^!endif\b/i.test(t)) pending.pop()
  })
  const never = new Set(pending)
  const out: string[] = []
  const at: number[] = []
  const unq = (v: string) => v.trim().replace(/^(["'])(.*)\1$/, '$2')
  // the names defined, as one pattern: made again after a definition, not for every line
  let names: RegExp | null = null
  const define = (name: string, d: { params?: string[]; body: string }) => {
    defs.set(name, d)
    names = null
  }
  // What the definitions put into the text, in all: a name that stands for a thousand of another, four deep, is a
  // text of 10^12 characters from a few lines.
  let made = 0
  const put = (text: string) => {
    made += text.length
    if (made > MAX_EXPANDED) throw new DiagramError('PlantUML: the text its definitions make is too large to draw')
    return text
  }
  const expand = (t: string): string => {
    for (let pass = 0; pass < 4 && defs.size; pass++) {
      names ??= new RegExp(`(?<![\\w$])(${[...defs.keys()].sort((a, b) => b.length - a.length).map(esc).join('|')})(?![\\w])(\\([^)]*\\))?`, 'g')
      const before = t
      t = t.replace(names, (all, name: string, args?: string) => {
        const d = defs.get(name)!
        if (!d.params) return put(d.body + (args ?? ''))
        if (!args) return all
        const vals = args.slice(1, -1).split(',').map((x) => unq(x))
        return put(d.params.reduce((b, p, k) => b.replace(new RegExp(`(?<![\\w$])${esc(p)}(?!\\w)`, 'g'), () => vals[k] ?? ''), d.body))
      })
      if (t === before) break
    }
    return t
  }
  const truthy = (e: string) => {
    const x = expand(e).trim()
    let m: RegExpExecArray | null
    if ((m = /^(.*?)\s*(==|!=|<=|>=|<|>)\s*(.*)$/.exec(x))) {
      const [a, b] = [unq(m[1]), unq(m[3])]
      const [na, nb] = [Number(a), Number(b)]
      const num = a !== '' && b !== '' && !Number.isNaN(na) && !Number.isNaN(nb)
      switch (m[2]) {
        case '==': return a === b
        case '!=': return a !== b
        case '<': return num && na < nb
        case '>': return num && na > nb
        case '<=': return num && na <= nb
        default: return num && na >= nb
      }
    }
    const v = unq(x).toLowerCase()
    return !!v && v !== '0' && v !== 'false' && v !== '%false()'
  }
  const on = () => stack.every((f) => f.on)
  for (const [k, line] of raw.entries()) {
    const t = line.trim()
    let m: RegExpExecArray | null
    if (!t.startsWith('!')) {
      if (on()) at.push(nums[k]), out.push(expand(line))
      continue
    }
    if (never.has(k)) {
      left.unclosed(nums[k], t, 'what follows it is read')
      stack.push({ on: true, taken: true, open: true })
    } else if ((m = /^!(ifdef|ifndef)\s+(\S+)/i.exec(t))) {
      const c = defs.has(m[2]) === (m[1].toLowerCase() === 'ifdef')
      stack.push({ on: c, taken: c })
    } else if ((m = /^!if\s+(.*)$/i.exec(t))) {
      const c = truthy(m[1])
      stack.push({ on: c, taken: c })
    } else if (/^!else/i.test(t) && stack[stack.length - 1]?.open) continue
    else if ((m = /^!elseif\s+(.*)$/i.exec(t)) && stack.length) {
      const f = stack[stack.length - 1]
      f.on = !f.taken && truthy(m[1])
      f.taken ||= f.on
    } else if (/^!else\b/i.test(t) && stack.length) {
      const f = stack[stack.length - 1]
      f.on = !f.taken
      f.taken = true
    } else if (/^!endif\b/i.test(t)) stack.pop()
    else if (!on()) continue
    else if ((m = /^!(\$[\w]+)\s*(\?)?=\s*(.*)$/.exec(t))) {
      if (!m[2] || !defs.has(m[1])) define(m[1], { body: unq(expand(m[3])) })
    } else if ((m = /^!define\s+(\w+)\(([^)]*)\)\s*(.*)$/i.exec(t))) define(m[1], { params: m[2].split(',').map((x) => x.trim()).filter(Boolean), body: m[3] })
    else if ((m = /^!define\s+(\w+)\s*(.*)$/i.exec(t))) define(m[1], { body: m[2] })
    else if ((m = /^!undef\s+(\S+)/i.exec(t))) {
      defs.delete(m[1])
      names = null
    }
    else at.push(nums[k]), out.push(line)
  }
  return { lines: out, nums: at }
}

/**
 * The tags PlantUML reads in a text, each in the forms it reads (https://plantuml.com/creole): they are not drawn.
 * Anything else in angle brackets is text, `List<String>`, `<T extends Item>`.
 */
const CREOLE_TAGS = [
  // how what follows on its line looks: `<b>`, `<u:red>` (with nothing after it, `Stack<s>`, it is text). Of capital
  // letters it reads `<W>`, `<SIZE:20>` and `<COLOR:red>` as text
  /<(?:[biuswBIUS]|strike|STRIKE|del|DEL|[pP][lL][aA][iI][nN]|[bB][aA][cC][kK])(?::[#$\w|\\/-]+)?>(?=.)/g,
  /<\/(?:[biusw]|strike|del|plain|back|size|color|font|text|sub|sup|code|math|latex)>/gi,
  // (`<size in bytes>` and `<color or shape>` are text)
  /<(?:size(?::[^<>]+|\s+\d+\s*)|color(?::[^<>]+|\s+#?\w+\s*)|(?:font|img|qrcode)[\s:][^<>]+|space:\d+\/?|&[\w-]+)>/g,
  // the side of its cell a line stands at
  /<(?:l|left|c|center|r|right)>(?<=(?:^|\|=?\s*|<#[\w#,]+>)<\w+>)/gm,
]

/** tags that are text where their end is missing, `Set<code>`, `search(<text to find>)` */
const PAIRED = /<(?:(text)[\s:][^<>]+|(sub|sup|code|math|latex))>/g

/** the signs `~` makes text of, and what stands for them until the marks and tags are read (characters no text has) */
const SIGNS = '<*/"_-'
const ASIDE = '\ufdd0\ufdd1\ufdd2\ufdd3\ufdd4\ufdd5'

/** creole / HTML markup out of a label */
export function pText(s: string): string {
  let text = guillemets(
    s
      .trim()
      .replace(/^"(.*)"$/s, '$1')
      // `~**one**`, `~<b>` is text (before another sign the `~` stays, `~/files`; `~~` escapes nothing)
      .replace(/~(?:(<|([*/"_-])\2)|.)/g, (all, signs?: string) => signs?.replace(/./g, (c) => ASIDE[SIGNS.indexOf(c)]) ?? all)
      .replace(/\*\*(.+?)\*\*|\/\/(.+?)\/\/|""(.+?)""|__(.+?)__|~~(.+?)~~|--(.+?)--/g, (...m) => m.slice(1, 7).find((x) => x !== undefined) ?? ''),
  )
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/\\n/g, '\n')
  // (`~<b>one</b>`: the end of a tag that is text is text too)
  const shown = new Set<string>()
  text = text.replace(/\ufdd0(\w+)|<(\/(\w+)>)|\n/g, (all, begins?: string, end?: string, name?: string) => {
    if (begins) shown.add(begins)
    else if (!name) shown.clear()
    else if (shown.delete(name)) return ASIDE[0] + end
    return all
  })
  const ends = new Set(text.match(/<\/\w+>/g))
  text = text.replace(PAIRED, (all, words?: string, one?: string) => (ends.has(`</${words ?? one}>`) ? '' : all))
  for (const tag of CREOLE_TAGS) text = text.replace(tag, '')
  return entities(guillemets(text).replace(/\\t/g, '  '))
    .replace(/<U\+0*([\da-f]{1,6})>/gi, (all, hex: string) => (parseInt(hex, 16) > 0x10ffff ? all : String.fromCodePoint(parseInt(hex, 16))))
    .replace(/[\ufdd0-\ufdd5]/g, (c) => SIGNS[ASIDE.indexOf(c)])
}

/**
 * The looks PlantUML writes after a name or an arrow: of `#red|green;line:blue;text:red` the first colour is kept
 * (the ground), outlines and line and text styles are left out.
 */
const STYLE = /\s##(?:\[[\w=,]*\])?\w*|\s#(?:line|text|header|back)(?:[.:]#?\w+(?:[|\\\/-]\w+)?)+(?:;(?:line|text|header|back)(?:[.:]#?\w+(?:[|\\\/-]\w+)?)+)*;?|(\s#\w+)(?:(?:[|\\\/-]\w+)(?:;(?:line|text|header|back)(?:[.:]#?\w+(?:[|\\\/-]\w+)?)+)*|(?:;(?:line|text|header|back)(?:[.:]#?\w+(?:[|\\\/-]\w+)?)+)+);?/g

/** `t` without those, but for its label (after ` : `) and what is quoted */
function unstyled(t: string): string {
  if (!t.includes('#')) return t
  const label = /\s:(?!:)/.exec(t)?.index ?? t.length
  return (
    t
      .slice(0, label)
      .split('"')
      .map((part, k) => (k % 2 ? part : part.replace(STYLE, (_, fill) => fill ?? '')))
      .join('"') + t.slice(label)
  )
}

/**
 * What PlantUML takes in any kind of diagram (its `CommonCommands`) and draws nothing of here: the look of a named
 * skin, sizes and paper, and the address an element leads to.
 */
const NO_PICTURE = /^(?:skin\s+[\w.]+|skinparamlocked\s.*|minwidth\s+\d+|rotate|footbox|url(?:\s*(?:of|for))?\s+(?:[\p{L}\p{N}_.@]+|"[^"]+")\s+(?:is\s*)?\[\[.*\]\])$/iu

/** `t` without the addresses `[[…]]` written at its elements and links; those in a label or in quotes are text and stay */
function unaddressed(t: string): string {
  if (!t.includes('[[') || !(/^(?:participant|actor|boundary|control|entity|database|collections|queue|class|abstract|interface|enum|object|map|component|node|usecase|state|package|namespace|rectangle|folder|frame|cloud|artifact|file|storage|card|agent|annotation|struct|protocol)\s/.test(t) || /--|->|<-|\.\./.test(t))) return t
  const label = /\s:(?!:)/.exec(t)?.index ?? t.length
  return (
    t
      .slice(0, label)
      .split('"')
      .map((part, k) => (k % 2 ? part : part.replace(/\[\[[^\[\]]*\]\]/g, '')))
      .join('"')
      .trimEnd() + t.slice(label)
  )
}

/** the words that declare an element, whose description may go over lines */
const DECLARES = /^(?:participant|actor\/?|boundary|control|entity|database|collections|queue|usecase\/?|component|node|cloud|folder|frame|package|artifact|file|storage|stack|card|rectangle|agent|label|hexagon|interface|person|action|process)\s/

/**
 * `component c [` … `]` and `usecase U as "…` over several lines: written as one declaration, its text the name's
 * label. Returns the last line taken.
 */
function joined(raw: string[], k: number): { line: string; last: number } | null {
  const t = raw[k].trim()
  if (!DECLARES.test(t)) return null
  const block = /^(\S+)\s+([^\[\]"]+?|"[^"]*"(?:\s+as\s+[^\[\]"\s]+)?)((?:\s+<<[^<>]*>>)?(?:\s+#[^\[\]\s]+)?)\s*\[([^\[\]]*)$/.exec(t)
  const open = !block && t.split('"').length % 2 === 0
  if (!block && !open) return null
  const text: string[] = block?.[4] ? [block[4]] : []
  let length = t.length
  for (let j = k + 1; j < raw.length; j++) {
    const next = raw[j].trim()
    length += next.length + 2
    if (length > MAX_LINE) throw tooLong(t + next)
    if (block ? next.endsWith(']') : next.includes('"')) {
      if (block) {
        if (next !== ']') text.push(next.slice(0, -1))
        const name = block[2].replace(/^"[^"]*"\s+as\s+/, '')
        // (nothing between the brackets: the name stands for itself)
        const label = text.join('\\n').replace(/"/g, "'") || name.replace(/"/g, '')
        return { line: `${block[1]} "${label}" as ${name}${block[3]}`, last: j }
      }
      return { line: [t, ...text, next].join('\\n'), last: j }
    }
    text.push(next)
  }
  return null
}

/** of the lines `clean` leaves out, those PlantUML has no use for in a sequence diagram */
const ELEMENTS_ONLY = /^(?:(?:left\s+to\s+right|top\s+to\s+bottom)\s+direction$|set\s+(?:namespaceSeparator|separator)\s|allow_?mixing$|(?:hide|show|remove|restore)\s+(?!footbox|unlinked|stereotype)[\w@$*<"])/i

/**
 * Comments and what changes nothing in the drawing out; the title and the direction.
 *
 * Left out on purpose, each because it only tunes PlantUML's own drawing or writes around it: `skinparam` and
 * `<style>` (looks), `hide` / `show` / `remove` / `restore` (filters), `scale`, `page`, `newpage` (paper), `header`,
 * `footer`, `caption`, `legend`, `mainframe` (words around the diagram), `sprite` (icons), `set`, `allowmixing`,
 * `autoactivate` (switches), every other `!` line of the preprocessor, and what `NO_PICTURE` and `unaddressed` take.
 */
function clean({ lines: raw, nums }: Lines, left: Undrawn): Lines & { title?: string; dir?: 'LR' | 'TB'; separator?: string; elements?: boolean; footer?: boolean } {
  const lines: string[] = []
  const at: number[] = []
  let title: string | undefined
  /** a line that is left out is one that only diagrams of elements have, not those of messages */
  let elements = false
  let footer: boolean | undefined
  let dir: 'LR' | 'TB' | undefined
  let separator: string | undefined
  let skip: RegExp | null = null
  /** the braces open in a block of `skinparam` */
  let braces = 0
  let titleLines: string[] | null = null
  let inComment = false
  // What opens a block of its own: `<style>`, `title`, `legend`…, a brace of `skinparam` or `sprite`, `/'`. One that
  // is never closed takes nothing with it: it is named, and the lines after it are read. Each kind is read to the end
  // in vain once at most; after that the next of its kind is known not to be closed either.
  let opener = { kind: '', k: 0, text: '' }
  const unclosed = new Set<string>()
  /** whether a block of `kind` may begin at line `k`; else it is named and passed over */
  const opens = (kind: string, k: number, text: string): boolean => {
    if (unclosed.has(kind) || (kind === 'brace' && !shut(k))) {
      left.unclosed(nums[k], text)
      return false
    }
    opener = { kind, k, text }
    return true
  }
  /** whether the brace opened at line `k` is closed: how deep each line is, and the least of it after each, once */
  let depths: { at: number[]; least: number[] } | undefined
  const shut = (k: number): boolean => {
    if (!depths) {
      const deep: number[] = []
      let d = 0
      for (const line of raw) {
        const t = line.trim()
        deep.push((d += t.endsWith('{') ? 1 : t === '}' ? -1 : 0))
      }
      const least = [...deep, Infinity]
      for (let j = deep.length - 1; j >= 0; j--) least[j] = Math.min(deep[j], least[j + 1])
      depths = { at: deep, least }
    }
    return depths.least[k + 1] < depths.at[k]
  }
  for (let k = 0; k < raw.length || inComment || braces || skip || titleLines; k++) {
    if (k >= raw.length) {
      // the end was not found: back to the line that opened the block
      unclosed.add(opener.kind)
      left.unclosed(nums[opener.k], opener.text)
      inComment = false
      braces = 0
      skip = null
      titleLines = null
      k = opener.k
      continue
    }
    let l = raw[k]
    if (inComment) {
      const e = l.indexOf("'/")
      if (e < 0) continue
      l = l.slice(e + 2)
      inComment = false
    }
    l = l.replace(/\/'.*?'\//g, '')
    const c = l.indexOf("/'")
    if (c >= 0) {
      // (inside a block of another kind the comment is the block's, and the block is what is looked for)
      if (!braces && !skip && !titleLines) inComment = opens('comment', k, raw[k].trim())
      else inComment = true
      l = l.slice(0, c)
    }
    const t = l.trim()
    if (braces) {
      if (t.endsWith('{')) braces++
      else if (t === '}') braces--
      continue
    }
    if (skip) {
      if (skip.test(t)) skip = null
      continue
    }
    if (titleLines) {
      if (/^end\s*title$/i.test(t)) {
        title = pText(titleLines.join('\n'))
        titleLines = null
      } else titleLines.push(t)
      continue
    }
    // (a second `@startuml` within a diagram says nothing)
    if (!t || t.startsWith("'") || /^@(?:start|end)\w+/.test(t)) continue
    let m: RegExpExecArray | null
    if (/^skinparam\b.*\{$/i.test(t)) {
      if (opens('brace', k, t)) braces = 1
      continue
    }
    if (/^<style>/i.test(t)) {
      if (!/<\/style>$/i.test(t) && opens('style', k, t)) skip = /<\/style>$/i
      continue
    }
    // `legend right` … `end legend`; `header` and `footer` alone on their line begin a block too
    if (/^(?:(?:left|right|center)\s+)?(?:legend(?:\s+(?:left|right|center|top|bottom))*|header|footer)$/i.test(t)) {
      if (opens('words', k, t)) skip = /^end\s*(?:legend|header|footer)$/i
      continue
    }
    // a sprite drawn in rows: `sprite $x {` … `}`, `sprite $x [16x16/16] {` … `}`
    if (/^sprite\b.*\{$/i.test(t)) {
      if (opens('brace', k, t)) braces = 1
      continue
    }
    const set = /^set\s+(?:namespaceSeparator|separator)\s+(\S+)/i.exec(t)
    if (set) separator = set[1]
    if (ELEMENTS_ONLY.test(t)) elements = true
    if (/^hide\s+footbox$/i.test(t)) footer = false
    if (/^(?:skinparam|hide|show|remove|restore|scale|page|newpage|ignore\s+newpage|caption|mainframe|sprite|set|allow_?mixing|autoactivate)(?![\w.-])(?!\s*(?:--|\.\.|<\||<-|\*-|o-|->|:))/i.test(t) || t.startsWith('!')) continue
    if (/^(?:(?:left|right|center)\s+)?(?:header|footer)\s/i.test(t) || /^legend\s*:/i.test(t) || NO_PICTURE.test(t)) continue
    if ((m = /^title(?![\w.-])(?!\s*(?:[-.<*|]|o[-.]))\s*:?\s*(.*)$/i.exec(t))) {
      if (m[1]) title = pText(m[1])
      else if (opens('title', k, t)) titleLines = []
      continue
    }
    if (/^left\s+to\s+right\s+direction$/i.test(t)) {
      dir = 'LR'
      continue
    }
    if (/^top\s+to\s+bottom\s+direction$/i.test(t)) {
      dir = 'TB'
      continue
    }
    // (the other two ways round are not drawn)
    if (/^(?:right\s+to\s+left|bottom\s+to\s+top)\s+direction$/i.test(t)) continue
    at.push(nums[k])
    const whole = joined(raw, k)
    if (whole) k = whole.last
    const styled = whole?.line ?? t
    const line = unstyled(styled)
    // (a message has no style after it, `A --> B #red;line.dashed`)
    if (line !== styled && message(line)) elements = true
    lines.push(unaddressed(line))
  }
  return { lines, nums: at, title, dir, separator, elements, footer }
}

/** the first line of a note, or of a `ref`, whose text is on the lines after it */
const NOTE_BEGINS = /^(?:\/\s*)?(?:floating\s+)?[rh]?note\b(?:[^:"]|::)*$|^ref\s+over\b[^:]*$/i
const NOTE_ENDS = /^end\s*(?:[rh]?note|ref)$/i

/** the lines but for those in a note: what a note says tells nothing of the diagram around it */
function withoutNotes(lines: string[]): string[] {
  const ends = lines.flatMap((l, k) => (NOTE_ENDS.test(l) ? [k] : []))
  if (!ends.length) return lines
  const out: string[] = []
  let next = 0
  for (let k = 0; k < lines.length; k++) {
    out.push(lines[k])
    if (!NOTE_BEGINS.test(lines[k])) continue
    while (next < ends.length && ends[next] <= k) next++
    // (one that is never closed takes nothing with it)
    if (next < ends.length) k = ends[next]
  }
  return out
}

/** a message with one end outside the diagram: `[-> A`, `A ->]`, `?-> A` (`[x-ray] --> A` links a component) */
function oneEnded(l: string): boolean {
  const head = l.split(':')[0].replace(/-\[[^\[\]]*\]/g, '-')
  return /[-<>]/.test(head) && (/^(?:\{\w+\}\s*)?[\[?][ox]?[<\\\/-][^\[\]]*$/.test(head) || /^[^\[\]]*[-\\\/>][ox]?[\]?](?:\s*(?:\+\+|--))?\s*$/.test(head))
}

/**
 * The lines of a sequence diagram that are no messages. A declaration has a name and what may follow one there
 * (`database X {` and `actor (Use)` are elements).
 */
const OF_SEQUENCE = new RegExp(
  [
    String.raw`(?:create\s+)?(?:participant|actor|boundary|control|entity|database|collections|queue)\s+(?:[\w.$\u00C0-\uFFFF]+|"[^"]*")(?:\s+as\s+(?:[\w.$\u00C0-\uFFFF]+|"[^"]*"))?(?:\s*<<[^>]*>>)*(?:\s+order\s+-?\d+)?(?:\s+#\S+)?$`,
    String.raw`(?:create|activate|deactivate|destroy)\s|(?:autonumber|return)(?![\w-])|ref\s+over\s`,
    String.raw`(?:[\/&]\s*)?[rh]?note\s+(?:left|right|over|across|(?:top|bottom)(?!\s+of))\b(?!\s+on\s+link)`,
    String.raw`(?:alt|opt|loop|par2?|break|critical|group|partition|else|also|end|box)(?![\w-])(?!.*\{$)`,
    String.raw`==.*==$|\.\.\.(?:.*\.\.\.)?$|\|\|\d*\|\|$|\|\|\|$`,
    String.raw`\{\w+\}\s*<-+>|[\w.$\u00C0-\uFFFF]+\s*(?:\+\+|--)\s*(?:#\w+)?$`,
  ].map((l) => `^(?:${l})`).join('|'),
  'i',
)

/** an arrow of links alone: `-[hidden]->` */
const OF_LINKS = /-\[[^\]]*\b(?:hidden|norank|thickness)\b/

/**
 * Whether all lines are of a sequence diagram. PlantUML takes a text for one first, and for another when a line of it
 * is none of that. So the text of a message says nothing (`login(user)`, `see [1]`), nor do its participants
 * (`database -> node`), and a line that is not known here leaves the kind to what `umlKind` finds in the lines.
 */
function ofMessages(lines: string[]): boolean {
  let some = false
  for (const l of lines) {
    const m = message(l)
    // (`A ..> B` is read as a message where the diagram is one of messages; to PlantUML it is a dependency)
    if (m ? m.dots || OF_LINKS.test(l) : !oneEnded(l) && !OF_SEQUENCE.test(l)) return false
    some ||= !!m
  }
  return some
}

function umlKind(lines: string[], elements = false): 'activity' | 'sequence' | 'state' | 'description' {
  if (!elements && ofMessages(lines)) return 'sequence'
  // (the slant of a message and the marks of its time say nothing of the kind)
  lines = lines.map((l) => l.replace(/(->|<-)\(\d+\)(?=\s)/, '$1').replace(/^(?:\{\w+\}|&)\s*/, ''))
  const has = (re: RegExp) => lines.some((l) => re.test(l))
  // `:Main Admin: as Admin` or `:Admin: --> (Use)` is an actor, not an action (actions run on to a closing `;`)
  const actor = /^:[^:;]+:\/?(?:\s+as\s|\s*<<|\s*[-.=<o*~#][^;]*$|\s*$)/
  if (has(/^(start|stop);?$/) || lines.some((l) => l.startsWith(':') && !actor.test(l)) || has(/^(if\s*\(.*\)\s*then|while\s*\(|repeat\b|fork;?$|endif;?$)/)) return 'activity'
  // (`state` in a list of the kinds of elements is no state diagram)
  if (has(/\[\*\]/) || (has(/^state\s/i) && !has(/^(abstract|class|interface|annotation)\s/))) return 'state'
  // an entity with attributes, or a relation of crow's feet: entities and relations, not messages
  const crowsFoot = lines.some((l) => {
    const link = /\|[|o{]|[}o]\||\}o|o\{/.test(l) ? LINK.exec(l) : null
    return !!link && (/^(\}o|\}\||\|o|\|\|)$/.test(link[3]) || /^(o\{|\|\{|o\||\|\|)$/.test(link[9]))
  })
  if (crowsFoot || has(/^(actor|database|entity|boundary|control|queue|collections)\s.*\{$/)) return 'description'
  if (has(/^(participant|autonumber|activate|deactivate|create|alt|loop|return|ref\s+over)\b/)) return 'sequence'
  // (in the body of a class, `== sep ==` and `...` part its members)
  if (!has(/^(abstract\s+class|abstract|class|interface|enum|annotation|struct|object|protocol)\s.*\{$/) && has(/^(==.*==|\.\.\.|\|\|\d*\|\||\|\|\|)$/)) return 'sequence'
  if (has(/^(abstract|class|interface|enum|annotation|struct|protocol|object|map|json|usecase|component|node|cloud|package|namespace|folder|frame|rectangle|artifact|storage|card|file|agent|person|hexagon|together)\b/)) return 'description'
  if (elements) return 'description'
  // An actor or database can be a sequence participant. Shorthand counts at a link endpoint, even with a label.
  const participant = has(/^(actor|database|entity|boundary|control|queue|collections)\b/)
  if (participant) {
    for (const line of lines) {
      if (!/[(\[:]/.test(line)) continue
      const link = LINK.exec(line)
      if (link && (/^[(\[:]/.test(link[1]) || /^[(\[:]/.test(link[11]))) return 'description'
    }
    if (!has(/^[(\[:]|<\|--|--\|>|\*--|\bo--|\.\.>/)) return 'sequence'
  }
  // (an actor written `:name:` is of a use case diagram; brackets in quotes are a name's)
  if (lines.some((l) => actor.test(l)) || lines.some((l) => /\([^)]*\)|\[[^\]*]+\]|<\|--|--\|>|\*--|o--|\.\.>/.test(l.replace(/"[^"]*"/g, '""')))) return 'description'
  if (participant) return 'sequence'
  // a link that is no message (`A -- B`, `A::x --> B`), a member of one that is linked (`A : x`), a note with a name
  const linked = new Set<string>()
  const others = lines.filter((l) => {
    const m = message(l)
    if (m) linked.add(m.from).add(m.to)
    return !m
  })
  if (has(/^note\s+(?:"[^"]*"\s+)?as\s/i) || others.some((l) => LINK.test(l) || OTHER_LINK.test(l) || /^[^\s:]+::[^\s:]+\s+\S*[-.]/.test(l) || linked.has(/^([\w.$\u00C0-\uFFFF]+)\s*:(?!:)/.exec(l)?.[1] ?? ''))) return 'description'
  if (has(/^\S+\s*<?-{1,2}>?>?\s*\S+\s*:/)) return 'sequence'
  return 'description'
}

// ---------------------------------------------------------------- sequence

/** the colour of the ground among `#a #b` (of a gradient, its first) */
function ground(colors: string): string | undefined {
  const last = colors.split('#').filter((c) => c.trim()).pop()?.split(/[/|\\-]/)[0].trim()
  return last ? color(last) ?? color('#' + last) : undefined
}

const KIND: Record<string, PKind> = dict({ participant: 'participant', actor: 'actor', boundary: 'boundary', control: 'control', entity: 'entity', database: 'database', collections: 'collections', queue: 'queue' })

function sequence({ lines, nums, left }: Read) {
  left.what = 'PlantUML sequence diagram'
  const b = new SequenceBuilder(pText)
  /** the frames that are open, and the line that began the note being read */
  const frames: { line: number; l: string }[] = []
  /** the boxes around participants that are open */
  const grouped: { line: number; l: string; drawn: boolean }[] = []
  let noteAt = { line: 0, l: '' }
  const calls: { from: string; to: string }[] = []
  let noteLines: string[] | null = null
  let note: { pos: 'left' | 'right' | 'over'; who: string[] } | null = null
  let last: { from: string; to: string } | null = null
  const id = (s: string) => {
    const t = s.trim().replace(/^"(.*)"$/, '$1')
    return t
  }
  for (let [k, l] of lines.entries()) {
    // (`&`: at the same time as the line before; drawn after it)
    if (!noteLines) l = l.replace(/^&\s*/, '')
    if (noteLines) {
      if (/^end\s*(note|ref|rnote|hnote)$/i.test(l)) {
        if (note && note.who.length) b.push({ t: 'note', pos: note.pos, who: note.who, text: pText(noteLines.join('\n')) })
        else left.add(noteAt.line, noteAt.l)
        noteLines = null
      } else noteLines.push(l)
      continue
    }
    // (before all others: a participant may be called `end`, `loop` or `database`)
    const msg = message(l)
    if (msg) {
      const { from, to, dashed, head, both, act, text, ends } = msg
      // (`A <- B`: A is on the left, though B sends)
      for (const [name, label] of ends) b.participant(name, { label })
      const activate = act === '++' || act === '--++'
      const deactivate = act === '--' || act === '--++' || act === '++--'
      if (act === '**') b.create(to, () => {})
      b.push({ t: 'msg', from, to, text, dashed, head, both, activate, deactivate })
      last = { from, to }
      if (deactivate && calls.length) calls.pop()
      if (activate) calls.push({ from, to })
      if (act === '!!') b.push({ t: 'destroy', who: to })
      continue
    }
    let m: RegExpExecArray | null
    // the time between two marked messages
    if (/^\{\w+\}\s*<-+>/.test(l)) continue
    if ((m = /^(create\s+)?(?:(participant|actor|boundary|control|entity|database|collections|queue)\s+|(?<=\s))(.+)$/i.exec(l))) {
      const order = /\s+order\s+(-?\d+)/.exec(m[3])
      let rest = (order ? m[3].replace(order[0], '') : m[3]).trim()
      const col = /\s+(#\w+)\s*$/.exec(rest)
      if (col) rest = rest.slice(0, col.index).trim()
      const kinds = (rest.match(/<<[^>]*>>/g) ?? []).map(stereotype).filter(Boolean)
      rest = rest.replace(/<<[^>]*>>/g, '').trim()
      const { id: pid, label } = nameAlias(rest)
      b.participant(pid, { kind: m[2] ? KIND[m[2].toLowerCase()] : undefined, label: [...kinds, pText(label)].join('\n'), order: order ? Number(order[1]) : undefined, fill: col ? color(col[1].slice(1)) ?? color(col[1]) : undefined })
      // (PlantUML refuses a text where another message comes first: here the line is named)
      if (m[1]) b.create(pid, () => left.add(nums[k], l))
      continue
    }
    if ((m = /^autonumber(?![\w-])\s*(.*)$/i.exec(l)) && autonumber(b, m[1])) continue
    if ((m = /^(activate|deactivate|destroy)\s+(\S+)/i.exec(l))) {
      const who = id(m[2])
      if (m[1].toLowerCase() === 'destroy') b.push({ t: 'destroy', who })
      else b.push({ t: 'act', who, on: m[1].toLowerCase() === 'activate' })
      continue
    }
    if ((m = /^return\b\s*(.*)$/i.exec(l))) {
      const c = calls.pop() ?? (last ? { from: last.from, to: last.to } : null)
      if (c) b.push({ t: 'msg', from: c.to, to: c.from, text: pText(m[1]), dashed: true, head: 'filled', deactivate: true })
      else left.add(nums[k], l)
      continue
    }
    if ((m = /^(?:\/\s*)?[rh]?note\s+(left|right|over)(?:\s+of)?\s*([^:]*?)\s*(?:#\w+)?\s*(?::\s*(.*))?$/i.exec(l)) || (m = /^ref\s+over\s+()([^:]+?)\s*(?::\s*(.*))?$/i.exec(l))) {
      const pos = (m[1] || 'over').toLowerCase() as 'left' | 'right' | 'over'
      let who = m[2] ? m[2].split(',').map(id).filter(Boolean) : []
      if (!who.length && last) who = [pos === 'left' ? last.from : last.to]
      if (!who.length && b.s.participants.length) who = [b.s.participants[0].id]
      if (m[3] !== undefined) {
        if (who.length) b.push({ t: 'note', pos, who, text: pText(m[3]) })
        else left.add(nums[k], l)
      } else {
        noteLines = []
        noteAt = { line: nums[k], l }
        note = { pos, who }
      }
      continue
    }
    if ((m = /^\/?\s*[rh]?note\s+across\s*:\s*(.*)$/i.exec(l))) {
      const ps = b.s.participants
      if (ps.length) b.push({ t: 'note', pos: 'over', who: [ps[0].id, ps[ps.length - 1].id], text: pText(m[1]) })
      else left.add(nums[k], l)
      continue
    }
    // (`alt #Red text`; of two colours the first is the tab's, which is not drawn, the second the ground's)
    if ((m = /^(alt|opt|loop|par2|par|break|critical|group|partition)(?![\w-])((?:\s*#[\w/|\\-]+){0,2})\s*(.*)$/i.exec(l))) {
      const kind = m[1].toLowerCase()
      frames.push({ line: nums[k], l })
      b.push({ t: 'block', kind: kind === 'group' ? pText(m[3]) || 'group' : kind, label: kind === 'group' ? '' : pText(m[3]), fill: ground(m[2]) })
      continue
    }
    if ((m = /^(?:else|also)(?![\w-])((?:\s*#[\w/|\\-]+){0,2})\s*(.*)$/i.exec(l))) {
      if (!frames.length) left.add(nums[k], l)
      else b.push({ t: 'else', label: pText(m[2]), fill: ground(m[1]) })
      continue
    }
    // (what follows `end` is a comment to PlantUML, `end alt`)
    if (/^end(?![\w-])(?!\s*box\b)/i.test(l)) {
      // (one `end` too many: PlantUML refuses the text, here it closes nothing and is named)
      if (frames.pop()) b.push({ t: 'end' })
      else left.add(nums[k], l)
      continue
    }
    if (/^end\s*box$/i.test(l)) {
      const open = grouped.pop()
      if (!open) left.add(nums[k], l)
      else if (open.drawn) b.endBox()
      continue
    }
    if ((m = /^box(?![\w.-])(?!\s*(?:-|<-|:))\s*(.*)$/i.exec(l))) {
      const col = /(?:^|\s)#([\w/|\\-]+)$/.exec(m[1])
      const name = (col ? m[1].slice(0, col.index) : m[1]).trim()
      const kinds = (name.match(/<<[^>]*>>/g) ?? []).map(stereotype).filter(Boolean)
      // (a box in a box is not drawn: what is in it is in the one around it)
      const drawn = !grouped.length
      if (drawn) b.beginBox([...kinds, pText(name.replace(/<<[^>]*>>/g, ''))].join(' ').replace(/\s+/g, ' ').trim(), col ? ground('#' + col[1]) : undefined)
      else left.add(nums[k], l)
      grouped.push({ line: nums[k], l, drawn })
      continue
    }
    if ((m = /^==\s*(.*?)\s*==$/.exec(l))) {
      b.push({ t: 'divider', text: pText(m[1]) })
      continue
    }
    if ((m = /^\.\.\.\s*(.*?)\s*(?:\.\.\.)?$/.exec(l))) {
      b.push({ t: 'delay', text: pText(m[1]) })
      continue
    }
    if ((m = /^\|\|(\d*)\|\|$/.exec(l)) || l === '|||') {
      b.push({ t: 'space', h: m?.[1] ? Math.min(400, Number(m[1])) : 20 })
      continue
    }
    // (among them messages with one end outside the diagram: `[-> A`, `A ->]`, `?-> A`)
    left.add(nums[k], l)
  }
  b.settle()
  // (the lines of a note that nothing closes are in no drawing)
  for (const x of [...frames, ...grouped, ...(noteLines ? [noteAt] : [])]) left.unclosed(x.line, x.l)
  // (sorting leaves those of one place as they were declared)
  b.s.participants.sort((p, q) => (p.order ?? 0) - (q.order ?? 0))
  return b.s
}

/**
 * `autonumber [start [step]] ["format"]`, `autonumber stop`, `autonumber resume [step] ["format"]`,
 * `autonumber inc A` (of 1.1.1, `A` is the first level).
 */
function autonumber(b: SequenceBuilder, rest: string): boolean {
  const quoted = /"([^"]*)"/.exec(rest)
  const format = quoted ? pText(quoted[1]) : undefined
  const words = (quoted ? rest.slice(0, quoted.index) : rest).trim().split(/\s+/).filter(Boolean)
  const op = words[0]?.toLowerCase()
  if (op === 'stop') b.autonumber('stop')
  else if (op === 'inc') b.increment(Math.max(0, (words[1] ?? 'A').toUpperCase().charCodeAt(0) - 65))
  else {
    if (op === 'resume') words.shift()
    if (words.some((w) => !/^\d+(?:[.;,:]\d+)*$/.test(w))) return false
    if (op === 'resume') b.autonumber('resume', { step: words[0] ? Number(words[0]) : undefined, format })
    else b.autonumber('start', { start: words[0]?.replace(/[;,:]/g, '.'), step: words[1] ? Number(words[1]) : undefined, format })
  }
  return true
}

// In the patterns of this file, a part that may be absent takes the white space before it: `(?:\s*x)?(?:\s*y)?\s*$`,
// not `\s*(x)?\s*(y)?$`. Written the second way, a run of spaces is shared out between the `\s*` in every way there
// is before the line is given up: with five of them, a line of 800 spaces took half a minute.
const ARROW = /^(\[|\]|[\w.$À-￿]+|"[^"]+")?\s*(<<?|[\\/]{1,2})?(-+|\.{1,2})(?:\[[^\]]*\](-*))?(>>?|[\\/]{1,2})?([ox](?=[\s"]))?(?:\s*(\[|\]|[\w.$À-￿]+|"[^"]+"))?(?:\s*(\+\+--|--\+\+|\+\+|--|\*\*|!!))?(?:\s*:\s*(.*))?\s*$/u

interface Message {
  from: string
  to: string
  text: string
  dashed: boolean
  /** its line is of dots, `..>` */
  dots: boolean
  head: MsgHead
  both: boolean
  act?: string
  /** its ends as they are written, from left to right, each with the name given there: `"Long name" as L <- B` */
  ends: [id: string, label?: string][]
}

/**
 * The message a line stands for. What is not drawn of it is passed over: the mark `{start}` of a time, the `&` of one
 * at the same time as the one before, the slant `->(30)`, the colour of its line and of its activation.
 */
function message(l: string): Message | null {
  const colon = /:(?!:)/.exec(l.replace(/"[^"]*"/g, (q) => ' '.repeat(q.length)))?.index ?? l.length
  // (most lines that are none have no arrow)
  if (!/[<>\\/]|-x\s/.test(l.slice(0, colon))) return null
  const named = new Map<string, string>()
  const head = l
    .slice(0, colon)
    .replace(/^(?:\{\w+\}\s*|&\s*)+/, '')
    .replace(/(->|<-)\(\d+\)(?=\s)|(?<=\s)\(\d+\)(?=<)/, '$1')
    .replace(/(?<=\s)#\w+(?=\s*$)/, '')
    .replace(/("[^"]*")\s+as\s+([\w.$]+)/g, (_, label: string, id: string) => {
      named.set(id, pText(label))
      return id
    })
  // "o->", "x<-", `o\\--`: marks before the arrow, a space after the name (`Hugo->B` is Hugo's)
  let before = ''
  const m = ARROW.exec(
    head.replace(/^(\S+)\s+([ox])(?=[<\\\/-])/, (_, name: string, mark: string) => {
      before = mark
      return name + ' '
    }) + l.slice(colon),
  )
  if (!m) return null
  const [, a, left, line, more, right, mark, z, act, text] = m
  if (!left && !right && mark !== 'x') return null
  if (!a || !z || /^[\[\]]$/.test(a) || /^[\[\]]$/.test(z)) return null
  const clean = (s: string) => s.replace(/^"(.*)"$/, '$1')
  const headOf = (s: string): MsgHead => (s === '>>' || s === '<<' ? 'open' : /[\\/]/.test(s) ? 'half' : 'filled')
  const back = !!left && !right
  return {
    from: clean(back ? z : a),
    to: clean(back ? a : z),
    dashed: line.length + (more?.length ?? 0) > 1 || line[0] === '.',
    dots: line[0] === '.',
    head: back ? (before === 'x' ? 'cross' : headOf(left)) : mark === 'x' ? 'cross' : headOf(right),
    both: !!left && !!right,
    act,
    text: pText(text ?? ''),
    ends: [clean(a), clean(z)].map((id) => [id, named.get(id)]),
  }
}

// ---------------------------------------------------------------- class, use case, component… (description diagrams)

const ELEMENT: Record<string, Shape> = dict({
  actor: 'actor', person: 'actor', usecase: 'ellipse', component: 'component', node: 'box3d', database: 'cylinder', cloud: 'cloud', folder: 'folder', frame: 'folder',
  package: 'folder', artifact: 'note', file: 'note', storage: 'stadium', queue: 'stadium', stack: 'rect', card: 'rect', rectangle: 'rect', agent: 'rect', label: 'none',
  boundary: 'circle', control: 'circle', entity: 'rect', collections: 'rect', hexagon: 'hexagon', interface: 'rect', circle: 'circle', port: 'point', portin: 'point', portout: 'point',
  action: 'rect', process: 'round', usecase_: 'ellipse', object: 'rect', map: 'rect', json: 'rect', diamond: 'diamond', state: 'round',
})
const CLASSES = new Set(['class', 'abstract', 'abstract class', 'interface', 'enum', 'annotation', 'struct', 'protocol', 'dataclass', 'record', 'entity', 'exception', 'metaclass', 'stereotype', 'object', 'map', 'json'])

const MARKS: Record<string, Head> = dict({
  '>': 'arrow', '<': 'arrow', '|>': 'triangle', '<|': 'triangle', '^': 'triangle', '*': 'diamond', o: 'odiamond', '#': 'odiamond', x: 'cross', '+': 'ocircle',
  '{': 'many', '}': 'many', '>>': 'open', '<<': 'open', '|o': 'zero-one', 'o|': 'zero-one', '||': 'one', '}o': 'zero-many', 'o{': 'zero-many', '}|': 'one-many', '|{': 'one-many',
})

/**
 * An end of a link. A name may have dashes and dots inside, not at its ends: those are the line's (`A--B` is A and
 * B, not `A-` and B), and a run of dashes is not shared out between two names and the line in every way there is.
 */
const NAME = String.raw`[\w$À-￿](?:[\w.$À-￿-]*[\w$À-￿])?`
const END = String.raw`\[\*\]|\[[^\]]+\]|\([^)]*\)|:[^:]+:|"[^"]+"|\(\)\s*"[^"]+"|\(\)\s*\w(?:[\w.]*\w)?|${NAME}`
const LINK = new RegExp(
  String.raw`^(${END})(?:\s*"([^"]*)")?\s*((?:<\||<<|\}o|\}\||\|o|\|\||[<*o#x+^}])?)([-.=~]+)(?:\[([^\]]*)\])?((?:up|down|left|right|u|d|l|r|le|ri|do)?)([-.=~]*)(?:\[([^\]]*)\])?((?:\|>|>>|o\{|\|\{|o\||\|\||[>*#+^{]|[ox](?=\s|\[|\(|"|:|$))?)(?:\s*"([^"]*)")?\s*(${END})\s*(?::\s*(.*))?$`,
  'u',
)

const OTHER_LINK = new RegExp(String.raw`^(${END})\s+([-.=~<>*o#x+^{}|()0@:_\\\/]+)\s+(?:"([^"]*)"\s+)?(${END})\s*(?::\s*(.*))?$`, 'u')

interface ClassInfo {
  kind: string
  /** the name given to it with `as`, and its types, `<T>`: a second declaration may say neither, and takes neither away */
  name?: string
  types?: string
  /** the page on which it has had a body `{ … }` */
  body?: number
  stereo?: string[]
  sections: { title?: string; rows: Member[] }[]
}

/** a member of a class, with what `{static}` and `{abstract}` say of it */
function member(l: string): Member {
  const text = l.replace(/\{(?:static|abstract|classifier|field|method)\}\s*/gi, '')
  return { text: pText(text), italic: /\{abstract\}/i.test(l), underline: /\{(?:static|classifier)\}/i.test(l) }
}

/** the stereotypes of a container that only say how it is drawn, `package A <<Cloud>> {` */
const SHAPE_NAME = /^«(?:node|rectangle|folder|frame|cloud|database|card|component|storage|artifact|file|stack|queue|agent|hexagon)»$/i

/** a line between the members of a class, with a title or without: `--`, `.. Getters ..` (`__init__()` is a member) */
const SEPARATOR = /^(--|==|\.\.|__)(?:(.*)\1)?$/

/** `<<(S,#FF7700) Service>>` as it is drawn, `«Service»`; the letter in its circle is not */
function stereotype(s: string): string {
  const name = s.replace(/^<<|>>$/g, '').replace(/^\s*\([^()]*\)/, '').trim()
  return name && `«${name}»`
}

/**
 * A stereotype (one does not run into the next), with the sign between it and the next one, `<<a>>, <<b>>`; or a name
 * between its signs, in which `<<` is text.
 */
const STEREOTYPE = /"[^"]*"|\([^()]*\)|\[[^\[\]]*\]|:[^:]*:|(<<(?:(?!<<|>>(?!>)).)+>>)(?:\s*[,;/|&+]\s*(?=<<))?/g

/** the `$tags` of a declaration (for `hide` and `remove`, which are left out) */
const DOLLAR_TAGS = /^((?:abstract\s+class|\w+)\s+(?:"[^"]*"|\[[^\]]*\]|\S+)(?:\s+as\s+\S+)?)(?:\s+\$\w+)+(?!\S)/

/** a declaration without its stereotypes, which stand after its name or between that and its `as`; and these as they are drawn */
function apart(l: string): { bare: string; kinds: string[] } {
  if (!l.includes('<<')) return { bare: l, kinds: [] }
  const kinds: string[] = []
  const bare = l.replace(STEREOTYPE, (all, one?: string) => (one ? (kinds.push(stereotype(one)), '') : all))
  // (the tags may stand behind them)
  return { bare: bare.replace(DOLLAR_TAGS, '$1'), kinds: kinds.filter(Boolean) }
}

/** `A::x --> B::y`: the ends are the classes, and the members are named at them */
const MEMBER_END = /(?<![\w$\u00C0-\uFFFF.])([\w$\u00C0-\uFFFF][\w.$\u00C0-\uFFFF]*)::("[^"]*"|[\w$\u00C0-\uFFFF]+(?:\([^()]*\))?)/g

/** the parents a declaration names: `class H extends I implements J, K` */
const PARENTS = /\s(extends|implements)\s+((?:"[^"]*"|[\w$\u00C0-\uFFFF][\w.$\u00C0-\uFFFF]*(?:<[^<>]*>)?)(?:\s*,\s*(?:"[^"]*"|[\w$\u00C0-\uFFFF][\w.$\u00C0-\uFFFF]*(?:<[^<>]*>)?))*)(?![\w.$\u00C0-\uFFFF])/g

/** what a name stands for, in the package `up` */
interface Spot {
  name: string
  /** in the drawing: the name by which the text first calls it, or with its packages where something else has that one */
  id: string
  up?: Spot
  has?: Map<string, Spot>
  /** the text opens it with `{`: it is drawn as a frame */
  frame?: boolean
}

/** before a name that counts from the outermost package, `.Order`: one sign, which the patterns take for a letter */
const OUTERMOST = '\uFFFE'

/** sets that sign for the dot of `.Base <|-- Person`, which is none of a line (`A .down. B`, `A .down.o B`, `A .o B`) */
const outermost = (l: string) =>
  l.replace(/"[^"]*"|<<[^<>]*>>|(?<=^|[\s,])\.(?!(?:up|down|left|right|le|ri|do|u|d|l|r)\.+[ox]?\s|(?<=\s\.)[ox]\s+[^\s:{<])(?=[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*(?:[\s,<]|$))/g, (x) => (x === '.' ? OUTERMOST : x))
/** and the dot for that sign */
const dotted = (name: string) => name.replace(OUTERMOST, '.')

/**
 * The names of a diagram of classes or objects, as PlantUML reads them: `Order` in the package `shop` is another class
 * than `Order` in the package `archive`. A name alone is the one thing that has it, in whatever package, or else one of
 * the package the line stands in. With packages, `shop.Order`, it counts from the outermost if that has the first of
 * them, or else from where the line stands.
 */
class Names {
  readonly top: Spot = { name: '', id: '' }
  /** the first thing that has a name, and whether others have it */
  private known = new Map<string, { first: Spot; more: boolean }>()
  private ids = new Set([''])

  constructor(readonly sep: string) {}

  /** `own`: the line declares it. Then it is of the package that line stands in, whoever else has the name */
  find(name: string, here: Spot, own: boolean): Spot {
    const bare = name.startsWith(OUTERMOST) ? name.slice(1) : this.sep !== '.' && name.startsWith(this.sep) ? name.slice(this.sep.length) : name
    let parts = bare.split(this.sep)
    // (`0..*`, `e.g.`: no name of packages)
    if (!parts.every((x) => x.trim())) parts = [bare]
    let at = bare !== name || (parts.length > 1 && this.top.has?.has(parts[0])) ? this.top : here
    const k = parts.length === 1 && !own && bare === name ? this.known.get(bare) : undefined
    if (k && !k.more && k.first !== here) at = k.first
    else for (const part of parts) at = this.child(at, part)
    if (!at.id) {
      at.id = this.ids.has(bare) ? this.below(this.top, at) : bare
      while (this.ids.has(at.id)) at.id = OUTERMOST + at.id
      this.ids.add(at.id)
    }
    return at
  }

  private child(up: Spot, name: string): Spot {
    let spot = up.has?.get(name)
    if (!spot) {
      spot = { name, id: '', up }
      ;(up.has ??= new Map()).set(name, spot)
      const k = this.known.get(name)
      if (k) k.more = true
      else this.known.set(name, { first: spot, more: false })
    }
    return spot
  }

  /** the name of `spot` with the packages it is in, up to `outer` */
  below(outer: Spot, spot: Spot): string {
    const parts: string[] = []
    for (let s = spot; s !== outer && s.up; s = s.up) parts.push(s.name)
    return parts.reverse().join(this.sep)
  }
}

/** an element that diagrams of classes and objects do not have, declared or at an end of a link (`(A, B)` they have) */
const NO_CLASS = /^(?:\[|\((?![^(),]+,[^(),]+\)\s*[-.])|:|(?:actor|usecase|component|node|database|cloud|folder|frame|artifact|file|storage|queue|stack|card|rectangle|agent|label|boundary|control|collections|hexagon|person|port|portin|portout|action|process|state)\s+(?!"[^"]*"\s*(?:[-.=*o]|<(?!<)))["\[(\w$\u00C0-\uFFFF])|[-.=~>*#+^}|]\s*(?:"[^"]*"\s*)?(?:\[[^\[\]]+\]|\((?![^(),]+,[^(),]+\))[^()]+\)|:[^:]+:)(?:\s*:.*)?$/

/** whether a text is one of classes or objects, where a name is one in its package only (`map` and `json` stand among components too) */
function ofClasses(lines: string[]): boolean {
  /** the end of the note or body the lines are in: `label varchar` is a row of an entity */
  let end: RegExp | undefined
  let elements = false
  for (const l of lines) {
    if (end) end = end.test(l) ? undefined : end
    else if (/^note\b/i.test(l)) end = /(?<!:):(?!:)|^note\s+"/i.test(l) ? undefined : /^end\s*note$/i
    else if (/^(?:entity|interface|map|json)\b.*\{$/.test(l)) end = /^\}$/
    else if (/^(?:abstract|class|enum|annotation|struct|protocol|exception|metaclass|stereotype|dataclass|record|object)\s+["\w$\u00C0-\uFFFF]/.test(l)) return true
    else elements ||= NO_CLASS.test(l)
  }
  return !elements
}

/** `pages`: the line of each `newpage` */
function description({ lines, nums, left }: Read, dir?: 'LR' | 'TB', separator?: string, pages: number[] = []) {
  left.what = 'PlantUML diagram'
  const members = separator !== '::'
  // (among components and use cases a name is one in the whole text, unless the text names a separator)
  const classes = ofClasses(lines)
  const sep = separator ? (/^none$/i.test(separator) ? '' : members ? separator : '\u2237') : classes ? '.' : ''
  const names = sep ? new Names(sep) : undefined
  /** the lines that opened the containers, the body and the note that are not closed yet */
  const opened: { line: number; l: string }[] = []
  let bodyAt = { line: 0, l: '' }
  let noteAt = { line: 0, l: '' }
  const b = new GraphBuilder(dir ?? 'TB', 'rect')
  const info = new Map<string, ClassInfo>()
  const ns: string[] = []
  const stackKinds: string[] = []
  /** the containers that may be left without anything in them, each with the shape it then has */
  const containers = new Map<string, Shape>()
  let body: { id: string; c: ClassInfo } | null = null
  let noteLines: string[] | null = null
  let noteTarget: string | undefined
  let noteId = ''
  let notes = 0
  let anon = 0
  const cur = () => ns[ns.length - 1]
  /** the packages that are open, from the outermost on: one for each of `ns`, which has `together` too */
  const within: Spot[] = names ? [names.top] : []
  /** what `name` stands for in this line; `own`: the line declares it */
  const find = (name: string, own = false): Spot => names?.find(name, within[within.length - 1], own) ?? { name: dotted(name), id: dotted(name) }
  /**
   * the frame of an element, where it goes in it (`at`: a `together` maybe), and what it says there: its `label`, or where
   * that is the name alone (`code`), the name without the packages whose frames are drawn around it
   */
  const seat = (spot: Spot, code = '', label = code): { frame?: string; at?: string; text: string } => {
    const text = label === code ? undefined : dotted(label)
    if (!names) return { at: cur(), text: text ?? spot.name }
    let up = spot.up!
    while (!up.frame && up.up) up = up.up
    const frame = up.id || undefined
    return { frame, at: up === within[within.length - 1] ? cur() : frame, text: text ?? names.below(up, spot) }
  }
  /** an element written in a link or a declaration: its id (created when new) */
  const element = (raw: string): string => {
    let t = raw.trim()
    let m: RegExpExecArray | null
    if (t === '(*)') return 'start'
    if ((m = /^\[(.+)\]$/.exec(t))) return ensure(m[1], 'component')
    if ((m = /^\((.*)\)$/.exec(t))) return ensure(m[1], 'ellipse')
    if ((m = /^:(.+):$/.exec(t))) return ensure(m[1], 'actor')
    if ((m = /^\(\)\s*"?([^"]+)"?$/.exec(t))) return ensure(m[1], 'circle')
    return ensure(t.replace(/^"(.*)"$/, '$1'))
  }
  const ensure = (name: string, shape?: Shape) => {
    // (in quotes a space at its end is a part of the name: `"Order "` is not `Order`)
    const spot = find(shape ? name.trim() : name)
    if (!b.has(spot.id) && !b.isCluster(spot.id)) {
      const { at, text } = seat(spot)
      b.node(spot.id, { label: pText(text), shape }, at)
    }
    return spot.id
  }
  /** the element declared or linked last, which a note without a name is of */
  let lastElement: string | undefined
  /** the braces open within a body of `json` or `map` */
  let depth = 0
  const noteStyle = { fill: '#fff6c8', stroke: '#c9a227' }
  /** `note on link`: written at the link before it */
  const onLink = (text: string) => {
    const e = b.g.edges[b.g.edges.length - 1]
    if (e) e.label = [e.label, pText(text)].filter(Boolean).join('\n')
  }
  let linkNote = false
  let page = 0
  for (let [k, l] of lines.entries()) {
    while (nums[k] > pages[page]) page++
    if (noteLines) {
      if (/^end\s*note$/i.test(l)) {
        if (linkNote) onLink(noteLines.join('\n'))
        else {
          b.node(noteId, { label: pText(noteLines.join('\n')), shape: 'note', style: { ...noteStyle } }, cur())
          if (noteTarget) b.edge({ from: noteTarget, to: noteId, line: 'dashed', head: 'none' })
        }
        noteLines = null
      } else noteLines.push(l)
      continue
    }
    if (body) {
      if (l === '}' && !depth) {
        body = null
        continue
      }
      if (body.c.kind === 'json' || body.c.kind === 'map') depth += (/[{\[]$/.test(l) ? 1 : 0) - (/^[}\]],?$/.test(l) ? 1 : 0)
      const part = SEPARATOR.exec(l)
      if (part) {
        const title = /[^-=._\s]/.test(part[2] ?? '') ? pText(part[2]).replace(/\s*\n\s*/g, ' ') : undefined
        const [first, ...more] = body.c.sections
        // (a title before the first member stands on the line under the name)
        if (title && !more.length && !first.rows.length && !first.title) first.title = title
        else body.c.sections.push({ title, rows: [] })
      } else body.c.sections[body.c.sections.length - 1].rows.push(member(l))
      continue
    }
    let m: RegExpExecArray | null
    const asWritten = { line: nums[k], l }
    // (`::` is between the parts of a name when the text says so: one character to the patterns, shown as written)
    if (!members) l = l.replace(/::/g, '\u2237')
    if (l === '}' || /^end\s*(package|namespace|rectangle|node|folder|frame|together)$/i.test(l)) {
      // (one too many: named, as it closes nothing)
      if (ns.pop() === undefined) left.add(nums[k], l)
      else if (names) within.pop()
      stackKinds.pop()
      opened.pop()
      continue
    }
    // note
    linkNote = false
    if ((m = /^note(?:\s+(?:left|right|top|bottom))?\s+on\s+link(?:\s*#\w+)?(?:\s*:\s*(.*))?$/i.exec(l))) {
      if (m[1] !== undefined) onLink(m[1])
      else {
        noteLines = []
        noteAt = asWritten
        linkNote = true
      }
      continue
    }
    // without a name: of the element before it
    if ((m = /^note\s+(?:left|right|top|bottom)(?:\s*#\w+)?(?:\s*:\s*(.*))?$/i.exec(l))) {
      const nid = `__note${notes++}`
      if (m[1] !== undefined) {
        b.node(nid, { label: pText(m[1]), shape: 'note', style: { ...noteStyle } }, cur())
        if (lastElement) b.edge({ from: lastElement, to: nid, line: 'dashed', head: 'none' })
      } else {
        noteLines = []
        noteAt = asWritten
        noteTarget = lastElement
        noteId = nid
      }
      continue
    }
    if ((m = /^note\s+(left|right|top|bottom)(?:\s+of)?\s+(\[[^\]]*\]|\([^)]*\)|"[^"]*"(?:::\S+?)?|\S+?(?:::"[^"]*")?)(?:\s*#\w+)?(?:\s*(?<!:):(?!:)\s*(.*))?\s*$/i.exec(l))) {
      const target = element(outermost(members ? m[2].replace(/::.*$/, '') : m[2]))
      const nid = `__note${notes++}`
      if (m[3] !== undefined) {
        b.node(nid, { label: pText(m[3]), shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } }, cur())
        b.edge({ from: target, to: nid, line: 'dashed', head: 'none' })
      } else {
        noteLines = []
        noteAt = asWritten
        noteTarget = target
        noteId = nid
      }
      continue
    }
    if ((m = /^note\s+"([^"]*)"\s+as\s+(\S+)$/i.exec(l))) {
      b.node(find(m[2], true).id, { label: pText(m[1]), shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } }, cur())
      continue
    }
    if ((m = /^note\s+as\s+(\S+)$/i.exec(l))) {
      noteLines = []
      noteAt = asWritten
      noteTarget = undefined
      noteId = find(m[1], true).id
      continue
    }
    l = l.replace(DOLLAR_TAGS, '$1')
    // the business variants `usecase/`, `actor/`, `(name)/`, `:name:/`: drawn as the others
    l = l.replace(/^(actor|usecase)\//, '$1').replace(/^(\([^)]*\)|:[^:]+:)\//, '$1')
    if (/^(abstract|class|interface|enum|entity|struct|protocol|exception|metaclass|stereotype|annotation|object|package|namespace)\s/.test(l)) l = outermost(l)
    // `extends` / `implements`: read off the declaration, and drawn as the arrows they stand for
    let parents: { name: string; dashed: boolean }[] | undefined
    if (/^(abstract|class|interface|enum|entity|struct|protocol|exception|metaclass|stereotype|annotation)\s/.test(l) && /\s(extends|implements)\s/.test(l)) {
      // (not from inside a quoted name, nor from a generic: `Foo<? extends Element>`)
      const quoted = [...l.matchAll(/"[^"]*"|<(?:[^<>]|<[^<>]*>)*>/g)].map((q) => [q.index, q.index + q[0].length])
      l = l.replace(PARENTS, (all: string, how: string, list: string, at: number) => {
        if (quoted.some(([from, to]) => at > from && at < to)) return all
        for (const name of list.split(',')) (parents ??= []).push({ name: name.trim().replace(/^"(.*)"$/, '$1'), dashed: how === 'implements' })
        return ''
      })
    }
    const { bare, kinds } = apart(l)
    // container: package "Name" { / rectangle System {
    if ((m = /^(package|namespace|rectangle|node|folder|frame|cloud|database|component|card|storage|artifact|file|stack|queue|agent|hexagon|action|process|together)(?:\s*(?:"([^"]*)"|([^\s{<#]+)))?(?:\s*as\s+("[^"]*"|[^\s"]+))?(?:\s*(#\S+))?\s*\{$/.exec(bare))) {
      const kind = m[1].toLowerCase()
      const first = m[2] ?? m[3] ?? ''
      const as = m[4]?.replace(/^"(.*)"$/, '$1')
      // (`package os as "Order service" {`: the name in quotes is the one it shows)
      const swapped = m[3] !== undefined && as !== m[4]
      const label = swapped ? as! : first
      const code = swapped ? first : as ?? (first || `__group${anon++}`)
      // (`together` is no package: what is in it is in the one around it)
      const here = within[within.length - 1]
      const spot = kind === 'together' ? here : find(code, true)
      const cid = kind === 'together' ? code : spot.id
      // (a frame stands where it is written: of its name the packages around it there are left out)
      let text = names?.below(here, spot) ?? dotted(code)
      // (written again it stays as it is, or goes into its package if it is there now: `package a.b {`, then `b` in `a`)
      const again = kind !== 'together' && spot.frame
      const moves = again && here.frame && !b.isIn(cid, here.id) && text !== names!.below(names!.top, spot)
      if (again && !moves) text = cid
      const name = kind === 'together' ? '' : (label === code && b.named(cid)) || pText(label === code ? text : dotted(label))
      const c = b.cluster(cid, [...kinds.filter((x) => !SHAPE_NAME.test(x)), name].join('\n'), cur())
      if (moves && !b.isIn(cur(), cid)) c.parent = cur()
      const fill = m[5] ? color(m[5].slice(1)) ?? color(m[5]) : undefined
      if (fill) c.style = { fill }
      if (kind === 'together') c.style = { fill: 'none', stroke: 'none' }
      ns.push(cid)
      if (names) {
        if (kind !== 'together') spot.frame = true
        within.push(spot)
      }
      stackKinds.push(kind)
      opened.push(asWritten)
      if (kind !== 'together') containers.set(cid, ELEMENT[kind] ?? 'rect')
      continue
    }
    // class-like declaration
    if ((m = /^(abstract\s+class|abstract|class|interface|enum|annotation|struct|protocol|entity|exception|metaclass|stereotype|dataclass|record|object|map|json)\s+("[^"]+"|[^\s{<#"]+)(?:\s+as\s+("[^"]+"|[^\s{<#]+))?(?:\s*<([^>]+)>)?(?:\s*(#\S+))?(?:\s*(\{))?(?:\s*(\}))?\s*$/.exec(bare)) && CLASSES.has(m[1].toLowerCase().replace(/\s+/, ' '))) {
      const kind = m[1].toLowerCase().replace(/\s+/, ' ')
      const { id: code, label } = nameAlias(m[3] ? `${m[2]} as ${m[3]}` : m[2])
      const spot = find(code, true)
      const cid = spot.id
      const { frame, at, text } = seat(spot, code, label)
      const c: ClassInfo = info.get(cid) ?? { kind, sections: [{ rows: [] }, { rows: [] }] }
      if (label !== code) c.name ??= text
      if (m[4]) c.types = `<${m[4]}>`
      const n = b.node(cid, { label: pText(c.name ?? text) + (c.types ?? ''), shape: 'rect' }, at)
      // (one that a link named before its package was opened goes into it)
      if (!b.isIn(n.cluster, frame)) n.cluster = at
      c.kind = kind
      if (kinds.length) c.stereo = kinds
      const fill = m[5] ? color(m[5].slice(1)) ?? color(m[5]) : undefined
      if (fill) b.node(cid).style = { fill }
      info.set(cid, c)
      lastElement = cid
      depth = 0
      for (const { name, dashed } of parents ?? []) {
        const generic = /<[^<>]*>$/.exec(name)?.[0] ?? ''
        const spot = find(name.slice(0, name.length - generic.length), true)
        const pid = spot.id
        if (!b.has(pid) && !b.isCluster(pid)) {
          const { at, text } = seat(spot)
          b.node(pid, { label: pText(text) + generic, shape: 'rect' }, at)
          info.set(pid, { kind: dashed ? 'interface' : kind === 'interface' ? 'interface' : 'class', sections: [{ rows: [] }, { rows: [] }] })
        }
        b.edge({ from: pid, to: cid, tail: 'triangle', head: 'none', line: dashed ? 'dashed' : 'solid' })
      }
      if (m[6] && !m[7]) {
        // (one that has members already keeps them: a second body goes on where the first ended, but on a new page, which
        // tells of the class anew)
        if (c.body !== page) c.sections = [{ rows: c.body === undefined ? c.sections.flatMap((s) => s.rows) : [] }]
        c.body = page
        body = { id: cid, c }
        bodyAt = asWritten
      }
      continue
    }
    // element declaration (`Database --> Server` is a link of what is called so)
    if (!(/^\w+\s+[-.=~<*o#x+^}|]/.test(l) && LINK.test(l)) && (m = /^(actor\/?|usecase\/?|component|node|database|cloud|folder|frame|package|artifact|file|storage|queue|stack|card|rectangle|agent|label|boundary|control|entity|collections|hexagon|interface|circle|person|port|portin|portout|action|process|diamond|state|circle|\(\)|<>)\s+(.+)$/i.exec(bare))) {
      const kind = m[1].toLowerCase().replace('/', '')
      let rest = m[2].trim()
      const col = /\s+(#[\w]+)\s*$/.exec(rest)
      if (col) rest = rest.slice(0, col.index).trim()
      const { id: code, label } = nameAlias(rest)
      const spot = find(code, true)
      const id = spot.id
      const { at, text: name } = seat(spot, code, label)
      const shape = kind === 'usecase' ? 'ellipse' : kind === 'actor' ? 'actor' : kind === '()' ? 'circle' : kind === '<>' ? 'diamond' : (ELEMENT[kind] ?? 'rect')
      const text = [pText(name), ...kinds].join('\n')
      // (a port is a small mark, with its name beside it)
      const n = b.node(id, { label: text, shape, xlabel: shape === 'point' ? text : undefined }, at)
      const fill = col ? color(col[1].slice(1)) ?? color(col[1]) : undefined
      if (fill) n.style = { ...n.style, fill }
      lastElement = id
      continue
    }
    // shorthand elements alone on a line, and names declared without a kind: `(name) as x << s >>`, `"Name" as x`
    if ((m = /^(\[[^\]]+\]|\([^)]+\)|:[^:]+:|"[^"]*"(?=\s+as\s)|[\w.$\u00C0-\uFFFF]+)(?:\s+as\s+(\([^)]*\)|"[^"]*"|[^\s<"]+))?(?:\s*#\w+)?\s*$/.exec(bare)) && (kinds.length || /^["([:]/.test(bare))) {
      const [, first, as] = m
      const { id: code, label } = nameAlias(as ? `${first} as ${as}` : first)
      const spot = find(code)
      const id = spot.id
      const { at, text } = seat(spot, code, label)
      const shape: Shape = /^\(/.test(first) || as?.startsWith('(') ? 'ellipse' : first.startsWith(':') ? 'actor' : first.startsWith('[') ? 'component' : 'rect'
      const known = b.has(id) ? b.get(id)! : undefined
      b.node(id, { label: [pText(text), ...kinds].join('\n'), shape: known?.shape ?? shape }, at)
      lastElement = id
      continue
    }
    // Class : member (before the links: `com.shop.Order : total` is none of `com.shop` with `Order`, as `A.B : uses` is
    // one of the components A and B)
    if ((m = /^(\.?[\w$\u00C0-\uFFFF]+(?:\.[\w$\u00C0-\uFFFF]+)*)\s*:(?!:)\s*(.+)$/.exec(l)) && (classes || !LINK.test(l))) {
      const id = ensure(outermost(m[1]))
      const c = info.get(id) ?? { kind: 'class', sections: [{ rows: [] }, { rows: [] }] }
      info.set(id, c)
      const mem = member(m[2])
      if (mem.text.includes('(') && c.sections.length > 1) c.sections[1].rows.push(mem)
      else c.sections[0].rows.push(mem)
      continue
    }
    const ends: (string | undefined)[] = []
    let link = l
    if (members && l.includes('::')) {
      // (the colon of a label is not one of these: it stands alone)
      const colon = /(?<!:):(?!:)/.exec(l)?.index ?? l.length
      link =
        l.slice(0, colon).replace(MEMBER_END, (_, name: string, member: string, at: number) => {
          ends[at ? 1 : 0] = member.replace(/^"(.*)"$/, '$1')
          return name
        }) + l.slice(colon)
    }
    // the colour of one link: not drawn
    link = link.replace(/(?<=[^\s:])\s+#\w+(?=\s*$|\s+:\s)/, '')
    // (not in a label, `runs on .NET`)
    const end = /(?<!:):(?!:)/.exec(link.replace(/"[^"]*"/g, (q) => '"'.repeat(q.length)))?.index ?? link.length
    link = outermost(link.slice(0, end)) + link.slice(end)
    // `Shop [id: Long] --> Item`: a qualifier, named at its end; `"owner"/role`
    link = link.replace(/^([\w.$\u00C0-\uFFFF]+)\s+\[([^\[\]]*)\](?=\s*(?:"|-|\.\.|<))/, (_, name: string, q: string) => {
      ends[0] = q
      return name
    })
    link = link.replace(/"([^"]*)"\s*\/\s*("[^"]*"|\w+)/g, (_, a: string, role: string) => `"${a} / ${role.replace(/"/g, '')}"`)
    if ((m = LINK.exec(link))) {
      const [, ra, la, lm, l1, , dirWord, l2, , rm, lb, rz, label] = m
      let a = element(ra)
      let z = element(rz)
      const line = l1 + l2
      let tail = lm ? MARKS[lm] ?? 'none' : 'none'
      let head = rm ? MARKS[rm] ?? 'none' : 'none'
      let tl = la ?? ends[0]
      let hl = lb ?? ends[1]
      // "up" / "left": laid out the other way round
      if (/^(up|u|left|l|le)$/i.test(dirWord)) {
        ;[a, z] = [z, a]
        ;[tail, head] = [head, tail]
        ;[tl, hl] = [hl, tl]
      }
      const e: GEdge = { from: a, to: z, head, tail, line: line.includes('.') ? 'dashed' : line.includes('=') ? 'thick' : line.includes('~') ? 'dotted' : 'solid' }
      // (a lone `<` or `>` at an end of the label says which way it is read: not drawn)
      if (label) e.label = pText(guillemets(label).replace(/(?:^|\s)[<>]\s*$|^\s*[<>](?=\s|$)\s*/g, ''))
      if (tl) e.tailLabel = pText(tl)
      if (hl) e.headLabel = pText(hl)
      b.edge(e)
      lastElement = z
      continue
    }
    // other arrows (lollipops and sockets `-(0)-`, `0)--`, `->x`): drawn as a line, its end a ring where one is written
    if ((m = OTHER_LINK.exec(link.replace(/(?<=[-.~=])(?:up|down|left|right|le|ri|do|u|d|l|r)(?=[-.~=()0<>])/g, ''))) && /[-.=~]/.test(m[2])) {
      const a = element(m[1])
      const z = element(m[4])
      const ring = (part: string): Head => (/[0()@]/.test(part) ? 'ocircle' : /</.test(part) ? 'arrow' : />/.test(part) ? 'arrow' : /x/.test(part) ? 'cross' : 'none')
      const mid = m[2].search(/[-.=~]/)
      b.edge({ from: a, to: z, tail: ring(m[2].slice(0, mid)), head: ring(m[2].slice(mid)), line: m[2].includes('.') ? 'dashed' : 'solid', label: m[5] || m[3] ? pText(m[5] ?? m[3]) : undefined })
      continue
    }
    left.add(asWritten.line, asWritten.l)
  }
  for (const x of [...opened, ...(body ? [bodyAt] : []), ...(noteLines ? [noteAt] : [])]) left.unclosed(x.line, x.l)
  // a container with nothing in it is an element of its kind (the innermost first: its parent then holds it)
  for (const [id, shape] of [...containers].reverse()) b.dissolve(id, shape)
  if (!members) for (const x of [...b.g.nodes, ...b.g.clusters]) x.label = x.label.replace(/\u2237/g, '::')
  // start / end of old-style activity links
  const start = b.get('start')
  if (start && start.label === 'start' && b.g.edges.some((e) => e.from === 'start' || e.to === 'start')) {
    start.shape = 'start'
    start.label = ''
    const ins = b.g.edges.filter((e) => e.to === 'start')
    if (ins.length) {
      b.node('__end', { shape: 'end', label: '' })
      for (const e of ins) e.to = '__end'
    }
  }
  for (const n of b.g.nodes) {
    const c = info.get(n.id)
    if (!c) continue
    const header: string[][] = []
    const kind = c.kind === 'interface' ? 'interface' : c.kind === 'enum' ? 'enumeration' : c.kind === 'annotation' ? 'annotation' : c.kind === 'abstract' || c.kind === 'abstract class' ? 'abstract' : undefined
    for (const x of c.stereo ?? (kind ? [`«${kind}»`] : [])) header.push([x])
    for (const x of n.label.split('\n')) header.push([x])
    const sections: Section[] = [{ rows: header, bold: true, center: true, italic: c.kind.startsWith('abstract') }]
    for (const s of c.sections) sections.push(memberSection(s.rows, s.title))
    n.sections = sections
  }
  return b.g
}

// ---------------------------------------------------------------- state

const STATE_END = String.raw`\[\*\]|(?:[\w$\u00C0-\uFFFF]+)?\[H\*?\]|"[^"]+"|[\w$\u00C0-\uFFFF](?:[\w.$\u00C0-\uFFFF]*[\w$\u00C0-\uFFFF])?`
const STATE_LINK = new RegExp(String.raw`^(${STATE_END})\s*(<?)(-+|\.+)(?:\[[^\]]*\])?((?:up|down|left|right|u|d|l|r)?)(?:\[[^\]]*\])?(-*|\.*)(?:\[[^\]]*\])?(>?)\s*(${STATE_END})\s*(?::\s*(.*))?$`, 'u')

function state({ lines, nums, left }: Read, dir?: 'LR' | 'TB') {
  left.what = 'PlantUML state diagram'
  /** the lines that opened the states in `scope`, and the note or `json` being read */
  const opened: { line: number; l: string }[] = []
  let openAt = { line: 0, l: '' }
  const b = new GraphBuilder(dir ?? 'TB', 'round')
  const scope: string[] = []
  const desc = new Map<string, string[]>()
  let notes = 0
  let noteLines: string[] | null = null
  let noteFor: string | undefined
  const cur = () => b.inside(scope[scope.length - 1])
  const st = (raw: string, asTarget: boolean): string => {
    const id = raw.trim().replace(/^"(.*)"$/, '$1')
    if (id === '[*]') {
      const sid = `${cur() ?? ''}__${asTarget ? 'end' : 'start'}`
      b.node(sid, { label: '', shape: asTarget ? 'end' : 'start' }, cur())
      return sid
    }
    if (!b.isCluster(id) && !b.has(id)) {
      // `[H]`, `[H*]`: the history of the state it is written in, or of the one named before it
      const history = /\[(H\*?)\]$/.exec(id)
      b.node(id, history ? { label: history[1], shape: 'circle' } : { label: pText(id) }, cur())
    }
    return id
  }
  /** `json name {` … `}`: its lines, as the rows of a box */
  let json: { rows: string[]; depth: number } | null = null
  let linkNote = false
  for (const [k, l] of lines.entries()) {
    if (noteLines) {
      if (/^end\s*note$/i.test(l)) {
        const e = b.g.edges[b.g.edges.length - 1]
        const nid = `__note${notes++}`
        if (linkNote && e) e.label = [e.label, pText(noteLines.join('\n'))].filter(Boolean).join('\n')
        else b.node(nid, { label: pText(noteLines.join('\n')), shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } }, cur())
        if (noteFor) b.edge({ from: noteFor, to: nid, line: 'dashed', head: 'none' })
        noteLines = null
      } else noteLines.push(l)
      continue
    }
    if (json) {
      if (l === '}' && !json.depth) json = null
      else {
        json.rows.push(l)
        json.depth += (/[{\[]$/.test(l) ? 1 : 0) - (/^[}\]],?$/.test(l) ? 1 : 0)
      }
      continue
    }
    let m: RegExpExecArray | null
    const asWritten = { line: nums[k], l }
    // concurrent regions, side by side as Mermaid's
    if (l === '--' || l === '||') {
      const c = scope[scope.length - 1]
      if (c !== undefined) b.part(c)
      else left.add(nums[k], l)
      continue
    }
    if ((m = /^json\s+("[^"]+"|[^\s{]+)\s*\{$/i.exec(l))) {
      const id = st(m[1], false)
      json = { rows: [], depth: 0 }
      openAt = asWritten
      desc.set(id, json.rows)
      continue
    }
    if ((m = /^(?:frame|package)\s+("[^"]+"|[^\s{<#"]+)(?:\s*#\w+)?\s*\{$/i.exec(l))) {
      const id = m[1].replace(/^"(.*)"$/, '$1')
      b.cluster(id, pText(id), cur())
      scope.push(id)
      opened.push(asWritten)
      continue
    }
    if ((m = /^note\s+"([^"]*)"\s+as\s+(\S+)$/i.exec(l))) {
      b.node(m[2], { label: pText(m[1]), shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } }, cur())
      continue
    }
    linkNote = false
    if ((m = /^note(?:\s+(?:left|right|top|bottom))?\s+on\s+link(?:\s*#\w+)?(?:\s*:\s*(.*))?$/i.exec(l))) {
      const e = b.g.edges[b.g.edges.length - 1]
      if (m[1] !== undefined) {
        if (e) e.label = [e.label, pText(m[1])].filter(Boolean).join('\n')
      } else {
        noteLines = []
        noteFor = undefined
        openAt = asWritten
        linkNote = true
      }
      continue
    }
    // a state and its description on one line
    if ((m = /^state\s+("[^"]+"|[^\s{<#":]+)(?:\s+as\s+("[^"]+"|[^\s{<#:]+))?(?:\s*<<[\w*]+>>)?(?:\s*#\w+)?\s*:\s*(.*)$/i.exec(l))) {
      const { id, label } = nameAlias(m[2] ? `${m[1]} as ${m[2]}` : m[1])
      if (!b.isCluster(id)) b.node(id, { label: pText(label) }, cur())
      desc.set(id, [...(desc.get(id) ?? []), pText(m[3])])
      continue
    }
    if ((m = /^state\s+("[^"]+"|[^\s{<#"]+)(?:\s+as\s+("[^"]+"|[^\s{<#]+))?(?:\s*(<<([\w*]+)>>))?(?:\s*(#\S+))?(?:\s*(\{))?\s*(\})?$/i.exec(l))) {
      const { id, label } = nameAlias(m[2] ? `${m[1]} as ${m[2]}` : m[1])
      const kind = m[4]?.toLowerCase()
      if (m[6]) {
        const c = b.cluster(id, (label === id && b.named(id)) || pText(label), cur())
        const ground = m[5] ? color(m[5].slice(1)) ?? color(m[5]) : undefined
        if (ground) c.style = { fill: ground }
        if (!m[7]) {
          scope.push(id)
          opened.push(asWritten)
        }
        continue
      }
      const history = kind?.startsWith('history')
      const shape: Shape | undefined =
        kind === 'fork' || kind === 'join' ? 'bar' : kind === 'choice' ? 'diamond' : kind === 'start' || kind === 'entrypoint' ? 'start' : kind === 'end' || kind === 'exitpoint' ? 'end' : history ? 'circle' : undefined
      if (b.isCluster(id)) {
        // (named or coloured after what is in it was told)
        const c = b.cluster(id, label === id ? '' : pText(label))
        const fill = m[5] ? color(m[5].slice(1)) ?? color(m[5]) : undefined
        if (fill) c.style = { fill }
        continue
      }
      // (the points where a composite state is entered and left have their names beside them)
      b.node(id, { label: history ? (kind!.endsWith('*') ? 'H*' : 'H') : shape ? '' : pText(label), shape, xlabel: /^(?:entry|exit)point$/.test(kind ?? '') ? pText(label) : undefined }, cur())
      const fill = m[5] ? color(m[5].slice(1)) ?? color(m[5]) : undefined
      if (fill) b.node(id).style = { fill }
      continue
    }
    if (l === '}') {
      if (scope.pop() === undefined) left.add(nums[k], l)
      opened.pop()
      continue
    }
    if ((m = /^note\s+(left|right|top|bottom)\s+of\s+(\S+)\s*(?::\s*(.*))?$/i.exec(l))) {
      if (m[3] !== undefined) {
        const nid = `__note${notes++}`
        b.node(nid, { label: pText(m[3]), shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } }, cur())
        b.edge({ from: st(m[2], false), to: nid, line: 'dashed', head: 'none' })
      } else {
        noteLines = []
        openAt = asWritten
        noteFor = st(m[2], false)
      }
      continue
    }
    // (the name before the line does not end with a dot: the dots are the line's, `A..>B` is A and B. Marks at the
    // ends of an arrow, `x->`, `->o`, are not drawn)
    const bare = l.replace(/(?<=\s)[xo](?=<?[-.])|(?<=>)[xo](?=\s)/g, '')
    if ((m = STATE_LINK.exec(bare)) && !!m[2] !== !!m[6]) {
      const [, from, left, line, word, , , to, label] = m
      // `A <-- B` goes from B to A
      let a = st(left ? to : from, false)
      let z = st(left ? from : to, true)
      let rev = false
      if (/^(up|u|left|l)$/i.test(word)) {
        ;[a, z] = [z, a]
        rev = true
      }
      b.edge({ from: a, to: z, head: rev ? 'none' : 'arrow', tail: rev ? 'arrow' : 'none', line: line.includes('.') ? 'dashed' : 'solid', label: label ? pText(label) : undefined })
      continue
    }
    // a state named alone
    if (/^"[^"]+"$|^\[H\*?\]$/.test(l)) {
      st(l, false)
      continue
    }
    if ((m = /^([\w.$À-￿]+)\s*:\s*(.+)$/u.exec(l))) {
      st(m[1], false)
      desc.set(m[1], [...(desc.get(m[1]) ?? []), pText(m[2])])
      continue
    }
    left.add(nums[k], l)
  }
  for (const x of noteLines || json ? [...opened, openAt] : opened) left.unclosed(x.line, x.l)
  // a composite state with nothing in it is a state (the innermost first)
  for (const c of [...b.g.clusters].reverse()) if (!c.id.includes('\u0000')) b.dissolve(c.id, 'round')
  for (const n of b.g.nodes) {
    const d = desc.get(n.id)
    if (d && n.shape === 'round') n.sections = [{ rows: n.label.split('\n').map((x) => [x]), bold: true, center: true }, { rows: d.map((x) => [x]) }]
  }
  // (what is said of a composite state stands under its name)
  for (const c of b.g.clusters) c.label = [c.label, ...(desc.get(c.id) ?? [])].join('\n')
  return b.g
}

// ---------------------------------------------------------------- activity (new syntax)

interface Exit {
  from: string
  label?: string
}

/**
 * The words of an activity diagram that PlantUML lets end with a `;`, alone or after the brackets of a condition (an
 * action begins with `:`, and its `;` is its own end).
 */
const ENDED = /^((?:start|stop|end|kill|detach|break|repeat|fork(?:\s+again)?|split(?:\s+again)?|end\s*(?:fork|merge|split|if|group|while|switch)|endif|endwhile|endswitch|else)|(?:if|else\s*if|elseif|else|while|end\s*while|endwhile|repeat\s*while|switch|case)\b[^:]*(?:\)|then))\s*;$/i

function activity({ lines: raw, nums, left }: Read) {
  left.what = 'PlantUML activity diagram'
  const b = new GraphBuilder('TB', 'round')
  // join multi-line actions ":…;"
  const lines: string[] = []
  const at: number[] = []
  for (let k = 0; k < raw.length; k++) {
    // (the colour of an action or a connector is written before it: `#blue:text;`)
    let l = raw[k].replace(/^#\w+(?=:)/, '').replace(ENDED, '$1')
    at.push(nums[k])
    // the label of an arrow may go over lines, to its `;`
    if (/^-(?:\[[^\]]*\]-)?>\s*\S/.test(l) && !l.endsWith(';')) {
      let j = k + 1
      while (j < raw.length && j - k < 20 && !raw[j].endsWith(';') && !/^[:\-|}]|^(?:if|else|endif|while|repeat|fork|start|stop|end)\b/.test(raw[j])) j++
      if (j < raw.length && raw[j].endsWith(';') && !/^[:\-|}]/.test(raw[j])) {
        l = raw.slice(k, j + 1).join('\n')
        if (l.length > MAX_LINE) throw tooLong(l)
        k = j
      }
    }
    if (/^:/.test(l) && !/^:\(\w{1,3}\)$/.test(l) && !/[;|<>/\]}]$/.test(l)) {
      // (the end is looked for in the line added, not in all the text so far again)
      for (let end = false; !end && k + 1 < raw.length; end = /[;|<>/\]}]$/.test(raw[k])) {
        l += '\n' + raw[++k]
        if (l.length > MAX_LINE) throw tooLong(l)
      }
    }
    lines.push(l)
  }
  let i = 0
  let n = 0
  const scope: string[] = []
  /** of each `partition` and `group` that is open, its line */
  const began = new Map<string, number>()
  let lane: string | undefined
  let lastNode: string | undefined
  const here = () => scope[scope.length - 1] ?? lane
  const node = (shape: Shape, label = '') => {
    const id = `a${n++}`
    b.node(id, { shape, label }, here())
    lastNode = id
    return id
  }
  let pendingLabel: string | undefined
  /** the line of the label `pendingLabel` came from */
  let labelAt = 0
  /** a label that no arrow takes is named */
  const lost = () => {
    if (pendingLabel !== undefined) left.add(at[labelAt], lines[labelAt])
    pendingLabel = undefined
  }
  const link = (exits: Exit[], to: string) => {
    for (const e of exits) b.edge({ from: e.from, to, head: 'arrow', label: e.label })
  }
  const cond = (s: string) => pText(s.replace(/^\((.*)\)$/, '$1'))
  /** `note …`, on one line or to `end note`; false when the line is none */
  const note = (l: string): boolean => {
    const m = /^(floating\s+)?[rh]?note(?:\s+(?:left|right|top|bottom))?(?:\s*#\w+)?(?:\s*:\s*(.*))?$/i.exec(l)
    if (!m) return false
    let text = m[2]
    if (text === undefined) {
      const buf: string[] = []
      while (i < lines.length && !/^end\s*note$/i.test(lines[i])) buf.push(lines[i++])
      i++
      text = buf.join('\n')
    }
    const id = `a${n++}`
    b.node(id, { shape: 'note', label: pText(text), style: { fill: '#fff6c8', stroke: '#c9a227' } }, here())
    if (!m[1] && lastNode) b.edge({ from: lastNode, to: id, line: 'dashed', head: 'none' })
    return true
  }
  /** statements until a line matching `stop` (left unread); returns the open ends */
  const block = (start: Exit[], stop: RegExp): Exit[] => {
    let cur = start
    const put = (id: string) => {
      if (pendingLabel !== undefined && cur.some((e) => e.label === undefined)) cur = cur.map((e) => ({ ...e, label: e.label ?? pendingLabel }))
      else lost()
      pendingLabel = undefined
      link(cur, id)
    }
    while (i < lines.length) {
      const l = lines[i]
      if (stop.test(l)) return cur
      i++
      let m: RegExpExecArray | null
      if (/^start$/i.test(l)) {
        const id = node('start')
        put(id)
        cur = [{ from: id }]
      } else if (/^(stop|end)$/i.test(l)) {
        const id = node('end')
        put(id)
        cur = []
      } else if (/^(kill|detach|break)$/i.test(l)) cur = []
      else if ((m = /^:([\s\S]*?)[;|<>/\]}]$/.exec(l))) {
        const id = node('round', pText(m[1]))
        put(id)
        cur = [{ from: id }]
      } else if ((m = /^-(?:\[[^\]]*\]-)?(?:>|(?=<))\s*([\s\S]*?);?$/.exec(l))) {
        lost()
        pendingLabel = pText(m[1]) || undefined
        labelAt = i - 1
      }
      // `if (a?) is (yes) then`, `equals (ok)`: the second brackets name the branch, and are no part of the condition
      else if ((m = /^if\s*(\(.*?\))\s*(?:is|equals)\s*\((.*)\)\s*then$/i.exec(l)) || (m = /^if\s*(\(.*?\))\s*(?:then\s*(?:\((.*)\))?)?\s*$/i.exec(l)) || (m = /^if\s*(\(.*\))\s*then\s*$/i.exec(l))) {
        const opened = i - 1
        let closed = false
        let d = node('diamond', cond(m[1]))
        put(d)
        let out: Exit[] = block([{ from: d, label: m[2] ? pText(m[2]) : undefined }], /^(?:\([^()]*\)\s*)?(elseif|else\s*if|else|endif|end\s*if)\b/i)
        let open = true
        while (i < lines.length) {
          // `(no) elseif (…)`: what leads to the next condition
          const led = /^\(([^()]*)\)\s*(?=else)/i.exec(lines[i])
          const t = lines[i++].slice(led?.[0].length ?? 0)
          let e: RegExpExecArray | null
          if ((e = /^(?:elseif|else\s*if)\s*(\(.*?\))\s*(?:is|equals)\s*\((.*)\)\s*then$/i.exec(t)) || (e = /^(?:elseif|else\s*if)\s*(\(.*?\))\s*(?:then\s*(?:\((.*)\))?)?$/i.exec(t))) {
            const d2 = node('diamond', cond(e[1]))
            b.edge({ from: d, to: d2, head: 'arrow', label: led?.[1] ? pText(led[1]) : undefined })
            d = d2
            out = out.concat(block([{ from: d2, label: e[2] ? pText(e[2]) : undefined }], /^(?:\([^()]*\)\s*)?(elseif|else\s*if|else|endif|end\s*if)\b/i))
          } else if ((e = /^else\s*(?:\((.*)\))?$/i.exec(t))) {
            out = out.concat(block([{ from: d, label: e[1] ? pText(e[1]) : undefined }], /^(endif|end\s*if)\b/i))
            open = false
          } else {
            // (what ends the `if` is its `endif`; anything else found here is named)
            closed = /^end\s*if$/i.test(t)
            if (!closed) left.add(at[i - 1], t)
            break
          }
        }
        if (!closed && i >= lines.length) left.unclosed(at[opened], lines[opened])
        if (open) out.push({ from: d })
        cur = out
      } else if ((m = /^switch\s*(\(.*\))$/i.exec(l))) {
        const opened = i - 1
        let closed = false
        const d = node('diamond', cond(m[1]))
        put(d)
        let out: Exit[] = []
        while (i < lines.length) {
          const t = lines[i++]
          const e = /^case\s*(\(.*\))$/i.exec(t)
          if (!e) {
            closed = /^endswitch$/i.test(t)
            if (!closed) left.add(at[i - 1], t)
            break
          }
          out = out.concat(block([{ from: d, label: cond(e[1]) }], /^(case\s*\(|endswitch)/i))
        }
        if (!closed && i >= lines.length) left.unclosed(at[opened], lines[opened])
        cur = out
      } else if ((m = /^while\s*(\(.*?\))\s*(?:is\s*\((.*)\))?$/i.exec(l))) {
        const opened = i - 1
        const w = node('diamond', cond(m[1]))
        put(w)
        const body = block([{ from: w, label: m[2] ? pText(m[2]) : undefined }], /^(endwhile|end\s*while)\b/i)
        link(body, w)
        if (i >= lines.length) left.unclosed(at[opened], lines[opened])
        const e = /^(?:endwhile|end\s*while)\s*(?:\((.*)\))?$/i.exec(lines[i++] ?? '')
        cur = [{ from: w, label: e?.[1] ? pText(e[1]) : undefined }]
      } else if ((m = /^repeat\s*(?::([\s\S]*?)[;|<>/\]}])?$/i.exec(l)) && !/^repeat\s*while/i.test(l)) {
        const opened = i - 1
        const r = m[1] !== undefined ? node('round', pText(m[1])) : node('diamond', '')
        put(r)
        const body = block([{ from: r }], /^(repeat\s*while|backward)/i)
        let back: string | undefined
        let bm: RegExpExecArray | null
        if ((bm = /^backward\s*:([\s\S]*?)[;|<>/\]}]$/i.exec(lines[i] ?? ''))) {
          back = node('round', pText(bm[1]))
          i++
        }
        while (i < lines.length && /^(?:floating\s+)?[rh]?note\b/i.test(lines[i])) note(lines[i++])
        if (i >= lines.length) left.unclosed(at[opened], lines[opened])
        const e = /^repeat\s*while(?:\s*(\(.*?\)))?(?:\s*is\s*\((.*?)\))?(?:\s*not\s*\((.*?)\))?\s*$/i.exec(lines[i++] ?? '')
        const d = node('diamond', e?.[1] ? cond(e[1]) : '')
        link(body, d)
        if (back) {
          b.edge({ from: d, to: back, head: 'arrow', label: e?.[2] ? pText(e[2]) : undefined })
          b.edge({ from: back, to: r, head: 'arrow' })
        } else b.edge({ from: d, to: r, head: 'arrow', label: e?.[2] ? pText(e[2]) : undefined })
        cur = [{ from: d, label: e?.[3] ? pText(e[3]) : undefined }]
      } else if (/^(fork|split)$/i.test(l)) {
        const opened = i - 1
        const fork = /^fork$/i.test(l)
        let f: string | undefined
        let starts = cur
        if (fork) {
          f = node('bar')
          put(f)
          starts = [{ from: f }]
        } else lost()
        let out: Exit[] = []
        for (;;) {
          out = out.concat(block(starts, /^(fork\s+again|split\s+again|end\s*fork|end\s*merge|end\s*split)\b/i))
          if (i >= lines.length) left.unclosed(at[opened], lines[opened])
          if (!/again/i.test(lines[i++] ?? '')) break
        }
        if (fork) {
          const j = node('bar')
          link(out, j)
          cur = [{ from: j }]
        } else cur = out
      } else if ((m = /^(?:partition|group|package|rectangle|card)\s+(?:"([^"]*)"|(\S[^{]*?))(?:\s*#\S+)?\s*\{?$/i.exec(l))) {
        const name = (m[1] ?? m[2]).trim()
        const cid = `__p${n++}`
        b.cluster(cid, pText(name), here())
        scope.push(cid)
        began.set(cid, i - 1)
      } else if (l === '}' || /^end\s*group$/i.test(l)) {
        if (scope.pop() === undefined) left.add(at[i - 1], l)
      }
      else if (note(l)) continue
      else if ((m = /^\|(?:#\w+\|)?([^|]+)\|\s*(.*)$/.exec(l))) {
        // a swimlane: the nodes after it are its members (`|f| Name` gives it a short name)
        lane = `__lane:${m[1].trim()}`
        if (m[2] || !b.isCluster(lane)) b.cluster(lane, pText(m[2] || m[1]))
      } else if ((m = /^\((\w{1,3})\)$|^:\((\w{1,3})\)$/.exec(l))) {
        const id = node('circle', m[1] ?? m[2])
        put(id)
        cur = [{ from: id }]
      } else if ((m = /^backward\s*:([\s\S]*?)[;|<>/\]}]$/i.exec(l))) {
        // (of a `while`: the step on the way back)
        const id = node('round', pText(m[1]))
        put(id)
        cur = [{ from: id }]
      } else if (/^(?:label|goto)\s+\S+$/i.test(l) || /^link\s+#\w+$/i.test(l)) continue // jumps and the colour of arrows: not drawn

      // `detach` and the like are read above; `floating` notes and swimlanes too
      else left.add(at[i - 1], l)
    }
    return cur
  }
  block([], /^\u0000$/)
  lost()
  for (const k of scope.map((s) => began.get(s)!)) left.unclosed(at[k], lines[k])
  return b.g
}

// ---------------------------------------------------------------- mind map / WBS

/** the sign of a side, before or after the `_` of a text without a box (`**<b>Bold</b>` and `** <&flag> Goal` have none) */
const WBS_SIDE = /^([*+\-#]+)(?:(_)?[<>]|[<>](_))(?=[\s:]|\[#|\(\w+\)|$)/

function tree({ lines, nums, left: unread }: Read, wbs: boolean): TreeNode {
  unread.what = wbs ? 'PlantUML work breakdown' : 'PlantUML mind map'
  const stack: { depth: number; n: TreeNode }[] = []
  let root: TreeNode | undefined
  /** after `left side` */
  let left = false
  for (let k = 0; k < lines.length; k++) {
    const l = lines[k]
    // (in a work breakdown a `<` or `>` right after the stars says on which side a box hangs under the one above it. Here
    // the boxes stand beside the one above them, not under it: the sign is read, and changes nothing)
    const m = /^([*+\-#]+)(_)?\s*(?:\[#[\w]+\])?\s*(.*)$/.exec(wbs ? l.replace(WBS_SIDE, '$1$2$3') : l)
    if (!m) {
      const side = /^(left|right)\s+side$/i.exec(l)
      if (side) left = side[1].toLowerCase() === 'left'
      // links between the boxes of a work breakdown: not drawn
      else if (!(wbs && /^[\w.$]+\s*[<o*]?[-.]+[>o*]?\s*[\w.$]+(?:\s*<<[^<>]*>>)?(?:\s*#\w+)?$/.test(l))) unread.add(nums[k], l)
      continue
    }
    let text = m[3]
    // ":multi\nline;" nodes; a stereotype may stand after the `;`
    if (text.startsWith(':')) {
      const end = /;\s*(<<.+>>)?$/
      let whole = text
      let last = k
      while (!end.test(lines[last]) && ++last < lines.length) {
        whole += '\n' + lines[last]
        if (whole.length > MAX_LINE) throw tooLong(whole)
      }
      if (last < lines.length) {
        text = whole.replace(end, (_, stereotype?: string) => (stereotype ? ` ${stereotype}` : ''))
        k = last
      }
      // one that nothing ends is the text of its line, and the lines below are read
      else unread.unclosed(nums[k], l)
      text = text.slice(1)
    }
    const depth = m[1].length
    const side = m[1][0] === '-' || left ? 'left' : 'right'
    // `"Name" as alias`, `(alias) Name`: the alias is for links, which are not drawn
    if (wbs) text = text.replace(/^"([^"]*)"\s+as\s+\S+$/, '$1').replace(/^\(\w+\)\s+/, '')
    const node: TreeNode = { label: pText(text), shape: m[2] ? 'none' : undefined, side: wbs ? undefined : side, children: [] }
    if (!root) {
      root = node
      stack.push({ depth, n: node })
      continue
    }
    while (stack.length > 1 && stack[stack.length - 1].depth >= depth) stack.pop()
    stack[stack.length - 1].n.children.push(node)
    stack.push({ depth, n: node })
  }
  if (!root) throw unread.error() ?? new DiagramError('The mind map is empty')
  // only the root's children choose a side
  const clear = (n: TreeNode, top: boolean) => n.children.forEach((c) => (top ? clear(c, false) : ((c.side = undefined), clear(c, false))))
  clear(root, true)
  return root
}
