/** Destinations with content of their own: headers / footers, notes, bookmarks, fields, pictures, shapes. */
import { Part } from '../../ooxml'
import { escAttr } from '../../raw'
import { isSymbolFont } from '../../symbol'
import { charsetCp, decode } from './codepage'
import { HexSink } from './lexer'
import { type Field, type HfKind, type Item, type Shape, type State, Story } from './model'
import { pictImage, type Image, type Pict } from './pictures'
import type { Chp } from './props'
import { isoDate } from '../props'
import { type CommentOut, rubyRun } from '../word'
import { dttm, type RtfReader } from './reader'
import { inlinePicture, shapeEnd, shows } from './shapes'
import { D_NONE, D_PICT, D_STORY, D_TEXT, runXml, TextAcc } from './text'

/** a bookmark name, as Word keeps them */
const markName = (s: string) => s.trim().slice(0, 40)

/** the link of a HYPERLINK field instruction */
function hyperlink(instr: string): string | undefined {
  const toks: string[] = []
  for (const m of instr.matchAll(/"((?:[^"\\]|\\.)*)"|(\S+)/g)) toks.push(m[1] !== undefined ? m[1].replace(/\\(.)/g, '$1') : m[2])
  let url: string | undefined
  let anchor: string | undefined
  for (let k = 1; k < toks.length; k++) {
    const t = toks[k]
    if (/^\\[a-z]$/i.test(t)) {
      const sw = t[1].toLowerCase()
      if (sw === 'l') anchor = toks[++k]
      else if (sw === 'o' || sw === 't' || sw === 'm') k++
    } else if (url === undefined) url = t
  }
  if (url) return 'r:' + url + (anchor ? '#' + anchor : '')
  return anchor ? 'a:' + anchor : undefined
}

/** a header or footer group */
export function headerFooter(r: RtfReader, kind: HfKind) {
  const st = r.st
  if (st.story !== r.body || st.dest !== D_STORY) {
    r.skip()
    return
  }
  r.flushRun()
  const tag = kind.startsWith('header') ? 'header' : 'footer'
  const part = new Part(`word/${tag}${++r.hfCount[tag]}.xml`)
  const story = new Story(part, 'hdr')
  st.story = story
  st.link = undefined
  st.onEnd = (s) => {
    r.sect.hf[kind] = { xml: r.finishStory(story, s), part }
  }
}

/** whether `text` begins with the note mark `mark` (and does not only go on: "2019" does not begin with the mark "2") */
function beginsWith(text: string | undefined, mark: string): boolean {
  if (!text?.startsWith(mark)) return false
  const after = text.slice(mark.length, mark.length + 2)
  return !((/\p{N}$/u.test(mark) && /^\p{N}/u.test(after)) || (/\p{L}$/u.test(mark) && /^\p{L}/u.test(after)))
}

/** the XML of an endnote whose relationships were made in the footnotes' part, with ones of the endnotes' part */
function toEndnotes(r: RtfReader, xml: string): string {
  const moved = new Map<string, string>()
  // (in tags only: text may say anything)
  return xml.replace(/<[^>]*>/g, (tag) =>
    tag.replace(/ r:(embed|id)="rId(\d+)"/g, (_, name: string, n: string) => {
      let id = moved.get(n)
      if (!id) {
        moved.set(n, (id = `rId${r.endPart.rels.length + 1}`))
        r.endPart.rels.push(r.notePart.rels[Number(n) - 1].replace(/Id="rId\d+"/, `Id="${id}"`))
      }
      return ` r:${name}="${id}"`
    }),
  )
}

export function footnote(r: RtfReader) {
  const st = r.st
  if (st.dest !== D_STORY || st.story.kind === 'note' || st.story.kind === 'hdr') {
    r.skip()
    return
  }
  r.flushRun()
  const before = st.story.items[st.story.items.length - 1]
  const mark = r.lastRun && r.lastRun.item === before && before.link === st.link && r.lastRun.sup && /^\S{1,10}$/.test(r.lastRun.text) ? r.lastRun : undefined
  const chftn = r.chftn
  r.chftn = undefined
  const rev = r.revOf(st.ch)
  const ref: Item = { xml: '', link: st.link }
  st.story.items.push(ref)
  const story = new Story(r.notePart, 'note')
  story.note = { end: false }
  const rPr = chftn?.rPr || '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
  st.story = story
  st.link = undefined
  st.onEnd = (s) => {
    const end = story.note!.end
    let blocks = r.finishStory(story, s)
    // \ftnalt may stand after a picture: what was related from the footnotes' part moves to the endnotes' one
    if (end) blocks = toEndnotes(r, blocks)
    const list = end ? r.endnotes : r.footnotes
    const id = list.length + 1
    const tag = end ? 'endnote' : 'footnote'
    list.push(`<w:${tag} w:id="${id}">${blocks}</w:${tag}>`)
    // without \chftn, a note has a mark of its own where the file says it: the superscript before it begins the note too
    const text = !chftn && !story.note!.auto && mark && beginsWith(story.note!.first, mark.text) ? mark.text : ''
    let run = `<w:r>${text ? mark!.rPr : rPr}<w:${tag}Reference${text ? ' w:customMarkFollows="1"' : ''} w:id="${id}"/></w:r>`
    if (text) {
      // (in a .docx the mark follows its reference, in one run)
      mark!.item.xml = ''
      run = run.replace('</w:r>', runXml(text, '').slice(5))
    }
    ref.xml = r.tracked(run, rev)
  }
}

/** \chftn: the note's mark (in a note), or the mark of the note that follows (in the text) */
export function noteMark(r: RtfReader) {
  const st = r.st
  if (st.dest !== D_STORY) return
  const note = st.story.note
  if (note) {
    note.auto = true
    r.item(`<w:r>${r.rPrOf(st)}<w:${note.end ? 'endnoteRef' : 'footnoteRef'}/></w:r>`)
  } else r.chftn = { rPr: r.rPrOf(st) }
}

/** a destination whose text is all it says */
export function textDest(r: RtfReader, done: (text: string) => void) {
  const st = r.st
  st.dest = D_TEXT
  st.acc = new TextAcc()
  st.onEnd = (s) => done(s.acc!.text())
}

/** `{\*\atrfstart n}`, `{\*\atrfend n}`: where the text comment n is about begins and ends; its w:id is put in at the end */
export function commentMark(r: RtfReader, end: 'Start' | 'End') {
  textDest(r, (text) => {
    const ref = /^\s*(-?\d{1,10})\s*$/.exec(text)?.[1]
    // (the group's own end: the state is the one around it again)
    if (ref && r.st.dest === D_STORY) r.item(`<w:commentRange${end} w:atn="${ref}"/>`)
  })
}

/** `{\*\annotation …}`: a comment, referred to where the group stands */
export function annotation(r: RtfReader) {
  const st = r.st
  const by = r.atnBy
  r.atnBy = {}
  if (st.dest !== D_STORY || st.story.atn || r.comments.length >= 100_000) {
    r.skip()
    return
  }
  r.flushRun()
  const k = r.comments.length
  const c: CommentOut = { author: by.author?.trim() ?? '', initials: by.initials?.trim() ?? '', blocks: '' }
  r.comments.push(c)
  // (Word has no comments in headers or text boxes: without a reference the comment is left out of the file)
  if (st.story.kind === 'body' || st.story.kind === 'note') st.story.items.push({ xml: `<w:r><w:commentReference w:id="${k}"/></w:r>`, link: st.link })
  const story = new Story(r.atnPart, 'note')
  story.atn = (word, value) => {
    if (word === 'atndate') c.date = dttm(Number(value) >>> 0)
    else if (word === 'atnref') {
      if (!r.atnRefs.has(value)) r.atnRefs.set(value, k)
    } else {
      // (\atnparent: the \atnref of the comment answered)
      const to = r.atnRefs.get(value)
      if (to !== undefined && to < k) c.parent = to
    }
  }
  st.story = story
  st.link = undefined
  st.ch = {}
  st.chOwn = true
  st.rtl = st.cs1 = false
  st.pp = {}
  st.ppOwn = true
  st.onEnd = (s) => {
    c.blocks = r.finishStory(story, s)
  }
}

export function bookmark(r: RtfReader, start: boolean, name: string) {
  const st = r.st
  const n = markName(name)
  if (!n || st.dest !== D_STORY) return
  if (start) {
    if (r.marks.has(n)) return
    const id = r.annId++
    r.marks.set(n, id)
    r.openMarks.add(id)
    r.item(`<w:bookmarkStart w:id="${id}" w:name="${escAttr(n)}"/>`)
  } else {
    const id = r.marks.get(n)
    if (id === undefined || !r.openMarks.has(id)) return
    r.openMarks.delete(id)
    r.item(`<w:bookmarkEnd w:id="${id}"/>`)
  }
}

export function fieldBegin(r: RtfReader) {
  const st = r.st
  const f: Field = { instr: new TextAcc(), outer: st.dest === D_TEXT ? st.acc : undefined, result: false, mark: -1, para: -1 }
  if (r.fields.length > 32) {
    r.skip()
    return
  }
  r.fields.push(f)
  st.onEnd = () => fieldEnd(r, f)
}

export function fieldResult(r: RtfReader) {
  const st = r.st
  const f = r.fields[r.fields.length - 1]
  if (!f) return
  f.result = true
  st.onEnd = (s) => {
    f.rch = s.ch
  }
  if (f.outer) {
    st.dest = D_TEXT
    st.acc = f.outer
    return
  }
  if (st.dest !== D_STORY) return
  const instr = f.instr.text()
  const name = /^\s*([A-Za-z]+)/.exec(instr)?.[1].toUpperCase()
  if (name === 'HYPERLINK') {
    const link = hyperlink(instr)
    if (link) {
      st.link = link
      r.dirty = true
    }
    f.kind = 'link'
  } else {
    r.flushRun()
    if (name === 'PAGE' || name === 'NUMPAGES' || name === 'SECTIONPAGES') f.kind = 'page'
    f.story = st.story
    f.mark = st.story.items.length
    f.para = st.story.paras
  }
}

function fieldEnd(r: RtfReader, f: Field) {
  const k = r.fields.lastIndexOf(f)
  if (k >= 0) r.fields.length = k
  const instr = f.instr.text().trim()
  const page = /^(PAGE|NUMPAGES|SECTIONPAGES)\b/i.test(instr)
  if (!page) {
    if (/^(AUTONUM(LGL|OUT)?|SEQ)\b/i.test(instr)) numberField(r, f, instr)
    else fieldValue(r, f, instr)
    return
  }
  if (f.outer) return
  const st = r.st
  r.flushRun()
  const attr = escAttr(` ${instr} `)
  const story = f.story
  if (f.kind === 'page' && story && story.paras === f.para && f.mark <= story.items.length) {
    const inner = story.items.splice(f.mark)
    const xml = inner.map((i) => i.xml).join('') || `<w:r>${r.rPrOf(st)}<w:t>1</w:t></w:r>`
    story.items.push({ xml: `<w:fldSimple w:instr="${attr}">${xml}</w:fldSimple>`, link: inner[0]?.link })
  } else if (!f.result) r.item(`<w:fldSimple w:instr="${attr}"><w:r>${r.rPrOf(st)}<w:t>1</w:t></w:r></w:fldSimple>`)
}

/** AUTONUM, SEQ: Word counts them itself; where the file has no result, the number is made and the field stays */
function numberField(r: RtfReader, f: Field, instr: string) {
  const st = r.st
  if (f.outer || st.dest !== D_STORY) return
  r.flushRun()
  const story = st.story
  // the result the file stores (of a field within one paragraph)
  const here = !f.result || (f.story === story && f.para === story.paras && f.mark <= story.items.length)
  const inner = f.result && here ? story.items.slice(f.mark).map((i) => i.xml).join('') : ''
  const stored = [...inner.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('')
  if (st.ch.del) return
  const pp = { ...r.styles.unstatedPap(st.pp.s), ...st.pp }
  const level = pp.outline ?? r.styles.paraBase(st.pp.s).pp.outline
  const value = story.numbers.field(instr, level !== undefined && level < 9 ? level : undefined, stored)
  if (value === undefined || !here || stored || inner.includes('<w:t') || inner.includes('<w:drawing>')) return
  const attr = `w:instr="${escAttr(` ${instr} `)}"`
  // (what the empty result holds stays: a bookmark's end, a comment's reference)
  r.item(value ? `<w:fldSimple ${attr}>${runXml(value, r.rPrOf({ ...st, ch: f.rch ?? f.instr.ch ?? st.ch }))}</w:fldSimple>` : `<w:fldSimple ${attr}/>`)
  // (where the result began: before what it holds, a bookmark's end among it)
  if (f.result) story.items.splice(f.mark, 0, story.items.pop()!)
}

/**
 * A field whose result the file leaves empty: what it shows is made from its instruction or its form field. One of which
 * nothing can be made stays a field, as Word may show it (a fraction, `EQ \f(1,2)`, is only an instruction).
 */
function fieldValue(r: RtfReader, f: Field, instr: string) {
  const name = /^(?:[A-Za-z]+|=)/.exec(instr)?.[0].toUpperCase()
  if (!name || name === 'HYPERLINK') return
  const button = name === 'GOTOBUTTON' || name === 'MACROBUTTON'
  // (the button's text follows the name of its bookmark or macro; a field inside one gave its result to it)
  const target = button ? /^\S+\s+("[^"]*"|\S+)\s?([\s\S]*)$/.exec(instr) : null
  const label = target?.[2].replace(/\\\*\s*(MERGEFORMAT|CHARFORMAT)\s*$/i, '').trim()
  if (f.outer) {
    if (label) f.outer.str(label)
    return
  }
  const st = r.st
  if (st.dest !== D_STORY) return
  r.flushRun()
  const { items } = st.story
  if (f.result && !(f.story === st.story && f.para === st.story.paras && f.mark <= items.length)) return
  // (a result that shows nothing may hold a bookmark's end: it stays after what is shown here)
  if (f.result && items.slice(f.mark).some((i) => !/^<w:(bookmark|commentRange)\w+ [^>]*\/>$/.test(i.xml))) return
  const put = (xml: string, link?: string) => {
    r.item(xml, link ?? st.link)
    if (f.result) items.splice(f.mark, 0, items.pop()!)
  }
  const form = name === 'FORMCHECKBOX' || name === 'FORMDROPDOWN'
  const ch = (form || name === 'SYMBOL' ? f.rch ?? f.instr.ch : f.instr.ch) ?? st.ch
  const rPr = (c: Chp) => r.rPrOf({ ...st, ch: c })
  if (button && label) {
    const to = name === 'GOTOBUTTON' ? markName(target![1].replace(/"/g, '')) : ''
    put(runXml(label, rPr(ch)), to && (to.startsWith('_') || r.marks.has(to)) ? 'a:' + to : st.link)
    return
  }
  const made = name === 'EQ' ? rubyXml(r, instr, ch, rPr) : name === 'SYMBOL' ? symbolXml(r, instr, ch, rPr) : undefined
  if (made) put(made)
  else if (form && f.form) {
    const { res, def, items: entries } = f.form
    // (25: the field has no value of its own yet)
    const value = res !== undefined && res !== 25 ? res : (def ?? 0)
    const text = name === 'FORMCHECKBOX' ? (value ? '\u2612' : '\u2610') : (entries[value] ?? '')
    if (text) put(runXml(text, rPr(ch)))
  } else {
    const mark = (type: string) => `<w:fldChar w:fldCharType="${type}"/>`
    const code = runXml(` ${instr.replace(/\s+/g, ' ')} `, '').replace(/<(\/?)w:t\b/g, '<$1w:instrText').slice('<w:r>'.length, -'</w:r>'.length)
    put(`<w:r>${rPr(ch)}${mark('begin')}${code}${mark('separate')}${mark('end')}</w:r>`)
  }
}

const RUBY_ALIGN = ['center', 'distributeLetter', 'distributeSpace', 'left', 'right']

/** `EQ \* jcN \* "Font:…" \* hpsN \o\ad(\s\up n(reading),base)`: Word's phonetic guide (furigana, pinyin) as `w:ruby` */
function rubyXml(r: RtfReader, instr: string, ch: Chp, rPr: (c: Chp) => string): string | undefined {
  const m = /\\o(?:\\a[cdlr])?\s*\(\s*\\s\s*\\up\s*(\d+(?:\.\d+)?)\s*\(/i.exec(instr)
  if (!m) return
  let k = m.index + m[0].length
  // the text up to the parenthesis that closes it; a backslash takes the next character as it is
  const part = () => {
    let out = ''
    for (let depth = 0; k < instr.length; k++) {
      let c = instr[k]
      if (c === '\\' && k + 1 < instr.length) c = instr[++k]
      else if (c === '(') depth++
      else if (c === ')' && !depth--) {
        k++
        return out
      }
      out += c
    }
  }
  const reading = part()
  const comma = /\s*[,;]/y
  comma.lastIndex = k
  if (reading === undefined || !comma.test(instr)) return
  k = comma.lastIndex
  const base = part()
  if (!base) return
  const size = ch.fs ?? r.styles.defChp.fs ?? 24
  const hps = Number(/\\\*\s*hps(\d+)/i.exec(instr)?.[1]) || Math.round(size / 2)
  const font = /\\\*\s*"Font:([^"]*)"/i.exec(instr)?.[1]
  const f = font === undefined ? undefined : r.fontNamed(font)
  const align = RUBY_ALIGN[Number(/\\\*\s*jc(\d)/i.exec(instr)?.[1] ?? 2)] ?? 'distributeSpace'
  const cp = charsetCp(r.tables.fonts.get(f ?? ch.f ?? -1)?.charset, r.ansi)
  const lid = cp === 936 ? 'zh-CN' : cp === 950 ? 'zh-TW' : cp === 949 ? 'ko-KR' : 'ja-JP'
  const rt = runXml(reading, rPr({ ...ch, fs: hps, ...(f === undefined ? {} : { f }) }))
  return rubyRun({ rPr: rPr(ch), align, hps, size, raise: Math.round(Number(m[1]) * 2), lid, rt, base: runXml(base, rPr(ch)) })
}

/** `SYMBOL code \f "font" \s size`: the character of Insert Symbol (`\u`: a Unicode code, else one of the code page) */
function symbolXml(r: RtfReader, instr: string, ch: Chp, rPr: (c: Chp) => string): string | undefined {
  let code = Number(/^SYMBOL\s+(0x[0-9a-f]+|\d+)/i.exec(instr)?.[1])
  if (!(code >= 0x20 && code <= 0xffff)) return
  const font = /\\f\s+(?:"([^"]*)"|([^\s\\]+))/i.exec(instr)
  const name = font?.[1] ?? font?.[2] ?? r.tables.fonts.get(ch.f ?? r.styles.defChp.f ?? -1)?.name
  if (!name) return
  if (isSymbolFont(name)) {
    if (code < 0x100) code += 0xf000
  } else if (code >= 0x80 && code < 0x100 && !/\\u/i.test(instr)) code = decode(Uint8Array.of(code), r.ansi).charCodeAt(0)
  const pt = Number(/\\s\s+(\d+)/i.exec(instr)?.[1])
  const char = code.toString(16).toUpperCase().padStart(4, '0')
  return `<w:r>${rPr(pt > 0 && pt <= 1638 ? { ...ch, fs: pt * 2 } : ch)}<w:sym w:font="${escAttr(name)}" w:char="${char}"/></w:r>`
}

/** the date and time of `\revtim`, else `\printim`, else `\creatim`, in the text of the `\info` group */
export function infoDate(info: string): { day: string; time: string } | undefined {
  for (const name of ['revtim', 'printim', 'creatim']) {
    const words = new RegExp(`\\\\${name}((?:\\s*\\\\[a-z]+\\d*)*)`).exec(info)?.[1]
    if (!words) continue
    const n = (w: string) => Number(new RegExp(`\\\\${w}(\\d+)`).exec(words)?.[1] ?? NaN)
    const [y, mo, dy, h, min] = [n('yr'), n('mo'), n('dy'), n('hr') || 0, n('min') || 0]
    if (!(y > 0 && mo >= 1 && mo <= 12 && dy >= 1 && dy <= 31 && h < 24 && min < 60)) continue
    const two = (v: number) => String(v).padStart(2, '0')
    const day = `${y}-${two(mo)}-${two(dy)}`
    // (the 31st of February is no date)
    if (isoDate(`${String(y).padStart(4, '0')}-${two(mo)}-${two(dy)}`)) return { day, time: `${two(h)}:${two(min)}` }
  }
}

/**
 * `\chdate`, `\chtime`: a DATE / TIME field. Its result is the date the file gives, never the clock's, so that every
 * conversion of a file is the same; without one the field has no result.
 */
export function dateTime(r: RtfReader, kind: 'DATE' | 'TIME') {
  if (r.st.dest !== D_STORY) return
  const [format, text] = kind === 'DATE' ? ['yyyy-MM-dd', r.date?.day] : ['HH:mm', r.date?.time]
  const instr = `w:instr="${escAttr(` ${kind} \\@ "${format}" `)}"`
  r.item(text ? `<w:fldSimple ${instr}>${runXml(text, r.rPrOf(r.st))}</w:fldSimple>` : `<w:fldSimple ${instr}/>`)
}

export function pictBegin(r: RtfReader) {
  const st = r.st
  const p: Pict = { data: new HexSink() }
  r.pict = p
  st.dest = D_PICT
  st.onEnd = (s) => pictEnd(r, p, s)
}

function pictEnd(r: RtfReader, p: Pict, s: State) {
  if (r.pict === p) r.pict = undefined
  const img = p.kind === 'mac' || p.kind === 'other' ? undefined : pictImage(p)
  if (s.pictTo) {
    // (a picture of another property of the shape, a line's or a shadow's, is not the shape's picture)
    if (img && r.sn === 'fillBlip') s.pictTo.fillImg = img
    else if (img && (r.sn === undefined || r.sn === 'pib')) s.pictTo.img = img
    return
  }
  const metafile = img?.ext === 'wmf' || img?.ext === 'emf'
  if (s.shppict) {
    r.shppict = img && !metafile ? 'ok' : 'fail'
    // a metafile waits for \nonshppict, whose bitmap would be shown in its place
    if (metafile) r.held = img
    else if (img) emitPicture(r, img, p.props)
    return
  }
  // (the metafile that waits stands unless this is a bitmap: see `nonShapePictEnd`)
  if (!img || (r.held && metafile)) return
  r.held = undefined
  emitPicture(r, img, p.props)
}

function emitPicture(r: RtfReader, img: Image, props?: Map<string, string>) {
  const st = r.st
  if (st.dest !== D_STORY) return
  inlinePicture(r, st.story, img, props)
}

/** shows the metafile of `\shppict` that nothing better has replaced */
export function emitHeld(r: RtfReader) {
  const img = r.held
  r.held = undefined
  if (img) emitPicture(r, img)
}

export function shapeBegin(r: RtfReader, group: boolean) {
  const st = r.st
  r.flushRun()
  const parent = r.shapes[r.shapes.length - 1]
  const story = st.dest === D_STORY ? st.story : parent?.story
  const sh: Shape = { l: 0, t: 0, r: 0, b: 0, behind: false, z: 0, props: new Map(), group, story, parent }
  r.shapes.push(sh)
  st.dest = D_NONE
  st.onEnd = () => {
    const k = r.shapes.lastIndexOf(sh)
    if (k >= 0) r.shapes.length = k
    shapeEnd(r, sh)
  }
}

/**
 * `{\*\do`: a drawing object as Word 6 and 95 wrote them. (Where a `\shp` stands for it, it is in the `\shprslt`,
 * which is not read.)
 */
export function drawingObject(r: RtfReader) {
  const st = r.st
  if (st.dest !== D_STORY) {
    r.skip()
    return
  }
  r.flushRun()
  const sh: Shape = { l: 0, t: 0, r: 0, b: 0, behind: false, z: 0, wr: 3, relH: 'column', relV: 'paragraph', props: new Map(), group: false, story: st.story, dp: { words: new Map(), points: [] } }
  r.shapes.push(sh)
  st.dest = D_NONE
  st.onEnd = () => {
    const k = r.shapes.lastIndexOf(sh)
    if (k >= 0) r.shapes.length = k
    if (drawingProps(sh)) shapeEnd(r, sh)
    else r.lostShapes = true
  }
}

/** the `\dp…` words of a drawing object → the properties of a shape (false: an object that is not converted) */
function drawingProps(sh: Shape): boolean {
  const { words, points } = sh.dp!
  if (words.has('dpgroup')) return false
  const n = (w: string) => words.get(w) ?? 0
  const type = words.has('dptxbx') ? 202 : words.has('dpline') ? 20 : words.has('dprect') ? (words.has('dproundr') ? 2 : 1) : words.has('dpellipse') ? 3 : 0
  if (!type) return false
  // a color is red, green and blue, or a gray. The RTF specification gives \dpfillfggray, \dpfillbggray and
  // \dplinegray as a "grayscale value (in half-percentages)"; that 0 is white and 200 black is assumed (the share of
  // ink, as Word's shadings count it), and a larger value is taken as 200
  const color = (p: string, gray: string) => {
    const g = words.get(gray)
    if (g !== undefined) return Math.round(255 * (1 - Math.max(0, Math.min(200, g)) / 200)) * 0x010101
    return (n(p + 'r') & 0xff) | ((n(p + 'g') & 0xff) << 8) | ((n(p + 'b') & 0xff) << 16)
  }
  const set = (name: string, v: number) => sh.props.set(name, String(v))
  set('shapeType', type)
  set('fFilled', n('dpfillpat') ? 1 : 0)
  set('fillColor', color('dpfillfgc', 'dpfillfggray'))
  if (words.has('dpfillbggray')) set('fillBackColor', color('dpfillbgc', 'dpfillbggray'))
  set('fLine', words.has('dplinehollow') ? 0 : 1)
  set('lineColor', color('dplineco', 'dplinegray'))
  if (words.has('dplinew')) set('lineWidth', n('dplinew') * 635)
  if (words.has('dplinedash')) set('lineDashing', 6)
  else if (words.has('dplinedot')) set('lineDashing', 5)
  if (words.has('dpaendsol')) set('lineEndArrowhead', 1)
  if (words.has('dpastartsol')) set('lineStartArrowhead', 1)
  if (words.has('dptxbxmar')) for (const side of ['dxTextLeft', 'dyTextTop', 'dxTextRight', 'dyTextBottom']) set(side, n('dptxbxmar') * 635)
  if (type === 20 && points.length >= 4) {
    set('fFlipH', points[2] < points[0] ? 1 : 0)
    set('fFlipV', points[3] < points[1] ? 1 : 0)
  }
  sh.l = n('dpx')
  sh.t = n('dpy')
  sh.r = sh.l + n('dpxsize')
  sh.b = sh.t + n('dpysize')
  return true
}

/** \shptxt: the text of a text box */
export function shapeText(r: RtfReader) {
  const st = r.st
  const sh = r.shapes[r.shapes.length - 1]
  if (!sh) {
    r.skip()
    return
  }
  const story = new Story(st.story.part, 'box')
  story.numbers = st.story.numbers
  st.story = story
  st.dest = D_STORY
  st.link = undefined
  st.onEnd = (s) => {
    sh.txt = r.finishStory(story, s)
  }
}

/** \shprslt: what a reader without shapes shows, skipped when the shape is shown */
export function shapeResult(r: RtfReader) {
  const sh = r.shapes[r.shapes.length - 1]
  if (sh && shows(sh)) {
    r.skip()
    return
  }
  if (sh) sh.result = true
  r.st.dest = D_STORY
}
