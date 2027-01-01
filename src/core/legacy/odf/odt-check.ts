/**
 * What an .odt was written as, looked at again: the file is converted as when it is opened, and what it shows is
 * compared with what the document shows. This knows nothing of how the file was written: a change that was lost on the
 * way is found here, whatever lost it.
 */
import type { Block, Inline, Paragraph } from '../../docx/types'
import { DocxDocument } from '../../docx/parser'
import { OpcPackage } from '../../opc'
import { hash128Bytes } from '../../hash'
import { getAttr, isNode, parseRaw, type RChild } from '../../raw'
import { BlobSource } from '../../source'
import { ZipArchive } from '../../zip'
import { OdfPackage } from './common'
import { odtToDocx } from './odt'
import { OdtRecord, TARGET_BOOKMARK } from './odt-record'

/** numbers as the formats round them, and nothing for what is not there */
const plain = (v: unknown) => JSON.stringify(v, (_, x) => (typeof x === 'number' ? Math.round(x) || undefined : x === false || x === 'none' || x === '' ? undefined : x))
const floats = (r: Inline) => r.t === 'img' && !!r.fl

/** a thing a document shows: what is compared of it, but for the case of its letters, and its text */
interface Line {
  said: string
  text: string
}

/** a line for each thing a document shows; the texts of `replies` are collected */
async function shownBy(docx: Blob, replies: Set<string>, dead: ReadonlySet<string>): Promise<Line[]> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(docx)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const blocks: Block[] = []
  await doc.stream({ onBlocks: (b) => void blocks.push(...b), onMeta: () => {} })
  const pictures = new Map<string, string>()
  for (const e of pkg.zip.list()) if (e.name.startsWith('word/media/')) pictures.set(e.name, hash128Bytes(new Uint8Array(await (await pkg.blob(e.name)).arrayBuffer())).join())
  const comments = new Map([...doc.comments.map.values()].map((c) => [c.id, c]))
  for (const c of comments.values()) if (c.parent) replies.add(c.text)
  const lines: Line[] = []
  const add = (text: string, ...what: unknown[]) => lines.push({ said: what.map(plain).join('|'), text })

  const run = (r: Inline) => {
    // (a reply is a comment of its own in the file, on words that need not say so in the document)
    const notes = ('cm' in r && r.cm ? r.cm : []).map((id) => comments.get(id)).filter((c) => c && !replies.has(c.text)).map((c) => [c!.author.name, c!.text, c!.done]).sort()
    if (r.t === 'img') return { look: plain([pictures.get(r.target), r.w, r.h, r.alt, notes]), text: '\ufffc' }
    if (r.t !== 'text') return { look: r.t === 'field' ? r.kind : r.t === 'ref' && r.ruby ? plain([r.t, r.ruby.text, r.s.b, r.s.i, r.s.color, r.s.sz]) : r.t, text: r.t === 'ref' ? r.text : '\ufffc' }
    const { b, i, u, strike, color, sz, font, va, caps, smallCaps } = r.s
    // a link to a heading, a table… goes by that name in the saved file: the bookmark made for it is numbered anew, and
    // there is none once the heading has other words, as in the program the file is from
    const to = r.href?.startsWith(`#${TARGET_BOOKMARK}`) || (r.href?.startsWith('#') && dead.has(r.href.slice(1))) ? '#' : r.href
    return { look: plain([b, i, u, strike, color, sz, font, r.s.hl ?? r.s.shd, va, caps, smallCaps, r.s.em, to, notes]), text: r.text }
  }
  const paragraph = (p: Paragraph, inner: boolean) => {
    const pieces: { look: string; text: string }[] = []
    for (const r of p.runs.filter((x) => !floats(x)).map(run)) {
      const last = pieces[pieces.length - 1]
      if (last?.look === r.look) last.text += r.text
      else if (r.text) pieces.push(r)
    }
    const text = pieces.map((x) => x.text).join('')
    const { align, indL, indR, indFirst, before, after, line, shd, bTop, bBottom, bLeft, bRight, pageBreakBefore } = p.ps
    // (a heading has the number of its level in the file)
    add(text, p.sid, align, indL, indR, indFirst, before, after, line && line * 20, shd, bTop, bBottom, bLeft, bRight, !inner && pageBreakBefore, p.lst && !/^Heading/.test(p.sid ?? '') ? p.marker?.text : '', pieces.map((x) => [x.look, x.text.toLowerCase()]))
  }
  const walk = (list: Block[], inner = false) => {
    // (one that floats can be beside the paragraphs in the file: which one shows it, and where in it, does not matter)
    for (const look of list.flatMap((b) => (b.t === 'p' ? b.runs.filter(floats).map((r) => run(r).look) : [])).sort()) add('', 'floating', look)
    // (in a cell, an empty paragraph counts; not one that a picture of the page stood in, nor one the editor needs after a table)
    const full = (b: Block) => b.t !== 'p' || b.runs.some((r) => !floats(r)) || !!b.marker
    const from = list.some((b) => b.t === 'p' && b.runs.some(floats)) ? list.length : list.some(full) ? list.findIndex(full) : list.length - 1
    list.forEach((b, i) => {
      if (b.t === 'p') {
        if (full(b) || (inner && i >= from && list[i - 1]?.t !== 'tbl')) paragraph(b, inner)
      } else if (b.t === 'tbl') {
        // (a table in a cell can be as wide as the cell is)
        const breaks = (x: Block): boolean => (x.t === 'p' ? !!x.ps.pageBreakBefore : x.t === 'tbl' && x.rows.some((r) => r.cells.some((c) => c.blocks.some(breaks))))
        add('', 'table', !inner && breaks(b), inner ? b.cols.length : b.cols, b.rows.map((r) => r.cells.map((c) => [c.colSpan, c.rowSpan, c.shd, c.vAlign === 'top' ? '' : c.vAlign, c.borders])))
        for (const r of b.rows) for (const c of r.cells) add('', 'cell'), walk(c.blocks, true)
        add('', 'table ends')
      }
    })
  }
  walk(blocks)
  for (const c of [...comments.values()].map((x) => plain([x.author.name, x.text, x.done])).sort()) add('', 'comment', c)
  return lines
}

/**
 * whether two texts that are the same but for the case of letters are so only where a style decides on it (words shown
 * capitalized are others once they are cut or typed in); `turned`: the words it does so for in `b`
 */
function sameLetters(a: string, b: string, turned: ReadonlySet<string>): boolean {
  if (a === b) return true
  // (letters that are two in the other case)
  if (a.length !== b.length) return turned.size > 0
  const free = new Set<number>()
  for (const word of turned) for (let i = b.indexOf(word); i >= 0; i = b.indexOf(word, i + 1)) for (let k = 0; k < word.length; k++) free.add(i + k)
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i] && !free.has(i)) return false
  return true
}

/**
 * Where the saved `odt` does not show what the document (`docx`, as saved) shows: the text there ('' : no text),
 * undefined when it shows all of it.
 */
export async function differsAt(odt: Blob, docx: Blob): Promise<string | undefined> {
  const rec = new OdtRecord()
  const again = await odtToDocx(await OdfPackage.open(await ZipArchive.open(new BlobSource(odt))), rec)
  const replies = new Set<string>()
  const [a, b] = [await shownBy(docx, replies, rec.dead), await shownBy(again, replies, rec.dead)]
  const i = a.findIndex((x, k) => x.said !== b[k]?.said || !sameLetters(x.text, b[k].text, rec.turned))
  if (i < 0 && a.length === b.length) return undefined
  return (a[i] ?? b[a.length])?.text ?? ''
}

/** what other programs would not read in an XML: a prefix nothing declares, an id that is there twice */
export function unsound(xml: string): string | undefined {
  const ids = new Set<string>()
  const look = (nodes: RChild[], known: ReadonlySet<string>): string | undefined => {
    for (const n of nodes) {
      if (!isNode(n)) continue
      const names = [...n.a.matchAll(/([^\s=]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)].map((m) => m[1])
      const own = names.filter((a) => a.startsWith('xmlns:')).map((a) => a.slice(6))
      const here = own.length ? new Set([...known, ...own]) : known
      for (const q of [n.q, ...names]) {
        const i = q.indexOf(':')
        if (i > 0 && !q.startsWith('xmlns:') && !here.has(q.slice(0, i))) return q
      }
      const id = getAttr(n, 'xml:id')
      if (id !== undefined && ids.has(id)) return `xml:id="${id}"`
      if (id !== undefined) ids.add(id)
      const found = look(n.c, here)
      if (found) return found
    }
  }
  return look(parseRaw(xml), new Set(['xml']))
}
