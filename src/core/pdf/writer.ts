/**
 * Pages of drawing commands written as a PDF file: no browser, no dependency. Fonts are embedded as subsets with the
 * text of their glyphs (text can be selected, copied and searched), JPEG pictures are copied as they are, PNG and GIF
 * ones unpacked and packed again with their transparency, links and an outline from the pages' titles are kept.
 * Streams are packed with the runtime's `CompressionStream`.
 */
import type { Font } from '../font/font'
import { isCidKeyed, subsetFont, toUnicodeCMap, type FontSubset } from '../font/subset'
import { decodeGif, decodePng, jpegInfo, sniffImage, type Pixels } from '../draw/image'
import { pictureInfo } from '../picture'
import { LUMA } from '../color'
import { apply, invert, multiply, IDENTITY } from '../draw/path'
import { glyphTexts } from '../draw/glyphs'
import { isBold, stdChar, stdWidth } from '../draw/stdfont'
import { isHidden } from '../font/text'
import { isRtlCp } from '../bidi'
import { isPlatformFont, type DrawItem, type ImageData, type Matrix, type Page, type Paint, type PlatformFont, type Recolor, type Rgba, type Seg, type StdFont, type Stop, type TagNode } from '../draw/types'
import { Structure, type Marks } from './structure'

export interface PdfOptions {
  /** the document's title (the file's metadata) */
  title?: string
  author?: string
  subject?: string
  keywords?: string
  /** the language of the text, a BCP 47 tag */
  lang?: string
  /** the program that made the document (default "office-engine") */
  producer?: string
  /** a bookmark for each page that has a title (default true) */
  outline?: boolean
  /** told of what could not be drawn as it is (a picture of a format that is not read, a font that may not be embedded) */
  onWarning?: (text: string) => void
  /**
   * A JPEG is drawn with its EXIF turn done, as a browser shows it: for the pages of a Markdown or HTML file or a mail.
   * Office does not do it, and it is not done unless asked.
   */
  turnPhotos?: boolean
  /** told of a font file that is not embedded after all (its license, or a damaged file): its text is in Helvetica */
  onRefused?: (font: Font) => void
}

/** px (1/96 in) to points */
const PT = 0.75

/** a PDF number: decimal, never an exponent (past what a page can use, a coordinate is clamped) */
const n = (v: number): string => {
  if (!Number.isFinite(v)) return '0'
  const r = Math.round(Math.max(-1e9, Math.min(1e9, v)) * 1000) / 1000
  return r === 0 ? '0' : r.toFixed(3).replace(/\.?0+$/, '')
}

/**
 * A number to six significant digits, never an exponent: the entries of transforms and the places of stops, which
 * three decimals would flatten (a scale of 0.00149 written as 0.001)
 */
const nm = (v: number): string => {
  if (!Number.isFinite(v) || Math.abs(v) < 1e-12) return '0'
  const c = Math.max(-1e9, Math.min(1e9, v))
  const s = c.toFixed(Math.max(0, Math.min(15, 5 - Math.floor(Math.log10(Math.abs(c))))))
  return s.includes('.') ? s.replace(/\.?0+$/, '') : s
}

/** a matrix as it is written: what is drawn, and the boxes and patterns worked out from it, use the same numbers */
const written = (m: Matrix): Matrix => m.map((v) => Number(nm(v))) as Matrix

/** a URI action's address: ASCII only, as the format asks (other characters percent-encoded as UTF-8), escaped */
// eslint-disable-next-line no-control-regex
const uriString = (url: string) =>
  '(' +
  url
    // (half a surrogate pair is no character: it cannot be encoded, and stands for U+FFFD as in a browser)
    .replace(/[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, '\ufffd')
    .replace(/[^\x21-\x7e]/gu, (c) => encodeURIComponent(c))
    .replace(/[\\()]/g, '\\$&') +
  ')'

/** a PDF text string: ASCII as it is (escaped), anything else as UTF-16 with its byte order mark */
function pdfString(s: string): string {
  // eslint-disable-next-line no-control-regex
  if (/^[\x20-\x7e]*$/.test(s)) return '(' + s.replace(/[\\()]/g, '\\$&') + ')'
  let hex = 'FEFF'
  for (let i = 0; i < s.length; i++) hex += s.charCodeAt(i).toString(16).padStart(4, '0')
  return `<${hex}>`
}

const pdfName = (s: string) => '/' + s.replace(/[^A-Za-z0-9+_.-]/g, (c) => '#' + c.charCodeAt(0).toString(16).padStart(2, '0'))

async function deflate(data: Uint8Array): Promise<Uint8Array> {
  const stream = new Blob([data as Uint8Array<ArrayBuffer>]).stream().pipeThrough(new CompressionStream('deflate') as unknown as TransformStream<Uint8Array, Uint8Array>)
  return new Uint8Array(await new Response(stream).arrayBuffer())
}

/** objects in one object stream */
const PACK = 200

function joined(chunks: Uint8Array[]): Uint8Array<ArrayBuffer> {
  let size = 0
  for (const c of chunks) size += c.length
  const out = new Uint8Array(size)
  size = 0
  for (const c of chunks) out.set(c, size), (size += c.length)
  return out
}

/** some item of a page names a node of a structure */
const tagged = (items: DrawItem[]): boolean => items.some((it) => !!it.tag || (it.t === 'group' && tagged(it.items)))

const firstTag = (items: DrawItem[]): TagNode | undefined => {
  for (const it of items) {
    const t = it.tag ?? (it.t === 'group' ? firstTag(it.items) : undefined)
    if (t) return t
  }
}

const latin1 = (s: string): Uint8Array => {
  const b = new Uint8Array(s.length)
  for (let i = 0; i < s.length; i++) b[i] = s.charCodeAt(i)
  return b
}

/** a glyph drawn for `chars`; `at`: the number of its first copy in the subset */
interface Split {
  glyph: number
  chars: string[]
  at: number
}

interface FontUse {
  name: string
  /** embedded whole (the license allows no subset): named without a subset's tag */
  whole?: boolean
  /** glyph → the text it stands for (the first glyph of a cluster carries it) */
  glyphs: Map<number, string>
  /** right-to-left glyphs that stand for several characters, set with a glyph for each (see `splitKey`) */
  split: Map<string, Split>
  /** the widths of the copies made for those (1000 to the em), in the order of the copies */
  copied?: number[]
  /** the subset, once every page's glyphs are known */
  sub?: FontSubset
}

interface StdUse {
  name: string
}

/** Writes `pages` as a PDF file. */
export async function writePdf(pages: Page[], opts: PdfOptions = {}): Promise<Uint8Array<ArrayBuffer>> {
  // (a file of no page is one readers refuse)
  if (!pages.length) throw new Error('A PDF file needs at least one page')
  const w = new PdfWriter(opts)
  return w.write(pages)
}

class PdfWriter {
  private objects: (Uint8Array | undefined)[] = [undefined]
  private fonts = new Map<Font, FontUse>()
  private std = new Map<StdFont, StdUse>()
  /** fonts that may not be embedded: their text is set in Helvetica */
  private refused = new Set<Font>()
  private images = new Map<string | Uint8Array | ImageData, { name: string; ref: number } | null>()
  private alphas = new Map<string, string>()
  private shadings: { name: string; ref: number }[] = []
  private warned = new Set<string>()

  constructor(private opts: PdfOptions) {}

  /** the structure of a tagged file: pages whose items name their nodes (`DrawItem.tag`) */
  private struct?: Structure

  private warn(text: string) {
    if (this.warned.has(text)) return
    this.warned.add(text)
    this.opts.onWarning?.(text)
  }

  /** a new object number */
  private alloc(): number {
    this.objects.push(undefined)
    return this.objects.length - 1
  }

  private set(ref: number, body: string | Uint8Array) {
    this.objects[ref] = typeof body === 'string' ? latin1(body) : body
  }

  private async stream(ref: number, dict: string, data: Uint8Array, compress = true) {
    const body = compress ? await deflate(data) : data
    const head = latin1(`<<${dict}${compress ? '/Filter/FlateDecode' : ''}/Length ${body.length}>>\nstream\n`)
    const tail = latin1('\nendstream')
    const out = new Uint8Array(head.length + body.length + tail.length)
    out.set(head)
    out.set(body, head.length)
    out.set(tail, head.length + body.length)
    this.objects[ref] = out
  }

  async write(pages: Page[]): Promise<Uint8Array<ArrayBuffer>> {
    const catalog = this.alloc()
    const tree = this.alloc()
    // the glyphs every font draws, before any page is written: pages name the subsets' glyphs
    for (const p of pages) this.collect(p.items)
    if (pages.some((p) => tagged(p.items))) this.struct = new Structure()
    for (const [font, use] of this.fonts) {
      if (this.refused.has(font)) continue
      try {
        // a right-to-left glyph of several characters, then a blank one for every further character of it. Where no copies
        // can be made (the whole font, or one without a space), such a glyph keeps all its characters
        const blank = font.fsType & 0x0100 ? 0 : font.glyphOf(0x20)
        if (!blank) {
          for (const { glyph, chars } of use.split.values()) if (!use.glyphs.get(glyph)) use.glyphs.set(glyph, chars.join(''))
          use.split.clear()
        }
        if (font.fsType & 0x0100) {
          // the license allows the whole font only: its glyphs as they are
          if (isCidKeyed(font)) throw new Error('it may not be subset, and its glyphs are not its characters')
          use.sub = { bytes: font.sfnt(), glyphs: new Map([0, ...use.glyphs.keys()].map((g) => [g, g])), copies: 0, outlines: font.outlines }
          use.whole = true
        } else {
          const copies = [...use.split.values()].flatMap(({ glyph, chars }) => [glyph, ...Array<number>(chars.length - 1).fill(blank)])
          use.sub = subsetFont(font, copies.length ? [...use.glyphs.keys(), blank] : use.glyphs.keys(), [], copies)
          use.copied = []
          for (const entry of use.split.values()) {
            entry.at = use.sub.copies + use.copied.length
            for (let i = 0; i < entry.chars.length; i++) use.copied.push((font.advanceOf(entry.glyph) * (1000 / font.unitsPerEm)) / entry.chars.length)
          }
        }
      } catch (e) {
        // a damaged font (or one that cannot be embedded whole) takes its text to Helvetica, not the file down
        this.refused.add(font)
        this.opts.onRefused?.(font)
        this.warn(`The font ${font.names.family} could not be embedded (${(e as Error).message}): its text is set in Helvetica`)
      }
    }
    const kids: number[] = []
    const outline: { title: string; level: number; page: number; top: number }[] = []
    // every page's object number first: a link may go to a page written after it
    for (let i = 0; i < pages.length; i++) kids.push(this.alloc())
    for (let pi = 0; pi < pages.length; pi++) {
      const page = pages[pi]
      const ref = kids[pi]
      const content = this.alloc()
      const W = page.w * PT
      const H = page.h * PT
      const ctx: Ctx = { ops: [], m: [PT, 0, 0, -PT, 0, H], base: IDENTITY, page: [W, H], links: [], res: new Set(), ...(this.struct ? { marks: this.struct.page(pi, ref) } : {}) }
      ctx.ops.push(`${n(PT)} 0 0 ${n(-PT)} 0 ${n(H)} cm`)
      await this.items(page.items, ctx)
      ctx.marks?.mark(ctx.ops, null, true)
      await this.stream(content, '', latin1(ctx.ops.join('\n')))
      const annots: number[] = []
      for (const l of ctx.links) {
        let action: string
        if (l.dest) {
          // a page of this file: one that is not written is no link
          const to = pages[l.dest.page]
          if (!Number.isInteger(l.dest.page) || !to) continue
          action = `/Dest[${kids[l.dest.page]} 0 R/XYZ null ${n((to.h - Math.max(0, Math.min(to.h, l.dest.y ?? 0))) * PT)} null]`
        } else action = `/A<</S/URI/URI${uriString(l.url)}>>`
        const a = this.alloc()
        // (a tagged link's annotation is in its node, and says where it goes)
        const at = l.tag && this.struct ? this.struct.link(l.tag, a, pi, ref) : undefined
        const tags = at === undefined ? '' : `/StructParent ${pages.length + at}/Contents ${pdfString(l.dest ? `Page ${l.dest.page + 1}` : l.url)}`
        this.set(a, `<</Type/Annot/Subtype/Link/Rect[${l.rect.map(n).join(' ')}]/Border[0 0 0]${action}${tags}>>`)
        annots.push(a)
      }
      this.set(ref, `<</Type/Page/Parent ${tree} 0 R/MediaBox[0 0 ${n(W)} ${n(H)}]/Resources ${this.resources(ctx.res)}/Contents ${content} 0 R${this.struct ? `/StructParents ${pi}/Tabs/S` : ''}${annots.length ? `/Annots[${annots.map((a) => `${a} 0 R`).join(' ')}]` : ''}>>`)
      if (page.outline) {
        for (const o of page.outline) {
          if (o.title) outline.push({ title: o.title, level: Math.min(9, Math.max(0, Math.floor(o.level) || 0)), page: ref, top: (page.h - Math.max(0, Math.min(page.h, o.y ?? 0))) * PT })
        }
      } else if (page.title) outline.push({ title: page.title, level: 0, page: ref, top: H })
    }
    this.set(tree, `<</Type/Pages/Kids[${kids.map((k) => `${k} 0 R`).join(' ')}]/Count ${kids.length}>>`)
    await this.writeFonts()
    let outlines = ''
    if (this.opts.outline !== false && outline.length) {
      const root = this.alloc()
      // a tree by level: an entry is under the last one before it of a lower level (a level skipped is no level; the
      // levels are at most 9, a document's headings, so the tree is no deeper than that)
      interface Node {
        ref: number
        kids: Node[]
        entry?: (typeof outline)[number]
      }
      const top: Node = { ref: root, kids: [] }
      const stack: { level: number; node: Node }[] = [{ level: -1, node: top }]
      for (const o of outline) {
        while (stack.length > 1 && stack[stack.length - 1].level >= o.level) stack.pop()
        const node: Node = { ref: this.alloc(), kids: [], entry: o }
        stack[stack.length - 1].node.kids.push(node)
        stack.push({ level: o.level, node })
      }
      const count = (nd: Node): number => nd.kids.reduce((k, c) => k + 1 + count(c), 0)
      const write = (parent: Node) => {
        parent.kids.forEach((nd, i) => {
          const o = nd.entry!
          const sib = `${i ? `/Prev ${parent.kids[i - 1].ref} 0 R` : ''}${i < parent.kids.length - 1 ? `/Next ${parent.kids[i + 1].ref} 0 R` : ''}`
          // (open: every bookmark shows its own)
          const below = nd.kids.length ? `/First ${nd.kids[0].ref} 0 R/Last ${nd.kids[nd.kids.length - 1].ref} 0 R/Count ${count(nd)}` : ''
          this.set(nd.ref, `<</Title ${pdfString(o.title)}/Parent ${parent.ref} 0 R${sib}${below}/Dest[${o.page} 0 R/XYZ null ${n(o.top)} null]>>`)
          write(nd)
        })
      }
      write(top)
      this.set(root, `<</Type/Outlines/First ${top.kids[0].ref} 0 R/Last ${top.kids[top.kids.length - 1].ref} 0 R/Count ${count(top)}>>`)
      outlines = `/Outlines ${root} 0 R/PageMode/UseOutlines`
    }
    // (a reader's window then shows the title, not the file's name)
    const shown = this.opts.title ? '/ViewerPreferences<</DisplayDocTitle true>>' : ''
    const lang = this.opts.lang ? `/Lang ${pdfString(this.opts.lang)}` : ''
    const structure = this.struct ? `/MarkInfo<</Marked true>>/StructTreeRoot ${this.structTree(pages.length)} 0 R` : ''
    this.set(catalog, `<</Type/Catalog/Pages ${tree} 0 R${outlines}${lang}${shown}${structure}>>`)
    const info = this.alloc()
    const d = new Date()
    const date = `D:${d.getUTCFullYear()}${[d.getUTCMonth() + 1, d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes(), d.getUTCSeconds()].map((v) => String(v).padStart(2, '0')).join('')}Z`
    const meta: [string, string | undefined][] = [['Title', this.opts.title], ['Author', this.opts.author], ['Subject', this.opts.subject], ['Keywords', this.opts.keywords], ['Producer', this.opts.producer ?? 'office-engine']]
    this.set(info, `<<${meta.filter(([, v]) => v).map(([k, v]) => `/${k} ${pdfString(v!)}`).join('')}/CreationDate(${date})>>`)
    return this.struct ? this.packedFile(catalog, info) : this.file(catalog, info)
  }

  /** the structure tree's objects, the number of its root; they are many and small, and are written packed */
  private structTree(pages: number): number {
    return this.struct!.write(
      pages,
      () => this.alloc(),
      (ref, body) => {
        this.set(ref, body)
        this.packed.add(ref)
      },
      pdfString,
    )
  }

  /** objects that go into compressed object streams */
  private packed = new Set<number>()

  /** the file with its packed objects in object streams, and so with a cross-reference stream for its table */
  private async packedFile(catalog: number, info: number): Promise<Uint8Array<ArrayBuffer>> {
    const all = [...this.packed]
    /** of each packed object, its stream and its place in it */
    const inStream = new Map<number, [number, number]>()
    for (let i = 0; i < all.length; i += PACK) {
      const refs = all.slice(i, i + PACK)
      const stream = this.alloc()
      let at = 0
      let index = ''
      const bodies: Uint8Array[] = []
      refs.forEach((r, k) => {
        const body = this.objects[r]!
        index += `${r} ${at} `
        at += body.length + 1
        bodies.push(body)
        inStream.set(r, [stream, k])
        this.objects[r] = undefined
      })
      const data = new Uint8Array(index.length + at)
      data.set(latin1(index))
      let to = index.length
      for (const b of bodies) {
        data.set(b, to)
        data[to + b.length] = 0x0a
        to += b.length + 1
      }
      await this.stream(stream, `/Type/ObjStm/N ${refs.length}/First ${index.length}`, data)
    }
    const xref = this.alloc()
    const chunks: Uint8Array[] = [latin1('%PDF-1.7\n%\xe2\xe3\xcf\xd3\n')]
    let at = chunks[0].length
    /** an entry of seven bytes: its type, an offset or a stream's number, a place in the stream */
    const table = new Uint8Array(this.objects.length * 7)
    const entry = (i: number, type: number, a: number, b: number) => {
      const v = new DataView(table.buffer, i * 7, 7)
      v.setUint8(0, type)
      v.setUint32(1, a)
      v.setUint16(5, b)
    }
    entry(0, 0, 0, 65535)
    for (let i = 1; i < xref; i++) {
      const at_ = inStream.get(i)
      if (at_) {
        entry(i, 2, at_[0], at_[1])
        continue
      }
      const body = this.objects[i] ?? latin1('null')
      const open = latin1(`${i} 0 obj\n`)
      const close = latin1('\nendobj\n')
      entry(i, 1, at, 0)
      chunks.push(open, body, close)
      at += open.length + body.length + close.length
    }
    entry(xref, 1, at, 0)
    // (each row as its difference from the one above, PNG's "Up": offsets and places run on, and pack to a tenth)
    const rows = new Uint8Array(this.objects.length * 8)
    for (let i = 0; i < table.length; i++) {
      const row = Math.floor(i / 7)
      rows[row * 8] = 2
      rows[row * 8 + 1 + (i % 7)] = table[i] - (table[i - 7] ?? 0)
    }
    await this.stream(xref, `/Type/XRef/Size ${this.objects.length}/W[1 4 2]/Root ${catalog} 0 R/Info ${info} 0 R/DecodeParms<</Predictor 12/Columns 7>>`, rows)
    chunks.push(latin1(`${xref} 0 obj\n`), this.objects[xref]!, latin1(`\nendobj\nstartxref\n${at}\n%%EOF\n`))
    return joined(chunks)
  }

  private file(catalog: number, info: number): Uint8Array<ArrayBuffer> {
    const head = latin1('%PDF-1.7\n%\xe2\xe3\xcf\xd3\n')
    const chunks: Uint8Array[] = [head]
    const offsets: number[] = [0]
    let at = head.length
    for (let i = 1; i < this.objects.length; i++) {
      const body = this.objects[i] ?? latin1('null')
      const open = latin1(`${i} 0 obj\n`)
      const close = latin1('\nendobj\n')
      offsets.push(at)
      chunks.push(open, body, close)
      at += open.length + body.length + close.length
    }
    let xref = `xref\n0 ${this.objects.length}\n0000000000 65535 f \n`
    for (let i = 1; i < offsets.length; i++) xref += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`
    xref += `trailer\n<</Size ${this.objects.length}/Root ${catalog} 0 R/Info ${info} 0 R>>\nstartxref\n${at}\n%%EOF\n`
    chunks.push(latin1(xref))
    return joined(chunks)
  }

  // ---- what the pages use -----------------------------------------------------

  private collect(items: DrawItem[]) {
    for (const it of items) {
      if (it.t === 'group') this.collect(it.items)
      else if (it.t === 'text' && typeof it.font !== 'string') {
        const font = it.font
        if (isPlatformFont(font)) {
          this.warn(`Text in a font of the platform (${font.css}) cannot be embedded: it is set in Helvetica`)
          continue
        }
        if (!this.refused.has(font) && (!font.embeddable || font.fsType & 0x0200)) {
          this.refused.add(font)
          this.opts.onRefused?.(font)
          this.warn(`The font ${font.names.family} may not be embedded${font.embeddable ? ' but as bitmaps' : ''}: its text is set in Helvetica`)
        }
        if (this.refused.has(font)) continue
        let use = this.fonts.get(font)
        if (!use) this.fonts.set(font, (use = { name: `F${this.fonts.size + this.std.size + 1}`, glyphs: new Map(), split: new Map() }))
        // the first glyph of a cluster stands for its characters (several for a ligature), the others for none
        const { glyphs, texts } = seen(it)
        glyphs.forEach((g, i) => {
          const chars = severalRtl(texts[i])
          if (chars) {
            use.split.set(splitKey(g, texts[i]), { glyph: g, chars, at: 0 })
            // (in the subset, with no text of its own: a text drawn with it elsewhere gives it one)
            if (!use.glyphs.has(g)) use.glyphs.set(g, '')
            return
          }
          // (a soft hyphen that is drawn is the glyph of the hyphen: it stands for that one in the rest of the text)
          if (!use.glyphs.get(g)) use.glyphs.set(g, texts[i] === '\u00ad' ? '-' : texts[i])
        })
      }
    }
  }

  private resources(res: Set<string>): string {
    const fonts: string[] = []
    const xobjects: string[] = []
    const states: string[] = []
    const shadings: string[] = []
    const patterns: string[] = []
    for (const r of res) {
      const [kind, name, ref] = r.split(' ')
      if (kind === 'F') fonts.push(`/${name} ${ref} 0 R`)
      else if (kind === 'X') xobjects.push(`/${name} ${ref} 0 R`)
      else if (kind === 'G') states.push(`/${name} ${ref} 0 R`)
      else if (kind === 'S') shadings.push(`/${name} ${ref} 0 R`)
      else if (kind === 'P') patterns.push(`/${name} ${ref} 0 R`)
    }
    return `<<${fonts.length ? `/Font<<${fonts.join('')}>>` : ''}${xobjects.length ? `/XObject<<${xobjects.join('')}>>` : ''}${states.length ? `/ExtGState<<${states.join('')}>>` : ''}${shadings.length ? `/Shading<<${shadings.join('')}>>` : ''}${patterns.length ? `/Pattern<<${patterns.join('')}>>` : ''}>>`
  }

  private fontRefs = new Map<string, number>()
  private tags = new Set<string>()
  private baseNames = new Set<string>()
  private forms = 0

  private fontRef(name: string): number {
    let ref = this.fontRefs.get(name)
    if (ref === undefined) this.fontRefs.set(name, (ref = this.alloc()))
    return ref
  }

  private async writeFonts() {
    for (const [font, use] of this.fonts) {
      const sub = use.sub
      if (this.refused.has(font) || !sub) continue
      const ref = this.fontRef(use.name)
      const upm = font.unitsPerEm
      const k = 1000 / upm
      // a tag of six capitals from the font and the glyphs kept, as the subsets of one font in two documents differ;
      // two subsets of one document never share one
      let hash = 0
      for (const c of font.names.postScript + font.names.family) hash = (hash * 31 + c.charCodeAt(0)) >>> 0
      for (const g of [...use.glyphs.keys()].sort((a, b) => a - b)) hash = (hash * 31 + g) >>> 0
      let tag = ''
      for (let tries = 0; !tag || this.tags.has(tag); tries++) {
        tag = ''
        let h = (hash + tries * 7919) >>> 0
        for (let i = 0; i < 6; i++) (tag += String.fromCharCode(65 + (h % 26))), (h = Math.floor(h / 26))
      }
      this.tags.add(tag)
      // (the name as it is, escaped: two fonts whose names differ only in punctuation keep apart)
      const ps = (font.names.postScript || font.names.family || 'Font').replace(/[^\x21-\x7e]/g, '')
      let base = use.whole ? ps : `${tag}+${ps}`
      // (two fonts of one name, two files of a family that say the same: kept apart, as a reader may share fonts by name)
      for (let k = 2; this.baseNames.has(base); k++) base = `${use.whole ? ps : `${tag}+${ps}`}-${k}`
      this.baseNames.add(base)
      const m = font.metrics
      const flags = 4 | (font.fixedPitch ? 1 : 0) | (font.italic ? 64 : 0)
      const file = this.alloc()
      const cff = font.outlines === 'cff'
      await this.stream(file, cff ? '/Subtype/OpenType' : `/Length1 ${sub.bytes.length}`, sub.bytes)
      const desc = this.alloc()
      this.set(
        desc,
        `<</Type/FontDescriptor/FontName${pdfName(base)}/Flags ${flags}/FontBBox[${m.bbox.map((v) => n(v * k)).join(' ')}]/ItalicAngle ${n(m.italicAngle)}/Ascent ${n(m.ascent * k)}/Descent ${n(-m.descent * k)}/CapHeight ${n((m.capHeight || m.ascent) * k)}/StemV ${font.weight >= 600 ? 120 : 80}/${cff ? 'FontFile3' : 'FontFile2'} ${file} 0 R>>`,
      )
      // widths of the subset's glyphs, in order
      const widths: [number, number][] = [...sub.glyphs].map(([old, now]) => [now, font.advanceOf(old) * k] as [number, number]).sort((a, b) => a[0] - b[0])
      /** the texts of the copies: of a split glyph's, the last character first, as they are seen from the left */
      const copied: [number, string][] = []
      for (const { chars, at } of use.split.values()) for (let i = 0; i < chars.length; i++) copied.push([at + i, chars[chars.length - 1 - i]])
      for (const [i] of copied) widths.push([i, use.copied![i - sub.copies]])
      const W: string[] = []
      for (let i = 0; i < widths.length; ) {
        let j = i
        while (j + 1 < widths.length && widths[j + 1][0] === widths[j][0] + 1) j++
        W.push(`${widths[i][0]}[${widths.slice(i, j + 1).map(([, v]) => n(v)).join(' ')}]`)
        i = j + 1
      }
      const cid = this.alloc()
      this.set(
        cid,
        `<</Type/Font/Subtype/${cff ? 'CIDFontType0' : 'CIDFontType2'}/BaseFont${pdfName(base)}/CIDSystemInfo<</Registry(Adobe)/Ordering(Identity)/Supplement 0>>/FontDescriptor ${desc} 0 R/DW ${n(font.advanceOf(0) * k)}/W[${W.join('')}]${cff ? '' : '/CIDToGIDMap/Identity'}>>`,
      )
      const toUni = this.alloc()
      const texts = [...use.glyphs].map(([g, text]) => [sub.glyphs.get(g)!, text] as [number, string])
      await this.stream(toUni, '', latin1(unescape(encodeURIComponent(toUnicodeCMap([...texts, ...copied])))))
      this.set(ref, `<</Type/Font/Subtype/Type0/BaseFont${pdfName(base)}/Encoding/Identity-H/DescendantFonts[${cid} 0 R]/ToUnicode ${toUni} 0 R>>`)
    }
    for (const [font, use] of this.std) {
      const ref = this.fontRef(use.name)
      const bold = isBold(font)
      const widths: string[] = []
      for (let c = 32; c <= 255; c++) widths.push(String(stdWidth(c, bold)))
      this.set(ref, `<</Type/Font/Subtype/Type1/BaseFont/${font}/Encoding/WinAnsiEncoding/FirstChar 32/LastChar 255/Widths[${widths.join(' ')}]>>`)
    }
  }

  // ---- page content -------------------------------------------------------------

  private async items(items: DrawItem[], ctx: Ctx) {
    for (const it of items) await this.item(it, ctx)
  }

  private async item(it: DrawItem, ctx: Ctx) {
    // what is drawn is marked as its node's content, or as decoration
    if (it.t === 'path' || it.t === 'text' || it.t === 'image') ctx.marks?.mark(ctx.ops, it.tag ?? null)
    switch (it.t) {
      case 'path':
        return this.path(it, ctx)
      case 'text':
        return it.echo ? this.echo(it, ctx) : this.text(it, ctx)
      case 'image':
        return this.image(it, ctx)
      case 'link': {
        const pts = [apply(ctx.m, it.x, it.y), apply(ctx.m, it.x + it.w, it.y), apply(ctx.m, it.x, it.y + it.h), apply(ctx.m, it.x + it.w, it.y + it.h)]
        const xs = pts.map((p) => p[0])
        const ys = pts.map((p) => p[1])
        ctx.links.push({ rect: [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)], url: it.url, ...(it.dest ? { dest: it.dest } : {}), ...(it.tag ? { tag: it.tag } : {}) })
        return
      }
      case 'group': {
        if (!it.items.length) {
          // (a picture that is not drawn: an empty sequence in its figure, and the box it would have stood in)
          if (!it.tag || !ctx.marks) return
          ctx.marks.mark(ctx.ops, it.tag)
          const at = it.clip?.flatMap((s) => (s.k === 'Z' ? [] : [apply(ctx.m, s.x, s.y)]))
          if (at?.length) this.struct!.box(it.tag, [Math.min(...at.map((p) => p[0])), Math.min(...at.map((p) => p[1])), Math.max(...at.map((p) => p[0])), Math.max(...at.map((p) => p[1]))].map(n).join(' '))
          ctx.marks.mark(ctx.ops, null, true)
          return
        }
        const solid = it.opacity === undefined || it.opacity >= 1
        // a group of one node is one marked sequence around it; one of several marks inside (a sequence does not
        // cross the q and Q of the group), but a transparent group, drawn as one picture, is its first node's
        const marks = ctx.marks
        const own = it.tag ?? (solid ? undefined : firstTag(it.items))
        if (own) marks?.mark(ctx.ops, own)
        else marks?.mark(ctx.ops, null, true)
        const within = own ? undefined : marks
        if (solid) {
          ctx.ops.push('q')
          ctx.marks = within
          await this.groupBody(it, ctx)
          ctx.marks?.mark(ctx.ops, null, true)
          ctx.marks = marks
          ctx.ops.push('Q')
          return
        }
        // a transparent group is drawn whole, then made transparent (an isolated transparency group): its parts do not
        // show through one another, as in the viewer
        const inner: Ctx = { ops: [], m: ctx.m, base: ctx.m, page: ctx.page, links: ctx.links, res: new Set() }
        await this.groupBody(it, inner)
        const form = await this.form(inner, '/Group<</S/Transparency/I true/CS/DeviceRGB>>')
        if (!form) return
        const { name, ref } = form
        ctx.res.add(`X ${name} ${ref}`)
        if (!own) marks?.mark(ctx.ops, null)
        ctx.ops.push('q')
        this.alpha(ctx, it.opacity!, it.opacity!)
        ctx.ops.push(`/${name} Do`, 'Q')
        return
      }
    }
  }

  /** a group's transform, clip and items, into `ctx` */
  private async groupBody(it: Extract<DrawItem, { t: 'group' }>, ctx: Ctx) {
    const saved = ctx.m
    if (it.transform) {
      const t = written(it.transform)
      ctx.ops.push(`${t.map(nm).join(' ')} cm`)
      ctx.m = multiply(t, ctx.m)
    }
    if (it.clip) ctx.ops.push((pathOps(it.clip) || '0 0 m') + (it.clipRule === 'evenodd' ? ' W* n' : ' W n'))
    await this.items(it.items, ctx)
    ctx.m = saved
  }

  /**
   * What was drawn into `inner` as a form XObject, its box the page in the form's space (what is off the page is not
   * seen anyway); null when that space is flattened to nothing
   */
  private async form(inner: Ctx, extra: string): Promise<{ name: string; ref: number } | null> {
    const back = invert(inner.base)
    if (!back) return null
    const [W, H] = inner.page
    const pts = [apply(back, 0, 0), apply(back, W, 0), apply(back, 0, H), apply(back, W, H)]
    const xs = pts.map((p) => p[0])
    const ys = pts.map((p) => p[1])
    const box = [Math.min(...xs) - 1, Math.min(...ys) - 1, Math.max(...xs) + 1, Math.max(...ys) + 1]
    const ref = this.alloc()
    const name = `Fm${++this.forms}`
    await this.stream(ref, `/Type/XObject/Subtype/Form/BBox[${box.map(n).join(' ')}]${extra}/Resources ${this.resources(inner.res)}`, latin1(inner.ops.join('\n')))
    return { name, ref }
  }

  /** an ExtGState for these alphas, made current */
  private alpha(ctx: Ctx, fill: number, stroke: number) {
    const key = `${n(fill)} ${n(stroke)}`
    let name = this.alphas.get(key)
    let ref: number
    if (!name) {
      name = `G${this.alphas.size + 1}`
      ref = this.alloc()
      this.set(ref, `<</Type/ExtGState/ca ${n(fill)}/CA ${n(stroke)}>>`)
      this.alphas.set(key, name)
      this.alphaRefs.set(name, ref)
    } else ref = this.alphaRefs.get(name)!
    ctx.res.add(`G ${name} ${ref}`)
    ctx.ops.push(`/${name} gs`)
  }

  private alphaRefs = new Map<string, number>()

  /** the `Color` blend mode, made current */
  private blend(ctx: Ctx) {
    let ref = this.alphaRefs.get('GColor')
    if (ref === undefined) {
      ref = this.alloc()
      this.set(ref, '<</Type/ExtGState/BM/Color>>')
      this.alphaRefs.set('GColor', ref)
    }
    ctx.res.add(`G GColor ${ref}`)
    ctx.ops.push('/GColor gs')
  }

  /** a shading object of the gradient's colors, or (`alpha`) of its stops' alphas as gray */
  private shadingObject(p: Exclude<Paint, { t: 'color' }>, alpha: boolean): number {
    const ref = this.alloc()
    const coords = p.t === 'linear' ? [p.x0, p.y0, p.x1, p.y1] : [p.fx, p.fy, p.fr ?? 0, p.cx, p.cy, p.r]
    const fn = stopsFunction(p.stops, alpha ? (c) => n(c.a) : rgb)
    this.set(ref, `<</ShadingType ${p.t === 'linear' ? 2 : 3}/ColorSpace/${alpha ? 'DeviceGray' : 'DeviceRGB'}/Coords[${coords.map(n).join(' ')}]/Function ${fn}/Extend[true true]>>`)
    return ref
  }

  /** the gradient as a shading of the content stream (`sh`) */
  private shading(ctx: Ctx, p: Exclude<Paint, { t: 'color' }>, alpha = false): string {
    const ref = this.shadingObject(p, alpha)
    const name = `Sh${this.shadings.length + 1}`
    this.shadings.push({ name, ref })
    ctx.res.add(`S ${name} ${ref}`)
    return name
  }

  /** the gradient as a shading pattern, to stroke with: placed in the current space, as the shading of `sh` is */
  private pattern(ctx: Ctx, p: Exclude<Paint, { t: 'color' }>): string | null {
    const back = invert(ctx.base)
    if (!back) return null
    const ref = this.alloc()
    this.set(ref, `<</PatternType 2/Shading ${this.shadingObject(p, false)} 0 R/Matrix[${multiply(ctx.m, back).map(nm).join(' ')}]>>`)
    const name = `P${++this.patterns}`
    ctx.res.add(`P ${name} ${ref}`)
    return name
  }

  private patterns = 0

  /**
   * Text that is only a look of other text (its shadow): a rectangle filled with a pattern that holds the glyphs. No
   * reader takes what a pattern draws for text, so a search and a copy have it once. (An empty ActualText is not known
   * to every reader, pdf.js among them.)
   */
  private async echo(item: Extract<DrawItem, { t: 'text' }>, ctx: Ctx) {
    const back = invert(ctx.base)
    if (!back) return
    const inner: Ctx = { ops: [], m: ctx.m, base: ctx.m, page: ctx.page, links: [], res: new Set() }
    await this.text(item, inner)
    if (!inner.ops.length) return
    // (room for what hangs out of the letters' own boxes)
    const room = item.size * 2
    const w = item.advances.reduce((a, b) => a + b, 0) + room * 2
    const [x, y, h] = [item.x - room, item.y - room, room * 2]
    const ref = this.alloc()
    const name = `P${++this.patterns}`
    await this.stream(ref, `/Type/Pattern/PatternType 1/PaintType 1/TilingType 1/BBox[${[x, y, x + w, y + h].map(n).join(' ')}]/XStep ${n(w)}/YStep ${n(h)}/Matrix[${multiply(ctx.m, back).map(nm).join(' ')}]/Resources ${this.resources(inner.res)}`, latin1(inner.ops.join('\n')))
    ctx.res.add(`P ${name} ${ref}`)
    ctx.ops.push('q', `/Pattern cs /${name} scn`, `${[x, y, w, h].map(n).join(' ')} re f`, 'Q')
  }

  /** the gradient's alphas as a soft mask, made current: a mask of the same shading in gray */
  private async gradientMask(ctx: Ctx, p: Exclude<Paint, { t: 'color' }>, clip: string) {
    const inner: Ctx = { ops: [], m: ctx.m, base: ctx.m, page: ctx.page, links: [], res: new Set() }
    const sh = this.shading(inner, p, true)
    if (clip) inner.ops.push(clip)
    inner.ops.push(`/${sh} sh`)
    const form = await this.form(inner, '/Group<</S/Transparency/CS/DeviceGray>>')
    if (!form) return
    const gs = this.alloc()
    this.set(gs, `<</Type/ExtGState/SMask<</Type/Mask/S/Luminosity/G ${form.ref} 0 R>>>>`)
    // (a name of their own: the alphas' are G1, G2…)
    const name = `M${++this.masks}`
    ctx.res.add(`G ${name} ${gs}`)
    ctx.ops.push(`/${name} gs`)
  }

  private masks = 0

  /** how see-through the gradient is, made current for what it paints or strokes: a soft mask where that changes along it */
  private async gradientAlpha(ctx: Ctx, p: Exclude<Paint, { t: 'color' }>, clip = '') {
    const alphas = p.stops.map((s) => s.color.a)
    if (alphas.some((a) => a !== alphas[0])) await this.gradientMask(ctx, p, clip)
    else if (alphas[0] < 1) this.alpha(ctx, alphas[0], alphas[0])
  }

  /** the gradient made what lines are drawn with: a shading pattern, its name; null where the space is flattened to nothing */
  private async strokeWith(ctx: Ctx, p: Exclude<Paint, { t: 'color' }>): Promise<string | null> {
    const name = this.pattern(ctx, p)
    if (!name) return null
    await this.gradientAlpha(ctx, p)
    ctx.ops.push(`/Pattern CS /${name} SCN`)
    return name
  }

  private async path(it: Extract<DrawItem, { t: 'path' }>, ctx: Ctx) {
    if (!it.d.length) return
    if (it.blend) {
      ctx.ops.push('q')
      this.blend(ctx)
      await this.path({ ...it, blend: undefined }, ctx)
      ctx.ops.push('Q')
      return
    }
    const ops = pathOps(it.d)
    const evenodd = it.rule === 'evenodd'
    const fill = it.fill && settled(it.fill)
    const stroke = it.stroke && it.stroke.width > 0 ? { ...it.stroke, paint: settled(it.stroke.paint) } : undefined
    if (fill && fill.t !== 'color') {
      // a gradient: the path clips, the shading paints
      const name = this.shading(ctx, fill)
      const clip = ops + (evenodd ? ' W* n' : ' W n')
      ctx.ops.push('q', clip)
      await this.gradientAlpha(ctx, fill, clip)
      ctx.ops.push(`/${name} sh`, 'Q')
    }
    const solid = fill?.t === 'color' && fill.color.a > 0 ? fill.color : undefined
    const sp = stroke && !(stroke.paint.t === 'color' && stroke.paint.color.a <= 0) ? stroke.paint : undefined
    // a color fill and a color outline are painted together (B): where they overlap, the outline is not over the fill
    const together = solid && sp?.t === 'color'
    if (solid && !together) {
      ctx.ops.push('q')
      if (solid.a < 1) this.alpha(ctx, solid.a, 1)
      ctx.ops.push(`${rgb(solid)} rg`, ops + (evenodd ? ' f*' : ' f'), 'Q')
    }
    if (!stroke || !sp) return
    ctx.ops.push('q')
    if (sp.t === 'color') {
      if (sp.color.a < 1 || (together && solid.a < 1)) this.alpha(ctx, together ? solid.a : 1, sp.color.a)
      if (together) ctx.ops.push(`${rgb(solid)} rg`)
      ctx.ops.push(`${rgb(sp.color)} RG`)
    } else if (!(await this.strokeWith(ctx, sp))) return void ctx.ops.push('Q')
    ctx.ops.push(`${n(stroke.width)} w`)
    if (stroke.dash?.length) ctx.ops.push(`[${stroke.dash.map(n).join(' ')}] 0 d`)
    if (stroke.join === 'miter' && stroke.miter) ctx.ops.push(`${n(stroke.miter)} M`)
    ctx.ops.push(`${{ butt: 0, round: 1, square: 2 }[stroke.cap ?? 'butt']} J`, `${{ miter: 0, round: 1, bevel: 2 }[stroke.join ?? 'miter']} j`, ops + (together ? (evenodd ? ' B*' : ' B') : ' S'), 'Q')
  }

  private async text(item: Extract<DrawItem, { t: 'text' }>, ctx: Ctx) {
    const { texts, ...it } = seen(item)
    if (!it.glyphs.length || (it.fill.a <= 0 && !it.outline && !it.paint)) return
    if (typeof it.font !== 'string' && (isPlatformFont(it.font) || this.refused.has(it.font))) return this.stdText(asStd(it, texts), ctx)
    if (typeof it.font === 'string') return this.stdText(it as StdText, ctx)
    const use = this.fonts.get(it.font)!
    const ref = this.fontRef(use.name)
    ctx.res.add(`F ${use.name} ${ref}`)
    const font = it.font
    const k = it.size / font.unitsPerEm
    // a glyph stands for one text in the whole file: where this text has it stand for another (a ligature of the font
    // and the one character U+FB01), the text is given as it is
    const actual = it.glyphs.length < item.glyphs.length || it.glyphs.some((g, i) => !use.split.has(splitKey(g, texts[i])) && use.glyphs.get(g) !== texts[i])
    if (actual) ctx.ops.push(`/Span<</ActualText ${pdfString(it.text)}>>BDC`)
    // (the split glyphs are numbers below zero from here on: each copy its own)
    const set = use.split.size ? parted(it, texts, use.split) : it
    await this.glyphText(
      set,
      ctx,
      use.name,
      (g) => (g < 0 ? -1 - g : (use.sub!.glyphs.get(g) ?? 0)).toString(16).padStart(4, '0'),
      (g) => (g < 0 ? (use.copied![-1 - g - use.sub!.copies] * it.size) / 1000 : font.advanceOf(g) * k),
    )
    if (actual) ctx.ops.push('EMC')
  }

  private async stdText(it: StdText, ctx: Ctx) {
    let use = this.std.get(it.font)
    if (!use) this.std.set(it.font, (use = { name: `F${this.fonts.size + this.std.size + 1}` }))
    ctx.res.add(`F ${use.name} ${this.fontRef(use.name)}`)
    const bold = isBold(it.font)
    await this.glyphText(it, ctx, use.name, (g) => g.toString(16).padStart(2, '0'), (g) => (stdWidth(g, bold) * it.size) / 1000)
  }

  /** the glyphs as one TJ, each moved from where the font's width puts it to where the layout did */
  private async glyphText(it: Extract<DrawItem, { t: 'text' }>, ctx: Ctx, font: string, code: (g: number) => string, width: (g: number) => number) {
    const ops = ctx.ops
    const syn = it.synthetic
    const line = it.outline
    if (it.paint) {
      // the gradient painted through the glyphs as a clip
      ops.push('q')
      // (not of a font that is not in the file: pdf.js has no outlines of it to clip with, and would show nothing)
      const name = typeof it.font === 'string' ? this.pattern(ctx, it.paint) : null
      if (name) {
        await this.gradientAlpha(ctx, it.paint)
        ops.push(`/Pattern cs /${name} scn`)
        this.glyphs(it, ctx, font, code, width, 0)
      } else {
        this.glyphs(it, ctx, font, code, width, 7)
        await this.gradientAlpha(ctx, it.paint)
        ops.push(`/${this.shading(ctx, it.paint)} sh`)
      }
      ops.push('Q')
      if (!line) return
    }
    if (line?.paint) {
      // a gradient along the outline, over the fill
      if (!it.paint && it.fill.a > 0) await this.glyphText({ ...it, outline: undefined }, ctx, font, code, width)
      ops.push('q')
      const name = await this.strokeWith(ctx, line.paint)
      if (name) {
        // (the pattern for the fill too, of which nothing is painted: pdf.js has the outlines of an embedded font only then)
        ops.push(`/Pattern cs /${name} scn`, `${n(line.width)} w`, '1 j')
        this.glyphs(it, ctx, font, code, width, 1)
      }
      ops.push('Q')
      return
    }
    ops.push('q')
    const filled = !it.paint && it.fill.a > 0
    const alpha = filled ? it.fill.a : (line?.color.a ?? it.fill.a)
    if (alpha < 1) this.alpha(ctx, alpha, alpha)
    if (filled) ops.push(`${rgb(it.fill)} rg`)
    // (an outline over the fill; else a bold the file has no font for is the fill's color drawn along the edges)
    if (line) ops.push(`${rgb(line.color)} RG`, `${n(line.width)} w`, '1 j')
    else if (syn?.bold) ops.push(`${rgb(it.fill)} RG`, `${n(it.size * 0.03)} w`)
    this.glyphs(it, ctx, font, code, width, line ? (filled ? 2 : 1) : syn?.bold ? 2 : 0)
    ops.push('Q')
  }

  /** the text object of `it`, in the rendering mode `mode` (0 filled, 1 stroked, 2 both, 7 a clip) */
  private glyphs(it: Extract<DrawItem, { t: 'text' }>, ctx: Ctx, font: string, code: (g: number) => string, width: (g: number) => number, mode: number) {
    const ops = ctx.ops
    const syn = it.synthetic
    if (mode) ops.push(`${mode} Tr`)
    const skew = syn?.italic ? 0.21 : 0
    ops.push('BT', `/${font} ${n(it.size)} Tf`)
    const placed = it.dx?.some((v) => v) || it.dy?.some((v) => v)
    if (placed) {
      // glyphs moved off the pen: each at its own place
      let x = it.x
      it.glyphs.forEach((g, i) => {
        ops.push(`1 0 ${n(skew)} -1 ${n(x + (it.dx?.[i] ?? 0))} ${n(it.y - (it.dy?.[i] ?? 0))} Tm <${code(g)}> Tj`)
        x += it.advances[i]
      })
    } else {
      ops.push(`1 0 ${n(skew)} -1 ${n(it.x)} ${n(it.y)} Tm`)
      let tj = ''
      let run = ''
      it.glyphs.forEach((g, i) => {
        run += code(g)
        const off = it.advances[i] - width(g)
        if (Math.abs(off) > 1e-3 && i < it.glyphs.length - 1) {
          tj += `<${run}>${n((-off * 1000) / it.size)}`
          run = ''
        }
      })
      if (run) tj += `<${run}>`
      ops.push(`[${tj}] TJ`)
    }
    ops.push('ET')
  }

  private async image(it: Extract<DrawItem, { t: 'image' }>, ctx: Ctx) {
    if (it.w <= 0 || it.h <= 0) return
    const xo = await this.xobject(it.image)
    if (!xo) return
    ctx.res.add(`X ${xo.name} ${xo.ref}`)
    ctx.ops.push('q')
    if (it.opacity !== undefined && it.opacity < 1) this.alpha(ctx, it.opacity!, it.opacity!)
    ctx.ops.push(`${placed(it, xo.turn).map(nm).join(' ')} cm`, `/${xo.name} Do`, 'Q')
  }

  private async xobject(img: ImageData): Promise<{ name: string; ref: number; turn?: number } | null> {
    const key = img.key ?? (img.recolor ? img : img.bytes)
    const known = this.images.get(key)
    if (known !== undefined) return known
    let out: { name: string; ref: number; turn?: number } | null = null
    const kind = sniffImage(img.bytes)
    try {
      if (kind === 'jpeg') {
        const info = jpegInfo(img.bytes)
        if (info) {
          const ref = this.alloc()
          const cs = img.recolor ? await this.recolored(img.recolor, info.components) : info.components === 1 ? '/DeviceGray' : info.components === 4 ? '/DeviceCMYK' : '/DeviceRGB'
          const decode = info.components === 4 && info.adobe ? '/Decode[1 0 1 0 1 0 1 0]' : ''
          await this.stream(ref, `/Type/XObject/Subtype/Image/Width ${info.w}/Height ${info.h}/ColorSpace${cs}/BitsPerComponent 8${decode}/Filter/DCTDecode`, img.bytes, false)
          // (DCTDecode named in the dictionary: the bytes are the JPEG as it is)
          out = { name: `Im${this.images.size + 1}`, ref, ...(this.opts.turnPhotos ? { turn: pictureInfo(img.bytes)?.orientation } : {}) }
        }
      } else if (kind === 'png' || kind === 'gif') {
        const px = kind === 'png' ? await decodePng(img.bytes) : decodeGif(img.bytes)
        out = { name: `Im${this.images.size + 1}`, ref: await this.pixels(px) }
      }
    } catch (e) {
      this.warn(`A picture could not be read: ${(e as Error).message}`)
    }
    if (!out && kind !== 'png' && kind !== 'jpeg' && kind !== 'gif') this.warn(`Pictures in ${(kind ?? 'an unknown format').toUpperCase()} are not drawn in a PDF yet`)
    this.images.set(key, out)
    return out
  }

  /**
   * The color space of a picture drawn in other colors than its own: its components are said to be inks of no name, and a
   * function says what red, green and blue each mix of them is. (A `Decode` array could say brightness and contrast, but
   * readers do not agree on one that goes past 0-1.)
   */
  private async recolored(r: Recolor, components: number): Promise<string> {
    const ref = this.alloc()
    await this.stream(ref, `/FunctionType 4/Domain[${'0 1 '.repeat(components).trim()}]/Range[0 1 0 1 0 1]`, latin1(recolorFunction(r, components)))
    return `[/DeviceN[${Array.from({ length: components }, (_, i) => `/C${i + 1}`).join('')}]/DeviceRGB ${ref} 0 R]`
  }

  private async pixels(px: Pixels): Promise<number> {
    const ref = this.alloc()
    let smask = ''
    if (px.alpha) {
      const s = this.alloc()
      await this.stream(s, `/Type/XObject/Subtype/Image/Width ${px.w}/Height ${px.h}/ColorSpace/DeviceGray/BitsPerComponent 8`, px.alpha)
      smask = `/SMask ${s} 0 R`
    }
    await this.stream(ref, `/Type/XObject/Subtype/Image/Width ${px.w}/Height ${px.h}/ColorSpace/${px.channels === 1 ? 'DeviceGray' : 'DeviceRGB'}/BitsPerComponent 8${smask}`, px.color)
    return ref
  }
}

/**
 * The matrix that puts an image (the unit square, its first row at the top) into the box of `it`: as stored, or with the
 * EXIF orientation `turn` done.
 */
function placed(it: { x: number; y: number; w: number; h: number }, turn = 1): number[] {
  /** where the stored point at `u` across, `v` down is seen, as shares of the box */
  const seen = (u: number, v: number): [number, number] =>
    ([[u, v], [1 - u, v], [1 - u, 1 - v], [u, 1 - v], [v, u], [1 - v, u], [1 - v, 1 - u], [v, 1 - u]] as [number, number][])[turn - 1] ?? [u, v]
  const at = ([x, y]: [number, number]) => [it.x + x * it.w, it.y + y * it.h]
  // (the unit square's origin is the image's bottom left)
  const o = at(seen(0, 1))
  const right = at(seen(1, 1))
  const up = at(seen(0, 0))
  return [right[0] - o[0], right[1] - o[1], up[0] - o[0], up[1] - o[1], o[0], o[1]]
}

/**
 * The characters of a glyph that stands for several of a right-to-left script (the lam-alef ligature, a letter with its
 * mark composed). Readers do not agree on the order of such a text: one that reorders what it reads (pdf.js) turns the
 * characters of one glyph round with the line, one that places glyphs (PDFKit) does not. A glyph for each character,
 * each a share of the width, reads the same in both.
 */
function severalRtl(text: string): string[] | undefined {
  const chars = [...text]
  return chars.length > 1 && isRtlCp(chars[0].codePointAt(0)!) ? chars : undefined
}

const splitKey = (glyph: number, text: string) => `${glyph} ${text}`

/** `it` with each split glyph as its copies: the drawn one first, the blank ones after it. A copy is -1 - its number in the subset */
function parted(it: Extract<DrawItem, { t: 'text' }>, texts: string[], split: FontUse['split']): Extract<DrawItem, { t: 'text' }> {
  const glyphs: number[] = []
  const advances: number[] = []
  const clusters: number[] = []
  const dx: number[] = []
  const dy: number[] = []
  it.glyphs.forEach((g, i) => {
    const entry = split.get(splitKey(g, texts[i]))
    const n = entry?.chars.length ?? 1
    for (let k = 0; k < n; k++) {
      glyphs.push(entry ? -1 - (entry.at + k) : g)
      advances.push(it.advances[i] / n)
      clusters.push(it.clusters[i])
      dx.push(it.dx?.[i] ?? 0)
      dy.push(it.dy?.[i] ?? 0)
    }
  })
  return { ...it, glyphs, advances, clusters, ...(it.dx ? { dx } : {}), ...(it.dy ? { dy } : {}) }
}

type StdText = Extract<DrawItem, { t: 'text' }> & { font: StdFont }

interface Ctx {
  ops: string[]
  /** user space to PDF space, for links */
  m: Matrix
  /** the content stream's own space to PDF space: the page's is the identity, a form's the space it is drawn in */
  base: Matrix
  /** the page's size in points: what a form's box must hold */
  page: [number, number]
  links: { rect: number[]; url: string; dest?: { page: number; y?: number }; tag?: TagNode }[]
  /** the page's marked content, of a tagged file (none inside a sequence that is open, and in a form) */
  marks?: Marks
  /** resources the page uses: "F name ref", "X name ref"… */
  res: Set<string>
}

/**
 * A text without the glyphs of characters that are not drawn (direction marks, joiners…), and the characters each other
 * glyph stands for. Such a glyph is a space of no width: a reader would give a space in the middle of a word for it.
 */
function seen(it: Extract<DrawItem, { t: 'text' }>): Extract<DrawItem, { t: 'text' }> & { texts: string[] } {
  const texts = glyphTexts(it)
  const hidden = it.clusters.map((c, i) => !it.advances[i] && isHidden(it.text.codePointAt(c) ?? 0))
  if (!hidden.includes(true)) return { ...it, texts }
  const kept = <T>(list: T[]) => list.filter((_, i) => !hidden[i])
  return { ...it, glyphs: kept(it.glyphs), advances: kept(it.advances), clusters: kept(it.clusters), ...(it.dx ? { dx: kept(it.dx) } : {}), ...(it.dy ? { dy: kept(it.dy) } : {}), texts: kept(texts) }
}

/** text of a font that is not embedded, set in Helvetica: each cluster's characters where its glyphs were */
function asStd(it: Extract<DrawItem, { t: 'text' }>, texts: string[]): StdText {
  const font = it.font as Font | PlatformFont
  const std = font.weight >= 600 ? (font.italic ? 'Helvetica-BoldOblique' : 'Helvetica-Bold') : font.italic ? 'Helvetica-Oblique' : 'Helvetica'
  const bold = isBold(std)
  const glyphs: number[] = []
  const advances: number[] = []
  const clusters: number[] = []
  // each cluster as wide as its glyphs together
  const widths = new Map<number, number>()
  it.clusters.forEach((c, k) => widths.set(c, (widths.get(c) ?? 0) + it.advances[k]))
  it.glyphs.forEach((_, i) => {
    const from = it.clusters[i] ?? 0
    if (!texts[i]) return
    // its last character takes up what its others do not; a tab is pen movement: a space, whose width is the layout's
    let width = widths.get(from) ?? 0
    const chars = [...texts[i].replace(/\t/g, ' ')]
    chars.forEach((ch, k) => {
      const code = stdCodeOf(ch)
      const w = k < chars.length - 1 ? (stdWidth(code, bold) * it.size) / 1000 : width
      glyphs.push(code)
      advances.push(w)
      clusters.push(from)
      width -= w
    })
  })
  return { ...it, font: std, glyphs, advances, clusters, dx: undefined, dy: undefined, synthetic: undefined }
}

function stdCodeOf(ch: string): number {
  const cp = ch.codePointAt(0)!
  for (let c = 32; c < 256; c++) if (stdChar(c).codePointAt(0) === cp) return c
  return 0x3f
}

function pathOps(d: Seg[]): string {
  const out: string[] = []
  for (const s of d) {
    if (s.k === 'M') out.push(`${n(s.x)} ${n(s.y)} m`)
    else if (s.k === 'L') out.push(`${n(s.x)} ${n(s.y)} l`)
    else if (s.k === 'C') out.push(`${n(s.x1)} ${n(s.y1)} ${n(s.x2)} ${n(s.y2)} ${n(s.x)} ${n(s.y)} c`)
    else out.push('h')
  }
  return out.join(' ')
}

const rgb = (c: Rgba) => `${n(c.r / 255)} ${n(c.g / 255)} ${n(c.b / 255)}`

/** what `Recolor` does, as a PDF calculates it: from the components of a pixel (gray; red, green, blue; or four inks) on the stack */
function recolorFunction({ gray, levels }: Recolor, components: number): string {
  const f = (v: number) => String(+v.toFixed(5))
  // one channel less its ink and the black, and the next one to the top
  const ink = '1 exch sub 3 index mul 3 1 roll '
  let out = components === 1 ? 'dup dup ' : components === 4 ? `1 exch sub 4 1 roll ${ink.repeat(3)}4 -1 roll pop ` : ''
  if (gray) out += `${f(LUMA[2])} mul exch ${f(LUMA[1])} mul add exch ${f(LUMA[0])} mul add dup dup `
  levels.forEach((l, i) => {
    // (what comes out at the end is cut to 0-1 by the function's range)
    const cut = i < levels.length - 1 ? 'dup 0 lt {pop 0} if dup 1 gt {pop 1} if ' : ''
    for (const k of [2, 1, 0]) out += `${f(l.slope[k])} mul ${f(l.intercept[k])} add ${cut}3 1 roll `
  })
  return `{${out.trim()}}`
}

/** a gradient of no length (its two points at one place, a circle of no radius) paints its last stop's color, as SVG says */
function settled(p: Paint): Paint {
  if (p.t === 'color') return p
  const flat = p.t === 'linear' ? p.x0 === p.x1 && p.y0 === p.y1 : !(p.r > 0 || p.fr)
  const last = [...p.stops].sort((a, b) => a.at - b.at).pop()
  return flat || !last ? { t: 'color', color: last?.color ?? { r: 0, g: 0, b: 0, a: 0 } } : p
}

/**
 * A function from 0-1 to the stops' colors (`color` writes one): an interpolation between two, a stitching of them for
 * more. Two stops at one place make a hard edge: the interval between them, of no width, is left out.
 */
function stopsFunction(stops: Stop[], color: (c: Rgba) => string): string {
  // (places as they are written: stops that round to one place make one hard edge, not an interval of no width)
  const s = (stops.length ? [...stops] : [{ at: 0, color: { r: 0, g: 0, b: 0, a: 1 } }]).map((x) => ({ ...x, at: Number(nm(Math.min(1, Math.max(0, x.at)))) })).sort((a, b) => a.at - b.at)
  if (s[0].at > 0) s.unshift({ at: 0, color: s[0].color })
  if (s[s.length - 1].at < 1) s.push({ at: 1, color: s[s.length - 1].color })
  const lerp = (a: Rgba, b: Rgba) => `<</FunctionType 2/Domain[0 1]/C0[${color(a)}]/C1[${color(b)}]/N 1>>`
  const parts: { from: number; fn: string }[] = []
  for (let i = 0; i < s.length - 1; i++) if (s[i + 1].at > s[i].at) parts.push({ from: s[i].at, fn: lerp(s[i].color, s[i + 1].color) })
  if (!parts.length) return lerp(s[s.length - 1].color, s[s.length - 1].color)
  if (parts.length === 1) return parts[0].fn
  return `<</FunctionType 3/Domain[0 1]/Functions[${parts.map((p) => p.fn).join('')}]/Bounds[${parts.slice(1).map((p) => nm(p.from)).join(' ')}]/Encode[${parts.map(() => '0 1').join(' ')}]>>`
}
