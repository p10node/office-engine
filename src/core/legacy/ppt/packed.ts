/**
 * The shapes PowerPoint 2007 and later keep in a .ppt a second time (the property `metroBlob`, [MS-ODRAW] 2.3.4.41): a
 * box the old format cannot say (text in columns, turned the other way) is a picture there, and beside it the box itself
 * as a small Office Open XML package. The package is whatever the file's author wrote: what is taken of it is written
 * anew, piece by piece, and anything not known here makes the whole of it unread, so that the picture is shown.
 */
import { SHAPE_LIMITS } from '../../limits'
import { dirOf, OpcPackage } from '../../opc'
import { attrText, escAttr, escText, isNode, kidOf, local, parseRaw, prefixOf, rootEl, type RNode } from '../../raw'
import { BlobSource } from '../../source'
import { decodeEntities, decodeXml } from '../../xml'
import { ZipArchive } from '../../zip'
import { MEDIA_EXTS } from './escher'

const NS: Record<string, string> = {
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}
/** elements inside one another: a shape has about twenty, and those of the slide and its groups come on top */
const MAX_DEPTH = 100
/** the accents the scheme of a .ppt has no room for: the file's theme says them */
const ACCENTS = /^accent[3-6]$/

/** relates a target to the part the shape is written into, and gives the relationship's id */
type Relate = (type: 'image' | 'hyperlink', target: string, external?: boolean) => string

export interface PackedShape {
  /** a text box (not a shape with text in it) */
  txBox: boolean
  /** its fill is the slide's background */
  bgFill: boolean
  /** degrees, turned before it is flipped (as `rotationOf`) */
  rot: number
  flipH: boolean
  flipV: boolean
  /** its size, in EMU */
  size: [number, number]
  /** how far each side of its picture is from its own: left, top, right, bottom, in parts of its width and height */
  room?: [number, number, number, number]
  /** all of it but its frame and what it is called */
  xml: (frame: string, relate: Relate) => string
}

const ATTR = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g

/** an element that is written: its attributes and what is in it, in order */
type Piece = string | ((relate: Relate) => string)

/** Reads the packed shapes of one presentation. */
export class PackedShapes {
  private left = { ...SHAPE_LIMITS }
  private count = 0

  /** `media` puts a picture into the presentation */
  constructor(private media: (name: string, data: Uint8Array) => void) {}

  /** the shape with text a package holds; undefined where it holds something else, or anything that is not known */
  async read(blob: Uint8Array, theme: () => Promise<Record<string, string> | undefined>): Promise<PackedShape | undefined> {
    try {
      const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([blob as Uint8Array<ArrayBuffer>]))))
      // (the relationships are read by the package itself: their size is counted before)
      const rels = async (part: string) => {
        const path = `${part ? `${dirOf(part)}/` : ''}_rels/${part.slice(part.lastIndexOf('/') + 1)}.rels`.replace(/^\//, '')
        if (pkg.zip.has(path)) await this.bytes(pkg.zip, path)
        return pkg.rels(part)
      }
      const root = await rels('')
      const of = (type: string) => [...root.values()].find((r) => !r.external && r.type === `http://schemas.microsoft.com/office/2006/relationships/${type}`)?.target
      const path = of('shapeXml')
      if (!path) return undefined
      const sp = rootEl(parseRaw(decodeXml(await this.bytes(pkg.zip, path))))
      const spPr = kidOf(sp, 'spPr')
      const body = kidOf(sp, 'txBody')
      if (sp?.q !== 'p:sp' || !spPr || !body) return undefined
      const media = new Map<string, Uint8Array>()
      const taken = new Reader(await rels(path), await theme(), async (file) => {
        const ext = file.slice(file.lastIndexOf('.') + 1).toLowerCase()
        const name = `shape${++this.count}.${{ jpeg: 'jpg', tif: 'tiff' }[ext] ?? ext}`
        if (!MEDIA_EXTS.has(name.slice(name.lastIndexOf('.') + 1))) throw new Error('a picture no viewer shows')
        media.set(name, await this.bytes(pkg.zip, file, 'pictures'))
        return `../media/${name}`
      })
      const scope = taken.scope(sp, {})
      const xfrm = kidOf(spPr, 'xfrm')
      spPr.c = spPr.c.filter((k) => k !== xfrm)
      const inner: Piece[] = []
      for (const k of sp.c) if (isNode(k) && ['spPr', 'style', 'txBody'].includes(local(k.q))) inner.push(k === spPr ? await taken.piece(k, scope, 1, true) : await taken.piece(k, scope, 1))
      if (!taken.text) return undefined
      const down = of('downRev')
      return {
        ...frameOf(xfrm),
        txBox: on(attrsOf(kidOf(kidOf(sp, 'nvSpPr'), 'cNvSpPr')).txBox),
        bgFill: on(attrsOf(sp).useBgFill),
        room: down ? roomOf(rootEl(parseRaw(decodeXml(await this.bytes(pkg.zip, down))))) : undefined,
        xml: (frame, relate) => {
          for (const [name, data] of media) this.media(name, data)
          return inner.map((p) => (typeof p === 'string' ? p : p(relate))).join('').replace(FRAME, () => frame)
        },
      }
    } catch {
      return undefined
    }
  }

  private async bytes(zip: ZipArchive, path: string, kind: 'xml' | 'pictures' = 'xml'): Promise<Uint8Array> {
    // (counted as it comes: a part that breaks off or runs past the limit has been unpacked too)
    const seen = new TransformStream<Uint8Array, Uint8Array>({ transform: (c, out) => ((this.left[kind] -= c.length), out.enqueue(c)) })
    return new Uint8Array(await new Response((await zip.stream(path, undefined, this.left[kind])).pipeThrough(seen)).arrayBuffer())
  }
}

/** stands for the frame, first in `p:spPr` (no text can hold it: this character is not one of XML's) */
const FRAME = '\u0000'

const on = (v: string | undefined) => v === '1' || v === 'true'

/** the attributes of an element, by the names they are written with */
function attrsOf(n: RNode | undefined): Record<string, string> {
  const out: Record<string, string> = Object.create(null)
  for (const m of n?.a.matchAll(ATTR) ?? []) out[m[1]] = attrText(m[2] ?? m[3])
  return out
}

function frameOf(xfrm: RNode | undefined): Pick<PackedShape, 'rot' | 'flipH' | 'flipV' | 'size'> {
  const a = attrsOf(xfrm)
  const [flipH, flipV] = [on(a.flipH), on(a.flipV)]
  const rot = ((((Number(a.rot) || 0) / 60000) % 360) + 360) % 360
  const { cx, cy } = attrsOf(kidOf(xfrm, 'ext'))
  return { flipH, flipV, rot: flipH !== flipV && rot ? 360 - rot : rot, size: [Math.max(0, Number(cx) || 0), Math.max(0, Number(cy) || 0)] }
}

/** the room between a shape and the sides of its picture, which PowerPoint writes in fractions of the shape's size */
function roomOf(root: RNode | undefined): PackedShape['room'] {
  const all = kidOf(root, 'preciseEffectOffsets')
  const side = (name: string) => {
    const { n, d } = attrsOf(kidOf(all, name))
    return Number(n) / Number(d)
  }
  const [l, t, r, b] = [side('l'), side('t'), side('r'), side('b')]
  const sane = [l, t, r, b].every((v) => Math.abs(v) < 100) && 1 - l + r > 0.01 && 1 - t + b > 0.01
  return sane ? [l, t, r, b] : undefined
}

/** Takes the elements of a shape over, and what they refer to. Throws where it finds anything it does not know. */
class Reader {
  /** there is text among them */
  text = false

  constructor(
    private rels: Awaited<ReturnType<OpcPackage['rels']>>,
    private theme: Record<string, string> | undefined,
    private picture: (path: string) => Promise<string>,
  ) {}

  /** the namespaces in reach of an element: what is written has one name for each of the three, which these have to be */
  scope(n: RNode, outer: Record<string, string>): Record<string, string> {
    if (!n.a.includes('xmlns')) return outer
    const own = { ...outer }
    for (const [k, v] of Object.entries(attrsOf(n))) if (k.startsWith('xmlns:')) own[k.slice(6)] = v
    return own
  }

  async piece(n: RNode, outer: Record<string, string>, depth: number, framed = false): Promise<Piece> {
    if (depth > MAX_DEPTH) throw new Error('nested too deep')
    const scope = this.scope(n, outer)
    const prefix = prefixOf(n.q).slice(0, -1)
    if ((prefix !== 'a' && prefix !== 'p') || scope[prefix] !== NS[prefix] || !/^[a-z]\w*$/i.test(local(n.q))) throw new Error(`unknown element ${n.q}`)
    const attrs = attrsOf(n)
    const name = local(n.q)
    let q = n.q
    if (name === 'schemeClr' && ACCENTS.test(attrs.val) && this.theme) [q, attrs.val] = ['a:srgbClr', this.theme[attrs.val]]
    let a = ''
    let related: ((relate: Relate) => string) | undefined
    for (const [k, v] of Object.entries(attrs)) {
      if (k === 'xmlns' || k.startsWith('xmlns:')) continue
      if (!k.includes(':')) {
        if (!/^[a-z]\w*$/i.test(k)) throw new Error(`unknown attribute ${k}`)
        a += ` ${k}="${escAttr(v)}"`
      } else if (k.startsWith('r:') && scope.r === NS.r) {
        // a picture is taken along; one that is linked, too, is shown as the copy in the file
        const rel = this.rels.get(v)
        if (k === 'r:embed' && name === 'blip' && rel && !rel.external) {
          const target = await this.picture(rel.target)
          related = (relate) => ` r:embed="${relate('image', target)}"`
        } else if (k === 'r:id' && LINKS.has(name)) {
          if (rel?.external && !attrs.action) related = (relate) => ` r:id="${relate('hyperlink', rel.target.replace(/[\u0000-\u001f\u007f]/g, '').trim(), true)}"`
          else if (!v && /^ppaction:\/\/hlinkshowjump\?jump=\w+$/.test(attrs.action ?? '')) a += ' r:id=""'
          // (a link to a slide: a package does not hold the presentation it was made from)
          else return ''
        } else if (k !== 'r:link' || name !== 'blip') throw new Error(`unknown reference ${k}`)
      }
    }
    if (LINKS.has(name) && !related && !a.includes(' r:id=')) return ''
    if (name === 'blip' && !related) throw new Error('a picture without its file')
    // (extensions are for the program that wrote them; the sound of a link is not taken)
    const kids: Piece[] = framed ? [FRAME] : []
    if (name === 't') {
      const t = textIn(n)
      this.text ||= /\S/.test(t)
      kids.push(escText(t))
    } else if (!LINKS.has(name)) for (const k of n.c) if (isNode(k) && local(k.q) !== 'extLst') kids.push(await this.piece(k, scope, depth + 1))
    if (!related && kids.every((k) => typeof k === 'string')) return kids.length ? `<${q}${a}>${kids.join('')}</${q}>` : `<${q}${a}/>`
    return (relate) => `<${q}${a}${related?.(relate) ?? ''}>${kids.map((k) => (typeof k === 'string' ? k : k(relate))).join('')}</${q}>`
  }
}

const LINKS = new Set(['hlinkClick', 'hlinkMouseOver', 'hlinkHover'])

/** the text in an element: what is not a comment or an instruction */
const textIn = (n: RNode) => n.c.map((c) => (typeof c !== 'string' ? '' : c.startsWith('<![CDATA[') ? c.slice(9, -3) : c.startsWith('<') ? '' : decodeEntities(c))).join('')
