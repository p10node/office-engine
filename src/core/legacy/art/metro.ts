/**
 * The shape in DrawingML that later Office programs put beside what a binary format can hold of it: the property
 * `metroBlob`, a ZIP file ([MS-ODRAW] 2.3.4.41). It is read for two things, and `packageOf` finds it for both:
 *
 * - beside the outline of a shape the format has no type for (.ppt, .doc, .rtf): the outline is drawn from its points
 *   (`freeform`), and the package names the preset, which says where the text stands. Only the beginning of the shape
 *   is read, here, without waiting;
 * - beside a picture of a box a .ppt cannot hold (text in columns): the box is taken in the picture's place, all of it
 *   (`../ppt/packed`).
 */
import { SHAPE_LIMITS } from '../../limits'
import { presetFrame } from '../../pptx/geometry'
import { P, type Props } from './props'

/** the package beside a property of a shape (its points, its picture): that of the shape which has the property, itself or its master */
export function packageOf(props: Props, beside: number): Uint8Array | undefined {
  let of: Props | undefined = props
  while (of && !of.own.has(beside)) of = of.master
  return of?.own.get(P.metroBlob)?.complex
}

/** left, top, right, bottom of the text in parts of 21600 of the frame `w` × `h` (undefined: the shape names no preset) */
export function metroArea(props: Props, w: number, h: number): number[] | undefined {
  const zip = packageOf(props, P.pVertices)
  const xml = zip && shapeXml(zip)
  const geom = xml ? /<a:prstGeom\s(?:[^<>]*?\s)?prst="(\w+)"[^<>]*>/.exec(xml) : null
  if (!xml || !geom) return undefined
  const from = geom.index + geom[0].length
  const list = geom[0].endsWith('/>') ? '' : xml.slice(from, xml.indexOf('</a:prstGeom>', from) >>> 0)
  const adj: Record<string, number> = {}
  for (const [, name, v] of list.matchAll(/<a:gd name="(\w{1,20})" fmla="val (-?\d{1,10})"/g)) adj[name] = Number(v)
  // (by the proportions of the frame alone: the formats measure it in different units)
  const long = Math.max(1, w, h) / 1000
  const [px, py] = [Math.max(1, w) / long, Math.max(1, h) / long]
  const text = presetFrame(geom[1], px, py, adj)?.text
  return text && [(text.x / px) * 21600, (text.y / py) * 21600, ((text.x + text.w) / px) * 21600, ((text.y + text.h) / py) * 21600]
}

/** the beginning of the shape in DrawingML: drs/shapexml.xml of PowerPoint, drs/e2oDoc.xml of Word */
function shapeXml(b: Uint8Array): string | undefined {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength)
  // the directory of the ZIP file, which its last record points to
  let end = b.length - 22
  while (end >= 0 && v.getUint32(end, true) !== 0x06054b50) end--
  if (end < 0) return undefined
  const name = (at: number, n: number) => String.fromCharCode(...b.subarray(at, at + Math.min(n, 64)))
  let at = v.getUint32(end + 16, true)
  for (let i = 0; i < 64 && at + 46 <= b.length && v.getUint32(at, true) === 0x02014b50; i++) {
    const n = v.getUint16(at + 28, true)
    if (/^drs\/(shapexml|e2oDoc)\.xml$/.test(name(at + 46, n))) {
      const method = v.getUint16(at + 10, true)
      const head = v.getUint32(at + 42, true)
      if (head + 30 > b.length) return undefined
      const from = head + 30 + v.getUint16(head + 26, true) + v.getUint16(head + 28, true)
      const data = b.subarray(from, from + v.getUint32(at + 20, true))
      return method === 8 || method === 0 ? new TextDecoder().decode(method ? inflate(data, SHAPE_LIMITS.head) : data.subarray(0, SHAPE_LIMITS.head)) : undefined
    }
    at += 46 + n + v.getUint16(at + 30, true) + v.getUint16(at + 32, true)
  }
  return undefined
}

// ---------------------------------------------------------------- deflate

/** how many symbols a Huffman code has of each length, and the symbols in the order of their codes */
interface Code {
  count: Uint16Array
  symbols: Uint16Array
}

function code(lengths: Uint8Array): Code {
  const count = new Uint16Array(16)
  for (const n of lengths) count[n]++
  count[0] = 0
  const next = new Uint16Array(16)
  for (let i = 1; i < 16; i++) next[i] = next[i - 1] + count[i - 1]
  const symbols = new Uint16Array(lengths.length)
  lengths.forEach((n, s) => n && (symbols[next[n]++] = s))
  return { count, symbols }
}

/** what a length or distance symbol begins at, and its extra bits */
const spans = (n: number, first: number, groups: number, bits: (s: number) => number) => {
  const out: [number, number][] = []
  for (let s = 0, at = first; s < n; s++) {
    const extra = s < groups * 2 ? 0 : bits(s)
    out.push([at, extra])
    at += 1 << extra
  }
  return out
}
const LENGTHS = spans(28, 3, 4, (s) => (s >> 2) - 1)
LENGTHS.push([258, 0])
const DISTANCES = spans(30, 1, 2, (s) => (s >> 1) - 1)
const ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15]
const FIXED = [code(Uint8Array.from({ length: 288 }, (_, i) => (i < 144 ? 8 : i < 256 ? 9 : i < 280 ? 7 : 8))), code(new Uint8Array(30).fill(5))]

/**
 * The first `most` bytes of deflated data, or as many as can be read. (The unpacking of the runtime gives its bytes
 * later; the shapes of a file are written one after the other, without waiting.)
 */
export function inflate(b: Uint8Array, most: number): Uint8Array {
  const out = new Uint8Array(most)
  let n = 0
  let at = 0
  let bit = 0
  const bits = (k: number) => {
    let v = 0
    for (let i = 0; i < k; i++) {
      if (at >= b.length) throw new RangeError('end of data')
      v |= ((b[at] >> bit) & 1) << i
      if (++bit === 8) {
        bit = 0
        at++
      }
    }
    return v
  }
  const symbol = ({ count, symbols }: Code) => {
    for (let len = 1, value = 0, first = 0, index = 0; len < 16; len++) {
      value |= bits(1)
      if (value - first < count[len]) return symbols[index + value - first]
      index += count[len]
      first = (first + count[len]) << 1
      value <<= 1
    }
    throw new RangeError('no such code')
  }
  const lengths = (): Code[] => {
    const [lits, dists, codes] = [bits(5) + 257, bits(5) + 1, bits(4) + 4]
    const own = new Uint8Array(19)
    for (let i = 0; i < codes; i++) own[ORDER[i]] = bits(3)
    const how = code(own)
    const all = new Uint8Array(lits + dists)
    for (let i = 0; i < all.length; ) {
      const s = symbol(how)
      if (s < 16) all[i++] = s
      else {
        const [value, times] = s === 16 ? [all[i - 1] ?? 0, 3 + bits(2)] : [0, s === 17 ? 3 + bits(3) : 11 + bits(7)]
        all.fill(value, i, (i += times))
      }
    }
    return [code(all.subarray(0, lits)), code(all.subarray(lits))]
  }
  try {
    for (let last = 0; !last && n < most; ) {
      last = bits(1)
      const type = bits(2)
      if (type === 0) {
        if (bit) at++
        bit = 0
        const part = b.subarray(at + 4, at + 4 + (b[at] | (b[at + 1] << 8))).subarray(0, most - n)
        out.set(part, n)
        n += part.length
        at += 4 + (b[at] | (b[at + 1] << 8))
        continue
      }
      if (type === 3) break
      const [lits, dists] = type === 1 ? FIXED : lengths()
      for (let s = symbol(lits); s !== 256 && n < most; s = symbol(lits)) {
        if (s < 256) out[n++] = s
        else {
          const [size, more] = LENGTHS[s - 257]
          let k = size + bits(more)
          const [start, extra] = DISTANCES[symbol(dists)]
          const back = start + bits(extra)
          if (back > n) return out.subarray(0, n)
          for (; k > 0 && n < most; k--, n++) out[n] = out[n - back]
        }
      }
    }
  } catch {
    // (damaged, or cut off: what came before)
  }
  return out.subarray(0, n)
}
