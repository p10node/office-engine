/**
 * What a picture's bytes say of it, read from their headers: the format, the size in pixels, the resolution and the EXIF
 * turn. The one place that knows: no DOM, nothing decoded.
 */
import { crc32 } from './zipwrite'

export type PictureType = 'png' | 'jpeg' | 'gif' | 'bmp' | 'webp' | 'tiff' | 'heic' | 'avif' | 'svg' | 'emf' | 'wmf'

export interface PictureInfo {
  type: PictureType
  /** pixels as stored, before any EXIF turn; 0 where the header is not read (HEIC, AVIF, SVG, EMF, WMF) */
  w: number
  h: number
  /** pixels per inch, when the file says */
  dpiX?: number
  dpiY?: number
  /** EXIF orientation: 1 as stored, 2–8 turned and / or mirrored (5–8: width and height change places) */
  orientation: number
}

/** the format of the first bytes (undefined: none of these) */
export function pictureType(b: Uint8Array): PictureType | undefined {
  const at = (i: number, s: string) => [...s].every((c, k) => b[i + k] === c.charCodeAt(0))
  if (b.length < 8) return undefined
  if (b[0] === 0x89 && at(1, 'PNG')) return 'png'
  if (b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return 'jpeg'
  if (at(0, 'GIF8')) return 'gif'
  if (at(0, 'BM') && b.length > 26) return 'bmp'
  if (at(0, 'RIFF') && at(8, 'WEBP')) return 'webp'
  if (b[0] === 1 && b[1] === 0 && b[2] === 0 && b[3] === 0 && at(40, ' EMF')) return 'emf'
  if ((b[0] === 0xd7 && b[1] === 0xcd && b[2] === 0xc6 && b[3] === 0x9a) || ((b[0] === 1 || b[0] === 2) && b[1] === 0 && b[2] === 9 && b[3] === 0)) return 'wmf'
  if (at(0, 'II*\u0000') || at(0, 'MM\u0000*')) return 'tiff'
  if (at(4, 'ftyp')) {
    const brand = String.fromCharCode(...b.subarray(8, 12))
    if (/^(heic|heix|hevc|heim|heis|mif1|msf1)$/.test(brand)) return 'heic'
    if (/^avi[fs]$/.test(brand)) return 'avif'
  }
  const head = new TextDecoder().decode(b.subarray(0, 2048)).replace(/^\ufeff/, '').trimStart()
  if (head.startsWith('<') && /<svg[\s>]/.test(head)) return 'svg'
  return undefined
}

const be16 = (b: Uint8Array, i: number) => (b[i] << 8) | b[i + 1]
const be32 = (b: Uint8Array, i: number) => ((b[i] << 24) | (b[i + 1] << 16) | (b[i + 2] << 8) | b[i + 3]) >>> 0
const le16 = (b: Uint8Array, i: number) => b[i] | (b[i + 1] << 8)
const le32 = (b: Uint8Array, i: number) => (b[i] | (b[i + 1] << 8) | (b[i + 2] << 16) | (b[i + 3] << 24)) >>> 0

interface Tags {
  w?: number
  h?: number
  dpiX?: number
  dpiY?: number
  orientation?: number
  /** where the orientation's value stands, to be written over (see `untagged`), and in which byte order */
  at?: { value: number; short: boolean; le: boolean }
}

/** the first directory of the TIFF structure at `at`: a TIFF file's own, and what an EXIF block is */
function tiffTags(b: Uint8Array, at: number): Tags {
  const out: Tags = {}
  if (at + 8 > b.length || (b[at] !== 0x49 && b[at] !== 0x4d)) return out
  const le = b[at] === 0x49
  const u16 = (i: number) => (le ? le16(b, i) : be16(b, i))
  const u32 = (i: number) => (le ? le32(b, i) : be32(b, i))
  const dir = at + u32(at + 4)
  if (dir + 2 > b.length) return out
  let x = 0
  let y = 0
  let unit = 2
  for (let k = 0, n = u16(dir); k < n && dir + 14 + k * 12 <= b.length; k++) {
    const e = dir + 2 + k * 12
    const tag = u16(e)
    const value = () => (u16(e + 2) === 3 ? u16(e + 8) : u32(e + 8))
    const rational = () => {
      const p = at + u32(e + 8)
      return p + 8 <= b.length && u32(p + 4) ? u32(p) / u32(p + 4) : 0
    }
    if (tag === 256) out.w = value()
    else if (tag === 257) out.h = value()
    else if (tag === 274) (out.orientation = value()), (out.at = { value: e + 8, short: u16(e + 2) === 3, le })
    else if (tag === 282) x = rational()
    else if (tag === 283) y = rational()
    else if (tag === 296) unit = value()
  }
  // (unit 1 is an aspect ratio, not a resolution)
  if (x && y && (unit === 2 || unit === 3)) [out.dpiX, out.dpiY] = unit === 2 ? [x, y] : [x * 2.54, y * 2.54]
  return out
}

const isExif = (b: Uint8Array, i: number) => b[i] === 0x45 && b[i + 1] === 0x78 && b[i + 2] === 0x69 && b[i + 3] === 0x66 && b[i + 4] === 0 && b[i + 5] === 0

export const pictureInfo = (b: Uint8Array): PictureInfo | null => read(b)

/**
 * `b` with every EXIF turn it says written as none: a browser applies the tag wherever it decodes a picture (a canvas
 * and `createImageBitmap` too, which no style or option stops in all of them), and Office documents mean the stored
 * pixels. `b` itself where there is no turn; else a copy of the same length.
 */
export function untagged(b: Uint8Array): Uint8Array {
  let out: Uint8Array | undefined
  read(b, (at, chunk) => {
    out ??= b.slice()
    const bytes = at.short ? 2 : 4
    out.fill(0, at.value, at.value + bytes)
    out[at.value + (at.le ? 0 : bytes - 1)] = 1
    // (a PNG chunk says the checksum of what it holds: a reader leaves out one that does not add up)
    if (chunk) new DataView(out.buffer).setUint32(chunk.end, crc32(out.subarray(chunk.from, chunk.end)))
  })
  return out ?? b
}

type TagPlace = NonNullable<Tags['at']>

/** `turned`: told of each orientation that turns (with the PNG chunk it stands in: from its type to its checksum) */
function read(b: Uint8Array, turned?: (at: TagPlace, chunk?: { from: number; end: number }) => void): PictureInfo | null {
  const type = pictureType(b)
  if (!type) return null
  const out: PictureInfo = { type, w: 0, h: 0, orientation: 1 }
  const size = (w: number, h: number) => ((out.w = w), (out.h = h))
  const dpi = (t: Tags) => t.dpiX && ((out.dpiX = t.dpiX), (out.dpiY = t.dpiY))
  const turn = (t: Tags, chunk?: { from: number; end: number }) => {
    if (!(t.orientation! >= 1 && t.orientation! <= 8)) return
    out.orientation = t.orientation!
    if (t.orientation! > 1) turned?.(t.at!, chunk)
  }
  if (type === 'png' && b.length >= 24) {
    size(be32(b, 16), be32(b, 20))
    // (pHYs and eXIf stand before the image data, or eXIf after it: not looked for there)
    for (let i = 8; i + 12 <= b.length; ) {
      const len = be32(b, i)
      const t = String.fromCharCode(b[i + 4], b[i + 5], b[i + 6], b[i + 7])
      if (t === 'IDAT' || len > b.length) break
      if (t === 'pHYs' && b[i + 16] === 1) dpi({ dpiX: be32(b, i + 8) * 0.0254, dpiY: be32(b, i + 12) * 0.0254 })
      if (t === 'eXIf' && i + 12 + len <= b.length) turn(tiffTags(b, i + 8), { from: i + 4, end: i + 8 + len })
      i += 12 + len
    }
  } else if (type === 'jpeg') {
    let jfif = false
    for (let i = 2, steps = 0; i + 4 <= b.length && steps < 10000; steps++) {
      if (b[i] !== 0xff || b[i + 1] === 0xff) {
        i++
        continue
      }
      const m = b[i + 1]
      if (m === 0xd8 || m === 0x01 || (m >= 0xd0 && m <= 0xd7)) {
        i += 2
        continue
      }
      if (m === 0xe0 && be32(b, i + 4) === 0x4a464946 && i + 16 <= b.length) {
        const unit = b[i + 11]
        const x = be16(b, i + 12)
        const y = be16(b, i + 14)
        if ((unit === 1 || unit === 2) && x && y) {
          dpi(unit === 1 ? { dpiX: x, dpiY: y } : { dpiX: x * 2.54, dpiY: y * 2.54 })
          jfif = true
        }
      } else if (m === 0xe1 && isExif(b, i + 4)) {
        const tags = tiffTags(b, i + 10)
        turn(tags)
        // (a JFIF density, when there is one, is the picture's; a camera writes none)
        if (!jfif) dpi(tags)
      } else if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) {
        if (i + 9 <= b.length) size(be16(b, i + 7), be16(b, i + 5))
        break
      }
      i += 2 + be16(b, i + 2)
    }
  } else if (type === 'gif') size(le16(b, 6), le16(b, 8))
  else if (type === 'bmp' && b.length >= 26) {
    size(Math.abs(le32(b, 18) | 0), Math.abs(le32(b, 22) | 0))
    const x = b.length >= 46 ? le32(b, 38) | 0 : 0
    const y = b.length >= 46 ? le32(b, 42) | 0 : 0
    if (x > 0 && y > 0) dpi({ dpiX: x * 0.0254, dpiY: y * 0.0254 })
  } else if (type === 'webp' && b.length >= 30) {
    const kind = String.fromCharCode(b[12], b[13], b[14], b[15])
    if (kind === 'VP8 ') size(le16(b, 26) & 0x3fff, le16(b, 28) & 0x3fff)
    else if (kind === 'VP8L') size((le32(b, 21) & 0x3fff) + 1, ((le32(b, 21) >>> 14) & 0x3fff) + 1)
    else if (kind === 'VP8X') size((le32(b, 24) & 0xffffff) + 1, (le32(b, 27) & 0xffffff) + 1)
    for (let i = 12; i + 8 <= b.length; i += 8 + le32(b, i + 4) + (le32(b, i + 4) & 1)) {
      if (String.fromCharCode(b[i], b[i + 1], b[i + 2], b[i + 3]) !== 'EXIF') continue
      const tags = tiffTags(b, isExif(b, i + 8) ? i + 14 : i + 8)
      turn(tags)
      dpi(tags)
      break
    }
  } else if (type === 'tiff') {
    const tags = tiffTags(b, 0)
    size(tags.w ?? 0, tags.h ?? 0)
    turn(tags)
    dpi(tags)
  }
  return out
}

/** the size in pixels as it is seen: after the EXIF turn */
export function seenSize(i: PictureInfo): { w: number; h: number } {
  return i.orientation >= 5 ? { w: i.h, h: i.w } : { w: i.w, h: i.h }
}

/** a resolution that is believed: one below or above is a slip of the program that wrote it */
const sane = (dpi: number | undefined, unsaid: number) => (dpi && dpi >= 10 && dpi <= 10_000 ? dpi : unsaid)

/**
 * The size a picture has on paper, in CSS px (96 to the inch): its pixels at its resolution, `unsaid` dpi when it says none.
 * `turned`: it is shown with its EXIF turn done.
 */
export function printedSize(i: PictureInfo, turned: boolean, unsaid = 96): { w: number; h: number } {
  const w = (i.w * 96) / sane(i.dpiX, unsaid)
  const h = (i.h * 96) / sane(i.dpiY, unsaid)
  return turned && i.orientation >= 5 ? { w: h, h: w } : { w, h }
}
