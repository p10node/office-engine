/** OfficeArt pictures of a PowerPoint file ([MS-ODRAW]): the picture store (BStore → FBSE → BLIP, embedded or in the Pictures stream). */
import { Rec, RT } from './records'

// ---------------------------------------------------------------- pictures

export interface Blip {
  ext: string
  data: Uint8Array
}

export const BLIP_FIRST = 0xf018
export const BLIP_LAST = 0xf117

/** the kinds of picture a presentation can hold */
export const MEDIA_EXTS: ReadonlySet<string> = new Set(['png', 'jpg', 'bmp', 'gif', 'emf', 'wmf', 'tiff'])

/** The picture store: FBSE entries of the drawing group, their BLIPs embedded or in the Pictures stream. */
export class BlipStore {
  private entries: Rec[] = []
  private cache = new Map<number, Promise<Blip | undefined>>()

  constructor(
    dgg: Rec | undefined,
    private pictures: Uint8Array | undefined,
  ) {
    const store = dgg?.kid(RT.BStoreContainer)
    if (store) this.entries = store.kids()
  }

  /** the picture of a 1-based BLIP index */
  get(pib: number | undefined): Promise<Blip | undefined> {
    if (!pib || pib < 1 || pib > this.entries.length) return Promise.resolve(undefined)
    let p = this.cache.get(pib)
    if (!p) {
      p = this.load(this.entries[pib - 1]).catch(() => undefined)
      this.cache.set(pib, p)
    }
    return p
  }

  private async load(e: Rec): Promise<Blip | undefined> {
    if (e.type >= BLIP_FIRST && e.type <= BLIP_LAST) return blipOf(e)
    if (e.type !== RT.FBSE) return undefined
    const nameLen = e.u8(33)
    const at = 36 + nameLen
    if (e.len >= at + 8) {
      const inner = Rec.at(e.buf, e.start + at, e.end)
      if (inner && inner.type >= BLIP_FIRST && inner.type <= BLIP_LAST) return blipOf(inner)
    }
    // an empty entry has no size, no reference and no id; some writers leave the size of a live one 0
    const used = e.u32(20) || e.u32(24) || e.bytes(2, 16).some((b) => b)
    if (!this.pictures || !used) return undefined
    const r = Rec.at(this.pictures, e.u32(28))
    return r && r.type >= BLIP_FIRST && r.type <= BLIP_LAST ? blipOf(r) : undefined
  }
}

/** an OfficeArtBlip record → image bytes */
async function blipOf(r: Rec): Promise<Blip | undefined> {
  const uids = r.inst & 1 ? 32 : 16
  switch (r.type) {
    case 0xf01a:
    case 0xf01b: {
      const h = uids
      const size = r.u32(h)
      const saved = r.u32(h + 28)
      const compressed = r.u8(h + 32) === 0
      let data = r.bytes(h + 34, saved || r.len)
      if (compressed) data = await inflate(data, size)
      if (r.type === 0xf01b) return { ext: 'wmf', data: placeable(data, r, h) }
      return { ext: 'emf', data }
    }
    case 0xf01d:
    case 0xf02a:
      return { ext: 'jpg', data: r.bytes(uids + 1) }
    case 0xf01e:
      return { ext: 'png', data: r.bytes(uids + 1) }
    case 0xf01f:
      return bmp(r.bytes(uids + 1))
    case 0xf029:
      return { ext: 'tiff', data: r.bytes(uids + 1) }
  }
  return undefined
}

async function inflate(data: Uint8Array, size: number): Promise<Uint8Array> {
  for (const format of ['deflate', 'deflate-raw'] as const) {
    try {
      const out = await new Response(new Blob([data as BlobPart]).stream().pipeThrough(new DecompressionStream(format))).arrayBuffer()
      if (out.byteLength) return new Uint8Array(out, 0, size && size < out.byteLength ? size : out.byteLength)
    } catch {
      // try the next format
    }
  }
  return data
}

/** a WMF without its placeable header gets one (from the BLIP's bounds and size) */
function placeable(data: Uint8Array, r: Rec, h: number): Uint8Array {
  if (data.length >= 4 && data[0] === 0xd7 && data[1] === 0xcd && data[2] === 0xc6 && data[3] === 0x9a) return data
  const [left, top, right, bottom] = [r.i32(h + 4), r.i32(h + 8), r.i32(h + 12), r.i32(h + 16)]
  const emuW = r.i32(h + 20)
  const inch = emuW > 0 && right > left ? Math.max(1, Math.min(0xffff, Math.round(((right - left) * 914400) / emuW))) : 1440
  const head = new Uint8Array(22)
  const dv = new DataView(head.buffer)
  dv.setUint32(0, 0x9ac6cdd7, true)
  dv.setInt16(6, left, true)
  dv.setInt16(8, top, true)
  dv.setInt16(10, right, true)
  dv.setInt16(12, bottom, true)
  dv.setUint16(14, inch, true)
  let sum = 0
  for (let i = 0; i < 20; i += 2) sum ^= dv.getUint16(i, true)
  dv.setUint16(20, sum, true)
  const out = new Uint8Array(22 + data.length)
  out.set(head)
  out.set(data, 22)
  return out
}

/** a DIB (BITMAPINFOHEADER + pixels) as a .bmp file */
function bmp(dib: Uint8Array): Blip | undefined {
  if (dib.length < 16) return undefined
  const dv = new DataView(dib.buffer, dib.byteOffset, dib.byteLength)
  const hsize = dv.getUint32(0, true)
  if (hsize < 12 || hsize > dib.length) return undefined
  const bits = hsize === 12 ? dv.getUint16(10, true) : dv.getUint16(14, true)
  const compression = hsize >= 20 ? dv.getUint32(16, true) : 0
  const used = hsize >= 36 ? dv.getUint32(32, true) : 0
  const colors = used || (bits <= 8 ? 1 << bits : 0)
  const masks = compression === 3 && hsize === 40 ? 12 : 0
  const out = new Uint8Array(14 + dib.length)
  const ov = new DataView(out.buffer)
  out[0] = 0x42
  out[1] = 0x4d
  ov.setUint32(2, out.length, true)
  ov.setUint32(10, Math.min(out.length, 14 + hsize + colors * (hsize === 12 ? 3 : 4) + masks), true)
  out.set(dib, 14)
  return { ext: 'bmp', data: out }
}
