import { normalize, type ZipArchive } from './zip'

// slicing-by-8 (Kounavis and Berry): t[k * 256 + n] is the CRC of the byte n followed by k zero bytes, which takes
// the CRC eight bytes a step instead of one, about four times as fast
const CRC_TABLE = (() => {
  const t = new Uint32Array(256 * 8)
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    t[n] = c >>> 0
  }
  for (let k = 256; k < 2048; k += 256) for (let n = 0; n < 256; n++) t[k + n] = (t[k - 256 + n] >>> 8) ^ t[t[k - 256 + n] & 0xff]
  return t
})()

/** the CRC-32 of ZIP, PNG and gzip of `data`, going on from `crc` (the CRC of the bytes before it) */
export function crc32(data: Uint8Array, crc = 0): number {
  const t = CRC_TABLE
  let c = ~crc
  let i = 0
  const n8 = data.length - 7
  for (; i < n8; i += 8) {
    const a = c ^ (data[i] | (data[i + 1] << 8) | (data[i + 2] << 16) | (data[i + 3] << 24))
    c =
      t[1792 + (a & 0xff)] ^
      t[1536 + ((a >>> 8) & 0xff)] ^
      t[1280 + ((a >>> 16) & 0xff)] ^
      t[1024 + (a >>> 24)] ^
      t[768 + data[i + 4]] ^
      t[512 + data[i + 5]] ^
      t[256 + data[i + 6]] ^
      t[data[i + 7]]
  }
  for (; i < data.length; i++) c = t[(c ^ data[i]) & 0xff] ^ (c >>> 8)
  return ~c >>> 0
}

const IS_BUN = typeof (globalThis as { Bun?: unknown }).Bun !== 'undefined'

export type PartData = Uint8Array | string | (() => ReadableStream<Uint8Array>)

/**
 * From this size or offset on, they are written in ZIP64 fields (their 32-bit fields holding 0xffffffff). An object,
 * so that the tests can lower it: a file of 4 GB is not one to write in a test.
 */
export const ZIP64 = { at: 0xffffffff }

interface Deflated {
  chunks: Uint8Array[]
  crc: number
  size: number
  csize: number
}

/** a part that does not pack into what it was: the save stops with this rather than write the file */
const notPacked = (name: string, why: string) =>
  new Error(`The file was not saved: the part “${name}” does not read back as it was packed (${why}). The document is unchanged; try saving again.`)

/**
 * Deflates (raw, as a ZIP entry holds it) the stream of the part `name`, with its CRC-32 and sizes, and checks what it
 * wrote before it is written. The stream is packed as gzip: without its header and trailer, gzip data is the raw
 * deflate data (RFC 1952), and the trailer carries the CRC-32 and size the runtime's zlib saw.
 *
 * Two checks, neither taking the compressor's word for anything:
 * - the bytes going in: the CRC-32 computed here, as they pass, is the one in the trailer (a chunk lost or changed on
 *   the way into zlib, or a trailer read wrong, differs);
 * - the bytes coming out: the deflate data, exactly as the entry will hold it, is unpacked again by the runtime's
 *   gunzip with that CRC-32 and the size in the trailer it is checked against (a chunk of the output lost, doubled
 *   or changed, or cut wrong here, fails), and the bytes it gives are counted (the trailer holds the size modulo 2^32).
 * So the entry unpacks to the bytes that were handed in, or the save fails: it never writes a part that reads back
 * damaged (a reader finds that only when the file is opened again, too late).
 */
async function deflate(input: ReadableStream<Uint8Array>, name: string): Promise<Deflated> {
  let size = 0
  let crc = 0
  const counted = input.pipeThrough(
    new TransformStream<Uint8Array, Uint8Array>({
      transform(chunk, ctrl) {
        crc = crc32(chunk, crc)
        size += chunk.length
        ctrl.enqueue(chunk)
      },
    }),
  )
  const chunks = await gathered(counted.pipeThrough(new CompressionStream('gzip') as unknown as TransformStream<Uint8Array, Uint8Array>))
  const total = chunks.reduce((n, c) => n + c.length, 0)
  const member = gzipMember(chunks, total)
  if (member.isize !== size >>> 0) throw notPacked(name, `${member.isize} bytes for ${size}`)
  if (member.crc !== crc) throw notPacked(name, 'checksum')
  const body = bytesOf(chunks, member.start, total - 8)
  await readBack(body, crc, size, name)
  return { chunks: body, crc, size, csize: total - 8 - member.start }
}

async function gathered(stream: ReadableStream<Uint8Array>): Promise<Uint8Array[]> {
  const reader = stream.getReader()
  const chunks: Uint8Array[] = []
  for (;;) {
    const { done, value } = await reader.read()
    if (done) return chunks
    chunks.push(value)
  }
}

/**
 * `body` (the deflate data of an entry) unpacked again as gzip, framed with the CRC-32 and size (modulo 2^32) the
 * entry is written with: the runtime's gunzip refuses data that is cut short, damaged or followed by more, and data
 * whose bytes have another CRC-32 or size than its trailer gives (Bun, Node, Chrome, Firefox and Safari were each seen to
 * refuse every one of these). The bytes are counted here too, for the exact size.
 */
async function readBack(body: Uint8Array[], crc: number, size: number, name: string): Promise<void> {
  const trailer = new Uint8Array(8)
  const dv = new DataView(trailer.buffer)
  dv.setUint32(0, crc, true)
  dv.setUint32(4, size >>> 0, true)
  const framed = new ReadableStream<Uint8Array>({
    start(c) {
      c.enqueue(new Uint8Array([0x1f, 0x8b, 8, 0, 0, 0, 0, 0, 0, 0xff]))
      for (const b of body) c.enqueue(b)
      c.enqueue(trailer)
      c.close()
    },
  })
  const reader = framed.pipeThrough(new DecompressionStream('gzip') as unknown as TransformStream<Uint8Array, Uint8Array>).getReader()
  let n = 0
  try {
    for (;;) {
      const { done, value } = await reader.read()
      if (done) break
      n += value.length
    }
  } catch {
    throw notPacked(name, 'it does not unpack, or not to its checksum')
  }
  if (n !== size) throw notPacked(name, `${n} bytes for ${size}`)
}

/**
 * The gzip member `chunks` hold (`total` bytes): where its deflate data starts, after the header, and the CRC-32 and
 * length (modulo 2^32) its trailer gives, the 8 bytes after the deflate data (RFC 1952).
 */
export function gzipMember(chunks: Uint8Array[], total: number): { start: number; crc: number; isize: number } {
  let ci = 0
  let base = 0
  const at = (p: number): number => {
    if (p < 0 || p >= total) throw new Error('gzip data is cut short')
    while (p < base) base -= chunks[--ci].length
    while (p >= base + chunks[ci].length) base += chunks[ci++].length
    return chunks[ci][p - base]
  }
  if (at(0) !== 0x1f || at(1) !== 0x8b || at(2) !== 8) throw new Error('CompressionStream wrote no gzip data')
  const flags = at(3)
  let p = 10
  if (flags & 4) p += 2 + (at(p) | (at(p + 1) << 8)) // FEXTRA: a length, then that many bytes
  if (flags & 8) while (at(p++) !== 0) {} // FNAME, ended by a zero byte
  if (flags & 16) while (at(p++) !== 0) {} // FCOMMENT, the same
  if (flags & 2) p += 2 // FHCRC
  if (p + 8 > total) throw new Error('gzip data is cut short')
  const u32 = (q: number) => (at(q) | (at(q + 1) << 8) | (at(q + 2) << 16) | (at(q + 3) << 24)) >>> 0
  return { start: p, crc: u32(total - 8), isize: u32(total - 4) }
}

/** the bytes `from` to `to` (not included) of `chunks`, as views of them */
function bytesOf(chunks: Uint8Array[], from: number, to: number): Uint8Array[] {
  const out: Uint8Array[] = []
  let base = 0
  for (const c of chunks) {
    const s = Math.max(from - base, 0)
    const e = Math.min(to - base, c.length)
    if (s < e) out.push(s === 0 && e === c.length ? c : c.subarray(s, e))
    base += c.length
  }
  return out
}

function toStream(d: PartData): ReadableStream<Uint8Array> {
  if (typeof d === 'function') return d()
  const bytes = typeof d === 'string' ? new TextEncoder().encode(d) : d
  return new ReadableStream({
    start(c) {
      c.enqueue(bytes)
      c.close()
    },
  })
}

function dosNow(): { time: number; date: number } {
  const d = new Date()
  return {
    time: (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1),
    date: ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate(),
  }
}

/** a part's name as a package spells it: with `/`, whatever the file it came from wrote (Windows tools write `word\\document.xml`), and no leading one */
const partName = (name: string) => name.replace(/\\/g, '/').replace(/^\/+/, '')

/**
 * Re-packs an archive: unchanged entries are copied as stored (no recompression,
 * zero-copy when the source is a Blob); changed/added entries are deflated.
 * `changes`: path → new data, or null to delete. `folders`: the entries of folders are kept too (Office Open XML
 * packages have none, OpenDocument ones do).
 */
export async function rebuildZip(zip: ZipArchive | null, changes: Map<string, PartData | null>, type = 'application/zip', opts: { folders?: boolean } = {}): Promise<Blob> {
  const enc = new TextEncoder()
  const parts: BlobPart[] = []
  const central: Uint8Array[] = []
  let offset = 0
  let count = 0
  const pending = new Map<string, { name: string; data: PartData | null }>()
  for (const [k, v] of changes) pending.set(normalize(k), { name: partName(k), data: v })

  const writeEntry = (name: string, method: number, crc: number, csize: number, size: number, time: number, date: number, body: BlobPart[]) => {
    const nameBytes = enc.encode(name)
    const utf8 = /[^\x20-\x7e]/.test(name) ? 0x800 : 0
    // Sizes or an offset of 4 GB or more are written in the entry's ZIP64 field, the 32 bits holding 0xffffffff: the
    // local header's field has both sizes, the directory's the sizes and then the offset, those it needs (APPNOTE
    // 4.5.3). (In 32 bits, a part of 4.3 GB was saved with its size cut to its low bits, and a file past 4 GB, a deck
    // with three videos of 1.5 GB, with the place of its directory: files that do not read back.)
    const bigSizes = size >= ZIP64.at || csize >= ZIP64.at
    const bigOffset = offset >= ZIP64.at
    const localExtra = bigSizes ? 20 : 0
    const lh = new Uint8Array(30 + nameBytes.length + localExtra)
    const dv = new DataView(lh.buffer)
    dv.setUint32(0, 0x04034b50, true)
    dv.setUint16(4, bigSizes ? 45 : 20, true)
    dv.setUint16(6, utf8, true)
    dv.setUint16(8, method, true)
    dv.setUint16(10, time, true)
    dv.setUint16(12, date, true)
    dv.setUint32(14, crc, true)
    dv.setUint32(18, bigSizes ? 0xffffffff : csize, true)
    dv.setUint32(22, bigSizes ? 0xffffffff : size, true)
    dv.setUint16(26, nameBytes.length, true)
    dv.setUint16(28, localExtra, true)
    lh.set(nameBytes, 30)
    if (bigSizes) {
      const x = 30 + nameBytes.length
      dv.setUint16(x, 0x0001, true)
      dv.setUint16(x + 2, 16, true)
      dv.setBigUint64(x + 4, BigInt(size), true)
      dv.setBigUint64(x + 12, BigInt(csize), true)
    }
    const centralExtra = (bigSizes ? 16 : 0) + (bigOffset ? 8 : 0)
    const ch = new Uint8Array(46 + nameBytes.length + (centralExtra ? 4 + centralExtra : 0))
    const cv = new DataView(ch.buffer)
    cv.setUint32(0, 0x02014b50, true)
    cv.setUint16(4, centralExtra ? 45 : 20, true)
    cv.setUint16(6, centralExtra ? 45 : 20, true)
    cv.setUint16(8, utf8, true)
    cv.setUint16(10, method, true)
    cv.setUint16(12, time, true)
    cv.setUint16(14, date, true)
    cv.setUint32(16, crc, true)
    cv.setUint32(20, bigSizes ? 0xffffffff : csize, true)
    cv.setUint32(24, bigSizes ? 0xffffffff : size, true)
    cv.setUint16(28, nameBytes.length, true)
    cv.setUint16(30, centralExtra ? 4 + centralExtra : 0, true)
    cv.setUint32(42, bigOffset ? 0xffffffff : offset, true)
    ch.set(nameBytes, 46)
    if (centralExtra) {
      let x = 46 + nameBytes.length
      cv.setUint16(x, 0x0001, true)
      cv.setUint16(x + 2, centralExtra, true)
      x += 4
      if (bigSizes) {
        cv.setBigUint64(x, BigInt(size), true)
        cv.setBigUint64(x + 8, BigInt(csize), true)
        x += 16
      }
      if (bigOffset) cv.setBigUint64(x, BigInt(offset), true)
    }
    parts.push(lh, ...body)
    central.push(ch)
    offset += lh.length + csize
    count++
  }

  const writeNew = async (name: string, data: PartData) => {
    const d = await deflate(toStream(data), name)
    const { time, date } = dosNow()
    writeEntry(name, 8, d.crc, d.csize, d.size, time, date, d.chunks as BlobPart[])
  }

  const folders = opts.folders && zip ? [...zip.folders] : []
  const foldersTo = (n: number) => {
    while (folders.length && folders[0].before <= n) {
      const f = folders.shift()!
      writeEntry(partName(f.name), 0, 0, 0, 0, f.time, f.date, [])
    }
  }
  for (const [i, e] of (zip?.list() ?? []).entries()) {
    foldersTo(i)
    const key = normalize(e.name)
    const ch = pending.get(key)
    if (ch) {
      pending.delete(key)
      if (ch.data !== null) await writeNew(partName(e.name), ch.data)
      continue
    }
    let raw = await zip!.rawData(e)
    // Bun drops lazily-read file slices when composing Blobs: materialize there (browsers stay zero-copy)
    if (IS_BUN && raw instanceof Blob) raw = new Uint8Array(await raw.arrayBuffer())
    writeEntry(partName(e.name), e.method, e.crc, e.compSize, e.size, e.time, e.date, [raw as BlobPart])
  }
  foldersTo(Infinity)
  for (const { name, data } of pending.values()) if (data !== null) await writeNew(name, data)

  const cdSize = central.reduce((n, c) => n + c.length, 0)
  const eocd = new Uint8Array(22)
  const ev = new DataView(eocd.buffer)
  ev.setUint32(0, 0x06054b50, true)
  // 65,535 entries or more, a directory of 4 GB or more or one that starts past 4 GB: what does not fit is in a ZIP64
  // end record, its field here holding all ones (in the 16 bits of this one, 70,000 entries were 4,464 and the reader
  // dropped every entry past them)
  const many = count >= 0xffff
  const zip64 = many || cdSize >= ZIP64.at || offset >= ZIP64.at
  ev.setUint16(8, many ? 0xffff : count, true)
  ev.setUint16(10, many ? 0xffff : count, true)
  ev.setUint32(12, cdSize >= ZIP64.at ? 0xffffffff : cdSize, true)
  ev.setUint32(16, offset >= ZIP64.at ? 0xffffffff : offset, true)
  const tail: BlobPart[] = []
  if (zip64) {
    const rec = new Uint8Array(56 + 20)
    const rv = new DataView(rec.buffer)
    rv.setUint32(0, 0x06064b50, true)
    rv.setBigUint64(4, 44n, true)
    rv.setUint16(12, 45, true)
    rv.setUint16(14, 45, true)
    rv.setBigUint64(24, BigInt(count), true)
    rv.setBigUint64(32, BigInt(count), true)
    rv.setBigUint64(40, BigInt(cdSize), true)
    rv.setBigUint64(48, BigInt(offset), true)
    // the locator: where that record is
    rv.setUint32(56, 0x07064b50, true)
    rv.setBigUint64(64, BigInt(offset + cdSize), true)
    rv.setUint32(72, 1, true)
    tail.push(rec)
  }
  return new Blob([...parts, ...(central as BlobPart[]), ...tail, eocd], { type })
}

/** Writes a new archive (all entries deflated). */
export function writeZip(entries: Map<string, PartData>, type = 'application/zip'): Promise<Blob> {
  return rebuildZip(null, entries, type)
}
