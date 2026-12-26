import { describe, expect, test } from 'bun:test'
import { zipSync } from 'fflate'
import { BufferSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { crc32, gzipMember, rebuildZip, writeZip, ZIP64, type PartData } from '../src/core/zipwrite'

// the CRC a byte at a time, from the polynomial: what crc32 (eight bytes a step) is checked against
const TABLE = Uint32Array.from({ length: 256 }, (_, n) => {
  let c = n
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
  return c >>> 0
})
function reference(data: Uint8Array, crc = 0): number {
  let c = ~crc >>> 0
  for (const b of data) c = TABLE[(c ^ b) & 0xff] ^ (c >>> 8)
  return ~c >>> 0
}

function random(n: number, seed: number): Uint8Array {
  const a = new Uint8Array(n)
  let x = seed
  for (let i = 0; i < n; i++) {
    x = (Math.imul(x, 1103515245) + 12345) >>> 0
    a[i] = x >>> 24
  }
  return a
}

const enc = new TextEncoder()
const through = async (data: Uint8Array, t: CompressionStream | DecompressionStream): Promise<Uint8Array> =>
  new Uint8Array(await new Response(new Blob([data as BlobPart]).stream().pipeThrough(t as unknown as TransformStream<Uint8Array, Uint8Array>)).arrayBuffer())

/** `data` cut where `cuts` say */
function cut(data: Uint8Array, cuts: number[]): Uint8Array[] {
  const out: Uint8Array[] = []
  let from = 0
  for (const to of [...cuts, data.length]) {
    out.push(data.subarray(from, to))
    from = to
  }
  return out
}

describe('crc32', () => {
  test('the check value of CRC-32/ISO-HDLC, and no bytes', () => {
    expect(crc32(enc.encode('123456789'))).toBe(0xcbf43926)
    expect(crc32(new Uint8Array(0))).toBe(0)
    expect(crc32(new Uint8Array(0), 0x12345678)).toBe(0x12345678)
  })

  test('is the bytewise CRC at every length and alignment', () => {
    const buf = random(4200, 1)
    for (let off = 0; off < 8; off++) {
      for (let n = 0; n <= 70; n++) expect(crc32(buf.subarray(off, off + n))).toBe(reference(buf.subarray(off, off + n)))
      for (const n of [255, 256, 1023, 4096]) expect(crc32(buf.subarray(off, off + n))).toBe(reference(buf.subarray(off, off + n)))
    }
    expect(crc32(new Uint8Array(1000).fill(0xff))).toBe(reference(new Uint8Array(1000).fill(0xff)))
  })

  test('goes on from the CRC of the bytes before', () => {
    const d = random(97, 2)
    const whole = reference(d)
    for (let k = 0; k <= d.length; k++) expect(crc32(d.subarray(k), crc32(d.subarray(0, k)))).toBe(whole)
  })
})

describe('gzipMember', () => {
  test("the runtime's gzip: deflate data after a 10-byte header, the CRC and length in the trailer", async () => {
    for (const data of [new Uint8Array(0), enc.encode('<a/>'), random(100_000, 3)]) {
      const gz = await through(data, new CompressionStream('gzip'))
      const m = gzipMember([gz], gz.length)
      expect(m).toEqual({ start: 10, crc: reference(data), isize: data.length })
      // what is between header and trailer is raw deflate data
      expect(await through(gz.subarray(m.start, gz.length - 8), new DecompressionStream('deflate-raw'))).toEqual(data)
    }
  })

  test('a header with every optional field, in chunks cut anywhere', async () => {
    const data = random(3000, 4)
    const gz = await through(data, new CompressionStream('gzip'))
    expect(gz[3]).toBe(0)
    const head = [0x1f, 0x8b, 8, 4 | 8 | 16 | 2, 0, 0, 0, 0, 0, 255, 3, 0, 7, 8, 9, ...enc.encode('word/document.xml'), 0, ...enc.encode('a comment'), 0]
    const hcrc = crc32(new Uint8Array(head)) & 0xffff
    const full = new Uint8Array([...head, hcrc & 0xff, hcrc >> 8, ...gz.subarray(10)])
    // a legal header: the runtime's gunzip takes it
    expect(await through(full, new DecompressionStream('gzip'))).toEqual(data)
    const want = { start: head.length + 2, crc: reference(data), isize: data.length }
    for (let i = 0; i <= full.length; i++) expect(gzipMember(cut(full, [i]), full.length)).toEqual(want)
    // a byte a chunk, and chunks of no bytes between them
    const bytewise = cut(full, Array.from({ length: full.length - 1 }, (_, i) => i + 1)).flatMap((c) => [c, new Uint8Array(0)])
    expect(gzipMember(bytewise, full.length)).toEqual(want)
  })

  test('refuses what is not gzip, or is cut short', async () => {
    const gz = await through(enc.encode('hello'), new CompressionStream('gzip'))
    expect(() => gzipMember([gz.subarray(1)], gz.length - 1)).toThrow()
    expect(() => gzipMember([gz.subarray(0, 12)], 12)).toThrow()
    const named = new Uint8Array([0x1f, 0x8b, 8, 8, 0, 0, 0, 0, 0, 3, 0x61, 0x62])
    expect(() => gzipMember([named], named.length)).toThrow()
  })
})

describe('writeZip', () => {
  test('entries read back whole, with the CRC and size of their bytes', async () => {
    const pieces = random(5000, 5)
    const entries = new Map<string, [PartData, Uint8Array]>([
      ['empty.bin', [new Uint8Array(0), new Uint8Array(0)]],
      ['a.xml', ['<a/>', enc.encode('<a/>')]],
      ['image.bin', [random(300_000, 6), random(300_000, 6)]],
      ['word/document.xml', [enc.encode('<w:p><w:r><w:t>text</w:t></w:r></w:p>'.repeat(20_000)), enc.encode('<w:p><w:r><w:t>text</w:t></w:r></w:p>'.repeat(20_000))]],
      [
        'pieces.bin',
        [
          () =>
            new ReadableStream<Uint8Array>({
              start(c) {
                for (let i = 0; i < pieces.length; i += 1 + (i % 7)) c.enqueue(pieces.subarray(i, i + 1 + (i % 7)))
                c.close()
              },
            }),
          pieces,
        ],
      ],
    ])
    const blob = await writeZip(new Map([...entries].map(([k, [d]]) => [k, d])))
    const zip = await ZipArchive.open(new BufferSource(new Uint8Array(await blob.arrayBuffer())))
    for (const [name, [, bytes]] of entries) {
      const e = zip.list().find((x) => x.name === name)!
      expect(e.method).toBe(8)
      expect(e.crc).toBe(reference(bytes))
      expect(e.size).toBe(bytes.length)
      // read with the CRC checked
      expect(await zip.bytes(name)).toEqual(bytes)
    }
  })
})

const cat = (cs: Uint8Array[]): Uint8Array => {
  const out = new Uint8Array(cs.reduce((n, c) => n + c.length, 0))
  let p = 0
  for (const c of cs) out.set(c, p), (p += c.length)
  return out
}

/**
 * The runtime's CompressionStream with a fault put in: `input` sees the chunks going into zlib, `output` all it wrote,
 * as one array (a stand-in for a runtime whose stream plumbing loses, doubles or changes bytes).
 */
async function withFaultyCompressor<T>(fault: { input?: (chunks: Uint8Array[]) => Uint8Array[]; output?: (gz: Uint8Array) => Uint8Array }, run: () => Promise<T>): Promise<T> {
  const Real = globalThis.CompressionStream
  class Faulty {
    readable: ReadableStream<Uint8Array>
    writable: WritableStream<Uint8Array>
    constructor(format: CompressionFormat) {
      const real = new Real(format) as unknown as TransformStream<Uint8Array, Uint8Array>
      const gather = (edit: (chunks: Uint8Array[]) => Uint8Array[]) => {
        const got: Uint8Array[] = []
        return new TransformStream<Uint8Array, Uint8Array>({
          transform: (c) => void got.push(c),
          flush: (ctrl) => edit(got).forEach((c) => ctrl.enqueue(c)),
        })
      }
      const into = gather(fault.input ?? ((c) => c))
      void into.readable.pipeTo(real.writable).catch(() => {})
      this.writable = into.writable
      this.readable = real.readable.pipeThrough(gather((c) => (fault.output ? [fault.output(cat(c))] : c)))
    }
  }
  globalThis.CompressionStream = Faulty as unknown as typeof CompressionStream
  try {
    return await run()
  } finally {
    globalThis.CompressionStream = Real
  }
}

describe('a saved part is checked before it is written', () => {
  const xml = enc.encode('<w:p><w:r><w:t>checked</w:t></w:r></w:p>'.repeat(5000))
  const save = () => writeZip(new Map<string, PartData>([['word/document.xml', () => new ReadableStream({ start(c) { for (let i = 0; i < xml.length; i += 4096) c.enqueue(xml.subarray(i, i + 4096)); c.close() } })]]))
  const refused = /The file was not saved: the part “word\/document\.xml” does not read back as it was packed/

  test('a byte of the deflate data changed on the way out', async () => {
    await expect(withFaultyCompressor({ output: (gz) => ((gz[gz.length >> 1] ^= 0x01), gz) }, save)).rejects.toThrow(refused)
  })

  test('bytes of the deflate data doubled on the way out', async () => {
    const mid = (gz: Uint8Array) => gz.length >> 1
    await expect(withFaultyCompressor({ output: (gz) => cat([gz.subarray(0, mid(gz)), gz.subarray(mid(gz) - 40, mid(gz)), gz.subarray(mid(gz))]) }, save)).rejects.toThrow(refused)
  })

  test('a chunk lost on the way into zlib', async () => {
    await expect(withFaultyCompressor({ input: (chunks) => chunks.filter((_, i) => i !== 3) }, save)).rejects.toThrow(refused)
  })

  test('a chunk changed on the way into zlib', async () => {
    await expect(withFaultyCompressor({ input: (chunks) => chunks.map((c, i) => (i === 2 ? c.map((b, j) => (j === 7 ? b ^ 0x20 : b)) : c)) }, save)).rejects.toThrow(refused)
  })

  test('a trailer whose checksum is not that of the bytes', async () => {
    await expect(withFaultyCompressor({ output: (gz) => ((gz[gz.length - 8] ^= 0x01), gz) }, save)).rejects.toThrow(refused)
  })

  test('a compressor that does its work right passes both checks', async () => {
    const blob = await withFaultyCompressor({}, save)
    const zip = await ZipArchive.open(new BufferSource(new Uint8Array(await blob.arrayBuffer())))
    expect(await zip.bytes('word/document.xml')).toEqual(xml)
  })
})

describe('ZIP64', () => {
  /** the entry's local header: its version, its 32-bit sizes and its extra field */
  function localHeader(bytes: Uint8Array, offset: number) {
    const dv = new DataView(bytes.buffer, bytes.byteOffset + offset)
    const nameLen = dv.getUint16(26, true)
    const extraLen = dv.getUint16(28, true)
    return { version: dv.getUint16(4, true), csize: dv.getUint32(18, true), size: dv.getUint32(22, true), extra: bytes.subarray(offset + 30 + nameLen, offset + 30 + nameLen + extraLen) }
  }

  test('sizes and offsets from ZIP64.at on are written in ZIP64 fields; written new or copied, the entries read back', async () => {
    const at = ZIP64.at
    // (lowered: 4 GB is not written in a test; a field of all ones means the same at any size)
    ZIP64.at = 1000
    try {
      const entries = new Map<string, Uint8Array>([
        ['small.xml', enc.encode('<a/>')], // sizes and offset under the bar
        ['big.xml', enc.encode('<r>' + 'x'.repeat(50_000) + '</r>')], // its size over it, packed under it
        ['image.bin', random(5000, 7)], // both sizes over it
        ['late.xml', enc.encode('<b/>')], // small, but past it in the file
      ])
      const blob = await writeZip(new Map([...entries]))
      const bytes = new Uint8Array(await blob.arrayBuffer())
      const check = async (zip: ZipArchive, want: Map<string, Uint8Array>) => {
        for (const [name, data] of want) {
          const e = zip.get(name)!
          expect(e.size).toBe(data.length)
          expect(e.crc).toBe(reference(data))
          expect(await zip.bytes(name)).toEqual(data)
        }
        expect(zip.list().length).toBe(want.size)
      }
      const zip = await ZipArchive.open(new BufferSource(bytes))
      await check(zip, entries)

      const small = localHeader(bytes, zip.get('small.xml')!.localOffset)
      expect([small.version, small.size, small.extra.length]).toEqual([20, 4, 0])
      for (const name of ['big.xml', 'image.bin']) {
        const h = localHeader(bytes, zip.get(name)!.localOffset)
        const x = new DataView(h.extra.buffer, h.extra.byteOffset, h.extra.byteLength)
        expect([h.version, h.size, h.csize, x.getUint16(0, true), x.getUint16(2, true)]).toEqual([45, 0xffffffff, 0xffffffff, 1, 16])
        expect(Number(x.getBigUint64(4, true))).toBe(entries.get(name)!.length)
        expect(Number(x.getBigUint64(12, true))).toBe(zip.get(name)!.compSize)
      }
      expect(zip.get('late.xml')!.localOffset).toBeGreaterThan(1000)
      // the end record sends the reader to the ZIP64 one: the directory starts past the bar
      const eocd = new DataView(bytes.buffer, bytes.byteOffset + bytes.length - 22)
      expect(eocd.getUint32(16, true)).toBe(0xffffffff)
      expect(new DataView(bytes.buffer, bytes.byteOffset + bytes.length - 42).getUint32(0, true)).toBe(0x07064b50)

      // copied as they are (unchanged) beside a changed one, and read back again
      const changed = new Map(entries).set('small.xml', enc.encode('<a>changed</a>'))
      const again = await ZipArchive.open(new BufferSource(new Uint8Array(await (await rebuildZip(zip, new Map([['small.xml', changed.get('small.xml')!]]))).arrayBuffer())))
      await check(again, changed)
    } finally {
      ZIP64.at = at
    }
  })
})

test('the entries of folders stay where they are when they are asked for', async () => {
  const bytes = zipSync({ mimetype: enc.encode('x'), 'Configurations2/': new Uint8Array(0), 'content.xml': enc.encode('<a/>'), 'Thumbnails/': new Uint8Array(0) })
  const zip = await ZipArchive.open(new BufferSource(bytes))
  const names = async (opts?: { folders?: boolean }) => {
    const out = new Uint8Array(await (await rebuildZip(zip, new Map([['content.xml', '<b/>'], ['new.xml', '<c/>']]), undefined, opts)).arrayBuffer())
    const again = await ZipArchive.open(new BufferSource(out))
    expect(await again.text('content.xml')).toBe('<b/>')
    return { files: again.list().map((e) => e.name), folders: again.folders.map((f) => [f.name, f.before]) }
  }
  const files = ['mimetype', 'content.xml', 'new.xml']
  expect(await names({ folders: true })).toEqual({ files, folders: [['Configurations2/', 1], ['Thumbnails/', 2]] })
  expect(await names()).toEqual({ files, folders: [] })
})
