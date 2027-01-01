/** Another layout for a slide: which place each shape takes (#1337 #1346), and what that does to a picture */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { deflateSync, strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { cropFor, matchHolders, type Holds } from '../src/core/pptx/holders'
import type { LayoutInfo, SlideModel } from '../src/core/pptx/types'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { openSource } from '../src/core/source'
import { crc32 } from '../src/core/zipwrite'

/** `type:idx` of a placeholder, `-` for none */
const ph = (s: string) => {
  const [type, idx] = s.split(':')
  return { ...(type && type !== '-' ? { type } : {}), ...(idx ? { idx } : {}) }
}
const LAYOUTS: Record<string, string[]> = {
  obj: ['title', '-:1'],
  secHead: ['title', 'body:1'],
  twoObj: ['title', '-:1', '-:2'],
  twoTxTwoObj: ['title', 'body:1', '-:2', 'body:3', '-:4'],
  titleOnly: ['title'],
  objTx: ['title', '-:1', 'body:2'],
  picTx: ['title', 'pic:1', 'body:2'],
  title: ['ctrTitle', 'subTitle:1'],
}

describe('which place each shape takes', () => {
  // the shapes as `placeholder/what it holds`, and for each the place it takes in the layout
  const cases: [string, string, string[], (string | undefined)[], from?: string][] = [
    ['a picture of a picture place, to two contents', 'twoObj', ['title/text', 'pic:1/picture', 'body:2/text'], ['title', '-:1', '-:2']],
    ['the same, to a comparison: no place for text', 'twoTxTwoObj', ['title/text', 'pic:1/picture', 'body:2/text'], ['title', '-:2', 'body:1']],
    ['the same, to content with a caption', 'objTx', ['title/text', 'pic:1/picture', 'body:2/text'], ['title', '-:1', 'body:2']],
    ['a picture back from a content place', 'picTx', ['title/text', '-:1/picture', '-:2/text'], ['title', 'pic:1', 'body:2']],
    ['a picture where only text goes', 'secHead', ['title/text', 'pic:1/picture'], ['title', undefined]],
    ['a picture and no content place', 'titleOnly', ['title/text', 'pic:1/picture'], ['title', undefined]],
    ['two columns to a picture place: one has none', 'picTx', ['title/text', '-:1/text', '-:2/text'], ['title', 'body:2', undefined]],
    ['a table to two contents', 'twoObj', ['title/text', '-:1/object', '-:2/text'], ['title', '-:1', '-:2']],
    ['a table takes no place for text', 'secHead', ['title/text', '-:1/object'], ['title', undefined]],
    ['text of two columns to a title slide', 'title', ['title/text', '-:1/text', '-:2/text'], ['ctrTitle', 'subTitle:1', undefined]],
    ['one with no number yet goes back to a place', 'twoObj', ['title/text', '-:4294967295/text', '-:1/text'], ['title', '-:2', '-:1']],
    // (#1555)
    ['two columns to a comparison: each stays in its column', 'twoTxTwoObj', ['title/text', '-:1/text', '-:2/text'], ['title', '-:2', '-:4']],
    ['the same, the right one first on the slide', 'twoTxTwoObj', ['title/text', '-:2/text', '-:1/text'], ['title', '-:4', '-:2'], 'twoObj'],
    ['the right column alone', 'twoTxTwoObj', ['title/text', '-:2/text'], ['title', '-:4'], 'twoObj'],
    ['the right column alone, to one content', 'obj', ['title/text', '-:2/text'], ['title', '-:1'], 'twoObj'],
    ['one content to a comparison', 'twoTxTwoObj', ['title/text', '-:1/text'], ['title', '-:2']],
    ['a table and a list to a comparison', 'twoTxTwoObj', ['title/text', '-:1/object', '-:2/text'], ['title', '-:2', '-:4']],
    ['a comparison to two contents', 'twoObj', ['title/text', 'body:1/text', '-:2/text', 'body:3/text', '-:4/text'], ['title', undefined, '-:1', undefined, '-:2']],
    ['a comparison to one content', 'obj', ['title/text', 'body:1/text', '-:2/text', 'body:3/text', '-:4/text'], ['title', undefined, '-:1', undefined, undefined]],
    ['a comparison to content with a caption', 'objTx', ['title/text', 'body:1/text', '-:2/text', 'body:3/text', '-:4/text'], ['title', 'body:2', '-:1', undefined, undefined]],
    ['the headings of a comparison alone', 'twoObj', ['title/text', 'body:1/text', 'body:3/text'], ['title', '-:1', '-:2']],
    ['content with a caption to a section', 'secHead', ['title/text', '-:1/text', 'body:2/text'], ['title', undefined, 'body:1']],
    ['content with a caption to a comparison', 'twoTxTwoObj', ['title/text', '-:1/text', 'body:2/text'], ['title', '-:2', 'body:1']],
    ['an empty one leaves its place to one with something in it', 'obj', ['title/text', '-:1/text/empty', '-:2/text'], ['title', undefined, '-:1']],
    ['two columns to a section, the right one first on the slide: the left one takes the place', 'secHead', ['title/text', '-:2/text', '-:1/text'], ['title', undefined, 'body:1'], 'twoObj'],
    ['one content to a section', 'secHead', ['title/text', '-:1/text'], ['title', 'body:1']],
  ]
  for (const [name, layout, shapes, want, from] of cases)
    test(name, () => {
      const got = matchHolders(
        shapes.map((s) => ({ ph: ph(s.split('/')[0]), holds: s.split('/')[1] as Holds, empty: s.endsWith('/empty') })),
        LAYOUTS[layout].map(ph),
        from ? LAYOUTS[from].map(ph) : undefined,
      )
      expect(got).toEqual(want.map((w) => (w === undefined ? undefined : ph(w))))
    })

  // (a comparison with a chart and a table, by way of a layout with a place for its heading alone, to two contents)
  test('of two left over the one that is about where the free place is takes it: the other would lie on it', () => {
    const at = (...box: number[]) => (([x, y, h]) => ({ x, y, w: 400 * 9525, h }))(box.map((v) => v * 9525))
    const out = { type: undefined, idx: '4294967295' }
    const places = [{ idx: '1', box: at(0, 100, 500) }, { idx: '2', box: at(450, 100, 500) }]
    const shapes = [{ ph: { type: 'body', idx: '1' }, holds: 'text' as Holds }, { ph: out, holds: 'object' as Holds, box: at(0, 160, 440) }, { ph: out, holds: 'object' as Holds, box: at(450, 160, 90) }]
    expect(matchHolders(shapes, places)).toEqual([places[0], undefined, places[1]])
    // (a text takes no place for content that way)
    const text = { ph: { type: 'body', idx: '4294967295' }, holds: 'text' as Holds, box: at(450, 160, 90) }
    expect(matchHolders([text, shapes[1]], [places[1]])).toEqual([undefined, places[1]])
  })
})

describe('a picture cropped for another frame', () => {
  const shown = (crop: number[], picture: number) => (picture * (1 - crop[0] - crop[2])) / (1 - crop[1] - crop[3])
  test('the frame is filled, and back in the frame of before it is as before', () => {
    const first = cropFor([0, 0, 0, 0], 1, 2)
    expect(first).toEqual([0, 0.25, 0, 0.25])
    expect(shown(first, 1)).toBeCloseTo(2)
    const then = cropFor(first, 1, 0.5)
    expect(then).toEqual([0.25, 0, 0.25, 0])
    expect(cropFor(then, 1, 2)).toEqual(first)
  })
  test('a crop by hand stays cut off: more is cut off what it left', () => {
    const crop = cropFor([0.2, 0, 0, 0], 1, 2)
    expect(crop[0]).toBeCloseTo(0.2)
    expect(crop[2]).toBeCloseTo(0)
    expect(shown(crop, 1)).toBeCloseTo(2)
  })
})

// ---- in a deck ------------------------------------------------------------------

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))

/** a gray picture of `w` by `h` */
function png(w: number, h: number): Uint8Array<ArrayBuffer> {
  const chunk = (type: string, data: Uint8Array) => {
    const out = new Uint8Array(12 + data.length)
    const view = new DataView(out.buffer)
    view.setUint32(0, data.length)
    out.set(strToU8(type), 4)
    out.set(data, 8)
    view.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)))
    return out
  }
  const head = new Uint8Array(13)
  new DataView(head.buffer).setUint32(0, w)
  new DataView(head.buffer).setUint32(4, h)
  head.set([8, 0, 0, 0, 0], 8)
  const raw = new Uint8Array((w + 1) * h).fill(128)
  for (let y = 0; y < h; y++) raw[y * (w + 1)] = 0
  return new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, ...chunk('IHDR', head), ...chunk('IDAT', deflateSync(raw)), ...chunk('IEND', new Uint8Array())])
}

const sp = (id: number, holder: string, paras: string[]) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr><p:ph ${holder}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${paras.map((t) => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp>`
const pic = `<p:pic><p:nvPicPr><p:cNvPr id="4" name="P"/><p:cNvPicPr/><p:nvPr><p:ph type="pic" idx="1"/></p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr/></p:pic>`

/** the sample's first slide with the layout `n` and these shapes */
function deck(n: number, shapes: string): Blob {
  const z = { ...SAMPLE }
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shapes + xml.slice(xml.indexOf('</p:spTree>')))
  z['ppt/media/image9.png'] = png(100, 100)
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('slideLayout1.xml', `slideLayout${n}.xml`).replace('</Relationships>', '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image9.png"/></Relationships>'))
  if (!strFromU8(z['[Content_Types].xml']).includes('Extension="png"')) z['[Content_Types].xml'] = strToU8(strFromU8(z['[Content_Types].xml']).replace('<Default', '<Default Extension="png" ContentType="image/png"/><Default'))
  return new Blob([zipSync(z) as BlobPart])
}

async function open(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const to = async (type: string) => {
    const layouts = (await client.call('pptx.layouts', 0)) as { layouts: LayoutInfo[] }
    return (await client.call('pptx.shapes', 0, [{ op: 'layout', layout: layouts.layouts.find((l) => l.type === type)!.path }])) as SlideModel
  }
  return { client, to }
}
async function slideXml(client: DocumentClient) {
  const zip = await ZipArchive.open(await openSource(await client.call('save')))
  return new TextDecoder().decode(await zip.bytes('ppt/slides/slide1.xml'))
}
/** the picture's width over its height as it is seen, per width over height of what it shows: 1 is not squeezed */
function squeeze(m: SlideModel, xml: string) {
  const el = m.els.find((e) => e.top === 4)!
  const rect = /<a:srcRect([^>]*)\/>/.exec(xml)?.[1] ?? ''
  const side = (k: string) => Number(new RegExp(`\\b${k}="(\\d+)"`).exec(rect)?.[1] ?? 0) / 100000
  return el.box.w / el.box.h / ((1 - side('l') - side('r')) / (1 - side('t') - side('b')))
}

const pictureDeck = () => deck(9, sp(2, 'type="title"', ['Title']) + pic + sp(3, 'type="body" sz="half" idx="2"', ['Caption']))

describe('another layout for a slide with a picture (#1337)', () => {
  for (const type of ['twoObj', 'twoTxTwoObj', 'objTx'])
    test(`${type}: the picture is not squeezed; Undo; and back in the picture frame`, async () => {
      const { client, to } = await open(pictureDeck())
      const was = await slideXml(client)
      const at = await to('picTx').then(() => client.call('pptx.slide', 0) as Promise<SlideModel>)
      const m = await to(type)
      const xml = await slideXml(client)
      expect(xml).toContain('<a:srcRect')
      expect(squeeze(m, xml)).toBeCloseTo(1, 2)
      const back = await to('picTx')
      expect(back.els.find((e) => e.top === 4)!.box).toEqual(at.els.find((e) => e.top === 4)!.box)
      expect(squeeze(back, await slideXml(client))).toBeCloseTo(1, 2)
      // (one picture frame: the picture is in it, and no empty one beside it)
      expect((await slideXml(client)).match(/type="pic"/g)).toHaveLength(1)
      await client.call('pptx.undo', false)
      await client.call('pptx.undo', false)
      expect(await slideXml(client)).toBe(was)
      client.destroy()
    })
})

/** two people in a room with the same file, and a wait until both have the same */
async function room(src: Blob) {
  const hub = new CollabHub()
  const join = async (name: string) => {
    const x = await open(src)
    const collab: Collab = startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name } })
    return { ...x, collab }
  }
  const [a, b] = [await join('Ann'), await join('Bob')]
  const settle = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      await Promise.all([a, b].map((x) => x.collab.session.idle()))
      if ([a, b].every((x) => x.collab.pending === 0) && a.collab.session.rev === b.collab.session.rev) return
    }
    throw new Error('did not settle')
  }
  const close = () => {
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }
  await settle()
  return { a, b, settle, close }
}

describe('each column stays in its column (#1555)', () => {
  const list = (id: number, holder: string, text: string) => sp(id, holder, [text, text])
  const title = sp(2, 'type="title"', ['Title'])
  const two = () => deck(4, title + list(3, 'sz="half" idx="1"', 'Left') + list(4, 'sz="half" idx="2"', 'Right'))
  /** the texts of the slide's shapes, by where they are: from the left, the title and headings first */
  const seen = (m: SlideModel) =>
    m.els.flatMap((e) => (e.t === 'shape' && e.text?.paras.some((p) => p.runs.some((r) => 'text' in r && r.text)) ? [{ sid: e.top, x: e.box.x + e.box.w / 2, y: e.box.y, h: e.box.h, bullets: e.text.paras.map((p) => !!p.bullet) }] : []))

  test('two contents to a comparison and back: the lists keep their columns and bullets, the headings are empty; Undo', async () => {
    const { client, to } = await open(two())
    const was = await slideXml(client)
    const m = await to('twoTxTwoObj')
    const [head, left, right] = seen(m)
    expect(left.x).toBeLessThan(right.x)
    expect([left.sid, right.sid, left.bullets, right.bullets]).toEqual([3, 4, [true, true], [true, true]])
    // (under the title and the two headings, in boxes of one size)
    expect(left.y).toBe(right.y)
    expect(left.y).toBeGreaterThan(head.y + head.h)
    const empty = m.els.filter((e) => e.t === 'shape' && ![2, 3, 4].includes(e.top!))
    expect(empty.length).toBe(2)
    for (const e of empty) expect(e.box.y + e.box.h).toBeLessThanOrEqual(left.y + 1)
    expect((await slideXml(client)).match(/<p:ph [^>]*>/g)).toEqual(['<p:ph type="title"/>', '<p:ph sz="half" idx="2"/>', '<p:ph sz="half" idx="4"/>', expect.stringContaining('idx="1"'), expect.stringContaining('idx="3"')])

    const back = seen(await to('twoObj'))
    expect(back.map((s) => s.sid)).toEqual([2, 3, 4])
    expect(back[1].x).toBeLessThan(back[2].x)
    expect((await slideXml(client)).match(/<p:ph /g)).toHaveLength(3)
    await client.call('pptx.undo', false)
    await client.call('pptx.undo', false)
    expect(await slideXml(client)).toBe(was)
    client.destroy()
  })

  test('the right column alone stays at the right', async () => {
    const { client, to } = await open(deck(4, title + list(4, 'sz="half" idx="2"', 'Right')))
    const m = await to('twoTxTwoObj')
    const right = seen(m)[1]
    expect(right.x).toBeGreaterThan(seen(m)[0].x)
    client.destroy()
  })

  test('through other layouts and back: each text is in its column, none on another', async () => {
    const comparison = title + sp(3, 'type="body" idx="1"', ['Head left']) + list(4, 'sz="half" idx="2"', 'Left') + sp(5, 'type="body" sz="quarter" idx="3"', ['Head right']) + list(6, 'sz="quarter" idx="4"', 'Right')
    const caption = title + list(3, 'idx="1"', 'Content') + sp(4, 'type="body" sz="half" idx="2"', ['Caption'])
    const reversed = title + list(4, 'sz="half" idx="2"', 'Right') + list(3, 'sz="half" idx="1"', 'Left')
    const ways: [number, string, string, string[][]][] = [
      [4, 'twoObj', reversed, [['title'], ['secHead'], ['picTx', 'twoTxTwoObj']]],
      [4, 'twoObj', title + list(3, 'sz="half" idx="1"', 'Left') + list(4, 'sz="half" idx="2"', 'Right'), [['title', 'twoTxTwoObj'], ['secHead', 'objTx']]],
      [5, 'twoTxTwoObj', comparison, [['obj', 'title'], ['twoObj', 'secHead'], ['title', 'twoObj']]],
      [8, 'objTx', caption, [['title', 'obj'], ['obj', 'picTx']]],
    ]
    for (const [n, own, shapes, tries] of ways)
      for (const by of tries) {
        const { client, to } = await open(deck(n, shapes))
        const places = (m: SlideModel) => Object.fromEntries(m.els.flatMap((e) => (e.t === 'shape' && !e.text?.empty ? [[e.top, [e.box.x, e.box.y, e.box.w, e.box.h].map(Math.round).join()]] : [])))
        const was = places((await client.call('pptx.slide', 0)) as SlideModel)
        for (const type of by) await to(type)
        const back = await to(own)
        const now = places(back)
        // (a list given a frame of its own on the way has that still: it may be a little higher than it was)
        const column = (p: Record<string, string>) => Object.entries(p).map(([top, box]) => [top, box.split(',')[0]])
        expect(column(now), `${own} by ${by}`).toEqual(column(was))
        expect(new Set(Object.values(now)).size, `${own} by ${by}`).toBe(Object.keys(was).length)
        expect(back.els.length).toBe(Object.keys(was).length)
        client.destroy()
      }
  })

  test('in a room both have the same, and Undo takes it back in both', async () => {
    const { a, b, settle, close } = await room(two())
    const was = await slideXml(a.client)
    await a.to('twoTxTwoObj')
    await settle()
    expect(await slideXml(b.client)).toBe(await slideXml(a.client))
    const [, left, right] = seen((await b.client.call('pptx.slide', 0)) as SlideModel)
    expect([left.sid, right.sid]).toEqual([3, 4])
    expect(left.x).toBeLessThan(right.x)
    await a.client.call('pptx.undo', false)
    await settle()
    expect(await slideXml(a.client)).toBe(was)
    expect(await slideXml(b.client)).toBe(was)
    close()
  }, 20_000)
})

describe('what has no place in another layout (#1346)', () => {
  const columns = () => deck(4, sp(2, 'type="title"', ['Title']) + sp(3, 'sz="half" idx="1"', ['Left one', 'Left two']) + sp(4, 'sz="half" idx="2"', ['Right']))

  test('keeps its bullets and its place, with a number no place has; back again it takes a place', async () => {
    const { client, to } = await open(columns())
    const bullets = (m: SlideModel, sid: number) => {
      const el = m.els.find((e) => e.top === sid)
      return el?.t === 'shape' ? el.text!.paras.map((p) => [!!p.bullet, p.marL > 0]) : []
    }
    const was = await client.call('pptx.slide', 0) as SlideModel
    expect(bullets(was, 4)).toEqual([[true, true]])
    const m = await to('picTx')
    // (the left column takes the place for text, the right one has none)
    expect(bullets(m, 3)).toEqual([[false, false], [false, false]])
    expect(bullets(m, 4)).toEqual(bullets(was, 4))
    expect(m.els.find((e) => e.top === 4)!.box).toEqual(was.els.find((e) => e.top === 4)!.box)
    const xml = await slideXml(client)
    expect(xml).toContain('idx="4294967295"')
    expect(xml.match(/idx="1"/g)).toHaveLength(1)
    await to('twoObj')
    expect(await slideXml(client)).not.toContain('4294967295')
    // (each in its own column again, no empty one beside them)
    const back = (await client.call('pptx.slide', 0)) as SlideModel
    expect(back.els.length).toBe(3)
    expect(back.els.find((e) => e.top === 3)!.box.x).toBeLessThan(back.els.find((e) => e.top === 4)!.box.x)
    client.destroy()
  })

  test('in a room both copies have the same slide, and Undo takes it back in both', async () => {
    const { a, b, settle, close } = await room(pictureDeck())
    const was = await slideXml(a.client)
    await a.to('twoObj')
    await settle()
    const now = await slideXml(a.client)
    expect(now).toContain('<a:srcRect')
    expect(await slideXml(b.client)).toBe(now)
    await a.client.call('pptx.undo', false)
    await settle()
    expect(await slideXml(a.client)).toBe(was)
    expect(await slideXml(b.client)).toBe(was)
    close()
  }, 20_000)
})

test('a title with a picture as its fill stays the title', async () => {
  const fill = '<p:spPr><a:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr>'
  const { client, to } = await open(deck(2, sp(2, 'type="title"', ['Head']).replace('<p:spPr/>', fill) + sp(3, 'idx="1"', ['Body'])))
  await to('twoObj')
  const zip = await ZipArchive.open(await openSource(await client.call('save')))
  const xml = new TextDecoder().decode(await zip.bytes('ppt/slides/slide1.xml'))
  expect(xml.match(/type="title"/g)?.length).toBe(1)
  expect(/<p:sp>(?:(?!<\/p:sp>).)*type="title"(?:(?!<\/p:sp>).)*<a:t>Head</s.test(xml)).toBe(true)
  expect(xml).not.toContain('srcRect')
  client.destroy()
})
