/**
 * What is done to shapes that are only selected: a turned one flipped (#1642), copies over all shapes (#1644), comments
 * that go with their shape (#1646), and boxes that grow to a text formatted as a whole (#1647). Alone and in a room.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { DocComment } from '../src/core/comments'
import type { TextSize } from '../src/core/pptx/fit'
import type { Box, ShapeOp, SlideEl, SlideModel } from '../src/core/pptx/types'
import { DocumentClient } from '../src/core/worker/client'
import { differ, growing, growsToText, textKey } from '../src/react/pptx/measure'
import { flipBox, topsOf } from '../src/react/pptx/shapes'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const SLIDE = 'ppt/slides/slide1.xml'
const PX = 9525
const xf = ([x, y, w, h]: number[], attrs = '', ch?: number[]) =>
  `<a:xfrm${attrs}><a:off x="${x * PX}" y="${y * PX}"/><a:ext cx="${w * PX}" cy="${h * PX}"/>${ch ? `<a:chOff x="${ch[0] * PX}" y="${ch[1] * PX}"/><a:chExt cx="${ch[2] * PX}" cy="${ch[3] * PX}"/>` : ''}</a:xfrm>`
interface Spec {
  body?: string
  fit?: string
  made?: string
  attrs?: string
}
const sp = (id: number, at: number[], { body = '', fit = '<a:spAutoFit/>', made, attrs }: Spec = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}">${made ? `<a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="${made}"/></a:ext></a:extLst>` : ''}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xf(at, attrs)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr${body}>${fit}</a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>S${id}</a:t></a:r></a:p></p:txBody></p:sp>`
const group = (id: number, at: number[], ch: number[], inner: string) => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${xf(at, '', ch)}</p:grpSpPr>${inner}</p:grpSp>`
const line = (id: number, at: number[]) => `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="L"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xf(at)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="9525"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></p:spPr></p:cxnSp>`

/** the sample with `shapes` alone on its first slide */
function deck(shapes: string, after = '') {
  const z = { ...SAMPLE }
  const xml = strFromU8(z[SLIDE])
  z[SLIDE] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shapes + after + xml.slice(xml.indexOf('</p:spTree>')))
  return new Blob([zipSync(z) as Uint8Array<ArrayBuffer>])
}
const ABC = sp(2, [100, 100, 200, 60]) + sp(3, [140, 120, 200, 60]) + sp(4, [180, 140, 200, 60])

type Client = DocumentClient
const open = (b: Blob) => DocumentClient.open(b, { worker: false })
const shapes = async (c: Client, ...ops: ShapeOp[]) => (await c.call('pptx.shapes', 0, ops))!
const read = (c: Client) => c.call('pptx.slide', 0)
const top = (m: SlideModel, id: number) => m.els.find((e) => e.top === id)!
const boxOf = (m: { els: SlideEl[] }, sid: number) => {
  const { x, y, w, h } = m.els.find((e): e is Extract<SlideEl, { t: 'shape' }> => e.t === 'shape' && e.sid === sid)!.box
  return [x, y, w, h].map((v) => Math.round(v * 100) / 100)
}
const texts = (m: SlideModel) => m.els.flatMap((e) => (e.t === 'shape' && e.top !== undefined && e.text ? [e.text.paras[0].runs[0].text] : []))
const parts = async (c: Client) => unzipSync(new Uint8Array(await (await c.call('save')).arrayBuffer()))
const part = async (c: Client, name: RegExp) => strFromU8(Object.entries(await parts(c)).find(([n]) => name.test(n))![1])

const ID = (n: number) => `{CCCCCCCC-0000-4000-8000-00000000000${n}}`
const on = (n: number, shape: number, x: number, y: number): DocComment => ({ id: ID(n), author: { name: 'Ann' }, time: '2026-01-02T03:04:05Z', text: `On ${shape}`, at: { slide: SLIDE, x: 0, y: 0, on: { shape, x, y } } })
const say = (c: Client, m: DocComment) => c.call('comments.set', m.id, m)
const place = async (c: Client, n: number) => {
  const at = (await c.call('comments.list')).find((x) => x.id === ID(n))?.at as { x: number; y: number }
  return at && [at.x, at.y].map((v) => Math.round(v * 100) / 100)
}

describe('a shape flipped', () => {
  // (what PowerPoint saves after Flip Horizontal and Flip Vertical of shapes that stand so)
  test('is turned the other way, as in a mirror', () => {
    const b: Box = { x: 10, y: 20, w: 30, h: 40 }
    expect(flipBox(b, 'flipH')).toEqual({ ...b, flipH: true })
    expect(flipBox({ ...b, rot: 90 }, 'flipH')).toEqual({ ...b, rot: 270, flipH: true })
    expect(flipBox({ ...b, rot: 90 }, 'flipV')).toEqual({ ...b, rot: 270, flipV: true })
    expect(flipBox({ ...b, rot: 30, flipH: true }, 'flipH')).toEqual({ ...b, rot: 330, flipH: false })
    expect(flipBox({ ...b, rot: 200, flipV: true }, 'flipH')).toEqual({ ...b, rot: 160, flipV: true, flipH: true })
    expect(flipBox({ ...b, rot: -90 }, 'flipH').rot).toBe(90)
  })
  test('twice is as it was', () => {
    for (const rot of [0, 20, 90, 180, 315]) for (const side of ['flipH', 'flipV'] as const) expect(flipBox(flipBox({ x: 0, y: 0, w: 1, h: 1, rot }, side), side).rot).toBe(rot)
  })
})

describe('a copy of a shape', () => {
  test('is over all others; the copies of several stand to each other as those do', async () => {
    const c = await open(deck(ABC))
    expect(texts(await shapes(c, { op: 'duplicate', top: 2 }))).toEqual(['S2', 'S3', 'S4', 'S2'])
    // (the original stays where it was in the reading order, and Undo takes the copy)
    expect(texts((await c.call('pptx.undo', false))!.model!)).toEqual(['S2', 'S3', 'S4'])
    expect(texts(await shapes(c, ...[2, 3, 4].map((top): ShapeOp => ({ op: 'duplicate', top }))))).toEqual(['S2', 'S3', 'S4', 'S2', 'S3', 'S4'])
    c.destroy()
  })
  test('and a shape put in stand before the extension list of the slide', async () => {
    const c = await open(deck(ABC, '<p:extLst><p:ext uri="{x}"/></p:extLst>'))
    await shapes(c, { op: 'duplicate', top: 3 })
    await shapes(c, { op: 'insert', kind: 'rect', box: { x: 1, y: 2, w: 30, h: 40 } })
    expect((await part(c, /slides\/slide1\.xml$/)).replace(/[\s\S]*<\/p:sp>/, '')).toStartWith('<p:extLst><p:ext uri="{x}"/></p:extLst></p:spTree>')
    c.destroy()
  })
})

describe('a comment made on a shape', () => {
  test('goes with it when it is moved, resized, or moved with the group it is in', async () => {
    const c = await open(deck(ABC + group(10, [400, 100, 400, 200], [0, 0, 200, 100], sp(11, [20, 10, 50, 40])) + line(12, [300, 400, 100, 50])))
    for (const [n, m] of [[1, on(1, 2, 200, 28)], [2, on(2, 11, 5, 6)], [3, on(3, 10, 400, 28)], [4, on(4, 12, 100, 28)]] as const) {
      await say(c, m)
      expect(await place(c, n)).toEqual([[300, 128], [445, 126], [800, 128], [400, 428]][n - 1])
    }
    const m = await read(c)
    await shapes(c, { op: 'xfrm', top: 2, box: { ...top(m, 2).box, x: 150, y: 300, w: 80 } }, { op: 'xfrm', top: 10, box: { ...m.groups![10], x: 500 } }, { op: 'xfrm', top: 12, box: { ...top(m, 12).box, y: 10 } })
    expect([await place(c, 1), await place(c, 2), await place(c, 3), await place(c, 4)]).toEqual([[350, 328], [545, 126], [900, 128], [400, 38]])
    // put into a group it is still on its shape
    await shapes(c, { op: 'group', tops: [3, 2] })
    expect(await place(c, 1)).toEqual([350, 328])
    await c.call('pptx.undo', false)
    await c.call('pptx.undo', false)
    expect([await place(c, 1), await place(c, 2)]).toEqual([[300, 128], [445, 126]])
    c.destroy()
  })

  test('is told to the views when it moves, and only then', async () => {
    const c = await open(deck(ABC))
    await say(c, on(1, 2, 200, 28))
    const heard: unknown[] = []
    c.on('comment', (e) => heard.push([e.c?.at && 'slide' in e.c.at && [e.c.at.x, e.c.at.y]]))
    await shapes(c, { op: 'xfrm', top: 3, box: { x: 0, y: 0, w: 10, h: 10 } })
    await shapes(c, { op: 'fill', top: 2, color: '#ff0000' })
    expect(heard).toEqual([])
    await shapes(c, { op: 'xfrm', top: 2, box: { x: 110, y: 100, w: 200, h: 60 } })
    await shapes(c, { op: 'xfrm', top: 2, box: { x: 110, y: 130, w: 200, h: 60 } })
    expect(heard).toEqual([[[310, 128]], [[310, 158]]])
    // set again, what it was is told where that is now
    const was = (await c.call('comments.set', ID(1), null)) as DocComment
    expect(was.at).toMatchObject({ x: 310, y: 158, on: { shape: 2, x: 200, y: 28 } })
    // (a file opened: nothing is told of what did not move)
    await say(c, on(2, 3, 5, 5))
    const again = await open(await c.call('save'))
    heard.length = 0
    again.on('comment', (e) => heard.push(e))
    await shapes(again, { op: 'fill', top: 2, color: '#00ff00' })
    expect(heard).toEqual([])
    for (const x of [c, again]) x.destroy()
  })

  test('is found on a table, in a group that says no frame, and inside the slide where its shape is outside', async () => {
    const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="20" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xf([300, 200, 100, 40]).replaceAll('a:xfrm', 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblGrid><a:gridCol w="${100 * PX}"/></a:tblGrid><a:tr h="${40 * PX}"><a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
    const loose = group(30, [0, 0, 1, 1], [0, 0, 1, 1], sp(31, [50, 60, 70, 80])).replace(/<p:grpSpPr>.*?<\/p:grpSpPr>/, '<p:grpSpPr/>')
    // (two shapes of one id: the first is the one an operation names)
    const c = await open(deck(ABC + table + loose + sp(3, [600, 600, 20, 20])))
    for (const [n, m] of [on(0, 20, 5, 6), on(1, 31, 5, 6), on(2, 3, 5, 6), on(3, 4, 5, 6)].entries()) {
      await say(c, m)
      expect(await place(c, n)).toEqual([[305, 206], [55, 66], [145, 126], [185, 146]][n])
    }
    await shapes(c, { op: 'xfrm', top: 4, box: { x: -300, y: -200, w: 200, h: 60 } })
    expect(await place(c, 3)).toEqual([0, 0])
    // (on no slide of this file: it is kept, and nothing fails for it)
    await c.call('comments.set', ID(4), { ...on(4, 2, 5, 6), at: { slide: 'ppt/slides/none.xml', x: 50, y: 60, on: { shape: 2, x: 5, y: 6 } } })
    expect(await place(c, 4)).toEqual([50, 60])
    c.destroy()
  })

  test('is told to the views where its shape is, also the first of a slide', async () => {
    const c = await open(deck(ABC))
    const heard: unknown[] = []
    c.on('comment', (e) => heard.push(e.c?.at && 'slide' in e.c.at && [e.c.at.x, e.c.at.y]))
    await say(c, on(1, 2, 200, 28))
    expect(heard.at(-1)).toEqual([300, 128])
    heard.length = 0
    await say(c, on(2, 3, 5, 5))
    const second = await place(c, 2)
    expect(heard).toEqual([second])
    c.destroy()
  })

  test('is saved with the shape it is on, as PowerPoint names one, and read again there', async () => {
    const made = '{12345678-0000-4000-8000-000000000001}'
    const c = await open(deck(sp(2, [100, 100, 200, 60], { made }) + line(12, [300, 400, 100, 50]) + sp(3, [0, 0, 50, 50])))
    await say(c, on(1, 2, 200, 28))
    await say(c, on(2, 12, 100, -4))
    const xml = await part(c, /comments\/modernComment/)
    expect(xml).toMatch(new RegExp(`<ac:deMkLst xmlns:ac="http://schemas.microsoft.com/office/drawing/2013/main/command"><pc:docMk [^>]*/><pc:sldMk [^>]*/><ac:spMk id="2" creationId="${made}"/></ac:deMkLst><p188:pos x="${200 * PX}" y="${28 * PX}"/>`))
    expect(xml).toContain(`<ac:cxnSpMk id="12" creationId="{00000000-0000-0000-0000-000000000000}"/></ac:deMkLst><p188:pos x="${100 * PX}" y="${-4 * PX}"/>`)
    const again = await open(await c.call('save'))
    expect(await again.call('comments.list')).toEqual(await c.call('comments.list'))
    expect(await again.direct('collab.digest')).toBe(await c.direct('collab.digest'))
    // edited, and taken off the shape
    const [first] = await again.call('comments.list')
    await say(again, { ...first, text: 'Changed' })
    expect(await part(again, /comments\/modernComment/)).toContain(/<ac:deMkLst[\s\S]*?<p188:pos [^>]*>/.exec(xml)![0])
    await say(again, { ...first, at: { slide: SLIDE, x: 40, y: 50 } })
    await shapes(again, { op: 'xfrm', top: 2, box: { x: 0, y: 0, w: 200, h: 60 } })
    expect(await place(again, 1)).toEqual([40, 50])
    expect(await part(again, /comments\/modernComment/)).toContain(`</pc:sldMkLst><p188:pos x="${40 * PX}" y="${50 * PX}"/>`)
    for (const x of [c, again]) x.destroy()
  })

  test('a place changed in a file that has one is written: another shape, another way from its corner, another point', async () => {
    const c = await open(deck(ABC))
    await say(c, on(1, 2, -4, -4))
    await say(c, { ...on(2, 2, 0, 0), at: { slide: SLIDE, x: 40, y: 50 } })
    const file = await c.call('save')
    const pos = (x: number, y: number) => `<p188:pos x="${x * PX}" y="${y * PX}"/>`
    for (const [n, at, want] of [
      [1, on(1, 3, -4, -4).at, '<ac:spMk id="3"'],
      // (both are 0 on the slide's own scale: only the way from the corner tells them apart)
      [1, on(1, 2, -8, -4).at, pos(-8, -4)],
      [1, on(1, 2, -4, -8).at, pos(-4, -8)],
      [2, { slide: SLIDE, x: 41, y: 50 }, pos(41, 50)],
      [2, { slide: SLIDE, x: 40, y: 51 }, pos(40, 51)],
    ] as const) {
      const again = await open(file)
      const had = (await again.call('comments.list')).find((x) => x.id === ID(n))!
      await say(again, { ...had, at })
      expect(await part(again, /comments\/modernComment/)).toContain(want)
      again.destroy()
    }
    // no whole number of the units of a file: kept as the file will have it
    await say(c, on(1, 2, 10.123456, 7.654321))
    const again = await open(await c.call('save'))
    expect(await again.direct('collab.digest')).toBe(await c.direct('collab.digest'))
    for (const x of [c, again]) x.destroy()
  })

  test('stays where it was when its shape goes, also in a file saved then, and is on it again after Undo', async () => {
    const file = await (async () => {
      const c = await open(deck(ABC + group(10, [400, 100, 400, 200], [0, 0, 200, 100], sp(11, [20, 10, 50, 40]))))
      await say(c, on(1, 4, 200, 28))
      await say(c, on(2, 10, 100, 28))
      const out = await c.call('save')
      c.destroy()
      return out
    })()
    // (the first thing done to a file opened: nobody asked for its comments before)
    const c = await open(file)
    await shapes(c, { op: 'delete', top: 4 })
    await shapes(c, { op: 'ungroup', top: 10 })
    const heard: unknown[] = []
    c.on('comment', (e) => heard.push(e))
    expect([await place(c, 1), await place(c, 2)]).toEqual([[380, 168], [500, 128]])
    const again = await open(await c.call('save'))
    const [a, b] = await again.call('comments.list')
    expect([a.at, b.at]).toEqual([{ slide: SLIDE, x: 380, y: 168 }, { slide: SLIDE, x: 500, y: 128 }])
    // a copy has no comment
    await shapes(again, { op: 'duplicate', top: 3 })
    expect((await again.call('comments.list')).length).toBe(2)
    for (const _ of [1, 2]) await c.call('pptx.undo', false)
    expect(heard).toEqual([])
    await shapes(c, { op: 'xfrm', top: 4, box: { x: 0, y: 0, w: 200, h: 60 } })
    expect([await place(c, 1), await place(c, 2)]).toEqual([[200, 28], [500, 128]])
    expect(await part(c, /comments\/modernComment/)).toContain('<ac:spMk id="4"')
    for (const x of [c, again]) x.destroy()
  })

  test('is on no shape made since its own went: not one put in, and no placeholder of another layout', async () => {
    const c = await open(deck(ABC))
    await say(c, on(1, 4, 200, 28))
    // (a file as PowerPoint saves it: the comment names a shape that is gone. The largest id is free again)
    const z = unzipSync(new Uint8Array(await (await c.call('save')).arrayBuffer()))
    z[SLIDE] = strToU8(strFromU8(z[SLIDE]).replace(sp(4, [180, 140, 200, 60]), ''))
    const file = new Blob([zipSync(z) as Uint8Array<ArrayBuffer>])
    const d = await open(file)
    expect(topsOf(await read(d))).toEqual([2, 3])
    expect(topsOf(await shapes(d, { op: 'insert', kind: 'rect', box: { x: 500, y: 500, w: 30, h: 40 } }))).not.toContain(4)
    expect(await place(d, 1)).toEqual([200, 28])
    const e = await open(file)
    const { layouts } = await e.call('pptx.layouts', 0)
    let made = 0
    for (const l of layouts) {
      const now = topsOf(await shapes(e, { op: 'layout', layout: l.path }))
      made += now.length - 2
      expect(now).not.toContain(4)
      await e.call('pptx.undo', false)
    }
    expect(made).toBeGreaterThan(0)
    for (const x of [c, d, e]) x.destroy()
  })

  test('no copy, group or paste gets the id of a gone shape that a comment names', async () => {
    const c = await open(deck(ABC))
    await say(c, on(1, 4, 5, 5))
    const z = await parts(c)
    z[SLIDE] = strToU8(strFromU8(z[SLIDE]).replace(sp(4, [180, 140, 200, 60]), ''))
    const clip = (await c.call('pptx.copy', 0, [3]))!
    for (const op of [{ op: 'duplicate', top: 2 }, { op: 'group', tops: [2, 3] }, { op: 'paste', clip }] as ShapeOp[]) {
      const d = await open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]))
      const now = topsOf(await shapes(d, op))
      expect(now).not.toContain(4)
      expect(now).not.toEqual([2, 3])
      d.destroy()
    }
    c.destroy()
  })

  test('its last place is noted in a file a room is joined from; a note that is none is passed over', async () => {
    const c = await open(deck(ABC + group(10, [400, 100, 400, 200], [0, 0, 200, 100], sp(11, [20, 10, 50, 40]))))
    await c.direct('collab.pptx.keep', true)
    await say(c, on(1, 10, 7, 8))
    await shapes(c, { op: 'ungroup', top: 10 })
    const z = await parts(c)
    const note = 'office-engine/deleted.xml'
    const said = /places="[^"]*"/.exec(strFromU8(z[note]))![0]
    for (const [places, want] of [[said, [407, 108]], ...['{', '7', '[7]', `[["${SLIDE}",10,"a",1]]`].map((bad) => [`places="${bad.replaceAll('"', '&quot;')}"`, [7, 8]] as const)] as const) {
      const d = await open(new Blob([zipSync({ ...z, [note]: strToU8(strFromU8(z[note]).replace(said, places)) }) as Uint8Array<ArrayBuffer>]))
      expect(await place(d, 1)).toEqual([...want])
      d.destroy()
    }
    // (on a shape that was only made and taken back: nothing was deleted)
    const e = await open(deck(ABC))
    await e.direct('collab.pptx.keep', true)
    const copy = topsOf(await shapes(e, { op: 'duplicate', top: 2, dx: 0, dy: 0 })).at(-1)!
    await say(e, on(2, copy, 5, 6))
    await e.call('pptx.undo', false)
    const f = await open(await e.call('save'))
    expect(await place(f, 2)).toEqual([105, 106])
    for (const x of [c, e, f]) x.destroy()
  })

  test('the comments of such a file are written again only when they changed', async () => {
    const c = await open(deck(ABC))
    await say(c, on(1, 4, 5, 5))
    const z = await parts(c)
    const name = Object.keys(z).find((n) => /comments\/modernComment/.test(n))!
    z[name] = strToU8(strFromU8(z[name]) + '<!-- as it came -->')
    const d = await open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]))
    await d.direct('collab.pptx.keep', true)
    await shapes(d, { op: 'delete', top: 4 })
    expect(await place(d, 1)).toEqual([185, 145])
    expect(await part(d, /comments\/modernComment/)).toContain('as it came')
    for (const x of [c, d]) x.destroy()
  })

  test('a placeholder that gets another layout takes it along, and a slide that cannot be read holds back none', async () => {
    // (the seventh layout is the sixth, that of the slide, with the title elsewhere: nothing changes on the slide itself)
    const own = unzipSync(new Uint8Array(await deck(ABC).arrayBuffer()))
    own['ppt/slideLayouts/slideLayout7.xml'] = strToU8(strFromU8(own['ppt/slideLayouts/slideLayout6.xml']).replace('<p:spPr/>', `<p:spPr>${xf([50, 300, 400, 90])}</p:spPr>`).replace('type="titleOnly"', 'type="title"'))
    const c = await open(new Blob([zipSync(own) as Uint8Array<ArrayBuffer>]))
    const third = c.info.pptx!.slides[2].path
    const title = async () => (await c.call('pptx.slide', 2)).els.find((e) => e.t === 'shape')!
    const { layouts } = await c.call('pptx.layouts', 2)
    const { top: id } = await title()
    await say(c, { ...on(1, id!, 7, 8), at: { slide: third, x: 0, y: 0, on: { shape: id!, x: 7, y: 8 } } })
    const were = new Set<string>()
    for (const l of [...layouts.filter((l) => /7\.xml$/.test(l.path)), ...layouts]) {
      await c.call('pptx.shapes', 2, [{ op: 'layout', layout: l.path }])
      const now = await title()
      if (now?.top !== id) break
      were.add(`${now.box.x} ${now.box.y}`)
      const [x, y] = await place(c, 1)
      expect([Math.abs(x - now.box.x - 7) < 0.02, Math.abs(y - now.box.y - 8) < 0.02]).toEqual([true, true])
    }
    expect(were).toContain('50 300')
    expect(were.size).toBeGreaterThan(1)
    const z = await parts(c)
    z[third] = strToU8('<p:sld><p:cSld>')
    const d = await open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]))
    expect(await place(d, 1)).toEqual([7, 8])
    for (const x of [c, d]) x.destroy()
  })

  test('takes no place that is none', async () => {
    const c = await open(deck(ABC))
    for (const [n, bad] of [{ shape: 0, x: 1, y: 1 }, { shape: 2, x: NaN, y: 1 }, { shape: 1.5, x: 1, y: 1 }, null, 7, { shape: 2, x: 1e9, y: 0 }].entries()) {
      await c.call('comments.set', ID(n), { ...on(n, 2, 0, 0), at: { slide: SLIDE, x: 10, y: 20, on: bad } } as unknown as DocComment)
      expect(await place(c, n)).toEqual([10, 20])
    }
    c.destroy()
  })
})

describe('the box of a text formatted as a whole', () => {
  const format = (top: number): ShapeOp => ({ op: 'format', top, set: { sz: 36 } })
  const fit = (top: number, sizes: [number, TextSize][]): ShapeOp => ({ op: 'fit', top, sizes })

  test('gets the size of the text in the same step, from the side the text is anchored to', async () => {
    for (const [body, want] of [['', [100, 100, 200, 150]], [' anchor="ctr"', [100, 55, 200, 150]], [' anchor="b"', [100, 10, 200, 150]], [' wrap="none"', [100, 100, 300, 150]]] as const) {
      const c = await open(deck(sp(2, [100, 100, 200, 60], { body })))
      expect(boxOf(await shapes(c, format(2)), 2)).toEqual([100, 100, 200, 60])
      expect(boxOf(await shapes(c, fit(2, [[2, { w: 300, h: 150 }]])), 2)).toEqual([...want])
      const undone = (await c.call('pptx.undo', false))!.model!
      expect(boxOf(undone, 2)).toEqual([100, 100, 200, 60])
      expect(undone.els.find((e) => e.t === 'shape' && e.text)).toMatchObject({ text: { paras: [{ runs: [{ sz: 18 }] }] } })
      expect(await c.call('pptx.undo', false)).toBeNull()
      expect(boxOf((await c.call('pptx.undo', true))!.model!, 2)).toEqual([...want])
      c.destroy()
    }
  })

  test('also of those a group holds, which grows with them; one that does not grow to its text is left', async () => {
    const c = await open(deck(group(10, [400, 100, 400, 200], [0, 0, 200, 100], sp(11, [0, 0, 50, 40]) + sp(13, [150, 60, 50, 40])) + sp(3, [0, 0, 100, 50], { fit: '<a:noAutofit/>' }) + sp(4, [0, 0, 100, 50], { fit: '<a:normAutofit/>' })))
    const m = await shapes(c, fit(10, [[11, { h: 100 }], [13, { h: 160 }]]), fit(3, [[3, { h: 90 }]]), fit(4, [[4, { h: 90 }]]))
    expect([boxOf(m, 11), boxOf(m, 13), boxOf(m, 3), boxOf(m, 4)]).toEqual([[400, 100, 100, 100], [700, 220, 100, 160], [0, 0, 100, 50], [0, 0, 100, 50]])
    expect([m.groups![10].y, m.groups![10].h]).toEqual([100, 280])
    c.destroy()
  })

  test('what comes as a size and is none changes nothing', async () => {
    for (const sizes of [undefined, 7, [null], [7], [[2, null]], [[2, 90]], [[2, { h: NaN }]], [[99, { h: 90 }]], [['2', { h: '90' }]]]) {
      const c = await open(deck(ABC))
      expect(boxOf(await shapes(c, { op: 'fit', top: 2, sizes } as unknown as ShapeOp), 2)).toEqual([100, 100, 200, 60])
      expect(await c.call('pptx.history')).toEqual({ undo: 0, redo: 0 })
      c.destroy()
    }
  })

  test('given another width, it is as high as the text there, whatever height it was given', async () => {
    for (const h of [60, 200]) {
      const c = await open(deck(ABC))
      expect(boxOf(await shapes(c, { op: 'xfrm', top: 2, box: { x: 100, y: 100, w: 90, h }, size: { h: 130 } }), 2)).toEqual([100, 100, 90, 130])
      c.destroy()
    }
  })

  test('also of a shape written in two ways: both get the size', async () => {
    const two = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">${sp(2, [100, 100, 200, 60])}</mc:Choice><mc:Fallback>${sp(2, [100, 100, 200, 60])}</mc:Fallback></mc:AlternateContent>`
    const c = await open(deck(two))
    expect(boxOf(await shapes(c, fit(2, [[2, { h: 150 }]])), 2)).toEqual([100, 100, 200, 150])
    expect((await part(c, /slides\/slide1\.xml$/)).split(`cy="${150 * PX}"`).length - 1).toBe(2)
    c.destroy()
  })

  test('that comes later belongs to the last step made on the slide, and what was undone can still be made again', async () => {
    const c = await open(deck(ABC))
    const undo = async (redo = false) => (await c.call('pptx.undo', redo))!.model!
    await shapes(c, format(2))
    await shapes(c, { op: 'xfrm', top: 3, box: { x: 0, y: 0, w: 50, h: 50 } })
    // (something done on another slide in between is no step of this one)
    await c.call('pptx.shapes', 1, [{ op: 'insert', kind: 'rect', box: { x: 1, y: 1, w: 5, h: 5 } }])
    expect(boxOf(await shapes(c, fit(2, [[2, { h: 150 }]])), 2)[3]).toBe(150)
    expect(await c.call('pptx.history')).toEqual({ undo: 3, redo: 0 })
    await undo()
    let m = await undo()
    expect([boxOf(m, 2)[3], boxOf(m, 3)[2]]).toEqual([60, 200])
    // sized again where one step of two is undone: that one still goes on from there
    m = await shapes(c, fit(2, [[2, { h: 150 }]]))
    expect(await c.call('pptx.history')).toEqual({ undo: 1, redo: 2 })
    m = await undo(true)
    expect([boxOf(m, 2)[3], boxOf(m, 3)[2]]).toEqual([150, 50])
    m = await undo()
    expect([boxOf(m, 2)[3], boxOf(m, 3)[2]]).toEqual([150, 200])
    m = await undo()
    expect(boxOf(m, 2)[3]).toBe(60)
    expect(m.els.find((e) => e.t === 'shape')).toMatchObject({ text: { paras: [{ runs: [{ sz: 18 }] }] } })
    // after a change of layout, which is kept as whole parts
    const { layouts, current } = await c.call('pptx.layouts', 0)
    await shapes(c, { op: 'layout', layout: layouts.find((l) => l.path !== current)!.path })
    await shapes(c, fit(2, [[2, { h: 150 }]]))
    expect((await c.call('pptx.history')).undo).toBe(1)
    expect(boxOf(await undo(), 2)[3]).toBe(60)
    expect(boxOf(await undo(true), 2)[3]).toBe(150)
    c.destroy()
  })

  test('is not given when the step it would belong to is undone: that can still be made again', async () => {
    const c = await open(deck(ABC))
    await shapes(c, format(2))
    await c.call('pptx.undo', false)
    expect(boxOf(await shapes(c, fit(2, [[2, { h: 150 }]])), 2)).toEqual([100, 100, 200, 60])
    expect(await c.call('pptx.history')).toEqual({ undo: 0, redo: 1 })
    expect((await c.call('pptx.undo', true))!.model!.els.find((e) => e.t === 'shape')).toMatchObject({ text: { paras: [{ runs: [{ sz: 36 }] }] } })
    c.destroy()
  })

  test('alone, with no step made before it, it is one', async () => {
    const c = await open(deck(ABC))
    await shapes(c, fit(2, [[2, { h: 150 }]]))
    expect(boxOf((await c.call('pptx.undo', false))!.model!, 2)[3]).toBe(60)
    c.destroy()
  })

  test('is asked for of shapes that grow to their text alone, and is another where the eye sees it', async () => {
    const c = await open(deck(ABC + sp(5, [0, 0, 9, 9], { fit: '' }) + sp(6, [0, 0, 9, 9], { body: ' vert="vert"' }) + sp(7, [0, 0, 9, 9], { body: ' numCol="2"' }) + group(10, [0, 0, 9, 9], [0, 0, 9, 9], sp(11, [0, 0, 5, 5]))))
    const m = await read(c)
    expect(growing(m, [2, 5, 6, 7, 10]).map((e) => e.sid)).toEqual([2, 11])
    const [a, b] = growing(m, [2, 3])
    expect(textKey(a.text)).not.toBe(textKey(b.text))
    expect(textKey(growing(await shapes(c, { op: 'duplicate', top: 2 }), topsOf(await read(c))).at(-1)!.text)).toBe(textKey(a.text))
    expect([differ({ w: 10, h: 10 }, { w: 10.4, h: 10.4 }), differ({ h: 10 }, { h: 11 }), differ({ w: 10, h: 10 }, { w: 11, h: 10 }), differ(undefined, { h: 1 }), differ({ h: 1 }, undefined)]).toEqual([false, true, true, false, false])
    c.destroy()
  })
})

describe('in a room', () => {
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
  type Copy = { client: Client; collab: Collab }
  /** a comment on the first shape, as the view that makes it says where it is on the slide */
  const ON = (n: number): DocComment => ({ ...on(n, 2, 200, 28), at: { slide: SLIDE, x: 300, y: 128, on: { shape: 2, x: 200, y: 28 } } })
  const DECK = () => deck(ABC + group(10, [400, 100, 400, 200], [0, 0, 200, 100], sp(11, [0, 0, 50, 40]) + sp(13, [150, 60, 50, 40])))
  async function join(hub: CollabHub, name: string, src: Blob, base = 0): Promise<Copy> {
    const client = await open(src)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name }, base })
    for (let i = 0; i < 300 && collab.status !== 'live' && collab.status !== 'error'; i++) await sleep(5)
    expect(collab.status).toBe('live')
    return { client, collab }
  }
  async function settle(cs: Copy[]) {
    for (let i = 0; i < 400; i++) {
      await sleep(5)
      await Promise.all(cs.map((c) => c.collab.session.idle()))
      if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  const leave = (...cs: Copy[]) =>
    cs.forEach((c) => {
      c.collab.close()
      c.client.destroy()
    })
  const snaps = new WeakMap<CollabHub, { snap: Snapshot; file: Blob }>()
  /** all copies hold one document, and one that joins now, from a snapshot, holds it too, with its comments where they are */
  async function same(hub: CollabHub, file: Blob, cs: Copy[]): Promise<Copy> {
    const last = snaps.get(hub)
    const server = await open(last?.file ?? file)
    const snap = decode<Snapshot>(encode(await compact(server, { ...(last ? { from: last.snap } : {}), batches: hub.rooms.get('r')!.log })))
    const now = await server.call('save')
    server.destroy()
    hub.snapshot('r', snap)
    snaps.set(hub, { snap, file: now })
    const joined = await join(hub, 'Joe', now, snap.seq)
    const all = [...cs, joined]
    expect(new Set(await Promise.all(all.map((c) => c.client.direct('collab.digest')))).size).toBe(1)
    const lists = await Promise.all(all.map(async (c) => (await c.client.call('comments.list')).sort((a, b) => (a.id < b.id ? -1 : 1))))
    for (const l of lists) expect(l).toEqual(lists[0])
    return joined
  }

  // what one does while the other does something else to the same slide
  const box = (id: number, x: number): ShapeOp => ({ op: 'xfrm', top: id, box: { x, y: 300, w: 200, h: 60 } })
  const ACTS: Record<string, (c: Client) => Promise<unknown>> = {
    flip: async (c) => shapes(c, { op: 'xfrm', top: 2, box: flipBox({ x: 100, y: 100, w: 200, h: 60, rot: 30 }, 'flipH') }),
    copy: (c) => shapes(c, { op: 'duplicate', top: 2 }, { op: 'duplicate', top: 3 }),
    size: async (c) => {
      const done = shapes(c, { op: 'format', top: 2, step: 1 }, { op: 'format', top: 10, step: 1 })
      return Promise.all([done, shapes(c, { op: 'fit', top: 2, sizes: [[2, { h: 120 }]] }, { op: 'fit', top: 10, sizes: [[11, { h: 90 }]] })])
    },
    narrow: (c) => shapes(c, { op: 'xfrm', top: 2, box: { x: 100, y: 100, w: 90, h: 60 }, size: { h: 130 } }),
    move: (c) => shapes(c, box(2, 500)),
    remove: (c) => shapes(c, { op: 'delete', top: 2 }),
    group: (c) => shapes(c, { op: 'group', tops: [2, 3] }),
    type: (c) => c.call('pptx.setText', 0, 2, [{ k: 0, runs: [{ text: 'typed' }] }], undefined, true, { h: 90 }),
    comment: (c) => say(c, ON(2)),
    uncomment: (c) => c.call('comments.set', ID(1), null),
  }
  const names = Object.keys(ACTS)
  for (const mine of ['flip', 'copy', 'size', 'narrow', 'comment', 'uncomment']) {
    test(`${mine}, while the other does each of the others: one document, also after Undo and Redo of both`, async () => {
      for (const theirs of names) {
        const file = DECK()
        const hub = new CollabHub()
        const [a, b] = [await join(hub, 'Ann', file), await join(hub, 'Bob', file)]
        await say(a.client, ON(1))
        await settle([a, b])
        await Promise.all([ACTS[mine](a.client).catch(() => undefined), ACTS[theirs](b.client).catch(() => undefined)])
        await settle([a, b])
        const j = await same(hub, file, [a, b])
        for (const redo of [false, true]) {
          await Promise.all([a, b].map((c) => c.client.call('pptx.undo', redo).catch(() => undefined)))
          await settle([a, b, j])
          leave(await same(hub, file, [a, b, j]))
        }
        leave(a, b, j)
      }
    }, 60_000)
  }

  test('a shape with a comment deleted, and taken back after another joined: the comment is on it in every copy', async () => {
    const file = DECK()
    const hub = new CollabHub()
    const [a, b] = [await join(hub, 'Ann', file), await join(hub, 'Bob', file)]
    await say(a.client, ON(1))
    await shapes(b.client, { op: 'delete', top: 2 })
    await settle([a, b])
    const j = await same(hub, file, [a, b])
    for (const c of [a, b, j]) expect(await place(c.client, 1)).toEqual([300, 128])
    // (a file one of them saves for good has it on the slide)
    const own = await open(await a.client.call('save'))
    expect((await own.call('comments.list'))[0].at).toEqual({ slide: SLIDE, x: 300, y: 128 })
    own.destroy()
    await b.client.call('pptx.undo', false)
    await settle([a, b, j])
    for (const c of [a, b, j]) expect(await place(c.client, 1)).toEqual([300, 128])
    await shapes(j.client, box(2, 500))
    await settle([a, b, j])
    for (const c of [a, b, j]) expect(await place(c.client, 1)).toEqual([700, 328])
    leave(a, b, j)
  })

  test('a comment on a shape that another moves and deletes in the same moment is in one place in every copy', async () => {
    const file = DECK()
    const hub = new CollabHub()
    const [a, b] = [await join(hub, 'Ann', file), await join(hub, 'Bob', file)]
    await Promise.all([say(a.client, ON(1)), shapes(b.client, box(2, 500)), shapes(b.client, { op: 'delete', top: 2 })])
    await settle([a, b])
    const j = await same(hub, file, [a, b])
    for (const c of [a, b, j]) expect(await place(c.client, 1)).toEqual([700, 328])
    // (a shape that was made, commented on, and taken back)
    await shapes(b.client, { op: 'duplicate', top: 3 })
    await settle([a, b, j])
    const copy = topsOf(await read(a.client)).at(-1)!
    const { box: at } = (await read(a.client)).els.find((e) => e.top === copy)!
    await Promise.all([say(a.client, { ...on(2, copy, 10, 5), at: { slide: SLIDE, x: at.x + 10, y: at.y + 5, on: { shape: copy, x: 10, y: 5 } } }), b.client.call('pptx.undo', false)])
    await settle([a, b, j])
    for (const c of [a, b, j]) expect(await place(c.client, 2)).toEqual([at.x + 10, at.y + 5])
    leave(a, b, j)
  })

  test('a comment on a shape that was deleted meanwhile is where it was made', async () => {
    const c = await open(DECK())
    await shapes(c, { op: 'delete', top: 2 })
    await say(c, ON(1))
    expect(await place(c, 1)).toEqual([300, 128])
    // (in a file a room is joined from too, and in what is saved of that with nothing done)
    await c.direct('collab.pptx.keep', true)
    const kept = await open(await c.call('save'))
    const own = await open(await kept.call('save'))
    expect((await own.call('comments.list'))[0].at).toEqual({ slide: SLIDE, x: 300, y: 128 })
    kept.destroy()
    own.destroy()
    await c.call('pptx.undo', false)
    expect(await place(c, 1)).toEqual([300, 128])
    await shapes(c, box(2, 500))
    expect(await place(c, 1)).toEqual([700, 328])
    // (the place said with it counts for a shape that is gone only)
    await c.call('comments.set', ID(1), { ...ON(1), at: { ...ON(1).at, x: 1, y: 2 } as DocComment['at'] })
    expect(await place(c, 1)).toEqual([700, 328])
    c.destroy()
  })

  test('a size that comes later is taken back and made again with the step it belongs to', async () => {
    const file = DECK()
    const hub = new CollabHub()
    const [a, b] = [await join(hub, 'Ann', file), await join(hub, 'Bob', file)]
    const fit = (h: number): ShapeOp => ({ op: 'fit', top: 2, sizes: [[2, { h }]] })
    const now = async () => {
      await settle([a, b])
      const [m, n] = [await read(a.client), await read(b.client)]
      expect(boxOf(n, 2)).toEqual(boxOf(m, 2))
      const el = m.els.find((e) => e.top === 2)!
      return [boxOf(m, 2)[3], el.t === 'shape' && el.text!.paras[0].runs[0].sz, topsOf(m).length]
    }
    await shapes(a.client, { op: 'format', top: 2, set: { sz: 36 } })
    await shapes(a.client, fit(120))
    await shapes(a.client, { op: 'duplicate', top: 2 })
    await a.client.call('pptx.shapes', 1, [{ op: 'insert', kind: 'rect', box: { x: 1, y: 1, w: 5, h: 5 } }])
    await shapes(a.client, fit(150))
    expect(await now()).toEqual([150, 36, 5])
    expect(await a.client.call('pptx.history')).toEqual({ undo: 3, redo: 0 })
    const undo = (redo = false) => a.client.call('pptx.undo', redo)
    await undo()
    expect(await now()).toEqual([150, 36, 5])
    await undo()
    expect(await now()).toEqual([120, 36, 4])
    // (with something to be made again: that stays)
    await shapes(a.client, fit(140))
    expect(await a.client.call('pptx.history')).toEqual({ undo: 1, redo: 2 })
    await undo()
    expect(await now()).toEqual([60, 18, 4])
    expect(await undo()).toBeNull()
    await undo(true)
    expect(await now()).toEqual([140, 36, 4])
    await undo(true)
    expect((await now()).slice(1)).toEqual([36, 5])
    expect(await a.client.call('pptx.history')).toEqual({ undo: 2, redo: 1 })
    leave(await same(hub, file, [a, b]), a, b)
  })

  const format = (top: number, sz: number): ShapeOp => ({ op: 'format', top, set: { sz } })
  const fitted = (top: number, h: number): ShapeOp => ({ op: 'fit', top, sizes: [[top, { h }]] })

  test('a size that comes when its step is undone changes nothing, and that can still be made again', async () => {
    const file = DECK()
    const hub = new CollabHub()
    const [a, b] = [await join(hub, 'Ann', file), await join(hub, 'Bob', file)]
    await shapes(a.client, format(2, 36))
    await a.client.call('pptx.undo', false)
    await shapes(a.client, fitted(2, 150))
    await settle([a, b])
    expect(await a.client.call('pptx.history')).toEqual({ undo: 0, redo: 1 })
    for (const c of [a, b]) expect(boxOf(await read(c.client), 2)).toEqual([100, 100, 200, 60])
    await a.client.call('pptx.undo', true)
    await settle([a, b])
    for (const c of [a, b]) expect((await read(c.client)).els.find((e) => e.t === 'shape')).toMatchObject({ text: { paras: [{ runs: [{ sz: 36 }] }] } })
    leave(a, b)
  })

  test('sizes take no place among the steps that can be taken back', async () => {
    const hub = new CollabHub()
    const a = await join(hub, 'Ann', DECK())
    for (let i = 1; i <= 205; i++) {
      await shapes(a.client, format(2, 10 + i))
      await shapes(a.client, fitted(2, 60 + i))
    }
    expect(await a.client.call('pptx.history')).toEqual({ undo: 200, redo: 0 })
    let n = 0
    while (await a.client.call('pptx.undo', false)) n++
    // (as many as without them: what is taken back is recorded too)
    expect(n).toBe(150)
    const el = (await read(a.client)).els.find((e) => e.t === 'shape')!
    expect([el.t === 'shape' && el.text!.paras[0].runs[0].sz, el.box.h]).toEqual([10 + 55, 60 + 55])
    leave(a)
  }, 60_000)

  test('typing that is taken back wholly is passed over by Undo with the size that came for it', async () => {
    const hub = new CollabHub()
    const a = await join(hub, 'Ann', DECK())
    const { client: c } = a
    await shapes(c, { op: 'xfrm', top: 3, box: { x: 0, y: 0, w: 50, h: 50 } })
    const stamp = await c.call('pptx.stamp')
    await c.call('pptx.setText', 0, 2, [{ k: 0, runs: [{ text: 'typed' }] }], undefined, true)
    await shapes(c, fitted(2, 90))
    expect(await c.call('pptx.entered', stamp)).toBe(1)
    await c.call('pptx.setText', 0, 2, [{ k: 0, runs: [{ text: 'S2' }] }], undefined, false)
    await shapes(c, fitted(2, 70))
    await c.call('pptx.forget', stamp)
    expect((await c.call('pptx.history')).undo).toBe(1)
    await c.call('pptx.undo', false)
    // (only the step before it is taken back)
    expect([boxOf(await read(c), 3), boxOf(await read(c), 2)[3]]).toEqual([[140, 120, 200, 60], 70])
    leave(a)
  })

  test('text that stays upright in a shape on its side leaves the shape as it is', () => {
    const body = { autofit: 'shape', upright: true } as Parameters<typeof growsToText>[0]
    expect([undefined, 0, 30, 90, 180, 270].map((rot) => growsToText(body, rot))).toEqual([true, true, true, false, true, false])
    expect(growsToText({ ...body, upright: false }, 90)).toBe(true)
  })

  test('a size goes with its step when a deleted slide takes that out of what can be taken back', async () => {
    const link = '<a:rPr lang="en-US" sz="1800"><a:hlinkClick r:id="rId77" action="ppaction://hlinksldjump"/></a:rPr>'
    const z = await unzipSync(new Uint8Array(await deck(ABC.replace('<a:rPr lang="en-US" sz="1800"/><a:t>S3', `${link}<a:t>S3`)).arrayBuffer()))
    const rels = 'ppt/slides/_rels/slide1.xml.rels'
    z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide2.xml"/></Relationships>'))
    const hub = new CollabHub()
    const a = await join(hub, 'Ann', new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]))
    await shapes(a.client, format(3, 36))
    await shapes(a.client, fitted(2, 90))
    await a.client.call('pptx.slides', { op: 'delete', index: 1 })
    expect(await a.client.call('pptx.history')).toEqual({ undo: 0, redo: 0 })
    expect(await a.client.call('pptx.undo', false)).toBeNull()
    expect(boxOf(await read(a.client), 2)[3]).toBe(90)
    leave(a)
  })
})
