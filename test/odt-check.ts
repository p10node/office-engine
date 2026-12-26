/** What the tests of .odt files saved as .odt share: a document opened in an editor, and what is looked at in it and in the saved file. */
import { expect } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { getAttr } from '../src/core/raw'
import { BlobSource } from '../src/core/source'
import { DocumentClient, type OpenOptions } from '../src/core/worker/client'
import { parseXml } from '../src/core/xml'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'

export const clients: DocumentClient[] = []
/** closes the documents that were opened (after each test) */
export function closeAll() {
  for (const client of clients.splice(0)) client.destroy()
}

export const zipOf = (b: Blob) => ZipArchive.open(new BlobSource(b))
export const bytesOf = async (b: Blob) => new Uint8Array(await b.arrayBuffer())
export const textOf = (p: Paragraph) => p.runs.map((r) => (r.t === 'text' ? r.text : r.t === 'field' ? `{${r.kind}}` : `[${r.t}]`)).join('')

export async function open(src: Blob, opts: OpenOptions = { nativeOdf: true }, name = 'test.odt') {
  const client = await DocumentClient.open(src, { worker: false, name, ...opts })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  const warnings: string[] = []
  client.on('warning', (w) => warnings.push(w.text))
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  let failed: string | undefined
  client.on('docx:done', (d) => (failed = d.error))
  await client.call('docx.start')
  if (failed) throw new Error(failed)
  const ed = new DocxEditor(client, st, () => {})
  const settle = async () => {
    for (let i = 0; ed.busy && i < 3000; i++) await Bun.sleep(1)
    expect(ed.busy).toBe(false)
  }
  /** the place of the paragraph that starts with a text (in the body or a cell) */
  const at = (text: string): string => {
    for (const [i, b] of st.blocks.entries()) {
      if (b.t === 'p' && textOf(b).startsWith(text)) return String(i)
      if (b.t === 'tbl') for (const [r, row] of b.rows.entries()) for (const [c, cell] of row.cells.entries()) for (const [k, x] of cell.blocks.entries()) if (x.t === 'p' && textOf(x).startsWith(text)) return `${i}.${r}.${c}.${k}`
    }
    throw new Error(`no paragraph “${text}”`)
  }
  /** selects from `a` to `b` in the paragraph that starts with `text`; `a` alone: the caret; neither: all of it */
  const select = (text: string, a?: number, b = a) => {
    const pa = at(text)
    const [i, r, c, k] = pa.split('.').map(Number)
    const top = st.blocks[i]
    const p = (top.t === 'tbl' ? top.rows[r].cells[c].blocks[k] : top) as Paragraph
    const len = p.runs.reduce((n, x) => n + (x.t === 'text' ? x.text.length : 1), 0)
    return (ed.input.lastSel = { a: { pa, o: a ?? 0 }, f: { pa, o: b ?? len } })
  }
  const save = async () => {
    await settle()
    const blob = await client.call('save')
    const zip = await zipOf(blob)
    return { blob, zip, content: await zip.text('content.xml'), styles: zip.has('styles.xml') ? await zip.text('styles.xml') : '', manifest: zip.has('META-INF/manifest.xml') ? await zip.text('META-INF/manifest.xml') : '' }
  }
  const undoAll = async () => {
    for (let i = 0; ed.canUndo && i < 100; i++) {
      ed.undo()
      await settle()
    }
  }
  return { client, st, ed, settle, at, select, save, undoAll, warnings }
}
export type Doc = Awaited<ReturnType<typeof open>>

/**
 * what the reader makes of a block, without what differs from file to file (ids, languages, rounding); `cm`: what is
 * said of the comments on a run
 */
export function plain(b: Block, cm?: unknown): unknown {
  const of = (typeof cm === 'function' ? cm : (ids?: string[]) => ids?.length) as (ids?: string[]) => unknown
  const round = (v: unknown) => (typeof v === 'number' ? Math.round(v) : v)
  if (b.t === 'tbl') return b.rows.map((r) => r.cells.map((c) => [c.colSpan, c.rowSpan, c.shd, c.borders, c.blocks.map((x) => plain(x, of))]))
  if (b.t !== 'p') return b.t
  const runs: { k: string; x: string }[] = []
  for (const r of b.runs) {
    if (r.t !== 'text') {
      runs.push({ k: r.t, x: r.t === 'img' ? `${Math.round(r.w)}×${Math.round(r.h)} ${r.alt ?? ''}` : '' })
      continue
    }
    if (!r.text) continue
    const { lang: _, ...s } = r.s as Record<string, unknown>
    const k = JSON.stringify([Object.entries(s).filter(([k, v]) => v !== undefined && v !== false && !(k === 'u' && v === 'none')).map(([a, v]) => [a === 'hl' ? 'shd' : a, round(v)]).filter(([a, v], i, all) => all.findIndex(([b, w]) => a === b && v === w) === i).sort((x, y) => String(x[0]).localeCompare(String(y[0]))), r.href, of(r.cm)])
    const last = runs[runs.length - 1]
    if (last?.k === k) last.x += r.text
    else runs.push({ k, x: r.text })
  }
  const ps = Object.entries(b.ps).filter(([k, v]) => v !== undefined && v !== false && v !== 0 && k !== 'outline').map(([k, v]) => [k, k === 'line' ? Math.round((v as number) * 20) : round(v)]).sort((x, y) => String(x[0]).localeCompare(String(y[0])))
  return [b.sid, ps, b.marker?.text || undefined, runs]
}

/** well-formed XML whose prefixes are declared and whose ids are there once */
export function sound(xml: string) {
  parseXml(xml)
  const open: string[][] = [['xml']]
  const ids = new Set<string>()
  for (const [tag, end, name, attrs, self] of xml.replace(/<!--.*?-->|<!\[CDATA\[.*?\]\]>|<[?!][^>]*>/gs, '').matchAll(/<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/g)) {
    if (end) {
      open.pop()
      continue
    }
    const said = [...attrs.matchAll(/\sxmlns:([\w.-]+)\s*=/g)].map((m) => m[1])
    open.push([...open[open.length - 1], ...said])
    for (const [, prefix] of `${name} ${attrs.replace(/"[^"]*"|'[^']*'/g, '')}`.matchAll(/([\w.-]+):/g)) if (prefix !== 'xmlns' && !open[open.length - 1].includes(prefix)) throw new Error(`${prefix}: is not declared at ${tag}`)
    const id = getAttr({ q: name, a: attrs, c: [], self: true }, 'xml:id')
    if (id !== undefined && ids.has(id)) throw new Error(`the id ${id} is there twice`)
    if (id !== undefined) ids.add(id)
    if (self) open.pop()
  }
}
