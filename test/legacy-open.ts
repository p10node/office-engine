/** Opens a file of an older format as the viewer does: its model, and the parts of the file it is saved as. */
import type { Block, DocxMeta, Inline, Paragraph, Table } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'

export async function openDoc(file: Uint8Array | Blob, name: string) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(file instanceof Blob ? file : new Blob([file as BlobPart]), { name })
  await engine.call('docx.start', [])
  const done = events.find((e) => e.event === 'docx:done')?.data
  if (done?.error) throw new Error(done.error)
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  const meta: DocxMeta = events.filter((e) => e.event === 'docx:meta').at(-1)?.data
  const zip = await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))
  /** a part of the saved file, '' for one it does not have */
  const part = async (path = 'word/document.xml') => (zip.has(path) ? await zip.text(path) : '')
  return { engine, blocks, meta, zip, part, xml: await part(), paras: blocks.filter((b): b is Paragraph => b.t === 'p'), tables: blocks.filter((b): b is Table => b.t === 'tbl') }
}

/** each character one byte: RTF, with its `\'hh` escapes */
export const bytesOf = (s: string) => Uint8Array.from(s, (c) => c.charCodeAt(0) & 0xff)

/** the text of each run of the XML, and whether the run is a right-to-left one */
export const directions = (xml: string): [string, boolean][] =>
  [...xml.matchAll(/<w:r>(?:<w:rPr>((?:(?!<\/w:rPr>).)*)<\/w:rPr>)?(?:<w:t[^>]*>([^<]*)<\/w:t>)/g)].map((m) => [m[2], /<w:rtl\/>/.test(m[1] ?? '')])

export const textRuns = (p: Paragraph) => p.runs.filter((r): r is Extract<Inline, { t: 'text' }> => r.t === 'text')
export const textOf = (p: Paragraph) => textRuns(p).map((r) => r.text).join('')
