/** A document in an editor without a page, for tests of table commands: the worker's engine on this thread. */
import { para } from './docx-builder'
import { DocumentClient } from '../src/core/worker/client'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { DocxEditor } from '../src/react/docx/DocxEditor'
import type { Sel } from '../src/react/edit/rich'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'

export const caret = (pa: string, o = 0): Sel => ({ a: { pa, o }, f: { pa, o } })

export async function load(blob: Blob, name?: string) {
  const client = await DocumentClient.open(blob, { worker: false, name })
  const st: any = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...(b as Block[])))
  let meta: any
  client.on('docx:meta', (m) => (meta = m))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.movesRead(meta)
  ed.listPara = meta?.listPara
  if (meta?.styles) ed.styles = meta.styles
  ed.looks = meta?.looks
  /** every write answered and taken in */
  const settle = async () => {
    for (let i = 0; i < 500; i++) {
      await new Promise<void>((r) => setImmediate(r))
      if (!ed.busy && i > 3) return
    }
    throw new Error('writes did not finish')
  }
  const save = async () => {
    await settle()
    return (await client.call('save')) as Blob
  }
  /** the file as saved, opened again */
  const reopen = async () => load(await save())
  const xml = async () => (await ZipArchive.open(new BlobSource(await save()))).text('word/document.xml')
  return { client, st, ed, settle, save, reopen, xml, close: () => client.destroy(), blocks: st.blocks as Block[] }
}

export const textOf = (b: Block | undefined) => (b?.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') : '')
export const tableAt = (blocks: Block[], i = 0) => blocks.filter((b): b is Table => b.t === 'tbl')[i]
/** the first paragraph of each cell */
export const paras = (t: Table) => t.rows.map((r) => r.cells.map((c) => c.blocks.find((b): b is Paragraph => b.t === 'p')!))
/** what a page shows of each cell and its text */
export const looks = (t: Table) =>
  t.rows.map((r) =>
    r.cells.map((c) => ({
      text: c.blocks.map(textOf).join('|'),
      shd: c.shd,
      vAlign: c.vAlign,
      pad: c.pad,
      borders: c.borders,
      ps: c.blocks.map((b) => (b.t === 'p' ? b.ps : null)),
      rs: c.blocks.map((b) => (b.t === 'p' ? b.runs.flatMap((r) => (r.t === 'text' && r.text ? [r.s] : [])) : null)),
    })),
  )

/** a table style with a look for the first and for the last row, and a table of four rows in it */
export const bandStyle = `<w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:tblPr/><w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/></w:rPr></w:tblStylePr><w:tblStylePr w:type="lastRow"><w:rPr><w:i/></w:rPr></w:tblStylePr></w:style>`
const row = (t: string) => `<w:tr><w:tc><w:tcPr/>${para(t)}</w:tc><w:tc><w:tcPr/>${para(`${t}2`)}</w:tc></w:tr>`
export const bandBody = `<w:tbl><w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstRow="1" w:lastRow="1" w:noHBand="1" w:noVBand="1" w:firstColumn="0" w:lastColumn="0"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${['Month', 'r1', 'r2', 'r3'].map(row).join('')}</w:tbl>${para('z')}`
