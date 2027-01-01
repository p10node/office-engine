/**
 * Rich Text Format (.rtf) → DOCX: text, character / paragraph formatting and styles, lists (list tables and the
 * older \pn numbering), tables (merged and nested cells), sections and page setup, headers / footers, footnotes /
 * endnotes, fields (hyperlinks, page numbers), bookmarks, pictures (PNG, JPEG, bitmaps) and text boxes.
 * Spec: RTF 1.9.1.
 */
import { packDocx } from './docx'
import { RtfReader } from './reader'

/** what is said on saving a converted file some of whose drawings did not come with it */
const LOST_SHAPES = 'Some drawings of the RTF file could not be read and are not in the saved file'

/**
 * Converts an RTF file (its bytes) to a DOCX file. `wrap`: body XML put before and after the document's (the header
 * of a mail message whose body is RTF); it may use direct formatting only.
 */
export const rtfToDocx = async (bytes: Uint8Array, wrap?: { before: string; after: string }): Promise<Blob> => (await convertedRtf(bytes, wrap)).file

/** The same with `lost`: what of the RTF file is not in the DOCX file. */
export async function convertedRtf(bytes: Uint8Array, wrap?: { before: string; after: string }): Promise<{ file: Blob; lost?: string }> {
  let k = 0
  while (k < bytes.length && k < 64 && (bytes[k] <= 0x20 || bytes[k] === 0xef || bytes[k] === 0xbb || bytes[k] === 0xbf)) k++
  if (bytes[k] !== 0x7b || bytes[k + 1] !== 0x5c || !/^(rtf|urtf|pwd)/.test(String.fromCharCode(...bytes.subarray(k + 2, k + 6))))
    throw new Error('Not an RTF file')
  const r = new RtfReader(k ? bytes.subarray(k) : bytes)
  r.run()
  r.finish()
  return { file: await packDocx(r, wrap), ...(r.lostShapes ? { lost: LOST_SHAPES } : {}) }
}
