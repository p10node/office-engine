/**
 * Other word-processing, spreadsheet and presentation formats, converted in the worker to the Office Open XML file
 * the views show and edit (saving writes that file):
 * - Word 97-2003 (.doc), Excel 97-2003 (.xls), PowerPoint 97-2003 (.ppt): binary records in a compound file
 * - Rich Text Format (.rtf)
 * - OpenDocument text, spreadsheet and presentation (.odt, .ods, .odp; also templates and flat XML .fodt / .fods / .fodp)
 */
import type { DocKind } from '../opc'
import type { ZipArchive } from '../zip'
import { Cfb, isCfb } from './cfb'
import { docToDocx } from './doc'
import { decryptDoc } from './doc/decrypt'
import { odfToOoxml, odfFormatOf, type OdfFormat, odtToEdit, odfEncryptedWhole } from './odf'
import { ODF_PASSWORD_MESSAGE } from './odf/common'
import { pptToPptx } from './ppt'
import { type DocProps, oleProps } from './props'
import { decryptPpt } from './ppt/decrypt'
import { convertedRtf } from './rtf'
import { biffToXlsx, xlsStream } from './xls'
import { decryptXls } from './xls/decrypt'

export { isCfb } from './cfb'
import { dict } from '../dict'
import { decodeWhole } from '../limits'
import { PASSWORD_MESSAGE } from '../filetype'

export type LegacyFormat = 'doc' | 'xls' | 'ppt' | 'rtf' | OdfFormat

/** what each format opens as */
export const LEGACY_KIND: Record<LegacyFormat, DocKind> = { doc: 'docx', rtf: 'docx', odt: 'docx', xls: 'xlsx', ods: 'xlsx', ppt: 'pptx', odp: 'pptx' }

/** extensions of the formats (with their templates and flat XML variants) */
export const LEGACY_EXT: Record<string, LegacyFormat> = dict({
  doc: 'doc',
  dot: 'doc',
  xls: 'xls',
  xlt: 'xls',
  ppt: 'ppt',
  pot: 'ppt',
  pps: 'ppt',
  rtf: 'rtf',
  odt: 'odt',
  ott: 'odt',
  fodt: 'odt',
  ods: 'ods',
  ots: 'ods',
  fods: 'ods',
  odp: 'odp',
  otp: 'odp',
  fodp: 'odp',
})

/** "{\rtf" */
export function isRtf(b: Uint8Array): boolean {
  // a UTF-8 byte order mark and blank space may come first; `{\urtf` is the Unicode variant some writers emit
  let i = b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf ? 3 : 0
  while (i < 64 && (b[i] === 0x20 || b[i] === 0x09 || b[i] === 0x0a || b[i] === 0x0d)) i++
  if (b[i] !== 0x7b || b[i + 1] !== 0x5c) return false
  if (b[i + 2] === 0x75) i++
  return b[i + 2] === 0x72 && b[i + 3] === 0x74 && b[i + 4] === 0x66
}

/** a flat OpenDocument file (one XML document): `<office:document` near the start */
export function isFlatOdf(b: Uint8Array): boolean {
  const t = new TextDecoder().decode(b.subarray(0, 4096))
  return /^\s*(<\?xml[^>]*>\s*)?(<!--[\s\S]*?-->\s*)*<office:document[\s>]/.test(t.replace(/^﻿/, ''))
}

/**
 * An Excel workbook stream outside a compound file (older Excel versions, some exporters): its first record is a BOF
 * (0x0809 BIFF5/8, 0x0409 BIFF4, 0x0209 BIFF3, 0x0009 BIFF2) of a plausible length
 */
export const isBareBiff = (b: Uint8Array) => b.length >= 8 && b[0] === 0x09 && [0x00, 0x02, 0x04, 0x08].includes(b[1]) && b[3] === 0 && b[2] >= 4 && b[2] <= 20

/** the format of a file whose first bytes are a compound file, RTF, a bare Excel stream or flat OpenDocument; null for others (ZIP packages, text) */
export function legacyFormatOf(head: Uint8Array): 'cfb' | 'rtf' | 'biff' | 'flat-odf' | null {
  if (isCfb(head)) return 'cfb'
  if (isRtf(head)) return 'rtf'
  if (isBareBiff(head)) return 'biff'
  if (head[0] === 0x3c || head[0] === 0xef || (head[0] <= 0x20 && head.length > 0)) return isFlatOdf(head) ? 'flat-odf' : null
  return null
}

export interface Converted {
  /** the Office Open XML file */
  file: Blob
  format: LegacyFormat
  /** the file is saved in its own format (`docxToOdt`) */
  native?: boolean
  /** why it is not although that was asked for */
  notNative?: string
  /** said when the file is saved as the converted one: what of the original is not in it */
  lost?: string
  /** the file was encrypted and opened with the password given: the converted file has none */
  encrypted?: true
}

/**
 * Whether an OpenDocument file is saved in its own format when `nativeOdf` is not given. (Off: saving writes the
 * Office Open XML file, as for the other formats converted here.)
 */
export const NATIVE_ODF = false

/**
 * Converts a compound file: a Word, Excel or PowerPoint 97-2003 file (also 95 and older where supported).
 * `password` opens an encrypted one (`PasswordError` without the right one).
 */
export async function convertCfb(bytes: Uint8Array, password?: string): Promise<Converted> {
  let cfb: Cfb
  try {
    cfb = Cfb.open(bytes)
  } catch (e) {
    throw new Error(`The file is damaged: ${(e as Error).message.replace(/^Compound file:?\s*/, '').replace(/^./, (c) => c.toLowerCase())} (an incomplete download or copy?)`)
  }
  if (cfb.has('EncryptedPackage') || cfb.has('EncryptionInfo')) throw new Error(PASSWORD_MESSAGE)
  if (cfb.has('WordDocument')) {
    const encrypted = decryptDoc(cfb, password)
    return { file: await docToDocx(cfb), format: 'doc', ...(encrypted ? { encrypted } : {}) }
  }
  if (cfb.has('Workbook') || cfb.has('Book')) return convertBiff(xlsStream(cfb), password, oleProps(cfb))
  if (cfb.has('PowerPoint Document')) {
    const encrypted = decryptPpt(cfb, password)
    return { file: await pptToPptx(cfb), format: 'ppt', ...(encrypted ? { encrypted } : {}) }
  }
  if (cfb.has('PP40')) throw new Error('PowerPoint 95 and older presentations are not supported')
  if (cfb.has('VisioDocument')) throw new Error('Visio 2003-2010 drawings (.vsd) are not supported: save the drawing as .vsdx')
  throw new Error('Not a Word, Excel or PowerPoint file (an OLE compound file without a document stream)')
}

/** Converts an Excel workbook stream (one not inside a compound file, as some programs write it). */
export async function convertBiff(bytes: Uint8Array, password?: string, props?: DocProps): Promise<Converted> {
  const { stream, encrypted } = decryptXls(bytes, password)
  return { file: await biffToXlsx(stream, props), format: 'xls', ...(encrypted ? { encrypted } : {}) }
}

/** Converts an RTF file. */
export async function convertRtf(bytes: Uint8Array): Promise<Converted> {
  return { ...(await convertedRtf(bytes)), format: 'rtf' }
}

/** Converts an OpenDocument package, or null when the ZIP is not one. `native`: it is to be saved in its own format (text documents). */
export async function convertOdfZip(zip: ZipArchive, native = NATIVE_ODF): Promise<Converted | null> {
  if (await odfEncryptedWhole(zip)) throw new Error(ODF_PASSWORD_MESSAGE)
  const format = await odfFormatOf(zip)
  if (!format) {
    // OpenOffice.org 1.x (.sxw, .sxc, .sxi): the format OpenDocument came from
    if (zip.has('mimetype') && zip.has('content.xml') && /^application\/vnd\.sun\.xml\./.test((await zip.text('mimetype')).trim())) {
      throw new Error('OpenOffice.org 1.x documents are not supported (open and save them as OpenDocument first)')
    }
    return null
  }
  if (native && format === 'odt') {
    const own = await odtToEdit(zip)
    if (own && 'file' in own) return { ...own, format, native: true }
    if (own) return { ...(await odfToOoxml(zip, format)), format, notNative: own.odd }
  }
  return { ...(await odfToOoxml(zip, format)), format }
}

/** Converts a flat OpenDocument file (.fodt, .fods, .fodp). */
export async function convertFlatOdf(bytes: Uint8Array): Promise<Converted> {
  const xml = decodeWhole(new TextDecoder(), bytes, 'The file', 'of text')
  const format = await odfFormatOf(xml)
  if (!format) throw new Error('Not an OpenDocument text, spreadsheet or presentation')
  return { ...(await odfToOoxml(xml, format)), format }
}
