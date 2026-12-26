/**
 * Pages of drawing commands that cross to another thread or process (`postMessage`, JSON with the bytes beside it):
 * a font file read by the engine is no plain object, so each text item names its font by an index into a list of the
 * files, given once. A host's own backend (a canvas, a PDF library of its own, a raster renderer) takes them on its
 * side: as they are, or read back as `Page`s with `fromPortable`.
 */
import { Font } from '../font/font'
import { isPlatformFont, type DrawItem, type Page, type PlatformFont, type StdFont } from './types'

/** a font file the pages' text is set in: its names and style, and the file itself (one font, never a collection) */
export interface PortableFont {
  family: string
  postScript: string
  /** OS/2 weight: 400 regular, 700 bold */
  weight: number
  italic: boolean
  unitsPerEm: number
  bytes: Uint8Array
}

type Text = Extract<DrawItem, { t: 'text' }>
type Group = Extract<DrawItem, { t: 'group' }>

/** a text item whose font is an index into `PortablePages.fonts`, one of the PDF's own fonts, or one of the platform */
export type PortableText = Omit<Text, 'font'> & { font: number | StdFont | PlatformFont }
export type PortableItem = Exclude<DrawItem, Text | Group> | PortableText | (Omit<Group, 'items'> & { items: PortableItem[] })
export type PortablePage = Omit<Page, 'items'> & { items: PortableItem[] }

export interface PortablePages {
  pages: PortablePage[]
  fonts: PortableFont[]
}

/** `pages` as plain objects: every font file once, text items naming theirs by index */
export function toPortable(pages: Page[]): PortablePages {
  const fonts: PortableFont[] = []
  const index = new Map<Font, number>()
  const item = (it: DrawItem): PortableItem => {
    if (it.t === 'group') return { ...it, items: it.items.map(item) }
    if (it.t !== 'text') return it
    if (typeof it.font === 'string' || isPlatformFont(it.font)) return { ...it, font: it.font }
    let i = index.get(it.font)
    if (i === undefined) {
      const f = it.font
      i = fonts.length
      fonts.push({ family: f.names.family, postScript: f.names.postScript, weight: f.weight, italic: f.italic, unitsPerEm: f.unitsPerEm, bytes: f.sfnt() })
      index.set(f, i)
    }
    return { ...it, font: i }
  }
  return { pages: pages.map((p) => ({ ...p, items: p.items.map(item) })), fonts }
}

/** Pages read back from their portable form: each font file read once (what `writePdf` and `pageToSvg` take). */
export async function fromPortable(p: PortablePages): Promise<Page[]> {
  const fonts = await Promise.all(p.fonts.map((f) => Font.open(f.bytes)))
  const item = (it: PortableItem): DrawItem => {
    if (it.t === 'group') return { ...it, items: it.items.map(item) }
    if (it.t !== 'text') return it
    if (typeof it.font !== 'number') return { ...it, font: it.font }
    const font = fonts[it.font]
    if (!font) throw new Error(`No font #${it.font} in the pages`)
    return { ...it, font }
  }
  return p.pages.map((page) => ({ ...page, items: page.items.map(item) }))
}
