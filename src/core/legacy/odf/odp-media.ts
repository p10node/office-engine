/** Images of an OpenDocument package for the PPTX: their type from their bytes, natural size, unique names. */
import { pictureInfo, pictureType, printedSize } from '../../picture'
import { tileUnit } from '../../pptx/picfill'
import type { ONode, OdfPackage } from './common'

/** image type from the first bytes: png, jpeg, gif, bmp, webp, svg, emf, wmf, tiff (others: undefined) */
export const sniffImage = (b: Uint8Array): string | undefined => {
  const type = pictureType(b)
  return type === 'heic' || type === 'avif' ? undefined : type
}

/**
 * the natural size of an image in points (its pixels, as stored, at its resolution, 96 dpi when it has none), and how
 * much of the tile PowerPoint makes of it that is
 */
export function naturalSize(b: Uint8Array): { w: number; h: number; ofTile: number } | undefined {
  const info = pictureInfo(b)
  if (!info || !(info.w > 0 && info.h > 0)) return undefined
  const { w, h } = printedSize(info, false)
  return { w: w * 0.75, h: h * 0.75, ofTile: w / tileUnit(info).w }
}

export interface MediaFile {
  /** file name in ppt/media */
  name: string
  type: string
  w?: number
  h?: number
  ofTile?: number
}

/** the images copied into ppt/media, once each */
export class Media {
  readonly files = new Map<string, Uint8Array>()
  private known = new Map<string | ONode, MediaFile | null>()
  private bytesTotal = 0

  constructor(private pkg: OdfPackage) {}

  async get(el: ONode): Promise<MediaFile | undefined> {
    const href = el.attrs['xlink:href']
    const key = href && !el.kids.length ? href.replace(/^\.\//, '') : el
    if (this.known.has(key)) return this.known.get(key) ?? undefined
    let file: MediaFile | null = null
    const bytes = await this.pkg.file(el)
    const type = bytes && sniffImage(bytes)
    if (bytes && type && this.bytesTotal + bytes.length < 2 ** 31) {
      const ext = type === 'jpeg' ? 'jpg' : type
      file = { name: `image${this.files.size + 1}.${ext}`, type, ...naturalSize(bytes) }
      this.files.set(file.name, bytes)
      this.bytesTotal += bytes.length
    }
    this.known.set(key, file)
    return file ?? undefined
  }
}
