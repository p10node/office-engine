/** Package plumbing shared by the iWork → OOXML converters: media extraction and image lookup. */
import { isWebImage } from '../opc'
import type { IworkPackage } from './iwa'
import type { Msg } from './proto'

export { mediaTypes, Part, XML_HEAD } from '../ooxml'

/** Images copied from the iWork package's Data/ folder into `dir` of the OOXML package. */
export class Media {
  private names = new Map<number, string>()
  /** OOXML path → iWork package path */
  readonly files = new Map<string, string>()

  constructor(
    private pkg: IworkPackage,
    private dir: string,
  ) {}

  /** file name (in `dir`) of a data object */
  name(dataId: number): string {
    let name = this.names.get(dataId)
    if (name) return name
    const path = this.pkg.dataPath(dataId)!
    const ext = /\.([a-z0-9]+)$/i.exec(path)?.[1].toLowerCase() ?? 'png'
    name = `image${this.names.size + 1}.${ext}`
    this.names.set(dataId, name)
    this.files.set(`${this.dir}/${name}`, path)
    return name
  }

  async bytes(): Promise<Map<string, Uint8Array>> {
    const out = new Map<string, Uint8Array>()
    for (const [name, src] of this.files) out.set(name, await this.pkg.zip.bytes(src))
    return out
  }
}

/** the data id of the first image of a TSD.ImageArchive that a browser shows (adjusted, current, original, thumbnail) */
export function imageData(pkg: IworkPackage, m: Msg, fields = [15, 11, 13, 12, 16]): number | undefined {
  return fields
    .map((f) => m.msg(f)?.u(1))
    .find((d) => {
      const p = d === undefined ? undefined : pkg.dataPath(d)
      return !!p && isWebImage(p)
    })
}
