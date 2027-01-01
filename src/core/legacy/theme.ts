/** Office 2007 and later put their theme, a small package of its own, into the older binary formats too (.xls, .ppt). */
import { BlobSource } from '../source'
import { dict } from '../dict'
import { decodeXml } from '../xml'
import { ZipArchive } from '../zip'

/** Office 2007's theme colors, the theme of files that do not have their own */
export const OFFICE_2007: Record<string, string> = dict({
  dk1: '000000', lt1: 'FFFFFF', dk2: '1F497D', lt2: 'EEECE1', accent1: '4F81BD', accent2: 'C0504D', accent3: '9BBB59',
  accent4: '8064A2', accent5: '4BACC6', accent6: 'F79646', hlink: '0000FF', folHlink: '800080',
})

/** the colors of a theme part (theme1.xml), as 'RRGGBB' by name */
function themeColors(xml: string): Record<string, string> {
  const out = { ...OFFICE_2007 }
  const scheme = /<(?:\w+:)?clrScheme\b[\s\S]*?<\/(?:\w+:)?clrScheme>/.exec(xml)?.[0] ?? ''
  for (const name of Object.keys(out)) {
    const m = new RegExp(`<(?:\\w+:)?${name}>\\s*<(?:\\w+:)?(?:srgbClr|sysClr)\\b([^>]*)`).exec(scheme)
    const hex = m && /\b(?:lastClr|val)="([0-9A-Fa-f]{6})"/.exec(m[1])?.[1]
    if (hex) out[name] = hex.toUpperCase()
  }
  return out
}

/** a part of such a package, read whole: at most `limit` bytes of it, whatever size it announces */
export async function partBytes(zip: ZipArchive, path: string, limit: number): Promise<Uint8Array> {
  return new Uint8Array(await new Response(await zip.stream(path, undefined, limit)).arrayBuffer())
}

/** a theme is some tens of kilobytes */
const THEME_BYTES = 16 * 1024 * 1024

/** the colors of a theme's package (undefined: there is none, or it cannot be read) */
export async function packedTheme(bytes: Uint8Array | undefined): Promise<Record<string, string> | undefined> {
  if (!bytes?.length) return undefined
  try {
    const zip = await ZipArchive.open(new BlobSource(new Blob([bytes as Uint8Array<ArrayBuffer>])))
    const path = zip.list().map((e) => e.name).find((p) => /theme\/theme\d*\.xml$/i.test(p))
    return path ? themeColors(decodeXml(await partBytes(zip, path, THEME_BYTES))) : undefined
  } catch {
    return undefined
  }
}
