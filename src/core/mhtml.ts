/**
 * A web page saved as one file (MHTML, RFC 2557: a MIME message whose parts are the HTML and what it shows; "Single
 * File Web Page" of Word, often named .doc) as the HTML file it opens as and is saved as. An HTML file has no parts: the
 * pictures the page shows are written into it as data: URLs, or a save would leave them out.
 */
import { decodeEntities, MAX_IMG, parseHtml, type LElement } from './html'
import { PAGE_LIMITS, tooLarge, ZIP_LIMITS } from './limits'
import { binary, decodeCharset, decodeWords, fileName, header, headerText, parseEntity, parseParams, partBytes, splitMultipart, type Entity } from './mail/mime'
import { pictureExt } from './mail/picture'
import { nextMatch } from './scan'
import { isSvg } from './svgfile'
import { readText } from './textfile'

/** parts inside one another, at most */
const MAX_DEPTH = 32
/** an address longer than this is taken for none (a `data:` URL is no part's) */
const MAX_ADDRESS = 4096
/** the same for what other addresses are relative to, which is read again with each of them */
const MAX_BASE = 1000
/** and for a boundary, which is looked for all through the file (RFC 2046 allows 70 characters) */
const MAX_BOUNDARY = 1000

interface Part {
  e: Entity
  type: string
  charset?: string
  /** its Content-Location (else its name) as the file has it, and in full */
  at: string
  url: string
  /** the address when it stood on more than one line, without the break: the blank after it may be the header's, not the address's */
  joined?: string
  /** what its address is relative to */
  within: string
  cid?: string
  /** its address was the picture itself, a data: URL */
  own?: true
  /** the picture as a data: URL, null for what is none (made when it is asked for) */
  data?: string | null
}

const unbracketed = (id: string | undefined) => id?.trim().replace(/^<|>$/g, '')

/** the base of a page that does not say where it was: compared with, never loaded */
const NOWHERE = 'http://page.invalid/'

/** an address in full; as it is when it is none */
function resolved(ref: string, base: string): string {
  let url = ref.trim().replace(/\\/g, '/')
  if (/^[a-z]:\//i.test(url)) url = 'file:///' + url
  for (const b of [base, NOWHERE]) {
    try {
      const u = new URL(url, b)
      u.hash = ''
      return u.href
    } catch {
      // (not an address, or relative to one that has no folders, as cid: is)
    }
  }
  return url
}

/** An address in full, as it is compared: no fragment, `\` as `/`, percent-encoding undone. */
function fullAddress(ref: string, base: string): string {
  const url = resolved(ref, base)
  try {
    return decodeURIComponent(url)
  } catch {
    return url
  }
}

/** what the addresses in a page or a multipart at `at` are relative to, itself in one at `base` (nothing is relative to a query) */
function baseAt(at: string, base: string): string {
  if (!at || at.length > MAX_ADDRESS) return base
  const url = resolved(at, base).replace(/\?.*$/s, '')
  return url.length > MAX_BASE ? base : url
}

/** what the addresses in a message or a part are relative to by its Content-Base (RFC 2110, from before Content-Location was one) */
const givenBase = (e: Entity, base: string) => baseAt(headerText(e, 'content-base').trim(), base)

/** an address without what programs write differently on the two sides: its case, letters of two characters */
const loosely = (url: string) => url.normalize('NFC').toLowerCase()

/** a text on more than one line as one word: without the breaks and the blanks around them */
const oneLine = (s: string) => (/[\r\n]/.test(s) ? s.split(/[\r\n]+/).map((l) => l.trim()).join('') : s)

/** a relative address (or one of a file on a disk) without the way up or down to it */
const pathOf = (at: string) => loosely(fullAddress(at, NOWHERE)).replace(/^[a-z]+:\/\/[^/]*/, '')

/** an address of the web, as it is written */
const isWeb = (at: string) => /^\s*(?:https?:|\/\/)/i.test(at)
/** one relative to another, or of a file on a disk (`C:\…`, `\\server\…`) */
const isLocal = (at: string) => /^\s*file:/i.test(at) || !/^\s*(?:\/\/|[a-z][a-z\d+.-]+:)/i.test(at)

/** a header's value up to what may follow it: also where the `;` is left out (`text/html charset=utf-8`) */
const typeOf = (e: Entity) => /^[^\s;,(]*/.exec((header(e, 'content-type') ?? '').trim())![0].toLowerCase()

/** the boundary a header names, read as programs that keep to no rules write it: a `(` in it without quotes, a line of its own */
function looseBoundary(head: string): string | undefined {
  const m = /boundary=(?:"([^"\r\n]+)"|"?([^"\s;]+))/i.exec(head)
  return m?.[1] ?? m?.[2]
}

/** the parts between the lines of a boundary; none when there is no boundary */
const splitAt = (body: string, boundary: string | undefined) => (boundary && boundary.length <= MAX_BOUNDARY ? splitMultipart(body, boundary, true) : [])

/** the parts of a multipart that are none themselves, those of nested ones in their place */
function leaves(raw: string, outer: string, out: Part[], depth = 0): Part[] {
  const e = parseEntity(raw)
  const base = givenBase(e, outer)
  const type = typeOf(e)
  const { params } = parseParams(header(e, 'content-type'))
  const at = headerText(e, 'content-location').trim()
  if (type.startsWith('multipart/')) {
    if (depth >= MAX_DEPTH) return out
    const inner = baseAt(at, base)
    for (const boundary of [params.boundary, looseBoundary(header(e, 'content-type')!)]) {
      const inside = splitAt(e.body, boundary)
      for (const p of inside) leaves(p, inner, out, depth + 1)
      if (inside.length) return out
    }
  }
  const short = (s: string | undefined) => (s && s.length <= MAX_ADDRESS ? s : '')
  const cid = short(unbracketed(header(e, 'content-id')))
  // (a picture given as its data: URL has no other address, and is wherever it is named)
  const own = /^data:/i.test(at)
  const named = own ? '' : short(at) || short(params.name ?? parseParams(header(e, 'content-disposition')).params.filename)
  const folded = named && named === at ? /^content-location:([^\r\n]*(?:\r?\n[ \t][^\r\n]*)+)/im.exec(raw.slice(0, raw.length - e.body.length)) : null
  const charset = params.charset ?? /charset="?([^"\s;]+)/i.exec(header(e, 'content-type') ?? '')?.[1]
  out.push({ e, type, charset, at: named, url: named && fullAddress(named, base), within: base, ...(folded ? { joined: decodeWords(oneLine(folded[1])).trim() } : {}), ...(cid ? { cid } : {}), ...(own ? { own: true as const } : {}) })
  return out
}

const isPage = (p: Part) => /^(?:text\/html|application\/xhtml\+xml)$/.test(p.type)

/**
 * The parts of the file, and which of them is the page. Exports are written by hand more often than not, and opened in
 * Word all the same: a boundary that does not begin its line, or no empty line after the first headers, is taken for
 * what it means. The ways to read the file are tried from the strictest on, until one finds a page.
 */
function readParts(raw: string): { parts: Part[]; page?: Part } {
  const top = parseEntity(raw)
  const { params } = parseParams(header(top, 'content-type'))
  const base = baseAt(headerText(top, 'content-location').trim(), givenBase(top, NOWHERE))
  const start = unbracketed(params.start)
  const found = (parts: Part[]) => parts.find((p) => start && p.cid === start && isPage(p)) ?? parts.find(isPage)
  const blank = /\r?\n\r?\n/.exec(raw)?.index
  const loose = looseBoundary(raw.slice(0, blank ?? 2048))
  // (from the start of the file: with no empty line after its headers, the first part is among them)
  const anywhere = loose && loose.length <= MAX_BOUNDARY ? raw.split(`--${loose}`).slice(1).map((p) => p.replace(/^[ \t]*\r?\n/, '')) : []
  const ways = [splitAt(raw, params.boundary), splitAt(raw, loose), anywhere]
  for (const way of ways) {
    const parts: Part[] = []
    for (const p of way) leaves(p, base, parts)
    const page = found(parts)
    if (page) return { parts, page }
  }
  // one that is the page alone, or does not say what is between its parts
  const parts = leaves(raw, NOWHERE, [])
  return { parts, page: found(parts) ?? (loose || blank === undefined ? undefined : parts[0]) }
}

/** the folders of an address that are compared where only its end is */
const MAX_FOLDERS = 16

/** the ends of a path that begin at a `/`, the longest first; the last folders of a deep one */
function endsOf(path: string): string[] {
  const out: string[] = []
  for (let k = path.lastIndexOf('/'); k >= 0 && out.length < MAX_FOLDERS; k = k ? path.lastIndexOf('/', k - 1) : -1) if (k < path.length - 1) out.unshift(path.slice(k))
  return out
}

/** the site of an address of the web */
const siteOf = (at: string) => /^[a-z]+:\/\/[^/]*/i.exec(fullAddress(at, NOWHERE))?.[0].toLowerCase()

/**
 * The part an address of the page names, or undefined. Of two with one address the first counts. `refs`: all the
 * addresses of the page, since a part that one of them names is not what another one means by a like path.
 */
function finder(parts: Part[], base: string, refs: string[]): (ref: string) => Part | undefined {
  const exact = new Map<string, Part>()
  const loose = new Map<string, Part>()
  /** the parts of a relative address, or of a file's, by what it would be in the page */
  const inPage = new Map<string, Part>()
  // what is found by its path alone: the pictures that do not say in full where they are from, and those of the web
  // when all are of one site. By the whole path; by an end of it (null: of two paths that end so)
  const byPath = new Map<string, Part>()
  const byEnd = new Map<string, Part | null>()
  const web = { byPath: new Map<string, Part>(), byEnd: new Map<string, Part | null>() }
  const sites = new Set(parts.filter((p) => isWeb(p.at)).map((p) => siteOf(p.at)))
  const add = <T>(map: Map<string, T>, key: string, p: T) => void (map.has(key) || map.set(key, p))
  for (const p of parts) {
    for (const url of [p.url, p.joined && fullAddress(p.joined, p.within), p.cid && fullAddress('cid:' + p.cid, NOWHERE)]) {
      if (!url) continue
      add(exact, url, p)
      add(loose, loosely(url), p)
    }
    const maps = isLocal(p.at) ? { byPath, byEnd } : isWeb(p.at) && sites.size === 1 ? web : null
    if (!maps) continue
    for (const at of [p.at, p.joined]) {
      if (at && maps !== web) add(inPage, loosely(fullAddress(at, base)), p)
      const path = at && pathOf(at)
      if (!path || path.endsWith('/') || maps.byPath.has(path)) continue
      maps.byPath.set(path, p)
      for (const end of endsOf(path)) maps.byEnd.set(end, maps.byEnd.has(end) && maps.byEnd.get(end) !== p ? null : p)
    }
  }
  const exactly = (url: string) => exact.get(url) ?? loose.get(loosely(url))
  const named = new Set<Part>()
  for (const written of refs) {
    if (written.length > MAX_ADDRESS) continue
    const url = fullAddress(oneLine(written), base)
    const p = exactly(url) ?? inPage.get(loosely(url))
    if (p) named.add(p)
  }
  const byItsPath = (path: string, url: string): Part | null | undefined => {
    // the page, or the picture, does not say its folder, or says another one: the one of this path, else the only one
    // whose path ends like this one, else the one whose path this one ends like
    const end = byPath.get(path) ?? byEnd.get(path)
    if (end !== undefined) return end
    for (const e of endsOf(path)) if (byPath.has(e)) return byPath.get(e)
    // Of the pictures of the web, which say in full where they are from, only for a page that does not: a page of a
    // site has named another picture, that is not here. And not by a name alone (`logo.png`), which every site has
    if (/^https?:/i.test(url) && !url.startsWith(NOWHERE)) return
    if (path.indexOf('/', 1) > 0) return web.byPath.get(path) ?? web.byEnd.get(path)
  }
  return (written) => {
    if (written.length > MAX_ADDRESS) return
    const ref = oneLine(written)
    const url = fullAddress(ref, base)
    const found = exactly(url)
    if (found || !isLocal(ref)) return found
    const own = inPage.get(loosely(url))
    if (own) return own
    const p = byItsPath(pathOf(ref), url)
    return p && !named.has(p) ? p : undefined
  }
}

/** pictures whose bytes are not looked at. (One that says it is a PNG, JPEG, GIF, BMP or WebP and is not is no picture.) */
const OTHER = /^image\/(?:avif|apng|hei[cf]|jxl|jp2|tiff?|x-tiff|(?:x-|vnd\.microsoft\.)icon|(?:x-)?[ew]m[fz])$/

/**
 * A part as the data: URL of a picture, null when it is none. The type is the one its bytes say, or one that can only be
 * a picture's: it goes where a browser shows a picture and runs nothing in it, not where the page would load a document.
 */
function pictureData(p: Part): string | null {
  if (p.data !== undefined) return p.data
  const bytes = partBytes(p.e)
  const ext = pictureExt(bytes)
  const type = ext
    ? `image/${ext}`
    : p.type === 'image/svg+xml'
      ? isSvg(new TextDecoder().decode(bytes)) && p.type
      : OTHER.test(p.type) && bytes.length > 0 && p.type
  return (p.data = type ? `data:${type};base64,${btoa(binary(bytes))}` : null)
}

/** an address in the page: where it stands (its quotes left out) */
interface Ref {
  from: number
  to: number
  url: string
  /** it stands without quotes */
  bare?: boolean
  /** it is the `src` of this `<img>`: the picture is one of the document */
  img?: LElement
}

/** a `srcset`: the whole attribute, its value, and the `<img>` it is of, or the `<picture>` its `<source>` is in */
interface SourceSet {
  from: number
  to: number
  set: string
  of: LElement
}

const ATTR = /([^\s"'<>/=]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?/g
/** the attributes of an element that name a picture, and can name nothing that runs (not an `<iframe>`, an `<object>`, a link) */
const PICTURE_ATTRS: Record<string, string[]> = { IMG: ['src'], IMAGE: ['src', 'href', 'xlink:href'], INPUT: ['src'], VIDEO: ['poster'], 'V:IMAGEDATA': ['src'], 'V:FILL': ['src'] }
/** a quote, also as it stands in an attribute */
const QUOTE = `(?:["']|&(?:quot|apos|#0*3[49]|#x0*2[27]);)`
const OPENS = new RegExp(`^${QUOTE}`, 'i')
const CLOSES = new RegExp(`${QUOTE}$`, 'i')
/** an address in quotes, up to the quote that opened it */
const QUOTED = new RegExp(`^[ \\t\\r\\n\\f]*(${QUOTE})([^]*?)\\1`, 'i')
/** the `url(…)` of a style, which stands at `at` in the page */
function cssRefs(css: string, at: number, decode: (s: string) => string, out: Ref[]): void {
  const open = /url\(/gi
  while (open.exec(css)) {
    const from = open.lastIndex
    // (in quotes, a `)` is a character like others)
    const quoted = QUOTED.exec(css.slice(from, from + MAX_ADDRESS))
    if (quoted) {
      const start = at + from + quoted[0].length - quoted[2].length - quoted[1].length
      if (quoted[2]) out.push({ from: start, to: start + quoted[2].length, url: decode(quoted[2]) })
      open.lastIndex = from + quoted[0].length
      continue
    }
    const end = css.indexOf(')', from)
    if (end < 0) return
    open.lastIndex = end
    if (end - from > MAX_ADDRESS) continue
    const inner = css.slice(from, end).trimEnd()
    const url = inner.trimStart().replace(OPENS, '')
    const start = at + from + inner.length - url.length
    const bare = url.replace(CLOSES, '')
    if (bare) out.push({ from: start, to: start + bare.length, url: decode(bare) })
  }
}

/** the addresses of pictures in the elements of the page, in order; not those in comments, scripts and the like */
function pictureRefs(html: string, root: LElement): { refs: Ref[]; sets: SourceSet[]; sources: Map<LElement, string>; base?: string } {
  const refs: Ref[] = []
  const sets: SourceSet[] = []
  /** the `src` of each `<img>`, '' for none */
  const sources = new Map<LElement, string>()
  let base: { from: number; url: string } | undefined
  const todo: LElement[] = [root]
  while (todo.length) {
    for (const k of todo.pop()!.childNodes) {
      if (k.nodeType !== 1) continue
      const el = k as LElement
      todo.push(el)
      if (el.css) cssRefs(el.css, el.inner, (s) => s, refs)
      const names = PICTURE_ATTRS[el.tagName] ?? []
      if (el.tagName === 'BASE' && el.getAttribute('href') && !(base && base.from < el.from)) base = { from: el.from, url: el.getAttribute('href')! }
      if (el.tagName === 'IMG') sources.set(el, el.getAttribute('src') ?? '')
      const wanted = [...names, 'background', 'style', ...(el.tagName === 'IMG' || (el.tagName === 'SOURCE' && el.parent!.tagName === 'PICTURE') ? ['srcset'] : [])].filter((a) => el.getAttribute(a))
      if (!wanted.length) continue
      const start = el.from + 1 + el.tagName.length
      for (const m of html.slice(start, el.inner).matchAll(ATTR)) {
        const name = m[1].toLowerCase()
        // (of one given twice the first counts)
        if (!wanted.includes(name)) continue
        wanted.splice(wanted.indexOf(name), 1)
        const value = m[2] ?? m[3] ?? m[4] ?? ''
        const to = start + m.index + m[0].length - (m[4] === undefined ? 1 : 0)
        if (name === 'srcset') {
          sets.push({ from: start + m.index, to: start + m.index + m[0].length, set: decodeEntities(value, true), of: el.tagName === 'IMG' ? el : el.parent! })
        } else if (name === 'style') cssRefs(value, to - value.length, (s) => decodeEntities(s, true), refs)
        else if (value.length <= MAX_ADDRESS || (el.tagName === 'IMG' && !isData(value))) refs.push({ from: to - value.length, to, url: decodeEntities(value, true), ...(m[4] !== undefined ? { bare: true } : {}), ...(el.tagName === 'IMG' && name === 'src' ? { img: el } : {}) })
      }
    }
  }
  return { refs, sets, sources, base: base?.url }
}

/** one picture of a `srcset`: its address, and for which screens it is */
const CANDIDATE = /[\s,]*([^\s,]\S*)([^,]*)/y

function candidates(set: string): { url: string; when: string }[] {
  const out: { url: string; when: string }[] = []
  CANDIDATE.lastIndex = 0
  for (let m = CANDIDATE.exec(set); m; m = CANDIDATE.exec(set)) {
    let end = m[1].length
    while (m[1][end - 1] === ',') end--
    const url = m[1].slice(0, end)
    // (an address that ends in a comma is one without a word about screens)
    if (url !== m[1]) CANDIDATE.lastIndex -= m[2].length
    out.push({ url, when: url === m[1] ? m[2].trim() : '' })
  }
  return out
}

/**
 * Word writes a picture twice: as VML in a comment for itself, `<!--[if gte vml 1]>…<![endif]-->`, and as the `<img>`
 * that all others show, `<![if !vml]>…<![endif]>`, often of another part. The parts of the first kind whose `<img>` is
 * in the page (`written`: where pictures were written, in order).
 */
function shownOtherwise(html: string, written: number[], find: (ref: string) => Part | undefined): Set<Part> {
  const out = new Set<Part>()
  const endif = nextMatch(html, /<!\[endif\]/gi)
  let k = 0
  for (let at = html.indexOf('<!--'); at >= 0; ) {
    const end = html.indexOf('-->', at + 4)
    if (end < 0) break
    if (/^\[if [^\]]*\bvml\b/i.test(html.slice(at + 4, at + 64)) && /^\s*<!\[if !vml\]/i.test(html.slice(end + 3, end + 64))) {
      const close = endif(end)?.index ?? html.length
      while (k < written.length && written[k] < end) k++
      if (k < written.length && written[k] < close) {
        for (const [tag] of html.slice(at + 4, end).matchAll(/<v:(?:imagedata|fill)\b[^<>]*/gi)) {
          const src = /\ssrc\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(tag)
          const p = src && find(decodeEntities(src[1] ?? src[2], true))
          if (p) out.add(p)
        }
      }
    }
    at = html.indexOf('<!--', end + 3)
  }
  return out
}

const isData = (url: string) => /^\s*data:/i.test(url)
/** whether the document can hold the picture (see html.ts and `dataPicture`) */
const isDrawn = (data: string) => /^data:image\/(?:png|jpeg|gif|bmp|webp);/.test(data) && data.length <= MAX_IMG

const PICTURE_NAME = /\.(?:png|jpe?g|gif|bmp|webp|svg|tiff?|[ew]m[fz])$/i

/** what a picture is called in a message: the last of its address */
const nameOf = (p: Part) => fileName(p.at ? fullAddress(p.at, NOWHERE).replace(/^.*\//s, '') : p.cid ?? '').slice(0, 80) || p.type.slice(0, 80)

/** the names for a message: the first ten, and that there are more */
const listed = (parts: Iterable<Part>) => {
  const names = [...new Set(Array.from(parts, nameOf))]
  return names.length > 10 ? `${names.slice(0, 10).join(', ')}…` : names.join(', ')
}

/**
 * The style sheets the page links to and the file has, written into it where their links stand, as a browser applies
 * them. A sheet that is not in the file keeps its link: nothing is fetched.
 */
function withSheets(html: string, parts: Part[], page: Part): string {
  if (!parts.some((p) => p.type === 'text/css')) return html
  const links: { from: number; to: number; href: string; media: string }[] = []
  let base = ''
  const todo: LElement[] = [parseHtml(html, true)]
  while (todo.length) {
    for (const k of todo.pop()!.childNodes) {
      if (k.nodeType !== 1) continue
      const el = k as LElement
      todo.push(el)
      if (el.tagName === 'BASE') base ||= el.getAttribute('href') ?? ''
      const rel = el.tagName === 'LINK' ? (el.getAttribute('rel') ?? '').toLowerCase().split(/\s+/) : []
      const href = el.tagName === 'LINK' ? el.getAttribute('href') : null
      if (href && rel.includes('stylesheet') && !rel.includes('alternate')) links.push({ from: el.from, to: el.inner, href, media: el.getAttribute('media') ?? '' })
    }
  }
  const sheets = parts.filter((p) => p !== page && p.type === 'text/css')
  const find = finder(sheets, baseAt(base, baseAt(page.at, page.within)), links.map((l) => l.href))
  const used = new Set<Part>()
  const out: string[] = []
  let at = 0
  let length = html.length
  for (const l of links.sort((a, b) => a.from - b.from)) {
    const p = find(l.href)
    // (one linked twice is written once)
    if (!p || used.has(p)) continue
    used.add(p)
    const css = decodeCharset(partBytes(p.e), p.charset).replace(/<\/(?=style)/gi, '<\\/')
    if ((length += css.length) > ZIP_LIMITS.string) break
    // (a sheet for print or for a screen of some size is one in a rule of that kind, which hides nothing here)
    const media = l.media.replace(/[^\w\s,():.-]/g, '').trim()
    out.push(html.slice(at, l.from), `<style>${media && media.toLowerCase() !== 'all' ? `@media ${media}{${css}}` : css}</style>`)
    at = l.to
  }
  return out.join('') + html.slice(at)
}

/**
 * The page of an MHTML file, its style sheets and pictures in it (no pictures when `pictures` is false: a workbook takes none); the file's text
 * when it has no page. `encoding`: of a part that does not say its own. `decoded`: the bytes are the UTF-8 of a file
 * read as text, in the encoding it was saved in whole: what stands in them as it is, is in no other one any more.
 * `warn` is told which pictures could not be put in.
 */
export function mhtmlToHtml(bytes: Uint8Array, opts: { pictures?: boolean; encoding?: string; decoded?: boolean; warn?: (text: string) => void } = {}): string {
  if (bytes.length > ZIP_LIMITS.string) throw tooLarge('The file', ZIP_LIMITS.string, 'of text')
  // (an export may begin with an empty line)
  const { parts, page } = readParts(binary(bytes).replace(/^\s+/, ''))
  const asItIs = !page || !/^\s*(?:base64|quoted-printable)\s*$/i.test(header(page.e, 'content-transfer-encoding') ?? '')
  // (one that says UTF-8 and is not is read as what it is)
  const charset = opts.decoded && asItIs ? 'utf-8' : page?.charset ? (/^utf-?8$/i.test(page.charset) ? undefined : page.charset) : opts.decoded ? undefined : opts.encoding
  const own = readText(page ? partBytes(page.e) : bytes, charset && `text/html; charset=${charset}`, undefined, opts.warn, true).text
  if (!page || parts.length < 2) return own
  const html = withSheets(own, parts, page)
  if (opts.pictures === false) return html

  const { refs, sets, sources, base } = pictureRefs(html, parseHtml(html, true))
  const others = parts.filter((p) => p !== page)
  const choices = sets.map((s) => ({ ...s, all: candidates(s.set) }))
  const find = finder(others, baseAt(base ?? '', baseAt(page.at, page.within)), [...refs.map((r) => r.url), ...choices.flatMap((s) => s.all.map((c) => c.url))].filter((url) => !isData(url)))
  const pictureAt = (url: string): Part | undefined => {
    const p = isData(url) ? undefined : find(url)
    return p && pictureData(p) ? p : undefined
  }
  const inPage = new Set<Part>()
  const onlyOnce = new Set<Part>()
  const notDrawn = new Set<Part>()
  let length = html.length
  let again = 0
  /** the picture as it is written in the page; null when there is no room for it */
  const put = (p: Part): string | null => {
    const size = p.data!.length + 2
    if (length + size > ZIP_LIMITS.string || (inPage.has(p) && again + size > PAGE_LIMITS.again)) {
      if (inPage.has(p)) onlyOnce.add(p)
      return null
    }
    if (inPage.has(p)) again += size
    inPage.add(p)
    length += size
    return p.data!
  }
  // what of each `srcset` is in the file, and by the `<img>` or the `<picture>` the first picture of them, one the
  // document can show before others
  const first = new Map<LElement, Part>()
  const alive = new Set<LElement>()
  const kept = choices.map((s) => {
    const here = s.all.map((c) => ({ ...c, part: pictureAt(c.url) })).filter((c) => c.part || isData(c.url))
    if (here.length) alive.add(s.of)
    for (const { part } of here) if (part && (!first.has(s.of) || (!isDrawn(first.get(s.of)!.data!) && isDrawn(part.data!)))) first.set(s.of, part)
    return { ...s, here }
  })
  /** the `<picture>` an `<img>` is in */
  const around = (img: LElement) => (img.parent?.tagName === 'PICTURE' ? img.parent : undefined)
  /** the picture of each `<img>`: its `src`, or where that is not in the file one of its `srcset`, or of its `<picture>`, which a browser shows and the document reads no address of */
  const main = new Map<LElement, Part>()
  /** the `<img>`s with a `src`, and the `<picture>`s they are in */
  const placed = new Set<LElement>()
  for (const [img, src] of sources) {
    const outer = around(img)
    if (src) placed.add(img)
    if (outer && src) placed.add(outer)
    const own = src ? pictureAt(src) : undefined
    const others = [first.get(img), outer && first.get(outer)].filter((p) => p !== undefined)
    const p = own ?? (isData(src) ? undefined : (others.find((o) => isDrawn(o.data!)) ?? others[0]))
    if (p) main.set(img, p)
    // (what an `<img>` has itself is what its `<picture>` has)
    if (outer && (own || isData(src) || alive.has(img))) alive.add(outer)
    if (p || isData(src)) alive.add(img)
  }
  /**
   * The one rule: at any width and scale a browser shows the picture, as large, that it would show with all the files
   * at hand; where that one is not in this file, one that is. So each `srcset` keeps all it has that is in the file,
   * with its words, also where that is the `src` again: a browser takes the first `<source>` that fits, then the
   * `srcset` of the `<img>`, then its `src`, and which `<source>` fits (`media`, `type`) is not known here. Only what is
   * not in the file goes, and only where the `<picture>` or the `<img>` has something that is. Null: it stays as it is.
   * (Two things are not in our hands: past what pictures may take that are used again some go too, and a message says
   * so; and of one `srcset` Chromium takes a denser picture than it needs when that is a data: URL.)
   */
  const setOf = ({ of, here }: (typeof kept)[number]): string | null => {
    if (!alive.has(of)) return null
    const img = of.tagName === 'IMG'
    // (an `<img>` whose `srcset` says no more than its `src`, for any screen: the one is the other)
    if (img && placed.has(of) && here.every((c) => c.part && c.part === main.get(of) && /^(?:1x)?$/i.test(c.when))) return ''
    // (an `<img>` with a `srcset` alone, that has none of it: the one of its `<picture>`, whose `<source>` may be for other screens)
    const spare = img && !here.length ? main.get(of) : undefined
    const list = (spare ? [{ url: '', when: '', part: spare }] : here).flatMap((c) => {
      const data = c.part ? put(c.part) : c.url
      // (with no `src` there is no place for the document's picture)
      if (c.part && data && !placed.has(of)) notDrawn.add(c.part)
      return data ? `${data} ${c.when}`.trim() : []
    })
    return list.length ? `srcset="${list.join(', ').replace(/&/g, '&amp;').replace(/"/g, '&quot;')}"` : ''
  }
  const refOf = (r: Ref): string | null => {
    const p = r.img ? main.get(r.img) : pictureAt(r.url)
    const text = p ? put(p) : null
    if (p && text && r.img && !isDrawn(text)) notDrawn.add(p)
    return text && r.bare ? `"${text}"` : text
  }
  const byPlace = <T extends { from: number }>(all: T[]) => all.sort((a, b) => a.from - b.from)
  // (each `srcset` last: where there is no room for all, the document has its pictures from the others)
  const texts = [...byPlace(refs).map((r) => ({ ...r, text: refOf(r) })), ...byPlace(kept).map((s) => ({ ...s, text: setOf(s) }))]
  const out: string[] = []
  const written: number[] = []
  let at = 0
  for (const { from, to, text } of byPlace(texts)) {
    if (text === null) continue
    written.push(from)
    out.push(html.slice(at, from), text)
    at = to
  }
  out.push(html.slice(at))

  const elsewhere = shownOtherwise(html, written, find)
  // (a program may write one as often as the page names it: any of them is all of them)
  const shown = new Set(Array.from(inPage, (p) => p.url))
  const lost = others.filter((p) => !p.own && !(p.url && shown.has(p.url)) && (p.type.startsWith('image/') || PICTURE_NAME.test(p.at)) && !inPage.has(p) && !elsewhere.has(p))
  if (lost.length) opts.warn?.(`Pictures of this web page that are not shown, and that a save leaves out: ${listed(lost)}`)
  if (notDrawn.size) opts.warn?.(`Pictures of this web page that are not shown, and that a save keeps: ${listed(notDrawn)}`)
  if (onlyOnce.size) opts.warn?.(`Pictures of this web page that are used too often to be shown everywhere, or to be saved everywhere: ${listed(onlyOnce)}`)
  return out.join('')
}
