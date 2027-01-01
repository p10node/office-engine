import { dict, own } from './dict'
import { kid, kids, num, type XEl } from './xml'
import type { Theme } from './theme'

export type RGB = [number, number, number]

// ---- colors given to CSS -----------------------------------------------------
//
// A color read from a file, sent by a collaboration peer or pasted is text someone else chose. Given to CSS as it
// is, "fff url(https://example.com/x.png)" makes a valid `background` and the browser requests the address: whoever
// made the file learns who opened it, and when. So a color is checked where it is read (`fileHex`) and again where
// it is given to a property that can load something (`cssColor`, `cssPaint`).

const HEX_COLOR = /^#(?:[0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})$/i
const FN_COLOR = /^(?:rgb|hsl)a?\([-+.,%/\s0-9]{1,80}\)$/i
const NAMED_COLOR = /^[a-z]{3,30}$/i

/**
 * `v` when it is a color and nothing more: hex digits, rgb() / hsl() of numbers, or a color name. Anything else
 * (another function, a second value, a quote) is undefined.
 */
export function cssColor(v: unknown): string | undefined {
  if (typeof v !== 'string' || v.length > 100) return undefined
  const s = v.trim()
  return HEX_COLOR.test(s) || FN_COLOR.test(s) || NAMED_COLOR.test(s) ? s : undefined
}

const G_NUM = '-?\\d+(?:\\.\\d+)?(?:e[-+]?\\d+)?'
const G_COLOR = '(?:#[0-9a-f]{3,8}|rgba?\\([-.,\\s0-9]{1,60}\\))'
const GRADIENT = new RegExp(`^(?:linear-gradient\\(${G_NUM}deg|radial-gradient\\(circle(?: at ${G_NUM}% ${G_NUM}%)?)(?:,\\s*${G_COLOR}(?:\\s+${G_NUM}%)?){1,400}\\)$`, 'i')

/** `v` when it is a color, or a gradient the way the engine writes one (an angle, or `circle` and where its centre is, then color stops). */
export function cssPaint(v: unknown): string | undefined {
  const c = cssColor(v)
  if (c !== undefined || typeof v !== 'string' || v.length > 20000) return c
  const s = v.trim()
  return GRADIENT.test(s) ? s : undefined
}

/**
 * The color a file gives as hex digits ("FF0000", SpreadsheetML's "FFFF0000" with its alpha first, or "F00"), as
 * `#rrggbb`; undefined for anything that is not exactly that.
 */
export function fileHex(v: string | undefined): string | undefined {
  if (typeof v !== 'string') return undefined
  if (/^[0-9a-f]{6}$/i.test(v)) return '#' + v.toLowerCase()
  if (/^[0-9a-f]{8}$/i.test(v)) return '#' + v.slice(2).toLowerCase()
  if (/^[0-9a-f]{3}$/i.test(v)) return '#' + v.toLowerCase().replace(/./g, '$&$&')
  return undefined
}

/**
 * A color an edit asks for (`#rrggbb` or `#rgb`, from the color picker, a peer or a host application) as the six
 * upper-case digits an Office file stores; undefined for anything else, which is then not written: the text would
 * become part of the file's XML and of what everyone who opens it is shown.
 */
export function officeHex(color: string | null | undefined): string | undefined {
  const digits = typeof color === 'string' ? color.replace(/^#/, '') : ''
  const hex = digits.length === 8 ? undefined : fileHex(digits)
  return hex?.slice(1).toUpperCase()
}

export function hexToRgb(hex: string): RGB {
  const h = hex.replace('#', '')
  const v = h.length === 8 ? h.slice(2) : h.padStart(6, '0').slice(0, 6)
  return [parseInt(v.slice(0, 2), 16) || 0, parseInt(v.slice(2, 4), 16) || 0, parseInt(v.slice(4, 6), 16) || 0]
}

export function rgbToHex([r, g, b]: RGB): string {
  const c = (x: number) => Math.max(0, Math.min(255, Math.round(x))).toString(16).padStart(2, '0')
  return '#' + c(r) + c(g) + c(b)
}

export function rgbToHsl([r, g, b]: RGB): [number, number, number] {
  r /= 255
  g /= 255
  b /= 255
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const l = (max + min) / 2
  if (max === min) return [0, 0, l]
  const d = max - min
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
  let h = 0
  if (max === r) h = (g - b) / d + (g < b ? 6 : 0)
  else if (max === g) h = (b - r) / d + 2
  else h = (r - g) / d + 4
  return [h / 6, s, l]
}

export function hslToRgb([h, s, l]: [number, number, number]): RGB {
  if (s === 0) return [l * 255, l * 255, l * 255]
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s
  const p = 2 * l - q
  const f = (t: number) => {
    if (t < 0) t += 1
    if (t > 1) t -= 1
    if (t < 1 / 6) return p + (q - p) * 6 * t
    if (t < 1 / 2) return q
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6
    return p
  }
  return [f(h + 1 / 3) * 255, f(h) * 255, f(h - 1 / 3) * 255]
}

const clamp01 = (x: number) => Math.max(0, Math.min(1, x))

/** an sRGB channel (0-255) as linear light (0-1), and back */
const toLinear = (v: number) => {
  const c = v / 255
  return c <= 0.04045 ? c / 12.92 : Math.pow((c + 0.055) / 1.055, 2.4)
}
const toSrgb = (c: number) => (c <= 0.0031308 ? c * 12.92 : 1.055 * Math.pow(c, 1 / 2.4) - 0.055) * 255

/** the channels of a color cut to what can be shown */
const cut = (rgb: RGB): RGB => rgb.map((c) => (c > 0 ? Math.min(255, c) : 0)) as RGB

/**
 * DrawingML's `tint` (towards white) and `shade` (towards black), of which `v` is what stays of the color. Office mixes
 * them in linear light: 4F81BD shaded to half is 385D8A. (SpreadsheetML's `tint` and Word's are other rules.)
 */
export const tintRgb = (rgb: RGB, v: number): RGB => cut(rgb.map((c) => toSrgb(toLinear(c) * v + (1 - v))) as RGB)
export const shadeRgb = (rgb: RGB, v: number): RGB => cut(rgb.map((c) => toSrgb(toLinear(c) * v)) as RGB)

/** the weights of red, green and blue in a gray */
export const LUMA = [0.2126, 0.7152, 0.0722] as const

export const WHITE_INK = '#ffffff'
export const BLACK_INK = '#000000'

/**
 * The color of a document's automatic text over `fill` (#rrggbb): white on a dark one, else black; undefined without
 * a fill (what is behind that one counts). Word does not say where dark ends: the weights and the limit are those
 * ONLYOFFICE found by trying (greys up to #3c3c3c are dark, the blue and the red of Office's themes are not).
 */
export function autoInk(fill: string | undefined): string | undefined {
  const m = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(fill ?? '')
  if (!m) return undefined
  const [r, g, b] = [m[1], m[2], m[3]].map((x) => parseInt(x, 16))
  return 0.5 * r + g + 0.195 * b < 103 ? WHITE_INK : BLACK_INK
}

/**
 * The fill of a run its automatic color goes by: its shading, or a light highlight over it. A dark highlight does not
 * turn the text white (black text is blacked out with one).
 */
export const runFill = (s: { hl?: string; shd?: string }): string | undefined => (autoInk(s.hl) === BLACK_INK ? s.hl : s.shd)

/** Excel/Word style tint (-1..1) applied in HSL luminance. */
export function applyTint(hex: string, tint: number): string {
  if (!tint) return hex
  const hsl = rgbToHsl(hexToRgb(hex))
  hsl[2] = tint < 0 ? hsl[2] * (1 + tint) : hsl[2] * (1 - tint) + tint
  return rgbToHex(hslToRgb(hsl))
}

/** the named colors of CSS, which DrawingML's preset colors are (by their name, see `presetColor`) */
const CSS_NAMED: Record<string, string> = (() => {
  const t = (
  'aliceblue f0f8ff antiquewhite faebd7 aqua 00ffff aquamarine 7fffd4 azure f0ffff beige f5f5dc bisque ffe4c4 ' +
  'black 000000 blanchedalmond ffebcd blue 0000ff blueviolet 8a2be2 brown a52a2a burlywood deb887 cadetblue 5f9ea0 ' +
  'chartreuse 7fff00 chocolate d2691e coral ff7f50 cornflowerblue 6495ed cornsilk fff8dc crimson dc143c cyan 00ffff ' +
  'darkblue 00008b darkcyan 008b8b darkgoldenrod b8860b darkgray a9a9a9 darkgreen 006400 darkgrey a9a9a9 ' +
  'darkkhaki bdb76b darkmagenta 8b008b darkolivegreen 556b2f darkorange ff8c00 darkorchid 9932cc darkred 8b0000 ' +
  'darksalmon e9967a darkseagreen 8fbc8f darkslateblue 483d8b darkslategray 2f4f4f darkslategrey 2f4f4f ' +
  'darkturquoise 00ced1 darkviolet 9400d3 deeppink ff1493 deepskyblue 00bfff dimgray 696969 dimgrey 696969 ' +
  'dodgerblue 1e90ff firebrick b22222 floralwhite fffaf0 forestgreen 228b22 fuchsia ff00ff gainsboro dcdcdc ' +
  'ghostwhite f8f8ff gold ffd700 goldenrod daa520 gray 808080 green 008000 greenyellow adff2f grey 808080 ' +
  'honeydew f0fff0 hotpink ff69b4 indianred cd5c5c indigo 4b0082 ivory fffff0 khaki f0e68c lavender e6e6fa ' +
  'lavenderblush fff0f5 lawngreen 7cfc00 lemonchiffon fffacd lightblue add8e6 lightcoral f08080 lightcyan e0ffff ' +
  'lightgoldenrodyellow fafad2 lightgray d3d3d3 lightgreen 90ee90 lightgrey d3d3d3 lightpink ffb6c1 ' +
  'lightsalmon ffa07a lightseagreen 20b2aa lightskyblue 87cefa lightslategray 778899 lightslategrey 778899 ' +
  'lightsteelblue b0c4de lightyellow ffffe0 lime 00ff00 limegreen 32cd32 linen faf0e6 magenta ff00ff maroon 800000 ' +
  'mediumaquamarine 66cdaa mediumblue 0000cd mediumorchid ba55d3 mediumpurple 9370db mediumseagreen 3cb371 ' +
  'mediumslateblue 7b68ee mediumspringgreen 00fa9a mediumturquoise 48d1cc mediumvioletred c71585 ' +
  'midnightblue 191970 mintcream f5fffa mistyrose ffe4e1 moccasin ffe4b5 navajowhite ffdead navy 000080 ' +
  'oldlace fdf5e6 olive 808000 olivedrab 6b8e23 orange ffa500 orangered ff4500 orchid da70d6 palegoldenrod eee8aa ' +
  'palegreen 98fb98 paleturquoise afeeee palevioletred db7093 papayawhip ffefd5 peachpuff ffdab9 peru cd853f ' +
  'pink ffc0cb plum dda0dd powderblue b0e0e6 purple 800080 rebeccapurple 663399 red ff0000 rosybrown bc8f8f royalblue 4169e1 ' +
  'saddlebrown 8b4513 salmon fa8072 sandybrown f4a460 seagreen 2e8b57 seashell fff5ee sienna a0522d silver c0c0c0 ' +
  'skyblue 87ceeb slateblue 6a5acd slategray 708090 slategrey 708090 snow fffafa springgreen 00ff7f ' +
  'steelblue 4682b4 tan d2b48c teal 008080 thistle d8bfd8 tomato ff6347 turquoise 40e0d0 violet ee82ee wheat f5deb3 ' +
  'white ffffff whitesmoke f5f5f5 yellow ffff00 yellowgreen 9acd32 '
  ).split(' ')
  const out: Record<string, string> = dict({})
  for (let i = 0; i + 1 < t.length; i += 2) out[t[i]] = '#' + t[i + 1]
  return out
})()

/** the color a name of CSS stands for (`yellow`), as '#rrggbb'; undefined when it is none */
export const namedColor = (name: string): string | undefined => CSS_NAMED[name.trim().toLowerCase()]

/**
 * A preset color (`a:prstClr`): a color of CSS by its name, with `dk`, `lt` and `med` for dark, light and medium
 * (`dkBlue`, `ltCoral`, `medAquamarine`) or with these in full, as other programs write them (`mediumAquamarine`). One
 * unknown is black, as before: there were 23 and `dkBlue` was black.
 */
function presetColor(val: string | undefined): string {
  const name = (val ?? '').replace(/^dk/, 'dark').replace(/^lt/, 'light').replace(/^med(?!ium)/, 'medium').toLowerCase()
  return CSS_NAMED[name] ?? '#000000'
}

export interface ColorCtx {
  theme?: Theme
  /** pptx clrMap: bg1→lt1 … */
  clrMap?: Record<string, string>
  /** Placeholder color for style matrix references. */
  phClr?: string
}

const DEFAULT_MAP: Record<string, string> = dict({ bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' })

export const COLOR_TAGS = new Set(['srgbClr', 'schemeClr', 'sysClr', 'prstClr', 'scrgbClr', 'hslClr'])

/** a percentage of DrawingML as a part of 1: in thousandths of a percent, or with its sign ("50%", as a strict file has it) */
export const fraction = (v: string | undefined): number | undefined => {
  const signed = v?.endsWith('%')
  const n = num(signed ? v!.slice(0, -1) : v)
  return n === undefined ? undefined : n / (signed ? 100 : 100000)
}

/** the same the other way: `part` of 1 as a file writes it, `strict`: one in the strict form of Open XML (see `isStrict`) */
export const percentage = (part: number, strict: boolean): string => (strict ? `${+(part * 100).toFixed(3)}%` : String(Math.round(part * 100000)))

/** Resolves a DrawingML color element (srgbClr, schemeClr, …) to a CSS color. */
export function drawingColor(el: XEl, ctx: ColorCtx): string | undefined {
  let hex: string | undefined
  switch (el.n) {
    case 'srgbClr':
      hex = el.a.val === undefined ? '#000000' : fileHex(el.a.val)
      break
    case 'sysClr':
      hex = fileHex(el.a.lastClr) ?? (el.a.val === 'window' ? '#ffffff' : '#000000')
      break
    case 'prstClr':
      hex = presetColor(el.a.val)
      break
    case 'scrgbClr': {
      // (the percentages are of linear light: half of it is BCBCBC)
      const part = (v: string | undefined) => toSrgb(fraction(v) ?? 0)
      return applyMods([part(el.a.r), part(el.a.g), part(el.a.b)], 1, el)
    }
    case 'hslClr':
      return applyMods(cut(hslToRgb([(num(el.a.hue) ?? 0) / 21600000, fraction(el.a.sat) ?? 0, fraction(el.a.lum) ?? 0])), 1, el)
    case 'schemeClr': {
      const v = el.a.val
      if (v === 'phClr') hex = ctx.phClr
      else {
        const mapped = own(ctx.clrMap, v) ?? DEFAULT_MAP[v] ?? v
        hex = own(ctx.theme?.colors, mapped) ?? own(ctx.theme?.colors, v)
      }
      break
    }
  }
  // a theme or placeholder color comes from elsewhere: it is a color too, or it is not used
  if (!hex || cssColor(hex) === undefined) return undefined
  if (!el.c.length) return hex
  // (a placeholder color that is see-through, as `applyMods` writes one)
  const clear = /^rgba\((\d+),(\d+),(\d+),([\d.]+)\)$/.exec(hex)
  return clear ? applyMods([+clear[1], +clear[2], +clear[3]], +clear[4], el) : applyMods(hexToRgb(hex), 1, el)
}

/**
 * The changes a color element holds (`a:tint`, `a:hueMod`, `a:redOff`…), made one after the other in the order of the
 * file. Hue, saturation and luminance are those of HSL; the red, green and blue of a color are in linear light, as
 * its tint, its shade and its inverse are. What a change makes of the color is cut to what can be shown before the
 * next one, and nothing else is: a saturation of 200 % is worked with as such.
 */
function applyMods(rgb: RGB, alpha: number, el: XEl): string {
  const CHANNELS: Record<string, number> = dict({ red: 0, green: 1, blue: 2 })
  for (const m of el.c) {
    const v = fraction(m.a.val) ?? 0
    // (an angle: sixty-thousandths of a degree, as parts of a turn)
    const turn = (num(m.a.val) ?? 0) / 21600000
    const hsl = (change: (x: [number, number, number]) => void) => {
      const from = cut(rgb)
      const x = rgbToHsl(from)
      // (white made darker is a gray, not the color that comes of the last digits of its numbers)
      const gray = Math.max(...from) - Math.min(...from) < 1e-3
      if (gray) x[1] = 0
      change(x)
      // Two ways of Office, measured in PowerPoint: a gray has no hue, which is -1 there, and given a saturation it
      // takes the color that comes of that (808080 with 30 % more is A65A00: SmartArt turns a gray accent this way);
      // and red, once it was changed, is at 360°, not at 0°, so that a part of its hue is another color.
      const hue = gray ? -1 : x[0] - Math.floor(x[0]) || 1 - 1e-9
      rgb = hslToRgb([hue, x[1], x[2]])
    }
    switch (m.n) {
      case 'alpha':
        alpha = v
        continue
      case 'alphaMod':
        alpha *= v
        continue
      case 'alphaOff':
        alpha += v
        continue
      case 'hue':
        hsl((x) => (x[0] = turn))
        break
      case 'hueMod':
        hsl((x) => (x[0] *= v))
        break
      case 'hueOff':
        hsl((x) => (x[0] += turn))
        break
      case 'comp':
        hsl((x) => (x[0] += 0.5))
        break
      case 'sat':
        hsl((x) => (x[1] = v))
        break
      case 'satMod':
        hsl((x) => (x[1] *= v))
        break
      case 'satOff':
        hsl((x) => (x[1] += v))
        break
      case 'lum':
        hsl((x) => (x[2] = v))
        break
      case 'lumMod':
        hsl((x) => (x[2] *= v))
        break
      case 'lumOff':
        hsl((x) => (x[2] += v))
        break
      case 'tint':
        rgb = tintRgb(rgb, v)
        break
      case 'shade':
        rgb = shadeRgb(rgb, v)
        break
      case 'inv':
        rgb = rgb.map((c) => toSrgb(1 - toLinear(c))) as RGB
        break
      case 'gray': {
        const [r, g, b] = cut(rgb)
        const y = r * LUMA[0] + g * LUMA[1] + b * LUMA[2]
        rgb = [y, y, y]
        break
      }
      case 'gamma':
        rgb = rgb.map((c) => toSrgb(c / 255)) as RGB
        break
      case 'invGamma':
        rgb = rgb.map((c) => toLinear(c) * 255) as RGB
        break
      default: {
        // red, greenMod, blueOff…
        const [, name, how] = /^(red|green|blue)(Mod|Off)?$/.exec(m.n) ?? []
        if (!name) break
        const i = CHANNELS[name]
        const was = toLinear(rgb[i])
        rgb[i] = toSrgb(how === 'Mod' ? was * v : how === 'Off' ? was + v : v)
      }
    }
    rgb = cut(rgb)
  }
  const out = rgbToHex(rgb)
  alpha = clamp01(alpha)
  if (alpha >= 1) return out
  const [r, g, b] = hexToRgb(out)
  return `rgba(${r},${g},${b},${+alpha.toFixed(3)})`
}

/** First color child of a fill-ish element (solidFill, fgClr, …). */
export function colorOf(parent: XEl | undefined, ctx: ColorCtx): string | undefined {
  if (!parent) return undefined
  for (const c of parent.c) if (COLOR_TAGS.has(c.n)) return drawingColor(c, ctx)
  return undefined
}

// SpreadsheetML legacy indexed palette
export const INDEXED = (
  '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF ' +
  '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 ' +
  '9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF ' +
  '00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 ' +
  '003366 339966 003300 333300 993300 993366 333399 333333'
)
  .split(' ')
  .map((h) => '#' + h)

const XL_THEME_ORDER = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']

/** SpreadsheetML <color rgb|theme|indexed tint>. */
export function sheetColor(el: XEl | undefined, theme: Theme | undefined, indexed: string[] = INDEXED): string | undefined {
  if (!el || el.a.auto === '1' || el.a.auto === 'true') return undefined
  let hex: string | undefined
  if (el.a.rgb) {
    hex = fileHex(el.a.rgb)
  } else if (el.a.theme !== undefined) {
    hex = own(theme?.colors, XL_THEME_ORDER[Number(el.a.theme)])
  } else if (el.a.indexed !== undefined) {
    const i = Number(el.a.indexed)
    if (i === 64 || i === 65) return undefined
    hex = indexed[i]
  }
  if (!hex || cssColor(hex) === undefined) return undefined
  const tint = num(el.a.tint) ?? 0
  return tint ? applyTint(hex, tint) : hex.toLowerCase()
}

export function customIndexed(stylesRoot: XEl | undefined): string[] {
  const list = kids(kid(kid(stylesRoot, 'colors'), 'indexedColors'), 'rgbColor')
  if (!list.length) return INDEXED
  // a color that is not hex digits keeps the palette's own at that index
  return list.map((c, i) => fileHex(c.a.rgb) ?? INDEXED[i] ?? '#000000')
}
