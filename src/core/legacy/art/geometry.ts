/** MSOSPT shape types and freeforms ([MS-ODRAW]) → DrawingML geometry. */
import { freeform } from './freeform'
import { metroArea } from './metro'
import { coord, type Room, whole } from './path'
import { P, type Props } from './props'

/** MSOSPT shape type → DrawingML preset geometry */
const PRESETS: Record<number, string> = {
  1: 'rect', 2: 'roundRect', 3: 'ellipse', 4: 'diamond', 5: 'triangle', 6: 'rtTriangle', 7: 'parallelogram', 8: 'trapezoid', 9: 'hexagon',
  10: 'octagon', 11: 'plus', 12: 'star5', 13: 'rightArrow', 14: 'rightArrow', 15: 'homePlate', 16: 'cube', 17: 'wedgeRoundRectCallout',
  18: 'star16', 19: 'arc', 20: 'line', 21: 'plaque', 22: 'can', 23: 'donut', 32: 'straightConnector1', 33: 'bentConnector2',
  34: 'bentConnector3', 35: 'bentConnector4', 36: 'bentConnector5', 37: 'curvedConnector2', 38: 'curvedConnector3', 39: 'curvedConnector4',
  40: 'curvedConnector5', 41: 'callout1', 42: 'callout2', 43: 'callout3', 44: 'accentCallout1', 45: 'accentCallout2', 46: 'accentCallout3',
  47: 'borderCallout1', 48: 'borderCallout2', 49: 'borderCallout3', 50: 'accentBorderCallout1', 51: 'accentBorderCallout2',
  52: 'accentBorderCallout3', 53: 'ribbon', 54: 'ribbon2', 55: 'chevron', 56: 'pentagon', 57: 'noSmoking', 58: 'star8', 59: 'star16',
  60: 'star32', 61: 'wedgeRectCallout', 62: 'wedgeRoundRectCallout', 63: 'wedgeEllipseCallout', 64: 'wave', 65: 'foldedCorner',
  66: 'leftArrow', 67: 'downArrow', 68: 'upArrow', 69: 'leftRightArrow', 70: 'upDownArrow', 71: 'irregularSeal1', 72: 'irregularSeal2',
  73: 'lightningBolt', 74: 'heart', 75: 'rect', 76: 'quadArrow', 77: 'leftArrowCallout', 78: 'rightArrowCallout', 79: 'upArrowCallout',
  80: 'downArrowCallout', 81: 'leftRightArrowCallout', 82: 'upDownArrowCallout', 83: 'quadArrowCallout', 84: 'bevel', 85: 'leftBracket',
  86: 'rightBracket', 87: 'leftBrace', 88: 'rightBrace', 89: 'leftUpArrow', 90: 'bentUpArrow', 91: 'bentArrow', 92: 'star24',
  93: 'stripedRightArrow', 94: 'notchedRightArrow', 95: 'blockArc', 96: 'smileyFace', 97: 'verticalScroll', 98: 'horizontalScroll',
  99: 'circularArrow', 100: 'circularArrow', 101: 'uturnArrow', 102: 'curvedRightArrow', 103: 'curvedLeftArrow', 104: 'curvedUpArrow',
  105: 'curvedDownArrow', 106: 'cloudCallout', 107: 'ellipseRibbon', 108: 'ellipseRibbon2', 109: 'flowChartProcess',
  110: 'flowChartDecision', 111: 'flowChartInputOutput', 112: 'flowChartPredefinedProcess', 113: 'flowChartInternalStorage',
  114: 'flowChartDocument', 115: 'flowChartMultidocument', 116: 'flowChartTerminator', 117: 'flowChartPreparation',
  118: 'flowChartManualInput', 119: 'flowChartManualOperation', 120: 'flowChartConnector', 121: 'flowChartPunchedCard',
  122: 'flowChartPunchedTape', 123: 'flowChartSummingJunction', 124: 'flowChartOr', 125: 'flowChartCollate', 126: 'flowChartSort',
  127: 'flowChartExtract', 128: 'flowChartMerge', 129: 'flowChartOfflineStorage', 130: 'flowChartOnlineStorage',
  131: 'flowChartMagneticTape', 132: 'flowChartMagneticDisk', 133: 'flowChartMagneticDrum', 134: 'flowChartDisplay', 135: 'flowChartDelay',
  176: 'flowChartAlternateProcess', 177: 'flowChartOffpageConnector', 178: 'callout1', 179: 'accentCallout1', 180: 'borderCallout1',
  181: 'accentBorderCallout1', 182: 'leftRightUpArrow', 183: 'sun', 184: 'moon', 185: 'bracketPair', 186: 'bracePair', 187: 'star4',
  188: 'doubleWave', 189: 'actionButtonBlank', 190: 'actionButtonHome', 191: 'actionButtonHelp', 192: 'actionButtonInformation',
  193: 'actionButtonForwardNext', 194: 'actionButtonBackPrevious', 195: 'actionButtonEnd', 196: 'actionButtonBeginning',
  197: 'actionButtonReturn', 198: 'actionButtonDocument', 199: 'actionButtonSound', 200: 'actionButtonMovie', 202: 'rect',
}

/** the preset geometry of a shape type (WordArt and unknown types: a rectangle) */
export const presetOf = (spt: number): string => PRESETS[spt] ?? 'rect'

/** shape types drawn as lines (connectors) */
export const isLineType = (spt: number) => spt === 20 || (spt >= 32 && spt <= 40)

/** the adjust values of a binary shape in its own units (21600 across the frame), and the frame they are converted for */
interface Shape {
  /** value `i`, or the shape type's own default where the file has none */
  v(i: number, def: number): number
  w: number
  h: number
}

/** 100000ths of `base` that `units` of the binary shape are along a side `side` long (preset guide values) */
const part = (units: number, side: number, base: number) => ((units / 21600) * side * 100000) / base
/** the frame's shorter side, which most presets measure by */
const short = (s: Shape) => Math.max(1, Math.min(s.w, s.h))
/** a length along the width, and along the height, as a part of the shorter side */
const across = (s: Shape, units: number) => part(units, s.w, short(s))
const down = (s: Shape, units: number) => part(units, s.h, short(s))
/** a length as a part of the side it is measured on: the same whatever the frame */
const of = (units: number) => (units / 21600) * 100000

type Guides = (s: Shape) => number[]

/** a line callout's points, the last of the file's first: DrawingML names each as y then x */
const callout = (defs: number[]): Guides => (s) => {
  const out: number[] = []
  for (let i = defs.length - 2; i >= 0; i -= 2) out.push(of(s.v(i + 1, defs[i + 1])), of(s.v(i, defs[i])))
  return out
}
const speech: Guides = (s) => [of(s.v(0, 1350) - 10800), of(s.v(1, 25920) - 10800)]
/** head length (where the head's base is, along the arrow) and shaft (where its side is, across it) */
const arrow = (from: 'end' | 'start', way: 'across' | 'down', head = from === 'start' ? 5400 : 16200): Guides => (s) => {
  const h = s.v(0, head)
  const length = from === 'start' ? h : 21600 - h
  return [of(21600 - 2 * s.v(1, 5400)), (way === 'across' ? across : down)(s, length)]
}
/** a star: how far in from the edge its inner points are */
const star = (def = 2700): Guides => (s) => [((10800 - s.v(0, def)) / 10800) * 50000]
/** a callout with an arrow: the box's edge, the head's side, the head's base and the shaft's side */
const boxed = (axis: 'left' | 'right' | 'up' | 'down', defs: [number, number, number, number]): Guides => (s) => {
  const [edge, head, base, shaft] = defs.map((d, i) => s.v(i, d))
  const sideways = axis === 'left' || axis === 'right'
  const over = sideways ? down : across
  const along = sideways ? across : down
  // (from the side the arrow points to)
  const near = axis === 'left' || axis === 'up'
  return [2 * over(s, 10800 - shaft), over(s, 10800 - head), along(s, near ? base : 21600 - base), of(near ? 21600 - edge : edge)]
}
/** the same with an arrow at both ends */
const boxed2 = (axis: 'sides' | 'ends'): Guides => (s) => {
  const [edge, head, base, shaft] = [5400, 5500, 2700, 8100].map((d, i) => s.v(i, d))
  const over = axis === 'sides' ? down : across
  const along = axis === 'sides' ? across : down
  return [2 * over(s, 10800 - shaft), over(s, 10800 - head), along(s, base), of(21600 - 2 * edge)]
}
/** one value measured on the side it lies along */
const one = (def: number, side: (s: Shape, units: number) => number, from: 'start' | 'end' = 'start'): Guides => (s) => [side(s, from === 'start' ? s.v(0, def) : 21600 - s.v(0, def))]
/** one value that is a part of the frame's side (a corner cut, a ring's width): of both sides alike */
const plain = (def: number): Guides => (s) => [of(s.v(0, def))]
const curved = (way: 'across' | 'down', base: number, length: (s: Shape, at: number) => number): Guides => (s) => {
  const [head, inner] = [s.v(0, 12960), s.v(1, 19440)]
  const over = way === 'across' ? across : down
  return [over(s, 2 * inner - head - 21600), over(s, 21600 - head), length(s, s.v(2, base))]
}
const braces: Guides = (s) => [down(s, s.v(0, 1800)), of(s.v(1, 10800))]
/** an angle of the file (degrees, 16.16) as DrawingML's 60000ths of a degree in one turn */
const turn = (deg: number) => (((deg % 360) + 360) % 360) * 60000

/**
 * The preset guides (`adj`, `adj1`…) of a shape type, from the binary shape's adjust values ([MS-ODRAW] 2.3.6, in the
 * shape's 21600 × 21600 space; the meaning of each is in the shape type's formulas, which Word also writes into a
 * `v:shapetype`). A file does not store a value that is the default, and the defaults of the two formats differ: the
 * binary one is converted then. A preset that measures both directions by one side, where the binary shape measures
 * each by its own, agrees with it in a square frame.
 */
const GUIDES: Record<number, Guides> = {
  2: plain(3600),
  5: plain(10800),
  7: one(5400, across),
  // (a preset takes all of its adjust values or none: `vf` is the hexagon's own height, as it comes)
  9: (s) => [across(s, s.v(0, 5400)), 115470],
  10: plain(6326),
  11: plain(5400),
  13: arrow('end', 'across'),
  14: arrow('end', 'across'),
  66: arrow('start', 'across'),
  67: arrow('end', 'down'),
  68: arrow('start', 'down'),
  15: one(16200, across, 'end'),
  55: one(16200, across, 'end'),
  16: plain(5400),
  21: plain(3600),
  22: one(5400, down),
  23: plain(5400),
  57: plain(2700),
  84: plain(2700),
  185: plain(3700),
  65: (s) => [of(21600 - s.v(0, 18900))],
  // (the mouth's ends are at 33030 minus the value)
  96: (s) => [of(s.v(0, 17520) - 16515)],
  183: plain(5400),
  184: plain(10800),
  97: plain(2700),
  98: plain(2700),
  18: star(),
  58: star(2538),
  59: star(),
  60: star(),
  92: star(),
  187: star(8100),
  // speech bubbles: where the tail's tip is, from the middle
  61: speech,
  62: (s) => [...speech(s), 16667],
  63: speech,
  106: speech,
  // waves: how deep they are, and how far the ends are shifted
  64: (s) => [of(s.v(0, 2809)), of(s.v(1, 10800) - 10800)],
  188: (s) => [of(s.v(0, 1404)), of(s.v(1, 10800) - 10800)],
  69: (s) => [of(21600 - 2 * s.v(1, 5400)), across(s, s.v(0, 4320))],
  70: (s) => [of(21600 - 2 * s.v(0, 5400)), down(s, s.v(1, 4320))],
  93: (s) => [of(21600 - 2 * s.v(1, 5400)), across(s, 21600 - s.v(0, 16200))],
  94: (s) => [of(21600 - 2 * s.v(1, 5400)), across(s, 21600 - s.v(0, 16200))],
  76: (s) => [2 * of(10800 - s.v(1, 8600)), of(10800 - s.v(0, 6500)), of(s.v(2, 4300))],
  89: (s) => {
    const [head, shaft, length] = [s.v(0, 9340), s.v(1, 18500), s.v(2, 6200)]
    return [of(2 * shaft - head - 21600), of((21600 - head) / 2), of(length)]
  },
  90: (s) => {
    const [head, shaft, length] = [s.v(0, 9340), s.v(1, 18500), s.v(2, 7200)]
    return [across(s, 2 * shaft - head - 21600), across(s, (21600 - head) / 2), down(s, length)]
  },
  77: boxed('left', [7200, 5400, 3600, 8100]),
  78: boxed('right', [14400, 5400, 18000, 8100]),
  79: boxed('up', [7200, 5400, 3600, 8100]),
  80: boxed('down', [14400, 5400, 18000, 8100]),
  81: boxed2('sides'),
  82: boxed2('ends'),
  83: (s) => {
    const [edge, head, base, shaft] = [5400, 8100, 2700, 9400].map((d, i) => s.v(i, d))
    return [2 * of(10800 - shaft), of(10800 - head), of(base), of(21600 - 2 * edge)]
  },
  85: one(1800, down),
  86: one(1800, down),
  87: braces,
  88: braces,
  186: plain(1800),
  // ribbons: the band's depth, and how wide its middle is
  53: (s) => [of(s.v(1, 2700)), of(21600 - 2 * s.v(0, 5400))],
  54: (s) => [of(21600 - s.v(1, 18900)), of(21600 - 2 * s.v(0, 5400))],
  107: (s) => [of(s.v(1, 5400)), of(21600 - 2 * s.v(0, 5400)), of(21600 - s.v(2, 18900))],
  108: (s) => [of(21600 - s.v(1, 16200)), of(21600 - 2 * s.v(0, 5400)), of(s.v(2, 2700))],
  // the upper part of a ring from an angle to its mirror, and the ring's inner radius; the file's angle is one in
  // the square shape, the preset's one in the frame as it is
  95: (s) => {
    const from = s.v(0, 180 * 65536) / 65536
    const seen = (deg: number) => turn((Math.atan2(s.h * Math.sin((deg * Math.PI) / 180), s.w * Math.cos((deg * Math.PI) / 180)) * 180) / Math.PI)
    return [seen(from), seen(180 - from), of(10800 - s.v(1, 5400))]
  },
  // curved arrows: the shaft's thickness, the head's width and its length
  102: curved('down', 14400, (s, at) => across(s, 21600 - at)),
  103: curved('down', 7200, across),
  104: curved('across', 7200, down),
  105: curved('across', 14400, (s, at) => down(s, 21600 - at)),
  // connectors: where each of their middle pieces lies
  34: plain(10800),
  38: plain(10800),
  35: (s) => [of(s.v(0, 10800)), of(s.v(1, 10800))],
  39: (s) => [of(s.v(0, 10800)), of(s.v(1, 10800))],
  36: (s) => [of(s.v(0, 10800)), of(s.v(1, 10800)), of(s.v(2, 10800))],
  40: (s) => [of(s.v(0, 10800)), of(s.v(1, 10800)), of(s.v(2, 10800))],
}
const LINE1 = [-8300, 24500, -1800, 4000]
const LINE2 = [-10000, 24500, -3600, 4000, -1800, 4000]
const LINE3 = [23400, 24500, 25200, 21600, 25200, 4000, 23400, 4000]
for (const spt of [41, 44, 47, 50]) GUIDES[spt] = callout(LINE1)
for (const spt of [178, 179, 180, 181]) GUIDES[spt] = callout([-1800, 24500, -1800, 4000])
for (const spt of [42, 45, 48, 51]) GUIDES[spt] = callout(LINE2)
for (const spt of [43, 46, 49, 52]) GUIDES[spt] = callout(LINE3)

/** the presets whose guides are not called `adj`, or `adj1`, `adj2`… as their number says */
const NAMED = new Map<number, string[]>([
  [9, ['adj', 'vf']],
  [34, ['adj1']],
  [38, ['adj1']],
])

/** Adjust values → DrawingML guide values, for the shape types whose meaning maps; others keep their defaults. */
export function adjustments(spt: number, props: Props, w: number, h: number): string {
  const guides = GUIDES[spt]
  if (!guides) return ''
  // (a corner or an apex as the preset has it by default, unless the file says otherwise)
  if ((spt === 2 || spt === 5) && props.get(P.adjustValue) === undefined) return ''
  const values = guides({ v: (i, def) => (props.get(P.adjustValue + i) ?? def) | 0, w: Math.max(1, w), h: Math.max(1, h) })
  const names = NAMED.get(spt) ?? (values.length === 1 ? ['adj'] : values.map((_, i) => `adj${i + 1}`))
  return values.map((v, i) => `<a:gd name="${names[i]}" fmla="val ${Number.isFinite(v) ? coord(v) : 0}"/>`).join('')
}

/*
 * Where the numbers of the outlines below are from: the file format's own defaults of the adjust values and its
 * formulas, as Word writes them into the v:shapetype of each shape type. The text rectangles (TEXT_AREAS) are worked out
 * here from those outlines. Nothing is taken from another program's source.
 */
/** shape types whose binary outline no preset can have: written out, in the shape's own 21600 × 21600 space */
const OUTLINES: Record<number, (v: (i: number, def: number) => number) => string> = {
  // the trapezoid stands on its short side, the preset's on its long one
  8: (v) => {
    const x = Math.max(0, Math.min(10800, v(0, 5400)))
    return `${move(0, 0)}${line(21600, 0)}${line(21600 - x, 21600)}${line(x, 21600)}<a:close/>`
  },
  // the balloon's body stops above its tail, inside the frame
  17: (v) => {
    const x = Math.max(0, Math.min(21600, v(0, 1400)))
    const corner = (from: number) => arcTo(3590, from, -90)
    return `${move(3590, 0)}${corner(270)}${line(0, 14460)}${corner(180)}${line(x, 21600)}${line(5420, 18050)}${line(18010, 18050)}${corner(90)}${line(21600, 3590)}${corner(0)}<a:close/>`
  },
  // the bent arrow's bend is a quarter of two ellipses, the preset's of circles
  91: (v) => {
    const head = Math.max(0, Math.min(21600, v(0, 15100)))
    const top = Math.max(0, Math.min(6079, v(1, 2900)))
    const bottom = 12158 - top
    const inner = 2 * (6079 - top)
    const bend = (to: [number, number], wR: number, hR: number, from: number, sweep: number) =>
      wR > 0 && hR > 0 ? `<a:arcTo wR="${wR}" hR="${hR}" stAng="${from * 60000}" swAng="${sweep * 60000}"/>` : line(...to)
    return `${move(0, 21600)}${line(0, 12160)}${bend([12427, top], 12427, 12160 - top, 180, 90)}${line(head, top)}${line(head, 0)}${line(21600, 6079)}${line(head, 12158)}${line(head, bottom)}${line(12427, bottom)}${bend([inner, 12160], 12427 - inner, 12160 - bottom, 270, -90)}${line(inner, 21600)}<a:close/>`
  },
  // the circular arrow: two angles and the inner radius, where the preset takes a width and a head of its own
  99: (v) => circularArrow(v),
  100: (v) => circularArrow(v),
  // the three-way arrow's cross bar is in the middle of the frame, the preset's at its foot
  182: (v) => {
    const [head, shaft, ratio] = [v(0, 6500), v(1, 8600), v(2, 6200)]
    const [a, b] = [Math.max(0, Math.min(10800, head)), Math.max(0, Math.min(10800, shaft))]
    const tip = ((21600 - a) * Math.max(0, Math.min(21600, ratio))) / 21600
    const [c, d, t, u] = [21600 - a, 21600 - b, whole(tip), 21600 - whole(tip)]
    const points = [[c, t], [d, t], [d, b], [u, b], [u, a], [21600, 10800], [u, c], [u, d], [t, d], [t, c], [0, 10800], [t, a], [t, b], [b, b], [b, t], [a, t]]
    return `${move(10800, 0)}${points.map(([x, y]) => line(x, y)).join('')}<a:close/>`
  },
}
/**
 * Shape types that measure each direction by its own side where the preset measures both by the shorter one: the preset
 * in a square frame, written out in any other. (Elliptic arcs and brackets of such a kind are a few px off at most and
 * stay presets.)
 */
const STRETCHED: typeof OUTLINES = {
  23: (v) => {
    const t = Math.max(0, Math.min(10800, v(0, 5400)))
    const ring = (r: number, way: 1 | -1) => `${move(10800 + r, 10800)}<a:arcTo wR="${r}" hR="${r}" stAng="0" swAng="${way * 21600000}"/><a:close/>`
    return ring(10800, 1) + (t < 10800 ? ring(10800 - t, -1) : '')
  },
  76: (v) => {
    const [a, b, c] = [v(0, 6500), v(1, 8600), v(2, 4300)]
    const [d, e, f] = [21600 - a, 21600 - b, 21600 - c]
    return polygon([[0, 10800], [c, a], [c, b], [b, b], [b, c], [a, c], [10800, 0], [d, c], [e, c], [e, b], [f, b], [f, a], [21600, 10800], [f, d], [f, e], [e, e], [e, f], [d, f], [10800, 21600], [a, f], [b, f], [b, e], [c, e], [c, d]])
  },
  83: (v) => {
    const [a, b, c, d] = [v(0, 5400), v(1, 8100), v(2, 2700), v(3, 9400)]
    const [e, f, g, h] = [21600 - a, 21600 - b, 21600 - c, 21600 - d]
    return polygon([[a, a], [d, a], [d, c], [b, c], [10800, 0], [f, c], [h, c], [h, a], [e, a], [e, d], [g, d], [g, b], [21600, 10800], [g, f], [g, h], [e, h], [e, e], [h, e], [h, g], [f, g], [10800, 21600], [b, g], [d, g], [d, e], [a, e], [a, h], [c, h], [c, f], [0, 10800], [c, b], [c, d], [a, d]])
  },
  89: (v) => {
    const [a, b, c] = [v(0, 9340), v(1, 18500), v(2, 6200)]
    const mid = a + (21600 - a) / 2
    const far = a + 21600 - b
    return polygon([[0, mid], [c, a], [c, far], [far, far], [far, c], [a, c], [mid, 0], [21600, c], [b, c], [b, b], [c, b], [c, 21600]])
  },
  90: (v) => {
    const [a, b, c] = [v(0, 9340), v(1, 18500), v(2, 7200)]
    const mid = a + (21600 - a) / 2
    const left = a + 21600 - b
    return polygon([[0, left + 21600 - b], [left, left + 21600 - b], [left, c], [a, c], [mid, 0], [21600, c], [b, c], [b, 21600], [0, 21600]])
  },
}
/** left, top, right, bottom of the text of a written-out outline, in its 21600 × 21600 space: the part of it text fits in */
const TEXT_AREAS: Record<number, (v: (i: number, def: number) => number) => number[]> = {
  // (between the slanted sides, at the height where they are closest)
  8: (v) => {
    const x = (Math.max(0, Math.min(10800, v(0, 5400))) * 5) / 6
    return [x, 3600, 21600 - x, 18000]
  },
  // inside the rounded corners, above the tail
  17: () => [1052, 1052, 20548, 16998],
  // the level part of the arrow
  91: (v) => {
    const top = Math.max(0, Math.min(6079, v(1, 2900)))
    return [12427, top, v(0, 15100), 12158 - top]
  },
  // the square inside the circle
  99: () => [3163, 3163, 18437, 18437],
  100: () => [3163, 3163, 18437, 18437],
  23: () => [3163, 3163, 18437, 18437],
  // the bar between the side arrows
  182: (v) => {
    const b = Math.max(0, Math.min(10800, v(1, 8600)))
    const t = ((21600 - Math.max(0, Math.min(10800, v(0, 6500)))) * Math.max(0, Math.min(21600, v(2, 6200)))) / 21600
    return [t, b, 21600 - t, 21600 - b]
  },
  76: (v) => [v(2, 4300), v(1, 8600), 21600 - v(2, 4300), 21600 - v(1, 8600)],
  // the box of a callout
  83: (v) => [v(0, 5400), v(0, 5400), 21600 - v(0, 5400), 21600 - v(0, 5400)],
  89: (v) => [v(2, 6200), v(0, 9340) + 21600 - v(1, 18500), v(1, 18500), v(1, 18500)],
  90: (v) => [0, v(0, 9340) + 2 * (21600 - v(1, 18500)), v(1, 18500), 21600],
}
const polygon = (points: [number, number][]) => `${move(...points[0])}${points.slice(1).map(([x, y]) => line(x, y)).join('')}<a:close/>`
const pt = (x: number, y: number) => `<a:pt x="${whole(x)}" y="${whole(y)}"/>`
const move = (x: number, y: number) => `<a:moveTo>${pt(x, y)}</a:moveTo>`
const line = (x: number, y: number) => `<a:lnTo>${pt(x, y)}</a:lnTo>`
/** an arc of a circle from the current point, angles in degrees, clockwise */
const arcTo = (r: number, from: number, sweep: number) => `<a:arcTo wR="${r}" hR="${r}" stAng="${whole(from * 60000)}" swAng="${whole(sweep * 60000)}"/>`

function circularArrow(v: (i: number, def: number) => number): string {
  const from = (v(0, 180 * 65536) / 65536) % 360
  const to = (v(1, 0) / 65536) % 360
  const r = Math.max(0, Math.min(10800, v(2, 5500)))
  const at = (radius: number, deg: number) => [10800 + radius * Math.cos((deg * Math.PI) / 180), 10800 + radius * Math.sin((deg * Math.PI) / 180)]
  const sweep = (((to - from) % 360) + 360) % 360 || 360
  // the head: its base across the ring at the arc's end, 2700 wider on each side, its point half as far out as the base is long
  const [ox, oy] = at(13500, to)
  const [ix, iy] = at(r - 2700, to)
  const half = Math.hypot(ox - ix, oy - iy) / Math.SQRT2
  const point = ((to + 45) * Math.PI) / 180
  const tip = [ix + half * Math.cos(point), iy + half * Math.sin(point)]
  return `${move(...(at(10800, from) as [number, number]))}${arcTo(10800, from, sweep)}${line(ox, oy)}${line(tip[0], tip[1])}${line(ix, iy)}${line(...(at(r, to) as [number, number]))}${arcTo(r, to, -sweep)}<a:close/>`
}

/**
 * An arc (shape type 19): part of an ellipse from the start to the end angle (clockwise degrees, adjust values 1
 * and 2). Its frame is the box of the arc itself, not of the whole ellipse, so the path is written in that box.
 */
export function arcPath(props: Props, filled: boolean): string {
  const angle = (pid: number, def: number) => {
    const v = props.get(pid)
    const a = v === undefined ? def : (v | 0) / 65536
    return ((a % 360) + 360) % 360
  }
  const st = angle(P.adjustValue, 270)
  const en = angle(P.adjustValue + 1, 0)
  let sweep = (en - st + 360) % 360
  if (sweep < 1e-6) sweep = 360
  const R = 21600
  const at = (deg: number): [number, number] => [R * Math.cos((deg * Math.PI) / 180), R * Math.sin((deg * Math.PI) / 180)]
  const pts = [at(st), at(st + sweep)]
  for (let k = Math.ceil(st / 90) * 90; k < st + sweep; k += 90) pts.push(at(k))
  const minX = Math.min(...pts.map((p) => p[0]))
  const minY = Math.min(...pts.map((p) => p[1]))
  const w = Math.max(1, whole(Math.max(...pts.map((p) => p[0])) - minX))
  const h = Math.max(1, whole(Math.max(...pts.map((p) => p[1])) - minY))
  const pt = (p: [number, number]) => `<a:pt x="${whole(p[0] - minX)}" y="${whole(p[1] - minY)}"/>`
  const arc = `<a:moveTo>${pt(pts[0])}</a:moveTo><a:arcTo wR="${R}" hR="${R}" stAng="${whole(st * 60000)}" swAng="${whole(sweep * 60000)}"/>`
  const line = `<a:path w="${w}" h="${h}" fill="none">${arc}</a:path>`
  const pie = filled ? `<a:path w="${w}" h="${h}" stroke="0">${arc}<a:lnTo>${pt([0, 0])}</a:lnTo><a:close/></a:path>` : ''
  return custGeom(pie + line)
}

/** `area`: the text rectangle in the 21600 × 21600 space; without one, or with one that is empty, the whole frame */
function custGeom(paths: string, area?: number[]): string {
  const [l, t, r, b] = (area ?? []).map((n) => whole(Math.max(0, Math.min(21600, n))))
  const own = l < r && t < b && (l > 0 || t > 0 || r < 21600 || b < 21600)
  // (the numbers of a:rect are lengths of the shape: guides give them as parts of its width and height)
  const gd = own ? ([['il', 'w', l], ['it', 'h', t], ['ir', 'w', r], ['ib', 'h', b]] as const).map(([name, of, n]) => `<a:gd name="${name}" fmla="*/ ${of} ${n} 21600"/>`).join('') : ''
  const rect = own ? 'l="il" t="it" r="ir" b="ib"' : 'l="l" t="t" r="r" b="b"'
  return `<a:custGeom><a:avLst/><a:gdLst>${gd}</a:gdLst><a:ahLst/><a:cxnLst/><a:rect ${rect}/><a:pathLst>${paths}</a:pathLst></a:custGeom>`
}

/**
 * Shape types that are drawn as the vertices they come with, if any: no type, the two that later programs give a shape
 * the format has no type for (a circular arrow without vertices), and those after the last type there is.
 */
const drawnByPath = (spt: number) => spt === 0 || spt === 99 || spt === 100 || spt > 202

/** the geometry of a shape of the frame `w` × `h`: its own path (`room`: what is left for these), an arc, or a preset with its adjust values */
export function geomXml(spt: number, props: Props, w: number, h: number, filled: boolean, room?: Room): string {
  if (spt === 19) return arcPath(props, filled)
  if (drawnByPath(spt) && props.get(P.pVertices) !== undefined) {
    const free = freeform(props, room)
    // (the text stands where that of the preset does that the shape names, else where its path or its type says)
    if (free) return custGeom(free.paths, metroArea(props, w, h) ?? free.area ?? TEXT_AREAS[spt]?.(() => 0))
    spt = 1
  }
  const outline = OUTLINES[spt] ?? (Math.abs(w - h) > 0.02 * Math.min(w, h) ? STRETCHED[spt] : undefined)
  if (outline) {
    const v = (i: number, def: number) => (props.get(P.adjustValue + i) ?? def) | 0
    return custGeom(`<a:path w="21600" h="21600">${outline(v)}</a:path>`, TEXT_AREAS[spt]?.(v))
  }
  return `<a:prstGeom prst="${presetOf(spt)}"><a:avLst>${adjustments(spt, props, w, h)}</a:avLst></a:prstGeom>`
}
