/**
 * Text measured by the platform, for text no font file serves on a page the platform itself paints: a browser draws
 * it in an installed font, and a canvas tells how wide it is in that font. There is no file, so such a page is no
 * PDF of the library's own.
 */

export interface PlatformText {
  text: string
  /** a CSS font-family list */
  font: string
  /** px */
  size: number
  weight: 400 | 700
  italic: boolean
}

export interface PlatformMeasure {
  /** where each cluster starts in the text (UTF-16), ascending */
  clusters: number[]
  /** how far each cluster moves the pen, in the unit of `size` */
  advances: number[]
  ascent: number
  descent: number
}

/** May answer later (a measurer on another thread): the layout awaits it. */
export type PlatformMeasurer = (t: PlatformText) => PlatformMeasure | Promise<PlatformMeasure>

/** what a 2D canvas context is used for here */
export interface MeasuringContext {
  font: string
  fontKerning?: string
  measureText(text: string): { width: number; fontBoundingBoxAscent?: number; fontBoundingBoxDescent?: number }
}

/** clusters measured as one piece, at most: a piece's prefixes are measured, so its cost grows with its square */
const MAX_PIECE = 32
/** pieces remembered (a sheet repeats the same words thousands of times) */
const MAX_CACHED = 20_000

function context(): MeasuringContext | undefined {
  try {
    if (typeof OffscreenCanvas !== 'undefined') return (new OffscreenCanvas(1, 1).getContext('2d') as MeasuringContext | null) ?? undefined
    if (typeof document !== 'undefined') return (document.createElement('canvas').getContext('2d') as MeasuringContext | null) ?? undefined
  } catch {
    // no canvas here
  }
  return undefined
}

type Segmenter = new (locale?: string, options?: { granularity: 'grapheme' }) => { segment(text: string): Iterable<{ segment: string; index: number }> }

/** where the clusters of `text` start: graphemes, else code points with their combining marks */
function clusterStarts(text: string): number[] {
  const S = (Intl as unknown as { Segmenter?: Segmenter }).Segmenter
  if (S) return Array.from(new S(undefined, { granularity: 'grapheme' }).segment(text), (s) => s.index)
  return Array.from(text.matchAll(/\P{M}\p{M}*|\p{M}+/gu), (m) => m.index)
}

/** a measurer on a canvas; undefined where there is none (a server): text no file serves is then set in Helvetica */
export function canvasMeasurer(ctx: MeasuringContext | undefined = context()): PlatformMeasurer | undefined {
  if (!ctx) return undefined
  const pieces = new Map<string, number[]>()
  const lines = new Map<string, { ascent: number; descent: number }>()
  const remember = <T>(map: Map<string, T>, key: string, value: T) => {
    if (map.size >= MAX_CACHED) map.delete(map.keys().next().value!)
    map.set(key, value)
    return value
  }
  return ({ text, font, size, weight, italic }) => {
    const css = `${italic ? 'italic ' : ''}${weight} ${size}px ${font}`
    const use = () => {
      // (a list the canvas cannot read leaves its font as it was: not the one measured before)
      ctx.font = `${size}px sans-serif`
      ctx.font = css
      ctx.fontKerning = 'normal'
    }
    let line = lines.get(css)
    if (!line) {
      use()
      const m = ctx.measureText('x')
      // (the line metrics of Arial, as the built-in Helvetica is given, where the canvas tells none)
      line = remember(lines, css, { ascent: m.fontBoundingBoxAscent ?? 0.905 * size, descent: m.fontBoundingBoxDescent ?? 0.212 * size })
    }
    const clusters = clusterStarts(text)
    const advances: number[] = []
    for (let i = 0; i < clusters.length; ) {
      // a piece: a word (kerning inside it is kept), or one white space
      const space = (k: number) => /^\s/.test(text[clusters[k]])
      let j = i + 1
      if (!space(i)) while (j < clusters.length && j - i < MAX_PIECE && !space(j)) j++
      const from = clusters[i]
      const piece = text.slice(from, clusters[j] ?? text.length)
      const key = `${css}\n${piece}`
      let widths = pieces.get(key)
      if (!widths || widths.length !== j - i) {
        use()
        let before = 0
        widths = []
        for (let k = i; k < j; k++) {
          const at = ctx.measureText(piece.slice(0, (clusters[k + 1] ?? text.length) - from)).width
          widths.push(at - before)
          before = at
        }
        remember(pieces, key, widths)
      }
      for (const w of widths) advances.push(w)
      i = j
    }
    return { clusters, advances, ...line }
  }
}
