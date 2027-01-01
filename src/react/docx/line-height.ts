/**
 * A line of single spacing is as high as its font says (ascent, descent and line gap), as in the PDF: what a browser
 * makes of `line-height: normal`. Read once per font, as a ratio of the size, so that a multiple of it can be asked for
 * and no rounding adds up line after line (of `normal` itself, a browser rounds ascent and descent to whole px).
 */
import { eaFont, type EaMetrics } from '../../core/docx/east-asian'
import { onArrivals, onFonts } from '../common/fonts'

/** where nothing can be read (no DOM, a document with no body) */
const USUAL = 1.17
const ratios = new Map<string, number>()
/** how far a line of single spacing reaches below its text's baseline, and how far the font's letters do (see `lineDepth`) */
const depths = new Map<string, [line: number, letters: number]>()
let listening = false

/** a font that arrives, or goes, changes what its name stands for */
function listen() {
  if (listening) return
  listening = true
  const again = () => (ratios.clear(), depths.clear())
  document.fonts?.addEventListener('loadingdone', again)
  onFonts(again)
  onArrivals(again)
}

/** an element to read a font from, at 1000 px (of no kind a host's style sheet names) */
function probeOf(font: string, bold?: boolean, italic?: boolean): HTMLElement {
  const probe = document.createElement('de-probe')
  probe.style.cssText = 'display:block;position:absolute;left:-9999px;top:0;visibility:hidden;white-space:pre;margin:0;padding:0;border:0;font-size:1000px;line-height:normal'
  probe.style.fontFamily = font
  if (bold) probe.style.fontWeight = '700'
  if (italic) probe.style.fontStyle = 'italic'
  return probe
}

/** the same of text in an East Asian font (`lineParts`) */
export const eaRatio = ({ asc, desc }: EaMetrics): number => Math.round((asc + desc) * 1000) / 1000

export function lineRatio(font: string, bold?: boolean, italic?: boolean): number {
  // (what Word gives the lines of an East Asian font is by the font's name)
  const ea = eaFont(font)
  if (ea) return eaRatio(ea)
  const key = `${bold ? 1 : 0}${italic ? 1 : 0}${font}`
  let r = ratios.get(key)
  if (r !== undefined) return r
  if (typeof document === 'undefined' || !document.body) return USUAL
  listen()
  const probe = probeOf(font, bold, italic)
  probe.textContent = 'x'
  document.body.append(probe)
  const normal = probe.offsetHeight
  probe.style.lineHeight = '1'
  const one = probe.offsetHeight
  probe.remove()
  if (!normal || !one) return USUAL
  ratios.set(key, (r = Math.round((normal / one) * 1000) / 1000))
  return r
}

/** What a line of that font has below the baseline, as ratios of the size: the line of `lineRatio`, and the letters alone. */
export function lineDepth(font: string, bold?: boolean, italic?: boolean): [line: number, letters: number] {
  const key = `${bold ? 1 : 0}${italic ? 1 : 0}${font}`
  let d = depths.get(key)
  if (d) return d
  if (typeof document === 'undefined' || !document.body) return [0.25, 0.25]
  const ratio = lineRatio(font, bold, italic)
  const probe = probeOf(font, bold, italic)
  probe.style.lineHeight = String(ratio)
  const text = document.createElement('de-probe')
  text.textContent = 'x'
  // (it stands on the baseline)
  const foot = document.createElement('de-probe')
  foot.style.cssText = 'display:inline-block;width:1px;height:0'
  probe.append(text, foot)
  document.body.append(probe)
  const box = probe.getBoundingClientRect()
  const line = (box.bottom - foot.getBoundingClientRect().bottom) / 1000
  const letters = text.getBoundingClientRect().height / 1000
  probe.remove()
  // (what a line has over its letters stands half above and half below them)
  depths.set(key, (d = [line, line - (ratio - letters) / 2]))
  return d
}
