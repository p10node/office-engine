/**
 * The marks a person switches on and off on text (bold, italic, underline, strikethrough, super- and subscript), and what
 * the styles of a document say of them. Switched off where no style has it, a mark leaves nothing on the text: "not bold"
 * would go along to the next line and win over the style chosen there (#1330).
 */
import type { RunSet, RunStyle } from './types'

const MARKS = ['b', 'i', 'u', 'strike', 'va'] as const

const has: Record<(typeof MARKS)[number], (s: RunStyle) => boolean> = {
  // (the bold of complex scripts is a property of its own, which goes with the other)
  b: (s) => !!s.b || !!s.bCs,
  i: (s) => !!s.i || !!s.iCs,
  u: (s) => !!s.u && s.u !== 'none',
  strike: (s) => !!s.strike,
  va: (s) => !!s.va,
}

/** the marks text of the look `s` has, their names with a space between */
export const marksOn = (s: RunStyle): string => MARKS.filter((k) => has[k](s)).join(' ')

/** those `s` says something of, on or off */
export const marksSaid = (s: RunStyle): string => MARKS.filter((k) => s[k] !== undefined || (k === 'b' && s.bCs !== undefined) || (k === 'i' && s.iCs !== undefined)).join(' ')

/**
 * What the look `s` of a style says of the marks: those it has, with a "+" the property of italics it has without the other
 * one, and with a "-" the properties it says "off" of.
 */
export const marksStyled = (s: RunStyle): string =>
  [marksOn(s), !s.i === !s.iCs ? '' : s.i ? '+i' : '+iCs', ...(['b', 'bCs', 'i', 'iCs', 'u', 'strike'] as const).filter((k) => s[k] === false || (k === 'u' && s.u === 'none')).map((k) => `-${k}`)].filter(Boolean).join(' ')

/** whether a style that says `styled` (`marksStyled`) has its text in italics, `cs`: one marked as of a complex script */
export function slantedBy(styled: string, cs: boolean): boolean {
  const said = styled.split(' ')
  return said.includes('i') && !said.includes(cs ? '+i' : '+iCs')
}

/** `d` with the marks it takes off not written as "off" but taken off the text itself, but for those the styles have (`styled`) */
export function unsaid(d: RunSet, styled: string): RunSet {
  const kept = styled.split(' ')
  const off = MARKS.filter((k) => (d[k] === false || (k === 'u' && d.u === 'none') || (k === 'va' && d.va === 'baseline')) && !kept.includes(k))
  return off.length ? { ...d, ...Object.fromEntries(off.map((k) => [k, null])) } : d
}

/**
 * The look `s` beside what is written for it, `d` made `less` by `unsaid`: of a mark that leaves nothing on the text it has
 * what the paragraph's style says (`styled`, see `marksStyled`), "off" or nothing, as the file gives it to every other copy.
 */
export function unseen(s: Partial<RunStyle>, d: RunSet, less: RunSet, styled = ''): Partial<RunStyle> {
  const gone = d === less ? [] : MARKS.filter((k) => less[k] === null && d[k] !== null)
  if (!gone.length) return s
  const off = styled.split(' ')
  const keys = gone.flatMap((k) => (k === 'b' || k === 'i' ? [k, `${k}Cs`] : [k]))
  return { ...s, ...Object.fromEntries(keys.map((k) => [k, off.includes(`-${k}`) ? (k === 'u' ? 'none' : false) : undefined])) }
}
