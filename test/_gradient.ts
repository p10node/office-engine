import type { Fill, Gradient } from '../src/core/pptx/types'

const pc = (v: number) => `${+(v * 100).toFixed(3)}%`

/** what a gradient of the model says, in the words of CSS (the angle too: 0deg is up), to compare whole */
export function said(of: Fill | Gradient | undefined): string {
  const g = of && 't' in of ? (of.t === 'grad' ? of.grad : undefined) : of
  if (!g) return JSON.stringify(of)
  const list = g.stops.map((s) => `${s.c} ${pc(s.at)}`).join(', ')
  if (!g.path) return `linear-gradient(${+(((g.ang ?? 0) + 90) % 360).toFixed(4)}deg, ${list})`
  const [l, t, r, b] = g.path.to
  const at = [(l + 1 - r) / 2, (t + 1 - b) / 2]
  return `radial-gradient(circle${at.every((v) => v === 0.5) ? '' : ` at ${at.map(pc).join(' ')}`}, ${list})${g.path.kind === 'rect' ? ` rect ${g.path.to.join(' ')}` : ''}${g.path.tile ? ` tile ${g.path.tile.join(' ')}` : ''}`
}
