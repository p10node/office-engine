/**
 * What conditional formats draw of a cell (`core/xlsx/condfmt.ts` evaluates them): the looks of the rows of a block,
 * the format of a cell under them, and its data bar and icon.
 */
import type { CSSProperties, ReactNode } from 'react'
import { ICON_SETS } from '../../core/xlsx/cond-icons'
import { parseBorder } from '../../core/xlsx/borders'
import type { CellCss, CondLook, CondRun, RowOut } from '../../core/xlsx/types'
import { langOf, type Strings } from '../strings'

/** an icon is this large where its cell has the room, and takes this much of its width */
export const ICON = 16
export const ICON_ROOM = ICON + 2

export type Looks = Map<number, CondRun[]>

export function looksOf(rows: RowOut[]): Looks | undefined {
  let out: Looks | undefined
  for (const r of rows) if (r.cf) (out ??= new Map()).set(r.r, r.cf)
  return out
}

/** the look of column `c` among the runs of a row, which are in column order */
export function lookAt(runs: CondRun[] | undefined, c: number): CondLook | undefined {
  if (!runs) return undefined
  let lo = 0
  let hi = runs.length - 1
  while (lo <= hi) {
    const mid = (lo + hi) >> 1
    if (c < runs[mid][0]) hi = mid - 1
    else if (c > runs[mid][1]) lo = mid + 1
    else return runs[mid][2]
  }
  return undefined
}

export const hasBorders = (looks: Looks | undefined) =>
  !!looks && [...looks.values()].some((runs) => runs.some(([, , l]) => !!l.css && Object.keys(l.css).some((k) => k.startsWith('border') && !!parseBorder(l.css![k]))))

const merged = new WeakMap<CellCss, WeakMap<CellCss, CellCss>>()
const NONE: CellCss = {}

/** the format of a place: its own with what the conditional formats say over it */
export function lookCss(css: CellCss | undefined, look: CondLook | undefined): CellCss | undefined {
  if (!look?.css) return css
  const own = css ?? NONE
  let by = merged.get(look.css)
  if (!by) merged.set(look.css, (by = new WeakMap()))
  let out = by.get(own)
  if (!out) {
    by.set(own, (out = { ...own, ...look.css }))
    // (a color given here is no longer the automatic one, `ownColor`, also where it is black)
    if (look.css.color !== undefined) delete out.autoColor
    // (a diagonal line is a background image, which a `background` set after it would take away)
    if (look.css.background !== undefined && own.backgroundImage !== undefined) {
      delete out.backgroundImage
      out.backgroundImage = own.backgroundImage
    }
  }
  return out
}

/** the bar and the icon of a cell `h` px high, to be put before its text */
export function condDecor(look: CondLook, h: number, align: string | undefined, valign: string | undefined, t: Strings): ReactNode[] {
  const out: ReactNode[] = []
  const bar = look.bar
  if (bar) {
    const paint = bar.fade ? `linear-gradient(to ${bar.fade}, ${bar.color}, ${bar.color}1f)` : bar.color
    out.push(
      <div key="bar" className="de-cf-bars" aria-hidden>
        {bar.to > bar.from && (
          <div
            className="de-cf-bar"
            style={{ left: `${bar.from * 100}%`, width: `${(bar.to - bar.from) * 100}%`, background: paint, ...(bar.border ? { border: `1px solid ${bar.border}` } : {}) }}
          />
        )}
        {bar.axis !== undefined && <div className="de-cf-axis" style={{ left: `${bar.axis * 100}%`, borderColor: bar.axisColor }} />}
      </div>,
    )
  }
  if (look.icon) {
    const size = Math.max(6, Math.min(ICON, h - 2))
    const label = t.xlsx.iconLevel(look.icon.level, look.icon.of)
    // (with its value hidden an icon goes where the cell aligns)
    const style: CSSProperties = {
      width: size,
      height: size,
      ...(look.hide && align === 'center' ? { left: `calc(50% - ${size / 2}px)` } : look.hide && align === 'right' ? { right: 2 } : { left: 2 }),
      ...(valign === 'flex-start' ? { top: 1 } : valign === 'center' ? { top: `calc(50% - ${size / 2}px)` } : { bottom: 1 }),
    }
    out.push(
      <svg key="icon" className="de-cf-icon" lang={langOf(t)} viewBox="0 0 16 16" style={style} role="img" aria-label={label}>
        <title>{label}</title>
        {ICON_SETS[look.icon.set]?.[look.icon.i]?.map((x, i) => <path key={i} d={x.d} fill={x.fill} stroke={x.stroke} strokeWidth={x.stroke ? 0.8 : undefined} />)}
      </svg>,
    )
  }
  return out
}
