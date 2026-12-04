import { useEffect, useMemo, useRef, useState, type CSSProperties } from 'react'
import type { FilterValues } from '../../core/xlsx/types'
import { useDismiss } from '../edit/Toolbar'
import { useStrings } from '../strings'

/** the width of the list of a filter column */
export const FILTER_CARD_W = 260

/** the values the list draws at once: past it, the search narrows it */
const SHOWN_MAX = 500

/**
 * The list of a filter column, under its header cell (as in Excel and Google Sheets): the values the column shows,
 * each with a check, all of them at once, a search that narrows the list. OK filters by the values checked: with a
 * search, by the checked ones among those found.
 */
export function FilterCard(props: {
  style: CSSProperties
  /** undefined while the values are read */
  data?: FilterValues
  /** the values whose rows are shown; null: every value (the column's criterion is cleared) */
  onApply: (shown: string[] | null) => void
  onClose: () => void
}) {
  const t = useStrings()
  const { data } = props
  const ref = useRef<HTMLDivElement>(null)
  const search = useRef<HTMLInputElement>(null)
  const [q, setQ] = useState('')
  const [off, setOff] = useState<Set<string>>(new Set())
  const [touched, setTouched] = useState(false)
  const capture = useDismiss(ref, true, props.onClose)
  useEffect(() => {
    if (!data) return
    // (letter case apart, as the filter compares)
    const shown = data.shown && new Set(data.shown.map((v) => v.toLowerCase()))
    setOff(new Set(shown ? data.values.filter((v) => !shown.has(v.toLowerCase())) : []))
    search.current?.focus()
  }, [data])
  const label = (v: string) => v || t.xlsx.filterBlanks
  const found = useMemo(() => {
    const all = data?.values ?? []
    const needle = q.trim().toLowerCase()
    return needle ? all.filter((v) => label(v).toLowerCase().includes(needle)) : all
  }, [data, q]) // eslint-disable-line react-hooks/exhaustive-deps
  const on = found.filter((v) => !off.has(v))
  const set = (vals: string[], checked: boolean) => {
    setTouched(true)
    setOff((p) => {
      const n = new Set(p)
      for (const v of vals) if (checked) n.delete(v)
      else n.add(v)
      return n
    })
  }
  const apply = () => {
    if (!data || !on.length) return
    // (a criterion of another kind left as it is: nothing was chosen to replace it)
    if (data.other && !touched && !q.trim()) return props.onClose()
    props.onApply(on.length === data.values.length ? null : on)
  }
  const all = useRef<HTMLInputElement>(null)
  useEffect(() => {
    if (all.current) all.current.indeterminate = on.length > 0 && on.length < found.length
  })
  return (
    <div
      ref={ref}
      className="de-filtercard"
      style={props.style}
      role="dialog"
      aria-label={t.xlsx.filter}
      onMouseDownCapture={capture}
      // the card is not the cells under it: a click on it selects none, what is typed, copied or pasted in it is its own
      onMouseDown={(e) => e.stopPropagation()}
      onDoubleClick={(e) => e.stopPropagation()}
      onContextMenu={(e) => e.stopPropagation()}
      onCopy={(e) => e.stopPropagation()}
      onCut={(e) => e.stopPropagation()}
      onPaste={(e) => e.stopPropagation()}
      onKeyDown={(e) => {
        e.stopPropagation()
        if (e.key === 'Escape') {
          e.preventDefault()
          props.onClose()
        } else if (e.key === 'Enter' && (e.target as HTMLElement).tagName !== 'BUTTON') {
          e.preventDefault()
          apply()
        } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
          // the arrows go through the search and the checks, as Tab does
          const els = [...(ref.current?.querySelectorAll<HTMLElement>('input') ?? [])]
          const i = els.indexOf(e.target as HTMLElement)
          const to = els[i + (e.key === 'ArrowDown' ? 1 : -1)]
          if (i >= 0 && to) {
            e.preventDefault()
            to.focus()
          }
        } else if (e.key === 'Tab') {
          // the keyboard stays in the card while it is open
          const els = [...(ref.current?.querySelectorAll<HTMLElement>('input, button:not(:disabled)') ?? [])]
          const [first, last] = [els[0], els[els.length - 1]]
          if (e.shiftKey && e.target === first) (e.preventDefault(), last?.focus())
          else if (!e.shiftKey && e.target === last) (e.preventDefault(), first?.focus())
        }
      }}
    >
      <input ref={search} className="de-filtercard-search" type="search" value={q} placeholder={t.xlsx.filterSearch} aria-label={t.xlsx.filterSearch} onChange={(e) => setQ(e.target.value)} />
      <div className="de-filtercard-list" role="group" aria-busy={!data}>
        {data && found.length > 0 && (
          <label className="de-filtercard-item">
            <input ref={all} type="checkbox" checked={on.length === found.length} onChange={(e) => set(found, e.target.checked)} />
            <span>{t.xlsx.filterSelectAll}</span>
          </label>
        )}
        {found.slice(0, SHOWN_MAX).map((v) => (
          <label key={v} className="de-filtercard-item" title={label(v)}>
            <input type="checkbox" checked={!off.has(v)} onChange={(e) => set([v], e.target.checked)} />
            <span>{label(v)}</span>
          </label>
        ))}
        {data && !found.length && <div className="de-filtercard-note">{t.xlsx.filterNoMatch}</div>}
        {found.length > SHOWN_MAX && <div className="de-filtercard-note">{t.xlsx.filterMore(found.length - SHOWN_MAX, t.locale)}</div>}
        {data?.capped && <div className="de-filtercard-note">{t.xlsx.filterCapped(data.values.length, t.locale)}</div>}
      </div>
      {data?.other && <div className="de-filtercard-note">{t.xlsx.filterOther}</div>}
      <div className="de-filtercard-btns">
        <button type="button" className="de-btn" onClick={props.onClose}>
          {t.common.cancel}
        </button>
        <button type="button" className="de-btn de-btn-primary" disabled={!data || !on.length} onClick={apply}>
          {t.common.ok}
        </button>
      </div>
    </div>
  )
}
