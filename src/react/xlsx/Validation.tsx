/**
 * Data validation in the sheet view: the list of values a cell takes, under the cell (its button, Alt+Down), and the
 * dialog that gives a list to the selected cells.
 */
import { useEffect, useRef, useState, type CSSProperties } from 'react'
import type { CellValidation, ListRule, ListValues } from '../../core/xlsx/types'
import { useStrings } from '../strings'
import { DefaultDialog, useHostUI, type DialogAction } from '../ui'

/**
 * The values of a cell's list. The keyboard stays with the grid (which moves `index` with the arrows and picks with
 * Enter): the card only shows where it is, and takes clicks.
 */
export function ListCard(props: { style: CSSProperties; data?: ListValues; index: number; onPick: (i: number) => void }) {
  const str = useStrings()
  const hi = useRef<HTMLDivElement>(null)
  useEffect(() => {
    // (the value the keys are on is in view)
    hi.current?.scrollIntoView({ block: 'nearest' })
  }, [props.index, props.data])
  const { data } = props
  return (
    <div
      className="de-listcard"
      style={props.style}
      role="listbox"
      aria-label={str.xlsx.listOpen}
      // the card is not the cells under it: a click on it selects none, and the keyboard stays with the grid
      onMouseDown={(e) => {
        e.stopPropagation()
        e.preventDefault()
      }}
      onDoubleClick={(e) => e.stopPropagation()}
      onContextMenu={(e) => e.stopPropagation()}
    >
      {data?.values.map((v, i) => (
        <div key={i} ref={i === props.index ? hi : undefined} role="option" aria-selected={i === props.index} className={'de-listcard-item' + (i === props.index ? ' on' : '')} title={v} onClick={() => props.onPick(i)}>
          {v}
        </div>
      ))}
      {data && !data.values.length && <div className="de-listcard-note">{str.xlsx.listEmpty}</div>}
      {data?.capped && <div className="de-listcard-note">{str.xlsx.listCapped(data.values.length, str.locale)}</div>}
    </div>
  )
}

/**
 * The list the selected cells take: its values typed here, or the cells that hold them; whether another value is
 * refused. `had`: the validation of the first of the cells, to start from (one of another kind is replaced).
 */
export function ValidationDialog(props: { cells: string; had?: CellValidation; onApply: (rule: ListRule | null) => void; onClose: () => void }) {
  const str = useStrings()
  const Dialog = useHostUI().Dialog ?? DefaultDialog
  const list = props.had?.type === 'list' ? props.had : undefined
  const [kind, setKind] = useState<'values' | 'range'>(list?.source !== undefined ? 'range' : 'values')
  const [values, setValues] = useState((list?.values ?? []).join('\n'))
  const [source, setSource] = useState(list?.source ?? '')
  const [strict, setStrict] = useState(list ? !!list.strict : true)
  const field = useRef<HTMLTextAreaElement & HTMLInputElement>(null)
  useEffect(() => {
    field.current?.focus()
  }, [kind])
  const rule = (): ListRule => (kind === 'range' ? { source: source.trim().replace(/^=/, ''), strict } : { values: values.split(/[\n,]/).map((v) => v.trim()).filter((v) => v !== ''), strict })
  const empty = kind === 'range' ? !source.trim() : !values.trim()
  const done = () => {
    if (empty) return
    props.onClose()
    props.onApply(rule())
  }
  const actions: DialogAction[] = [
    ...(props.had
      ? [
          {
            label: str.xlsx.validationRemove,
            extra: true,
            onClick: () => {
              props.onClose()
              props.onApply(null)
            },
          },
        ]
      : []),
    { label: str.common.cancel, onClick: props.onClose },
    { label: str.common.ok, primary: true, submit: true, onClick: done },
  ]
  return (
    <Dialog title={str.xlsx.validationTitle} onClose={props.onClose} onSubmit={done} actions={actions}>
      <div className="de-dialog-label">{str.xlsx.validationCells(props.cells)}</div>
      <div className="de-dv-row" role="radiogroup" aria-label={str.xlsx.validationTitle}>
        <label className="de-dv-opt">
          <input type="radio" name="de-dv-kind" checked={kind === 'values'} onChange={() => setKind('values')} />
          {str.xlsx.validationValues}
        </label>
        <label className="de-dv-opt">
          <input type="radio" name="de-dv-kind" checked={kind === 'range'} onChange={() => setKind('range')} />
          {str.xlsx.validationRange}
        </label>
      </div>
      {kind === 'values' ? (
        <textarea ref={field} rows={4} value={values} aria-label={str.xlsx.validationValues} placeholder={str.xlsx.validationValuesHint} onChange={(e) => setValues(e.target.value)} />
      ) : (
        <input ref={field} value={source} aria-label={str.xlsx.validationRange} placeholder={str.xlsx.validationRangeHint} spellCheck={false} autoComplete="off" onChange={(e) => setSource(e.target.value)} />
      )}
      <label className="de-dv-opt">
        <input type="checkbox" checked={strict} onChange={(e) => setStrict(e.target.checked)} />
        {str.xlsx.validationStrict}
      </label>
      {props.had && !list && <div className="de-dialog-note">{str.xlsx.validationOther}</div>}
    </Dialog>
  )
}
