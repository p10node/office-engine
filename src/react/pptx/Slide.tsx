import { memo, useId, type CSSProperties, type MouseEvent as ReactMouseEvent, type ReactNode } from 'react'
import { cssColor, cssPaint } from '../../core/color'
import type { Box, ClickAction, Fill, Shadow, SlideEl, SlideModel, Stroke, TCell, TextBody, TRun } from '../../core/pptx/types'
import { openHref } from '../../core/url'
import type { DocumentClient } from '../../core/worker/client'
import { chartUrl } from '../common/chart'
import { useMediaUrl } from '../common/hooks'
import { useStrings } from '../strings'
import { geomFillPath, geomPath, LINE_GEOMS } from '../../core/pptx/geometry'

function boxStyle(b: Box): CSSProperties {
  const t: string[] = []
  if (b.rot) t.push(`rotate(${b.rot}deg)`)
  return { left: b.x, top: b.y, width: b.w, height: b.h, transform: t.length ? t.join(' ') : undefined }
}

/**
 * A fill as CSS. `background` loads what a url() in it names, so a color or gradient of the model (read from the
 * file, or sent by a peer) is only used when it is exactly that: see `cssColor`.
 */
function useFillCss(client: DocumentClient, fill: Fill | undefined, enabled: boolean): CSSProperties | undefined {
  const url = useMediaUrl(client, fill?.t === 'img' ? fill.target : undefined, enabled)
  if (!fill) return undefined
  switch (fill.t) {
    case 'solid': {
      const c = cssColor(fill.c)
      return c ? { background: c } : undefined
    }
    case 'grad': {
      const css = cssPaint(fill.css)
      return css ? { background: css } : undefined
    }
    case 'img':
      return url && url !== 'unsupported'
        ? { backgroundImage: `url("${url}")`, backgroundSize: fill.tile ? 'auto' : '100% 100%', backgroundRepeat: fill.tile ? 'repeat' : 'no-repeat' }
        : undefined
    default:
      return undefined
  }
}

function runStyle(r: TRun): CSSProperties {
  const s: CSSProperties = { fontSize: `${r.baseline ? r.sz * 0.65 : r.sz}pt` }
  if (r.b) s.fontWeight = 700
  if (r.i) s.fontStyle = 'italic'
  const deco = [r.u ? 'underline' : '', r.strike ? 'line-through' : ''].filter(Boolean).join(' ')
  if (deco) s.textDecoration = deco
  if (r.color) s.color = cssColor(r.color)
  if (r.font) s.fontFamily = r.font
  if (r.baseline) s.verticalAlign = r.baseline > 0 ? 'super' : 'sub'
  if (r.caps) s.textTransform = 'uppercase'
  if (r.hl) s.background = cssColor(r.hl)
  return s
}

/** what a slide show reads off the element clicked; an address only as `openHref` lets it through */
function actionData({ href, jump, show }: ClickAction) {
  const url = openHref(href)
  if (show === undefined && jump === undefined && !url) return undefined
  return { 'data-act': '', 'data-show': show, 'data-jump': show === undefined ? jump : undefined, 'data-href': url }
}

export interface TextEdit {
  /** contentEditable root callback */
  root: (el: HTMLDivElement | null) => void
}

export function TextView({ text, flow, edit }: { text: TextBody; flow?: boolean; edit?: TextEdit }) {
  const str = useStrings()
  const [l, t, r, b] = text.ins
  const style: CSSProperties = {
    ...(flow ? { position: 'relative', inset: 'auto', minHeight: '100%' } : {}),
    padding: `${t}px ${r}px ${b}px ${l}px`,
    justifyContent: text.anchor === 'ctr' ? 'center' : text.anchor === 'b' ? 'flex-end' : 'flex-start',
  }
  if (text.vert) style.writingMode = text.vert === 'vert270' ? 'sideways-lr' : 'vertical-rl'
  // columns filled one after the other, as PowerPoint fills them. CSS columns are no flex box: they are in a block of
  // their own, no taller than the text box, which the box anchors as a whole (as the PDF does)
  const cols = text.cols && text.cols.n > 1 ? text.cols : undefined
  // (vertical text with columns is as it was, a block at the top: its columns run the other way, and "no taller than
  // the box" is not what bounds them)
  const anchored = !!cols && !text.vert
  if (cols && !anchored) Object.assign(style, { display: 'block', columnCount: cols.n, columnGap: cols.spc, columnFill: 'auto' })
  const colsStyle: CSSProperties | undefined = anchored ? { columnCount: cols!.n, columnGap: cols!.spc, columnFill: 'auto', maxHeight: '100%', ...(edit ? { outline: 'none' } : {}) } : undefined
  if (text.empty && !edit) return <div className="de-txt" style={style} data-placeholder={str.pptx.placeholder} />
  const box = text.wrap ? 'de-txt' : 'de-txt de-nowrap'
  const body = (
    <div
      ref={edit?.root}
      className={anchored ? undefined : box + (edit ? ' de-txt-edit' : '')}
      style={anchored ? colsStyle : style}
      data-placeholder={str.pptx.placeholder}
      contentEditable={edit ? true : undefined}
      suppressContentEditableWarning
      spellCheck={edit ? false : undefined}
    >
      {text.paras.map((p, i) => {
        const ps: CSSProperties = {
          textAlign: p.algn,
          paddingLeft: p.marL || undefined,
          textIndent: p.indent || undefined,
          paddingTop: p.spcBef || undefined,
          paddingBottom: p.spcAft || undefined,
          lineHeight: p.lnPx ? `${p.lnPx}px` : p.lnPct ? +(p.lnPct * 1.2).toFixed(3) : 1.2,
        }
        if (!p.runs.length || p.runs.every((x) => !x.text && !x.br)) ps.fontSize = `${p.endSz}pt`
        const hang = p.indent < 0 ? -p.indent : 0
        let o = 0
        const nodes: ReactNode[] = p.runs.map((r, k) => {
          const at = o
          o += r.fld ? 1 : r.br ? 1 : r.text.length
          if (edit) {
            if (r.fld)
              return (
                <span key={k} data-o={at} data-obj="" contentEditable={false} style={runStyle(r)}>
                  {r.text}
                </span>
              )
            return (
              <span key={k} data-o={at} style={runStyle(r)}>
                {r.br ? '\n' : r.text}
              </span>
            )
          }
          const href = openHref(r.href)
          return r.br ? (
            <br key={k} />
          ) : href ? (
            <a key={k} href={href} target="_blank" rel="noreferrer noopener" style={{ color: 'inherit' }}>
              <span style={runStyle(r)}>{r.text}</span>
            </a>
          ) : (
            // (a target that is not followed stays readable, as the address of a cell's link does)
            <span key={k} style={runStyle(r)} title={r.href} {...actionData({ jump: r.jump, show: r.show })}>
              {r.text}
            </span>
          )
        })
        const empty = o === 0
        return (
          <div key={i} style={ps} data-pa={edit ? String(i) : undefined}>
            {p.bullet && !empty && (
              <span
                className="de-bul"
                contentEditable={edit ? false : undefined}
                style={{ minWidth: hang || undefined, paddingRight: hang ? undefined : '0.4em', fontSize: `${p.bullet.sz}pt`, color: cssColor(p.bullet.color), fontFamily: p.bullet.font }}
              >
                {p.bullet.text}
              </span>
            )}
            {nodes}
            {empty &&
              (edit ? (
                <span data-o={0} data-empty="">
                  {'\u200B'}
                </span>
              ) : (
                '\u200B'
              ))}
          </div>
        )
      })}
    </div>
  )
  if (!anchored) return body
  // (the box being edited is the whole text box, as one without columns: its outline, and a click on the part of it
  // the text does not reach, which keeps the text being edited and puts the caret at the end of the text it is nearer)
  const onBlank = (e: ReactMouseEvent<HTMLDivElement>) => {
    const inner = e.currentTarget.firstElementChild as HTMLElement | null
    if (e.target !== e.currentTarget || !inner) return
    e.preventDefault()
    e.stopPropagation()
    const range = document.createRange()
    range.selectNodeContents(inner)
    range.collapse(e.clientY < inner.getBoundingClientRect().top)
    const sel = window.getSelection()
    sel?.removeAllRanges()
    sel?.addRange(range)
    inner.focus({ preventScroll: true })
  }
  return (
    <div className={box + (edit ? ' de-txt-edit' : '')} style={style} onMouseDown={edit ? onBlank : undefined}>
      {body}
    </div>
  )
}

const END_SIZE = { sm: 2, med: 3, lg: 5 }

/** a line end as PowerPoint draws it: its kind, 2, 3 or 5 times the line's width (at least 2 pt's) across and along */
function Marker({ id, s, end }: { id: string; s: Stroke; end: 'head' | 'tail' }) {
  const kind = end === 'head' ? s.head : s.tail
  const base = Math.max(s.w, 8 / 3) / Math.max(s.w, 0.01)
  const mw = base * END_SIZE[(end === 'head' ? s.headLen : s.tailLen) ?? 'med']
  const mh = base * END_SIZE[(end === 'head' ? s.headW : s.tailW) ?? 'med']
  const color = cssColor(s.c)
  const centred = kind === 'diamond' || kind === 'oval'
  return (
    <marker id={id} viewBox="0 0 10 10" refX={centred ? 5 : 10} refY="5" markerWidth={mw} markerHeight={mh} orient="auto-start-reverse" preserveAspectRatio="none" overflow="visible">
      {kind === 'oval' ? (
        <ellipse cx="5" cy="5" rx="5" ry="5" fill={color} />
      ) : kind === 'arrow' ? (
        <path d="M0 0 L10 5 L0 10" fill="none" stroke={color} strokeWidth={10 / mw} />
      ) : (
        <path d={kind === 'stealth' ? 'M0 0 L10 5 L0 10 L4 5 Z' : kind === 'diamond' ? 'M0 5 L5 0 L10 5 L5 10 Z' : 'M0 0 L10 5 L0 10 Z'} fill={color} />
      )}
    </marker>
  )
}

/** an outer shadow as CSS: of what the element draws (its transparent pixels cast none), turned with it */
function shadowCss(sh: Shadow | undefined): CSSProperties {
  const c = sh && cssColor(sh.c)
  return c ? { filter: `drop-shadow(${+sh.dx.toFixed(2)}px ${+sh.dy.toFixed(2)}px ${+(sh.blur / 2).toFixed(2)}px ${c})` } : {}
}

/** a color with no transparency (`rgba()`, `#rrggbbaa` and `transparent` are not) */
const opaque = (c: string | undefined) => !!c && (/^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i.test(c) || /^rgb\(\s*[\d.]+%?(?:\s*,\s*|\s+)[\d.]+%?(?:\s*,\s*|\s+)[\d.]+%?\s*\)$/i.test(c) || (/^[a-z]+$/i.test(c) && c.toLowerCase() !== 'transparent'))

/**
 * What a shadowed shape casts, drawn with no filter where the shape is a plain box: a rectangle, rounded rectangle or
 * ellipse with an opaque fill (and, if any, an opaque solid line, which the shadow takes in as spread) has its own
 * outline for the shadow's, and `box-shadow` draws that without the layer of its own a filter makes (the page paints
 * every filtered element apart: slow on a slide of hundreds). Other shapes keep `shadowCss`.
 */
function boxShadow(el: Extract<SlideEl, { t: 'shape' }>): CSSProperties | undefined {
  const { shadow: sh, stroke: s, fill, box } = el
  const c = sh && cssColor(sh.c)
  if (!sh || !c || el.path || fill?.t !== 'solid' || fill.patt || !opaque(cssColor(fill.c))) return undefined
  if (s && (s.dash || !(s.w > 0) || !opaque(cssColor(s.c)))) return undefined
  const ss = Math.min(box.w, box.h)
  const r =
    el.geom === 'rect' || el.geom === 'flowChartProcess'
      ? 0
      : el.geom === 'ellipse'
        ? '50%'
        : el.geom === 'roundRect'
          ? Math.min(ss * ((el.adj?.adj ?? 16667) / 100000), box.w / 2, box.h / 2)
          : undefined
  if (r === undefined) return undefined
  const f = (n: number) => +n.toFixed(2)
  // (a filter's blur is a standard deviation, a box-shadow's twice that)
  return { borderRadius: r, boxShadow: `${f(sh.dx)}px ${f(sh.dy)}px ${f(sh.blur)}px ${f((s?.w ?? 0) / 2)}px ${c}` }
}

export interface SlideEditing {
  sid: number
  /** [row, column]: the text is a cell's of table `sid` */
  cell?: [number, number]
  text: TextBody
  edit: TextEdit
}

function ShapeView({ el, client, live, editing }: { el: Extract<SlideEl, { t: 'shape' }>; client: DocumentClient; live: boolean; editing?: SlideEditing }) {
  const id = useId().replace(/:/g, '')
  const { box } = el
  const isLine = LINE_GEOMS.has(el.geom)
  const fillCss = useFillCss(client, el.fill, live)
  const d = el.path ?? geomPath(el.geom, box.w, box.h, el.adj)
  // (an open preset whose area is not its outline closed: an arc fills its pie)
  const fillD = el.path ? null : geomFillPath(el.geom, box.w, box.h, el.adj)
  const flipped = box.flipH || box.flipV
  const flip = flipped ? `translate(${box.flipH ? box.w : 0} ${box.flipV ? box.h : 0}) scale(${box.flipH ? -1 : 1} ${box.flipV ? -1 : 1})` : undefined
  const isRect = !isLine && !el.path && (el.geom === 'rect' || el.geom === 'flowChartProcess')
  // an SVG fill / stroke can name a url() too
  const solid = !isLine && el.fill?.t === 'solid' ? cssColor(el.fill.c) : undefined
  const css = !isLine && fillCss && el.fill?.t !== 'solid' ? fillCss : undefined
  const s = el.stroke
  const w = Math.max(box.w, 1)
  const h = Math.max(box.h, 1)
  const boxed = !isLine ? boxShadow(el) : undefined
  return (
    <div className="de-el" style={{ ...boxStyle(box), ...(boxed ? {} : shadowCss(el.shadow)) }} data-sid={el.sid !== undefined && el.text ? el.sid : undefined} data-top={el.top} data-unseen={el.unseen || undefined}>
      {boxed && <div className="de-shadow" style={{ position: 'absolute', inset: 0, pointerEvents: 'none', ...boxed }} />}
      {isRect && !s && (solid || css) ? (
        <div style={{ position: 'absolute', inset: 0, ...(css ?? { background: solid }) }} />
      ) : (
        <>
          {css && (
            <div
              style={{
                position: 'absolute',
                inset: 0,
                ...css,
                // quoted into the value: path data and nothing that could end the quote
                clipPath: isRect || !/^[\sA-Za-z0-9.,+-]*$/.test(fillD ?? d) ? undefined : `path("${fillD ?? d}")`,
                transform: flipped ? `scale(${box.flipH ? -1 : 1}, ${box.flipV ? -1 : 1})` : undefined,
              }}
            />
          )}
          {(solid || s) && (
            <svg width={w} height={h} viewBox={`0 0 ${w} ${h}`} style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible' }}>
              {s && (s.head || s.tail) && (
                <defs>
                  {s.head && <Marker id={`h${id}`} s={s} end="head" />}
                  {s.tail && <Marker id={`t${id}`} s={s} end="tail" />}
                </defs>
              )}
              {fillD && solid && <path d={fillD} transform={flip} fill={solid} fillRule="evenodd" stroke="none" />}
              <path
                d={d}
                transform={flip}
                fill={fillD ? 'none' : (solid ?? 'none')}
                fillRule="evenodd"
                stroke={cssColor(s?.c) ?? 'none'}
                strokeWidth={s?.w}
                strokeDasharray={s?.dash}
                strokeLinejoin="round"
                markerStart={s?.head ? `url(#h${id})` : undefined}
                markerEnd={s?.tail ? `url(#t${id})` : undefined}
              />
            </svg>
          )}
        </>
      )}
      {editing && !editing.cell && editing.sid === el.sid ? <TextView text={editing.text} edit={editing.edit} /> : el.text && <TextView text={el.text} />}
    </div>
  )
}

/** a chart drawn from its model at its frame's size; its placeholder box where it cannot be drawn */
function ChartView({ el }: { el: Extract<SlideEl, { t: 'chart' }> }) {
  const str = useStrings()
  const url = chartUrl(el.model, el.box.w, el.box.h)
  return (
    <div className="de-el" style={{ ...boxStyle(el.box), ...(url ? {} : { display: 'flex' }) }} data-top={el.top}>
      {url ? <img src={url} alt={str.xlsx.drawings.chart} style={{ position: 'absolute', left: 0, top: 0, width: '100%', height: '100%' }} draggable={false} /> : <div className="de-ph" style={{ width: '100%', height: '100%' }}>{str.xlsx.drawings.chart}</div>}
    </div>
  )
}

function PicView({ el, client, live }: { el: Extract<SlideEl, { t: 'pic' }>; client: DocumentClient; live: boolean }) {
  const url = useMediaUrl(client, el.target, live)
  const str = useStrings()
  const { box } = el
  const style: CSSProperties = { ...boxStyle(box), overflow: 'hidden', ...shadowCss(el.shadow) }
  const top = el.top
  if (el.geom === 'ellipse') style.borderRadius = '50%'
  else if (el.geom === 'roundRect') style.borderRadius = Math.min(box.w, box.h) * 0.1667
  if (el.stroke) style.outline = `${el.stroke.w}px solid ${cssColor(el.stroke.c) ?? 'transparent'}`
  let img: CSSProperties = { position: 'absolute', left: 0, top: 0, width: '100%', height: '100%' }
  const flip = box.flipH || box.flipV ? `scale(${box.flipH ? -1 : 1}, ${box.flipV ? -1 : 1})` : undefined
  if (el.crop) {
    const [l, t, r, b] = el.crop
    const sw = box.w / Math.max(0.01, 1 - l - r)
    const sh = box.h / Math.max(0.01, 1 - t - b)
    // the cropped part is flipped in the frame: about the frame's centre, not the whole picture's
    img = { position: 'absolute', left: -l * sw, top: -t * sh, width: sw, height: sh, ...(flip ? { transformOrigin: `${l * sw + box.w / 2}px ${t * sh + box.h / 2}px` } : {}) }
  }
  if (flip) img.transform = flip
  return (
    <div className="de-el" style={style} data-top={top}>
      {url && url !== 'unsupported' ? (
        <img src={url} alt="" style={img} draggable={false} />
      ) : url === 'unsupported' ? (
        <div className="de-ph" style={{ width: '100%', height: '100%' }}>
          {str.pptx.imageOf(el.target?.split('.').pop()?.toUpperCase() ?? '')}
        </div>
      ) : null}
      {el.video && <div className="de-ph" style={{ position: 'absolute', right: 8, bottom: 8, padding: '2px 6px', border: 0, background: 'var(--de-tip-bg, rgba(0,0,0,.6))', color: 'var(--de-tip-ink, #fff)' }}>▶ {str.pptx.media}</div>}
    </div>
  )
}

const strokeCss = (s: Stroke | undefined) => (s ? `${Math.max(1, s.w)}px solid ${cssColor(s.c) ?? 'transparent'}` : undefined)

function CellView({ cell, client, live, h, sid, at, editing }: { cell: TCell; client: DocumentClient; live: boolean; h: number; sid?: number; at: [number, number]; editing?: SlideEditing }) {
  const fill = useFillCss(client, cell.fill, live)
  const own = editing && editing.sid === sid && editing.cell?.[0] === at[0] && editing.cell[1] === at[1]
  return (
    <td
      data-sid={sid !== undefined && cell.text ? sid : undefined}
      data-cell={sid !== undefined && cell.text ? `${at[0]},${at[1]}` : undefined}
      colSpan={cell.colSpan > 1 ? cell.colSpan : undefined}
      rowSpan={cell.rowSpan > 1 ? cell.rowSpan : undefined}
      style={{ ...(fill ?? {}), borderLeft: strokeCss(cell.bl), borderRight: strokeCss(cell.br), borderTop: strokeCss(cell.bt), borderBottom: strokeCss(cell.bb), height: h }}
    >
      {own ? <TextView text={editing.text} flow edit={editing.edit} /> : cell.text && !cell.text.empty && <TextView text={cell.text} flow />}
    </td>
  )
}

function TableView({ el, client, live, editing }: { el: Extract<SlideEl, { t: 'table' }>; client: DocumentClient; live: boolean; editing?: SlideEditing }) {
  return (
    <div className="de-el" style={{ ...boxStyle(el.box), height: 'auto' }} data-top={el.top}>
      <table className="de-stbl">
        <colgroup>
          {el.cols.map((w, i) => (
            <col key={i} style={{ width: w }} />
          ))}
        </colgroup>
        <tbody>
          {el.rows.map((r, ri) => (
            <tr key={ri}>
              {r.cells.map((c, ci) => (c.hidden ? null : <CellView key={ci} cell={c} client={client} live={live} h={r.h} sid={el.sid} at={[ri, ci]} editing={editing} />))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  )
}

function ElView({ el, client, live, editing }: { el: SlideEl; client: DocumentClient; live: boolean; editing?: SlideEditing }) {
  switch (el.t) {
    case 'shape':
      return <ShapeView el={el} client={client} live={live} editing={editing} />
    case 'pic':
      return <PicView el={el} client={client} live={live} />
    case 'table':
      return <TableView el={el} client={client} live={live} editing={editing} />
    case 'chart':
      return <ChartView el={el} />
    case 'placeholder':
      return (
        <div className="de-el de-ph" style={{ ...boxStyle(el.box), display: 'flex' }} data-top={el.top}>
          {el.label}
        </div>
      )
  }
}

export interface SlideViewProps {
  model: SlideModel
  client: DocumentClient
  scale: number
  /** load media (false for far-away thumbnails) */
  live?: boolean
  editing?: SlideEditing
  /** extra layer drawn in slide coordinates (selection handles) */
  overlay?: ReactNode
}

export const SlideView = memo(function SlideView({ model, client, scale, live = true, editing, overlay }: SlideViewProps) {
  const bg = useFillCss(client, model.bg, live)
  return (
    <div className={model.hidden ? 'de-slide de-hidden-slide' : 'de-slide'} style={{ width: model.w * scale, height: model.h * scale }}>
      <div className="de-slide-inner" style={{ width: model.w, height: model.h, transform: `scale(${scale})`, background: 'var(--de-page, #fff)', ...(bg ?? {}) }}>
        {model.els.map((el, i) => {
          const view = <ElView key={i} el={el} client={client} live={live} editing={editing} />
          const data = el.action && actionData(el.action)
          // (a box of no size of its own: the element is placed in the slide as before)
          return data ? (
            <div key={i} style={{ display: 'contents' }} {...data}>
              {view}
            </div>
          ) : (
            view
          )
        })}
        {overlay}
      </div>
    </div>
  )
})
