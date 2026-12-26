import { useEffect, useRef, useState } from 'react'
import type { PresentationMeta, ShowJump } from '../../core/pptx/types'
import type { DocumentClient } from '../../core/worker/client'
import { SlideSlot } from './PptxView'
import { keyOf } from '../common/keys'
import { Icon } from '../edit/Toolbar'
import { useStrings } from '../strings'

/** the keys of the show that are named; any other it knows types a character */
const SHOW_KEYS = new Set(['Escape', 'Enter', 'Backspace', 'ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'PageUp', 'PageDown', 'Home', 'End'])

/** how long the pointer and the controls stay after the pointer last moved, or a tap */
const AWAKE_MS = 3000
/** wheel events closer than this are one turn of the wheel (a touchpad sends many, and goes on after the fingers) */
const WHEEL_GAP_MS = 200
/** how far a finger goes to be a swipe */
const SWIPE_PX = 40

interface Show {
  /** the slide on the screen (its index) */
  at: number
  /** the one shown before it */
  was: number
  /** after the last slide: the end screen */
  end: boolean
  blank: 'black' | 'white' | null
}

/**
 * Full-screen slideshow, with PowerPoint's controls: ←/→/Space/PageUp/PageDown/Home/End, a number and Enter, B / W for a
 * black / white screen, click = next or what the link clicked says, wheel, swipe and buttons, Esc = exit.
 * `onClose` is told the slide last shown.
 */
export function Presenter({ client, meta, start, onClose }: { client: DocumentClient; meta: PresentationMeta; start: number; onClose: (slide: number) => void }) {
  const str = useStrings()
  const ref = useRef<HTMLDivElement>(null)
  const visible = meta.slides.filter((s) => !s.hidden).map((s) => s.index)
  // what next and previous go through. A hidden slide is shown only where it is asked for: by its number or by a link
  const order = visible.length ? visible : meta.slides.map((s) => s.index)
  const [show, setShow] = useState<Show>(() => {
    const at = order.find((i) => i >= start) ?? order[0]
    return { at, was: at, end: false, blank: null }
  })
  // (the slide list may change under a show, in a shared session)
  const at = Math.min(show.at, meta.count - 1)
  const pos = order.indexOf(at)
  const [vw, setVw] = useState({ w: window.innerWidth, h: window.innerHeight })
  const [awake, setAwake] = useState(false)
  const sleep = useRef<ReturnType<typeof setTimeout>>(undefined)
  const typed = useRef('')
  const touch = useRef<{ x: number; y: number } | null>(null)
  const tapped = useRef(false)
  const swiped = useRef(false)
  const pointer = useRef({ x: -1, y: -1 })
  const wheel = useRef(0)
  /** a link to an address was followed, and nothing done in the show since */
  const left = useRef(false)

  const close = () => onClose(at)
  // Parents usually pass an inline onClose; keep it in a ref so a parent re-render (entering
  // fullscreen resizes the page) doesn't re-run the effect, exit fullscreen and close the show.
  const closeRef = useRef(close)
  closeRef.current = close

  const fullScreen = () => {
    const el = ref.current
    if (el && document.fullscreenElement !== el) el.requestFullscreen?.().catch(() => {})
  }
  useEffect(() => {
    ref.current?.focus()
    fullScreen()
    const resize = () => setVw({ w: window.innerWidth, h: window.innerHeight })
    // (a browser leaves full screen to open a link in a new tab: the show goes on, as PowerPoint's does)
    // (no time limit: the event may come only when the user is back from the new tab and this one is drawn again)
    const exitFs = () => {
      if (document.fullscreenElement) return
      if (left.current) left.current = false
      else closeRef.current()
    }
    window.addEventListener('resize', resize)
    document.addEventListener('fullscreenchange', exitFs)
    return () => {
      clearTimeout(sleep.current)
      window.removeEventListener('resize', resize)
      document.removeEventListener('fullscreenchange', exitFs)
      if (document.fullscreenElement) document.exitFullscreen().catch(() => {})
    }
  }, []) // eslint-disable-line react-hooks/exhaustive-deps

  const wake = () => {
    setAwake(true)
    clearTimeout(sleep.current)
    sleep.current = setTimeout(() => setAwake(false), AWAKE_MS)
  }

  // (a number typed and not yet entered is for the slide it was typed on)
  const forget = () => (typed.current = '')
  const goTo = (i: number) => {
    forget()
    setShow((s) => ({ at: i, was: i === s.at ? s.was : s.at, end: false, blank: null }))
  }
  const next = () => {
    forget()
    const i = order.find((i) => i > at)
    if (i !== undefined) goTo(i)
    else setShow((s) => ({ ...s, end: true, blank: null }))
  }
  const previous = () => {
    // (from the end screen: back to the slide it came after)
    if (show.end) return goTo(at)
    const i = [...order].reverse().find((i) => i < at)
    goTo(i ?? at)
  }
  /** what a key or a click that goes on does */
  const forward = () => (show.end ? close() : next())
  const unblank = () => setShow((s) => ({ ...s, blank: null }))
  // the keys go on being the show's when what had them (a link reached by Tab) left with its slide
  useEffect(() => {
    if (!ref.current?.contains(document.activeElement)) ref.current?.focus()
  }, [at, show.end])

  const act = (name: ShowJump | undefined, jump: number) => {
    if (name === 'next') next()
    else if (name === 'previous') previous()
    else if (name === 'first') goTo(order[0])
    else if (name === 'last') goTo(order[order.length - 1])
    else if (name === 'lastviewed') goTo(show.was)
    else if (name === 'end') close()
    else if (Number.isInteger(jump) && jump >= 0 && jump < meta.count) goTo(jump)
  }

  const onClick = (e: React.MouseEvent) => {
    const tap = tapped.current
    tapped.current = false
    if (swiped.current) return void (swiped.current = false)
    fullScreen()
    if (tap) wake()
    if (show.blank) return unblank()
    if (show.end) return close()
    const hit = (e.target as Element).closest<HTMLElement>('a[href], [data-act]')
    if (hit) {
      // (the keys stay the show's: Enter on a link just clicked would follow it again)
      ref.current?.focus()
      const { show: name, jump, href } = hit.dataset
      if (hit.matches('a[href]') || href) left.current = true
      if (href) window.open(href, '_blank', 'noopener,noreferrer')
      else if (!hit.matches('a[href]')) act(name as ShowJump | undefined, jump === undefined ? -1 : Number(jump))
      return
    }
    // by touch, the left third goes back: there is no key for it on a phone
    if (tap && e.clientX < window.innerWidth / 3) previous()
    else next()
  }

  const onKey = (e: React.KeyboardEvent) => {
    left.current = false
    // a button of the show, or a link reached by Tab, does its own on Enter and Space
    if ((e.key === 'Enter' || e.key === ' ') && (e.target as Element).closest('button, a')) return
    // a key the show has no use for (Shift, Tab, F12, a lock or media key) does nothing and stays the browser's
    if (e.key.length > 2 && !SHOW_KEYS.has(e.key)) return
    // (N, P, B and W on any layout; the other keys are named, which `keyOf` leaves as they are)
    const k = keyOf(e)
    const plain = !e.ctrlKey && !e.metaKey && !e.altKey
    const number = typed.current
    typed.current = ''
    if (e.key === 'Escape') close()
    // (a shortcut of the browser is neither a key of the show nor one that leaves it or a blank screen)
    else if (!plain) return
    else if (show.blank) unblank()
    else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace', 'p'].includes(k)) previous()
    else if (show.end) close()
    else if (/^\d$/.test(k)) typed.current = number + k
    else if (k === 'Enter' && number) goTo(Math.max(0, Math.min(meta.count, Number(number)) - 1))
    else if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter', 'n'].includes(k)) next()
    else if (e.key === 'Home') goTo(order[0])
    else if (e.key === 'End') goTo(order[order.length - 1])
    else if (k === 'b' || e.key === '.') setShow((s) => ({ ...s, blank: 'black' }))
    else if (k === 'w' || e.key === ',') setShow((s) => ({ ...s, blank: 'white' }))
    else return
    e.preventDefault()
  }

  // (a listener of its own: React's is passive, and cannot keep the page under the show from scrolling)
  const onWheel = useRef<(e: WheelEvent) => void>(undefined)
  onWheel.current = (e) => {
    // (with Ctrl it is a zoom gesture)
    if (e.ctrlKey) return
    e.preventDefault()
    forget()
    const d = Math.abs(e.deltaY) >= Math.abs(e.deltaX) ? e.deltaY : e.deltaX
    if (!d) return
    const again = e.timeStamp - wheel.current < WHEEL_GAP_MS
    wheel.current = e.timeStamp
    if (again || show.blank) return
    // (the end screen is left by a click or a key only: a wheel still turning would run past it)
    if (d < 0) previous()
    else if (!show.end) next()
  }
  useEffect(() => {
    const el = ref.current!
    const on = (e: WheelEvent) => onWheel.current?.(e)
    // A finger that moves is the show's swipe and nothing of the browser's. Left to it, a swipe also starts a fling,
    // though nothing scrolls, and Chromium takes the next tap for the one that stops the fling: for a second or so after
    // a swipe a tap on the slide or on a button of the show gives no click.
    const moved = (e: TouchEvent) => e.preventDefault()
    el.addEventListener('wheel', on, { passive: false })
    el.addEventListener('touchmove', moved, { passive: false })
    return () => {
      el.removeEventListener('wheel', on)
      el.removeEventListener('touchmove', moved)
    }
  }, [])

  const control = (label: string, run: () => void, icon: React.ReactNode) => (
    <button
      type="button"
      className="de-show-ctl"
      aria-label={label}
      title={label}
      onClick={(e) => {
        e.stopPropagation()
        tapped.current = false
        forget()
        wake()
        // (clicked, not pressed: the keys go on being the show's, Space would press this button again)
        if (e.detail) ref.current?.focus()
        run()
      }}
    >
      {icon}
    </button>
  )
  const arrow = (turn: number) => (
    <span style={{ display: 'flex', transform: `rotate(${turn}deg)` }}>
      <Icon name="chevron" size={24} />
    </span>
  )

  const scale = Math.min(vw.w / meta.w, vw.h / meta.h)
  return (
    <div
      ref={ref}
      className="de-present"
      data-awake={awake || undefined}
      tabIndex={-1}
      onClick={onClick}
      onContextMenu={(e) => {
        e.preventDefault()
        // (a long press is no right click, and neither is the menu key)
        if (tapped.current || (e.button !== 2 && !e.ctrlKey)) return
        if (show.blank) unblank()
        else previous()
      }}
      onKeyDown={onKey}
      onPointerDown={(e) => {
        forget()
        left.current = false
        tapped.current = e.pointerType !== 'mouse'
        swiped.current = false
        touch.current = tapped.current ? { x: e.clientX, y: e.clientY } : null
      }}
      onPointerUp={(e) => {
        const from = touch.current
        touch.current = null
        if (!from) return
        const dx = e.clientX - from.x
        if (Math.abs(dx) < SWIPE_PX || Math.abs(dx) < Math.abs(e.clientY - from.y)) return
        swiped.current = true
        wake()
        if (show.blank) unblank()
        else if (dx > 0) previous()
        else if (!show.end) next()
      }}
      // (a finger is not a pointer at rest: the controls come with its tap, not before, where it would press one unseen)
      onPointerMove={(e) => {
        const was = pointer.current
        if (e.pointerType !== 'mouse' || (e.clientX === was.x && e.clientY === was.y)) return
        pointer.current = { x: e.clientX, y: e.clientY }
        wake()
      }}
    >
      {!show.end && (
        <div style={{ width: meta.w * scale, height: meta.h * scale }}>
          <SlideSlot key={at} client={client} index={at} meta={meta} scale={scale} live />
        </div>
      )}
      {show.end && <div className="de-present-end">{str.pptx.endOfShow}</div>}
      {/* a hidden slide, asked for by number or link, has no place among the ones counted */}
      {!show.end && pos >= 0 && (
        <div className="de-present-n">
          {pos + 1} / {order.length}
        </div>
      )}
      {show.blank && <div className="de-present-blank" data-blank={show.blank} />}
      <div className="de-show-ctls" onClick={(e) => e.stopPropagation()}>
        {control(str.pptx.previousSlide, previous, arrow(90))}
        {control(str.pptx.nextSlide, forward, arrow(-90))}
        {control(str.pptx.endShow, close, <Icon name="close" size={22} />)}
      </div>
    </div>
  )
}
