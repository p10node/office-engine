/**
 * Fixture for the browser tests: DocViewer configured from the query string, callbacks recorded on window.
 *   ?src=samples/sample.docx&editable=1&allowSave=0&onSave=1&items=1&close=1&collab=ws://…&room=r
 *   comments: &me=Ann&meId=u1 (author), &people=1 (mentions: Ann, Bob Stone, Cid), &comments=0 (hidden), &cmOpen=1
 *   &icons=1: every icon from a host resolver, as `<svg data-host-icon={name}>`
 *   &autoFormat=links,lists,typography: what a document changes as it is typed (none of them: nothing)
 *   &locale=de-DE: the tag numbers typed are read in
 *   &newFile={…}: the DocViewer prop, as JSON
 *   &fonts=[{"family":"Carlito","src":"/fonts/carlito.ttf"}]: the host's fonts (JSON)
 *   &texts=de: the optional German table; &fileLabel=… overrides the File label
 *   &components=1: the host's own Button, Separator, Dialog and Toast (`data-host-*` markers)
 *   &headless=1: the document alone; the viewer is driven through window.__ctl (its controller) either way
 *   &chrome=1: the host-placed controls (ZoomBar, StatusText, FormatBar, OfficeUIProvider, OutlineList, SheetTabs) in `#host-chrome`
 *   pdf.js for PDF files: imported, its worker set (default); &pdfjs=url: the address of its module file; &pdfjs=0: none
 */
import { StrictMode, useEffect, useState } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { createViewerController, useDocument, useViewerState, type OpenOptions, DocViewer, FormatBar, OfficeUIProvider, OutlineList, SheetTabs, StatusText, useThemeRoot, ZoomBar, type DocViewerProps, type FileMenuItem, type UIComponents, type ViewerController } from '../../src'
import { de } from '../../src/locales/de'
import pdfjsUrl from 'pdfjs-dist/build/pdf.min.mjs?url'
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url'

type Ev = { type: string; [k: string]: unknown }
declare global {
  interface Window {
    __events: Ev[]
    __setProps: (p: Partial<DocViewerProps>) => void
    __setLanguage: (language: 'en' | 'de-DE') => void
    __german: typeof de
    __ctl: ViewerController
    __overlap: (phase: number, props?: Partial<DocViewerProps>) => void
    /** `useDocument` on its own, as a host with a view of its own has it: each document and error is an event 'hook'; `typed`: what it is given when it asks for a password (without, it cannot ask) */
    __hook: (src: string, options: OpenOptions, typed?: string) => void
    /** the fixture's pdf.js, for tests that read a PDF file themselves */
    __pdfjs: () => Promise<typeof import('pdfjs-dist')>
  }
}
window.__events = []
window.__ctl = createViewerController()
window.__german = de
// a host reading the state, as the tests do through snapshot(): views read slide titles only for one
window.__ctl.subscribe(() => {})
const log = (e: Ev) => window.__events.push(e)

const q = new URLSearchParams(location.search)
const flag = (k: string) => (q.has(k) ? q.get(k) !== '0' : undefined)
const texts = q.get('texts') === 'de' ? de : undefined

/** pdf.js as a host with a bundler gives it: imported when a PDF file is first shown, its worker set */
async function importPdfJs() {
  const lib = await import('pdfjs-dist')
  lib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl
  return lib
}
window.__pdfjs = importPdfJs
const pdfjs = q.get('pdfjs') === '0' ? undefined : q.get('pdfjs') === 'url' ? pdfjsUrl : importPdfJs

async function b64(blob: Blob) {
  const bytes = new Uint8Array(await blob.arrayBuffer())
  let s = ''
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(s)
}

const items: FileMenuItem[] = [
  { label: 'Share…', icon: 'open', onClick: () => log({ type: 'item', label: 'Share' }) },
  { label: 'Version history', hint: 'beta', onClick: () => log({ type: 'item', label: 'Version history' }) },
]

// plain host components: no engine classes, so nothing of the engine's CSS styles them
const components: Partial<UIComponents> = {
  Button: (p) => (
    <button type="button" data-host-button="" data-active={p.active || undefined} title={p.title} aria-label={p.title} aria-expanded={p.expanded} disabled={p.disabled} onMouseDown={p.onMouseDown} onClick={p.onClick} style={p.iconName === 'more' ? { width: 140 } : undefined}>
      {p.icon}
      {p.label}
      {p.children}
    </button>
  ),
  Separator: () => <i data-host-sep="" />,
  Dialog: (p) => {
    const actions = p.actions.map((a, i) => (
      <button key={i} type={a.submit ? 'submit' : 'button'} data-primary={a.primary || undefined} autoFocus={a.autoFocus} onClick={a.submit && p.onSubmit ? undefined : a.onClick}>
        {a.label}
      </button>
    ))
    const body = (
      <>
        <h2>{p.title}</h2>
        {p.children}
        {actions}
      </>
    )
    return (
      <div data-host-dialog="" role={p.kind === 'alert' ? 'alertdialog' : 'dialog'} aria-label={p.title} onKeyDown={(e) => e.key === 'Escape' && p.onClose()}>
        {p.onSubmit ? (
          <form
            onSubmit={(e) => {
              e.preventDefault()
              p.onSubmit!()
            }}
          >
            {body}
          </form>
        ) : (
          body
        )}
      </div>
    )
  },
  Toast: ({ text }) => <output data-host-toast="">{text}</output>,
}

const initial: DocViewerProps = {
  src: q.get('src'),
  name: q.get('name') ?? undefined,
  language: q.get('language') ?? undefined,
  style: { height: '100vh' },
  toolbar: flag('toolbar'),
  editable: flag('editable'),
  allowEdit: flag('allowEdit'),
  allowSave: flag('allowSave'),
  allowDownload: flag('allowDownload'),
  fileMenu: flag('fileMenu'),
  allowOpen: flag('allowOpen'),
  about: flag('about'),
  nativeOdf: flag('nativeOdf'),
  autoFormat: q.has('autoFormat') ? { links: q.get('autoFormat')!.includes('links'), lists: q.get('autoFormat')!.includes('lists'), typography: q.get('autoFormat')!.includes('typography') } : undefined,
  thumbnails: flag('thumbnails'),
  captureSelectAll: flag('captureSelectAll'),
  theme: (q.get('theme') as DocViewerProps['theme']) ?? undefined,
  injectStyles: flag('injectStyles'),
  locale: q.get('locale') ?? undefined,
  newFile: q.get('newFile') ? JSON.parse(q.get('newFile')!) : undefined,
  strings: q.has('fileLabel') ? { ...texts, file: { ...(texts?.file ?? {}), menu: q.get('fileLabel')! } } : texts,
  headless: flag('headless'),
  controller: flag('controller') ? window.__ctl : undefined,
  onSave: q.has('onSave') ? async (blob, name) => void log({ type: 'save', name, mime: blob.type, b64: await b64(blob) }) : undefined,
  onDirtyChange: (dirty) => log({ type: 'dirty', dirty }),
  onRename: (name) => log({ type: 'rename', name }),
  onClose: q.has('close') ? () => log({ type: 'close' }) : undefined,
  fileMenuItems: q.has('items') ? items : undefined,
  onLoad: (client) => log({ type: 'load', kind: client.kind, name: client.name, imported: client.info?.imported, encrypted: client.info?.encrypted }),
  onError: (error) => log({ type: 'error', message: error.message, code: (error as { code?: string }).code }),
  comments:
    q.get('comments') === '0'
      ? false
      : {
          user: q.get('me') ? { name: q.get('me')!, id: q.get('meId') ?? undefined } : undefined,
          mentions: q.has('people') ? [{ name: 'Ann', id: 'u1' }, { name: 'Bob Stone', id: 'u2' }, { name: 'Cid', id: 'u3' }] : undefined,
          open: flag('cmOpen'),
          onEvent: (e) => log({ type: 'comment', action: e.type, id: e.comment.id, text: e.comment.text, thread: e.thread.id, quote: e.quote, mentioned: e.mentioned.map((m) => m.id ?? m.name), participants: e.participants.map((m) => m.id ?? m.name) }),
        },
  components: q.has('components') ? components : undefined,
  icons: q.has('icons')
    ? (name) => (
        <svg data-host-icon={name} viewBox="0 0 24 24">
          <circle cx={12} cy={12} r={8} fill="currentColor" />
        </svg>
      )
    : undefined,
  fonts: q.get('fonts') ? JSON.parse(q.get('fonts')!) : undefined,
  pdfjs,
  collab: q.get('collab') ? { transport: q.get('collab')!, room: q.get('room') ?? 'e2e', base: Number(q.get('base')) || 0, user: { name: q.get('user') ?? 'Tester' } } : undefined,
}

function RenderingHost({ props }: { props: DocViewerProps }) {
  const f = useViewerState(window.__ctl).format
  return <><input aria-label="React host size" type="number" disabled={!f} defaultValue="" onChange={(e) => window.__ctl.format({ op: 'size', pt: e.currentTarget.valueAsNumber })} />
    <DocViewer {...props} onSave={async (blob, name) => { log({ type: 'save', name, b64: await b64(blob) }) }} /></>
}

function App() {
  const [props, setProps] = useState(initial)
  const [phase, setPhase] = useState(0)
  const [nextProps, setNextProps] = useState<Partial<DocViewerProps>>({})
  window.__overlap = (phase, next) => {
    if (next) setNextProps(next)
    setPhase(phase)
  }
  window.__setProps = (p) => setProps((cur) => ({ ...cur, ...p }))
  window.__setLanguage = (language) => setProps((cur) => ({ ...cur, strings: language === 'de-DE' ? de : undefined }))
  const { undo, redo } = window.__ctl
  if (q.has('renderHost')) return <RenderingHost props={props} />
  // the host's controls are drawn from the viewer's controller, so it is given one whatever `controller` says
  if (q.has('chrome'))
    return (
      <OfficeUIProvider strings={props.strings} locale={props.locale}>
        <div style={{ display: 'flex', flexDirection: 'column', height: '100vh' }}>
          <HostChrome />
          <DocViewer {...props} controller={window.__ctl} style={{ flex: 1, minHeight: 0 }} />
        </div>
      </OfficeUIProvider>
    )
  return <>
    {q.has('hostControls') && <div><button onClick={undo}>Host undo</button><button onClick={redo}>Host redo</button><button onMouseDown={(e) => e.preventDefault()} onClick={() => window.__ctl.goto(window.__ctl.snapshot().outline!.items[1].id)}>Host second sheet</button></div>}
    {phase < 2 && <DocViewer key="old" {...props} />}
    {phase > 0 && phase < 3 && <DocViewer key="new" {...props} {...nextProps} />}
  </>
}

function HookHost({ src, options, typed }: { src: string; options: OpenOptions; typed?: string }) {
  const { client, error } = useDocument(src, options, false, typed === undefined ? undefined : async () => typed)
  useEffect(() => {
    if (client || error) log({ type: 'hook', kind: client?.kind, code: (error as { code?: string } | null)?.code })
  }, [client, error])
  return null
}
let hookRoot: Root | undefined
window.__hook = (src, options, typed) => (hookRoot ??= createRoot(document.createElement('div'))).render(<HookHost src={src} options={options} typed={typed} />)

function HostChrome() {
  const root = useThemeRoot(undefined, undefined, { host: true })
  const ctl = window.__ctl
  return (
    <div id="host-chrome" className={root.className} style={{ ...root.style, flex: 'none' }}>
      <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
        <ZoomBar controller={ctl} />
        <StatusText controller={ctl} />
      </div>
      <FormatBar controller={ctl} />
      <div style={{ display: 'flex' }}>
        <OutlineList controller={ctl} style={{ maxHeight: 160, width: 300 }} />
        <SheetTabs controller={ctl} />
      </div>
    </div>
  )
}

createRoot(document.getElementById('root')!).render(q.has('strict') ? <StrictMode><App /></StrictMode> : <App />)
