import { useCallback, useContext, useEffect, useInsertionEffect, useMemo, useRef, useState, type CSSProperties, type ReactNode, type RefObject } from 'react'
import { HandoffContext, newSaveSession, type Running } from './documentHandoff'
import { SourceError, type DocSource } from '../core/source'
import { DocumentClient, type OpenOptions } from '../core/worker/client'
import type { Zoom } from './common/ZoomControl'
import { DocxView } from './docx/DocxView'
import { ViewerContext, type DropPictures, type FileOps, type KeptView, type ViewerApi } from './common/Slots'
import { StatusContext } from './common/Status'
import { DrawFault, Guard, tellHost } from './common/Guard'
import { PasswordButton, ConfirmDialog, PromptDialog, Toast, type PromptSpec } from './common/Dialog'
import { download, Icon, IconsProvider, type Icons } from './edit/Toolbar'
import { UIComponentsProvider, type UIComponents } from './ui'
import { createViewerController, internalController, type ViewerController } from './controller'
import { AboutDialog } from './file/AboutDialog'
import { coreXml, DetailsDialog } from './file/DetailsDialog'
import { givenName } from './unnamed'
import { FileMenu, useFileActions, type FileMenuItem } from './file/FileMenu'
import { importFile, type Imported } from './file/importFile'
import { newFile, type NewFileOptions } from '../core/blank'
import { parasToDocx } from '../core/convert'
import { PasswordError } from '../core/filetype'
import type { DocKind } from '../core/opc'
import { extOf, fileNameAs, HAS_SOURCE, PLAIN_EXT, PLAIN_FILE, SAVES_SOURCE, unpackedName, type PlainFormat } from '../core/plain'
import { writeText } from '../core/textfile'
import type { TextFile } from '../core/worker/protocol'
import { injectStyles } from './injectStyles'
import { isTextEntry, useIsoLayoutEffect, useLatest, useSize } from './common/hooks'
import { useCopiedPictures } from './common/copied-pictures'
import { useThemeRoot, type Theme } from './theme'
import { SourceEditor } from './source/SourceEditor'
import { CodeView } from './source/CodeView'
import { LANGUAGE_EXT, LANGUAGE_NAME, languageOf, languageOfName } from '../core/syntax'
import { PictureView } from './picture/PictureView'
import { PdfView } from './pdf/PdfView'
import type { PdfJsSource } from './pdf/source'
import { PptxView } from './pptx/PptxView'
import { openAsking, openedFrom, useDocument, type AskPassword } from './useDocument'
import { XlsxView } from './xlsx/XlsxView'
import type { CollabOptions } from '../collab'
import { CollabBar, PeerOverlay, useCollab } from '../collab/react'
import { dateOrderOf } from '../core/xlsx/typed-date'
import { TOO_LARGE } from '../collab/protocol'
import { CommentsContext, CommentsCtl, useCommentsState, type CommentOptions } from './comments/Comments'
import { commentKeys, CommentsPanel } from './comments/CommentsPanel'
import { formatBytes, langOf, StringsProvider, useStrings, type Locale, type StringsOverride } from './strings'
import type { FontSource } from '../core/fonts'
import { FontsContext, useFontsThere, useHostFonts } from './common/fonts'
import { cmd, isApple, keyOf, shortcut } from './common/keys'
import { activeIn, cycleRegion, focusDocument, focusToolbar, noteFocus, toolbarKey, watchInput } from './common/focus'
import { cleanName } from '../core/names'

export interface DocViewerProps {
  /**
   * File, Blob, ArrayBuffer, Uint8Array or URL (HTTP Range requests are used when the server supports them): an Office file,
   * an Apple Pages / Keynote / Numbers file, a Microsoft Visio drawing or an e-mail message (.eml, .msg; view only), CSV / TSV / text / Markdown / HTML (opened as a
   * workbook / document),
   * an SVG picture, a Mermaid / PlantUML / Graphviz diagram, a source file (main.ts, script.py, config.json…: shown as code),
   * or a PDF file (view only, drawn by `pdfjs`).
   */
  src: DocSource | null | undefined
  /** Display name (defaults to File.name or the URL's last segment); its extension also tells the format of a source without one. */
  name?: string
  /**
   * The file is source code in this language ("typescript", "ts", "python", "c++"…): a text file opens in the code
   * view, colored in it, whatever its name and MIME type say (a language the viewer does not color is shown plain).
   * Without it, a source file is told by its name's extension or its MIME type.
   */
  language?: string
  className?: string
  style?: CSSProperties
  /** Show the top bar (name, status, progress). Default true. */
  toolbar?: boolean
  /** Extra toolbar content (rendered at the right). */
  toolbarExtra?: ReactNode
  /** Initial zoom for documents and presentations. Default 'fit'. */
  zoom?: Zoom
  /** Show slide thumbnails for presentations. Default true. */
  thumbnails?: boolean
  headers?: Record<string, string>
  credentials?: RequestCredentials
  /** Custom worker factory, or false to parse on the main thread. */
  worker?: OpenOptions['worker']
  /** Where to inject the stylesheet (document or a shadow root). */
  styleTarget?: Document | ShadowRoot
  /**
   * Inject the stylesheet. Default true. Set false when the page loads `@p10node/office-engine/styles.css` itself
   * (a CSP without inline styles, a cascade layer of its own, a bundler that extracts CSS).
   */
  injectStyles?: boolean
  /**
   * Color scheme of the viewer chrome (bars, menus, dialogs): 'light', 'dark' or 'auto' (follows the OS / browser setting),
   * or a theme object with that mode and design token overrides (see docs/theming.md). The document itself keeps its own
   * colors. Default 'light'.
   */
  theme?: Theme
  onLoad?: (client: DocumentClient) => void
  onError?: (error: Error) => void
  /** Start in edit mode. Default false (view). */
  editable?: boolean
  /** Show the Edit/View toggle. Default true. */
  allowEdit?: boolean
  /** Show the Save/Download button and enable Ctrl+S. Default true. */
  allowSave?: boolean
  /**
   * Allow downloading files to the user's device (the save fallback without `onSave`, "Download image").
   * With `onSave`, saving still works when this is false. Default true.
   */
  allowDownload?: boolean
  /** Show the File menu (new, open, save, rename, download as PDF / HTML / text…, details, print) and its shortcuts. Default true. */
  fileMenu?: boolean
  /** File → New / Open: replace the document with a blank one or a local file (Office, Pages, Keynote, Numbers, Visio, e-mail, CSV, text, Markdown, HTML). Default true. */
  allowOpen?: boolean
  /** The files of File → New: the paper and the language of their text (default: those of `locale`, else of the browser's language), who made them. */
  newFile?: NewFileOptions
  /**
   * OpenDocument files are saved in their own format: what was edited is written into the file, the rest of it stays
   * as it is. Text documents (.odt) for now; .ods, .odp, .ott and .fodt files are saved as Office files, as all of
   * them are without it. Read when a document is opened; without effect with `collab` (a room edits the Office file).
   * Default false.
   */
  nativeOdf?: boolean
  /**
   * CSV / TSV files: which comes first in dates such as `05/12/2026`, where the file does not say it. Without it, a file
   * opened alone is read in the order of `locale`, and one in a room (`collab`) keeps such a column as text: give
   * everyone in a room the same. Read when a document is opened.
   */
  dateOrder?: 'dmy' | 'mdy'
  /**
   * What a document changes as it is typed, each change a step of Undo of its own. `links` (default true): a web or mail
   * address becomes a link at the space or Enter after it. `lists` (default true): `1. `, `- ` or `* ` typed at the start
   * of a paragraph makes it an item of a numbered or bulleted list. `typography` (default false): quotes are those of the
   * document's language, `--` is a dash, `...` one sign, `(c)` `(r)` `(tm)` `1/2` `1/4` `3/4` their signs, `1st` has its
   * letters raised. false: none of them.
   */
  autoFormat?: { links?: boolean; lists?: boolean; typography?: boolean } | false
  /**
   * File → About Office Engine: the library's version, license and website, and where a problem with it is reported
   * (a new issue, started with the version, the browser and the kind of file that is open; nothing of the document).
   * Default true; false for a host that says what it is itself (`VERSION` is the library's, for an entry of its own
   * in `fileMenuItems`).
   */
  about?: boolean
  /** Extra File menu entries (Share, Version history…), shown before About and Close. */
  fileMenuItems?: FileMenuItem[]
  /** File → Rename: called with the new name (extension included). Rename is shown when `fileMenu` is on. */
  onRename?: (name: string) => void
  /** Adds File → Close. */
  onClose?: () => void
  /** Receives the saved file instead of downloading it. */
  onSave?: (file: Blob, name: string) => void | Promise<void>
  /**
   * Called when the document gets / loses unsaved changes; with true once more after a save during which it was edited,
   * so that a host may save each time it is told true.
   */
  onDirtyChange?: (dirty: boolean) => void
  /**
   * The browser asks before the page is left (reload, close, another address) while there is work that would be lost:
   * unsaved changes of a document that can be saved, or changes a room has not acknowledged. Default true; false for a
   * host that asks itself.
   */
  warnBeforeLeaving?: boolean
  /**
   * Real-time collaboration: everyone opening the same base document (`src`) with the same `room`
   * edits it together through the hub at `transport` (see src/collab).
   */
  collab?: CollabOptions
  /**
   * Ctrl/⌘+A anywhere on the page selects the document (text fields outside the viewer keep their own).
   * Default true. With false the shortcut works from the viewer only (its content or toolbar).
   */
  captureSelectAll?: boolean
  /**
   * Comments (stored in the file, shared with collaborators): who writes them, who can be @mentioned, what the
   * host hears about. Shown by default, written while editing; `false` hides them.
   */
  comments?: CommentOptions | false
  /**
   * The host's icons, shown instead of the built-in ones: a map by name (see `ICON_NAMES`) or a resolver
   * `(name, { size }) => node`; a missing entry, or `undefined` / `null` from the resolver, keeps the built-in icon.
   * Each is rendered in `span.de-icon`, sized by font-size (1em).
   */
  icons?: Icons
  /**
   * The host's own UI components (`Button`, `Select`, `Separator`, `Dialog`, `Toast`), rendered in the toolbars and
   * dialogs instead of the built-in ones; each one left out keeps the built-in one. See docs/theming.md.
   */
  components?: Partial<UIComponents>
  /**
   * BCP 47 tag for number/date display and typed numbers ("de-DE" reads 1,5). An explicitly supplied tag
   * takes precedence over the table or enclosing StringsProvider. No tag uses a decimal point for input.
   * This does not select UI texts or change formulas or saved values.
   */
  locale?: Locale
  /** ISO 4217 code of the currency the sheet toolbar's currency button formats with ("EUR"), written as `locale` writes it. Default: dollars. */
  currency?: string
  /** Texts replacing the enclosing provider's or English texts, key by key (see `Strings`): a group may be given in part, e.g. `{ file: { menu: 'Datei' } }`. */
  strings?: StringsOverride
  /**
   * The viewer's state and commands for the host (`createViewerController()`): zoom, page, outline, editing, unsaved
   * changes, save, undo… Subscribe to it to draw your own controls; see `headless`.
   */
  controller?: ViewerController
  /**
   * The document alone: no top bar, zoom control, outline panel, sheet tabs or slide list (the host draws its own,
   * driven by `controller`). While editing, the formatting toolbar keeps its row. The top bar shows when `toolbar` is
   * set explicitly. Default false.
   */
  headless?: boolean
  /**
   * Font files the host supplies (the library ships none): `{ family, src, weight?, style?, unicodeRange? }`, `src` a URL
   * or the bytes. A file is loaded when a document's text names its family, directly (`Calibri`) or as the fallback
   * the font list puts after it (`Carlito` for Calibri, `Caladea` for Cambria, `Liberation Sans / Serif / Mono` for
   * Arial, Times New Roman, Courier New); documents are laid out once it is there. One that fails is reported to
   * `onError`, one slower than 3 s is waited for no longer: the text is shown in the next font of its list, and laid
   * out again when it arrives.
   */
  fonts?: readonly FontSource[]
  /**
   * pdf.js (pdfjs-dist 4 or later), which PDF files are shown with: the library ships none and depends on none.
   * `() => import('pdfjs-dist')` (its worker set up as pdf.js asks: `GlobalWorkerOptions.workerSrc`), the address of its
   * module file (`…/build/pdf.min.mjs`: its worker, character maps and fonts are then found beside it), or
   * `{ module, assets }` with the address of its `cmaps/`, `standard_fonts/` and `wasm/` folders. Without it a PDF
   * file opens to a message (its File menu still downloads it).
   */
  pdfjs?: PdfJsSource
}

const EXT: Record<string, string> = { docx: '.docx', xlsx: '.xlsx', pptx: '.pptx', pdf: '.pdf' }
const IMPORTED_BADGE: Record<PlainFormat, string> = { csv: 'csv', tsv: 'tsv', text: 'txt', markdown: 'md', html: 'html', svg: 'svg', mermaid: 'mmd', plantuml: 'puml', graphviz: 'dot', code: 'code' }
/** the language of each plain format shown in the source pane, and what the pane calls it */
const SOURCE_LANG: Partial<Record<PlainFormat, [string, string]>> = {
  markdown: ['markdown', 'Markdown'],
  html: ['html', 'HTML'],
  svg: ['xml', 'SVG'],
  mermaid: ['mermaid', 'Mermaid'],
  plantuml: ['plantuml', 'PlantUML'],
  graphviz: ['graphviz', 'Graphviz'],
}
/** a Word document of source code: one code paragraph in its language (the colors are drawn, not stored) */
function codeDocx(text: string, language: string): Promise<Blob> {
  const code = text.replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n')
  return parasToDocx([{ runs: code ? [{ text: code }] : [], code: language }])
}

/** `name`, with the extension of `fmt` where it says another format: what a preview of the edited source is opened as */
const asFormat = (name: string, fmt: PlainFormat) => (PLAIN_EXT[extOf(unpackedName(name) ?? name)] === fmt ? name : `${name}.${PLAIN_FILE[fmt].ext}`)

/** `blob` gzip-compressed where `name` says the file is (`.svgz`, `.md.gz`) */
async function packedAs(blob: Blob, name: string): Promise<Blob> {
  if (unpackedName(name) === null) return blob
  const packed = await new Response(blob.stream().pipeThrough(new CompressionStream('gzip'))).blob()
  return new Blob([packed], { type: /\.svgz$/i.test(name) ? 'image/svg+xml' : 'application/gzip' })
}

/** a key per opened client: a view is built again for each (the edited source's previews have one name) */
const clientIds = new WeakMap<object, number>()
let nextClientId = 0
const clientKey = (c: object) => {
  let id = clientIds.get(c)
  if (id === undefined) clientIds.set(c, (id = ++nextClientId))
  return id
}

/** in place of a viewer that failed as a whole */
function Failed({ props, error, again, box }: { props: DocViewerProps; error: Error; again: () => void; box: RefObject<HTMLDivElement | null> }) {
  const root = useThemeRoot(props.theme, props.style)
  useInsertionEffect(() => {
    if (props.injectStyles ?? true) injectStyles(props.styleTarget)
  }, [props.styleTarget, props.injectStyles])
  return (
    <div className={root.className + (props.className ? ` ${props.className}` : '')} style={root.style}>
      <DrawFault error={error} again={again} box={box} />
    </div>
  )
}

export function DocViewer(props: DocViewerProps) {
  return (
    <StringsProvider locale={props.locale} strings={props.strings}>
      {/* (what fails in one of the viewer's parts is caught there, and the document stays open: see `partFault`) */}
      <Guard of={props.src} onFault={(e) => tellHost(() => props.onError?.(e))} fallback={(error, again, box) => <Failed props={props} error={error} again={again} box={box} />}>
        <Viewer {...props} />
      </Guard>
    </StringsProvider>
  )
}

function Viewer(props: DocViewerProps) {
  const t = useStrings()
  const fmtBytes = (n: number) => formatBytes(t, n)
  const { src, name, className, style, toolbarExtra, zoom, thumbnails, headers, credentials, worker, styleTarget, theme, onLoad, onError } = props
  const headless = !!props.headless
  const toolbar = props.toolbar ?? !headless
  // without a controller from the host the viewer keeps its own: the view publishes to one either way
  const ownCtl = useMemo(() => createViewerController(), [])
  const controller = internalController(props.controller ?? ownCtl)
  const ctl = useMemo(() => controller.createBinding(), [controller])
  const root = useThemeRoot(theme, style)
  const fonts = useHostFonts(props.fonts, onError)
  const { allowEdit = true, allowSave = true, allowDownload = true, fileMenu = true, allowOpen = true, captureSelectAll = true, onSave, onDirtyChange } = props
  const [editing, setEditing] = useState(!!props.editable)
  useEffect(() => {
    if (props.editable !== undefined) setEditing(!!props.editable)
  }, [props.editable])
  const handoff = useContext(HandoffContext)
  const moved = handoff?.current
  const [dirty, setDirtyState] = useState(moved?.saveSession.revision !== moved?.saveSession.stored)
  const [saving, setSaving] = useState(!!moved?.saveSession.running)
  const [barEl, setBarEl] = useState<HTMLDivElement | null>(null)
  const inject = props.injectStyles ?? true
  useInsertionEffect(() => {
    if (inject) injectStyles(styleTarget)
  }, [styleTarget, inject])
  // File → New / Open: a local file shown instead of `src` until the host passes another `src`
  const [openedOver, setOpened] = useState<Imported | null>(moved?.opened ?? null)
  const [renamedOver, setRenamed] = useState<string | null>(moved?.renamed ?? null)
  // both belong to the `src` they were set over. Another `src` takes them in the render that brings it, not after it:
  // nothing then reads or writes the new document through what was the old one's (the name below, what Save writes)
  const [over, setOver] = useState(src)
  if (over !== src) {
    setOver(src)
    setOpened(null)
    setRenamed(null)
  }
  const opened = over === src ? openedOver : null
  const renamed = over === src ? renamedOver : null
  const loadName = opened ? opened.name : name
  // the name is a label, of the document open too; a new one from the host takes the place of File → Rename's
  // (a preview of the edited source is the same document: the host's name goes on to it)
  const hostName = useRef(name)
  useEffect(() => {
    if (hostName.current === name) return
    hostName.current = name
    // (a file opened from the File menu has its own name, as its preview has)
    if (opened && (!opened.live || opened.picked)) return
    setRenamed(null)
    const fmt = opened && PLAIN_EXT[extOf(unpackedName(opened.name) ?? opened.name)]
    if (opened && fmt && name) setOpened({ ...opened, name: asFormat(name, fmt), label: name })
  }, [name, opened])
  // a preview of the edited source keeps the one shown until it is ready
  // (the host's language hint is for its own file, not one opened from the File menu)
  // (a mail message's header is written in the viewer's language)
  const mailTexts = useMemo(() => ({ texts: t.mail, locale: t.locale }), [t])
  // ---- password: a protected file asks for it, again after a wrong one, until it opens or the dialog is cancelled ----
  // (numbered: what was typed for one file is never left in the field that asks for another's)
  const [passwordPrompt, setPasswordPrompt] = useState<{ n: number; spec: PromptSpec } | null>(null)
  const asked = useRef(0)
  const tRef = useLatest(t)
  const askPassword = useCallback<AskPassword>(
    (wrong, signal) =>
      new Promise((resolve) => {
        if (signal.aborted) return resolve(null)
        const p = tRef.current.password
        const spec: PromptSpec = {
          title: wrong ? p.wrong : p.needed,
          label: p.label,
          ok: p.open,
          secret: true,
          unasked: true,
          onOk: resolve,
          onCancel: () => resolve(null),
        }
        // another file is opened, or the viewer is gone: its question goes with it
        signal.addEventListener('abort', () => {
          setPasswordPrompt((cur) => (cur?.spec === spec ? null : cur))
          resolve(null)
        })
        setPasswordPrompt({ n: ++asked.current, spec })
      }),
    [tRef],
  )
  /** an error as the user reads it: a protected file's in the viewer's language (`onError` gets the error itself) */
  const errorText = (e: Error) =>
    e instanceof PasswordError ? (e.code === 'wrong-password' ? t.password.wrong : t.password.needed) : e instanceof SourceError ? t.pdf.fault[e.fault] : e.message
  const hint = opened ? undefined : props.language
  // an open file is read again for another language only if it was never edited (see `useDocument`)
  const untouched = useRef((): boolean => true)
  const [codeOpen, setCodeOpen] = useState(moved?.codeOpen ?? false)
  // (a preview of the edited source keeps the picture it has, while its pane is there to say why)
  const keep = !opened?.live ? false : codeOpen ? true : 'all'
  const { client, error, loading, progress, retry, held } = useDocument(opened ? opened.src : src, { name: loadName, headers, credentials, worker, language: hint, mail: mailTexts, password: opened?.password, nativeOdf: props.nativeOdf && !props.collab, dateOrder: props.dateOrder, readerDateOrder: dateOrderOf(t.locale), inRoom: !!props.collab }, keep, askPassword, () => untouched.current())
  // The host's font files measure and draw the engine's own pages too (paper, PDF). A host that names none may have
  // set fonts on the client itself: they are left as they are.
  const fontsIn = useRef<DocumentClient | null>(null)
  useEffect(() => {
    if (!client || (!fonts.length && fontsIn.current !== client)) return
    fontsIn.current = fonts.length ? client : null
    // (a client already closed has no pages to write)
    client.call('fonts.set', [...fonts]).catch(() => {})
  }, [client, fonts])
  // Save ownership follows the document, including a source change before its client is ready. A preview of the edited
  // source replaces the client, not the document: what was edited and saved of it stays, a save under way goes on.
  const owned = useRef({ client, src, opened })
  if (!opened?.live || owned.current.src !== src) owned.current = { client, src, opened }
  const saveSession = useMemo(
    () => moved?.saveSession ?? newSaveSession(),
    [owned.current.client, owned.current.src, owned.current.opened],
  )
  useEffect(() => {
    saveSession.live = true
    setSaving(!!saveSession.running)
    return () => {
      if (handoff?.current?.saveSession !== saveSession) saveSession.live = false
    }
  }, [saveSession])
  const viewCtl = useMemo(() => ctl.createView(), [ctl, client])
  // what the file is called: of a preview of the edited source, the one it is a preview of
  const clientName = (opened?.live ? opened.label : loadName) || client?.name
  // a PDF file: shown as it is, view only (nothing in it is edited, commented on or shared live)
  const isPdf = client?.kind === 'pdf'
  // an OpenDocument text file that is saved as one (a room joined with it open reports that it cannot be shared)
  const nativeOdt = client?.info?.ext === 'odt'
  // a document protected by its settings (one without a password can be edited all the same, as in Word)
  const [unlocked, setUnlocked] = useState<unknown>(null)
  const protection = unlocked === client ? undefined : client?.info?.protection?.edit
  const locked = !!protection && protection !== 'trackedChanges'
  // (until a save took the signature out)
  const [unsigned, setUnsigned] = useState<unknown>(null)
  const signatureGone = useRef<unknown>(null)
  const signed = !!client?.info?.signed && unsigned !== client
  // (one that takes comments only: "editing" it is to write them, once the reader or the host asks for that)
  const commentsOnly = protection === 'comments'
  // a mail message, view only as well: the document it is shown as is not shared live (a peer's edits would change it)
  // (one not edited yet is being read again without the viewer's order of day and month: it joins the room after that)
  const rereads = !!client?.readerDateOrder && client.info.dateColumns === 'order' && !saveSession.revision
  const collab = useCollab(client, isPdf || client?.info?.mail || rereads ? undefined : props.collab, (editing && allowEdit && !locked) || (editing && commentsOnly && allowEdit ? 'comments' : false) || ((!locked || commentsOnly) && props.comments && props.comments.canComment ? 'comments' : false))
  const srcFormat = client?.info?.imported
  // an SVG file: the picture alone, read only (its text is edited in the source pane)
  const isPicture = srcFormat === 'svg'
  // a source file: its code, colored, edited as text (with collaboration: read only, the session shares the document)
  const isCode = srcFormat === 'code'
  // (the host's hint, as it is now: the file opened as code under another is colored and named by it)
  const codeLang = isCode && hint?.trim() ? languageOf(hint.trim()) ?? hint.trim().toLowerCase() : client?.info?.language ?? ''
  // converted from another format (Apple Pages, Keynote, Numbers, Microsoft Visio, a mail message): view only
  const readOnly = !!client?.info?.from || isPicture || isPdf || (isCode && !!props.collab)
  // with collaboration, editing waits for the shared history (offline edits sync on reconnect)
  const joined = !props.collab || collab.status === 'live' || collab.status === 'offline'
  const canEdit = !readOnly && !locked && joined
  const [statusEl, setStatusEl] = useState<HTMLSpanElement | null>(null)

  // ---- source (Markdown, HTML, SVG, diagrams): edited side by side with the document built from it ----
  // (a source file's code is the view itself; an HTML table opened as a workbook saves as .xlsx)
  const hasSource = !!srcFormat && HAS_SOURCE.has(srcFormat) && !isCode && client?.kind !== 'xlsx'
  const codeShown = codeOpen && hasSource
  // Markdown / HTML / SVG files are saved in their own format; Markdown and HTML are built again from an edited document
  const saveFormat = client?.kind !== 'xlsx' && srcFormat && SAVES_SOURCE.has(srcFormat) ? srcFormat : null
  const rebuilds = saveFormat === 'markdown' || saveFormat === 'html'
  /**
   * What was edited last: the document (it is ahead of its source, which lacks what an edit of it would take away) or
   * the source (the document is built from it). Null: nothing was, or the source was built from the document.
   */
  const lastEdit = useRef<'doc' | 'source' | null>(null)
  const fileOps = useRef<FileOps | null>(null)
  const [code, setCode] = useState<string | null>(moved?.code ?? null)
  /** `code` as of now, for what reads it before the next render */
  const codeNow = useRef(code)
  const setSource = useCallback((text: string | null) => setCode((codeNow.current = text)), [])
  /** which edit of the source each preview was built from */
  const [builtFrom] = useState(() => moved?.builtFrom ?? new WeakMap<object, number>())
  /** whether the document shown is not the one of the source as it is now: its preview is still to come */
  const previewStale = () => !!client && saveSession.source !== (builtFrom.get(openedFrom.get(client) as object) ?? 0)
  /** the file whose text is saved, as it was opened: what is saved of it is written over these bytes */
  const textFile = useRef<Promise<TextFile | null> | null>(moved?.textFile ?? null)
  const saidUtf8 = useRef(false)
  useEffect(() => {
    // (a preview of the edited source is not the file)
    if (!client || opened?.live) return
    textFile.current = client.call('plain.file') as Promise<TextFile | null>
    textFile.current.catch(() => {})
    saidUtf8.current = false
  }, [client]) // eslint-disable-line react-hooks/exhaustive-deps
  /** previews read to their end: one still being read cannot be saved yet */
  const [whole] = useState(() => moved?.whole ?? new WeakSet<DocumentClient>())
  useEffect(() => client?.on('docx:done', (d) => !d.error && whole.add(client)), [client, whole])
  // Capture the document before useDocument's cleanup closes its client. A normal unmount leaves nothing behind.
  useIsoLayoutEffect(() => () => {
    if (handoff?.moving && client && !client.closed) {
      handoff.current = { client, src, opened, renamed, saveSession, lastEdit: lastEdit.current, code: codeNow.current, codeOpen, textFile: textFile.current, builtFrom, whole }
    }
  }, [handoff, client, src, opened, renamed, saveSession, codeOpen, builtFrom, whole])
  const reloadTimer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  // a preview still to be built is of the document that is there now: with another `src` it goes, before its time can come
  useIsoLayoutEffect(() => () => clearTimeout(reloadTimer.current), [src])
  // another document (not a preview of the edited source): its own source
  useEffect(() => {
    if (moved) {
      lastEdit.current = moved.lastEdit
      // (moved before the document of the source as it is now was built: it is built here)
      if (srcFormat && codeNow.current !== null && previewStale()) reloadTimer.current = setTimeout(() => previewLatest.current(codeNow.current!), 0)
      return
    }
    if (opened?.live) return
    clearTimeout(reloadTimer.current)
    setSource(null)
    lastEdit.current = null
  }, [src, opened])
  // the source shown: the file's text, or (Markdown / HTML edited as a document) the text built from the document
  useEffect(() => {
    if (!client || (!codeShown && !isCode)) return
    // (in a room what the document holds is the others' too, whoever typed here: built from it until the source is edited)
    const stale = rebuilds && (lastEdit.current === 'doc' || (!!props.collab && code === null && lastEdit.current !== 'source'))
    if (code !== null && !stale) return
    let live = true
    const ops = fileOps.current
    const at = saveSession.revision
    // the source the document was built from: what was not edited is kept from it
    const built =
      stale && ops
        ? // (saved from the file the document was built from, not from an earlier save: its paragraphs are what the
          // document's ids name, see markdown/save.ts and plainmerge.ts)
          (client.call('plain.source') as Promise<string | null>)
            .then((base) => ops.text(saveFormat === 'html' ? 'html' : 'md', base ?? undefined))
            .catch(() => null)
        : Promise.resolve(null)
    built
      .then(async (t) => ({ made: typeof t === 'string', text: typeof t === 'string' ? t : ((await client.call('plain.source')) as string | null) }))
      .then(
        ({ made, text }) => {
          if (!live) return
          // (edited meanwhile, or no text could be made of the document: still to be built from it)
          if (made && saveSession.revision === at) lastEdit.current = null
          setSource(text ?? '')
        },
        () => {},
      )
    return () => {
      live = false
    }
  }, [client, codeShown, isCode, code, rebuilds, saveFormat, props.collab])
  const [bodyRef, bodySize] = useSize<HTMLDivElement>()
  const mainRef = useRef<HTMLDivElement>(null)
  const stacked = bodySize.w > 0 && bodySize.w < 720
  const [split, setSplit] = useState(0.45)
  // ---- comments ----
  // (a Markdown or HTML file is saved as itself, which holds no comment: none is offered that Save would drop)
  const cmOn = props.comments !== false && !isPicture && !isCode && !isPdf && !rebuilds
  /** what the document shown is: one built again from its edited source (see `KeptView`) */
  const rebuilt = !!client && builtFrom.has(openedFrom.get(client) as object)
  const lastCm = useRef<CommentsCtl | null>(null)
  const cmCtl = useMemo(() => {
    if (!client || !cmOn) return null
    const ctl = new CommentsCtl(client)
    // (the panel stays as the reader had it)
    const was = rebuilt ? lastCm.current?.state : undefined
    if (was) ctl.state = { ...ctl.state, open: was.open, showResolved: was.showResolved }
    return ctl
  }, [client, cmOn]) // eslint-disable-line react-hooks/exhaustive-deps
  lastCm.current = cmCtl ?? lastCm.current
  useEffect(() => {
    cmCtl?.attach()
    return () => cmCtl?.dispose()
  }, [cmCtl])
  const cmOpts = props.comments || {}
  if (cmCtl) {
    cmCtl.opts = cmOpts
    cmCtl.t = t
    cmCtl.me = cmOpts.user ?? props.collab?.user ?? { name: 'Me' }
    // (not on a document older than its source: the preview to come would take the comment away)
    cmCtl.canComment = !readOnly && (!locked || commentsOnly) && !(hasSource && previewStale()) && (cmOpts.canComment ?? (editing && (commentsOnly ? allowEdit && joined : canEdit)))
  }
  const cmState = useCommentsState(cmCtl)
  const cmOpenAtLoad = !!cmOpts.open
  useEffect(() => {
    if (cmCtl && cmOpenAtLoad && !rebuilt) cmCtl.toggle(true)
  }, [cmCtl]) // eslint-disable-line react-hooks/exhaustive-deps
  const cmCount = cmCtl ? cmCtl.visible().length : 0
  // comments.focus: the thread shown once it is in the document (DOCX threads appear as the text loads)
  const cmFocus = cmOpts.focus
  const cmFocused = useRef<string | null>(null)
  useEffect(() => {
    if (!cmCtl || !cmFocus || cmFocused.current === cmFocus || !cmCtl.loaded) return
    const c = cmCtl.list.get(cmFocus)
    const root = c?.parent ?? cmFocus
    if (!cmCtl.threads().some((t) => t.root.id === root)) return
    cmFocused.current = cmFocus
    cmCtl.toggle(true)
    if (cmCtl.list.get(root)?.done) cmCtl.setShowResolved(true)
    cmCtl.select(root)
  }, [cmCtl, cmFocus, cmState.rev])

  // once per document: a new `onLoad` function (a host's inline callback, with every render) is not another load
  const onLoadRef = useRef(onLoad)
  onLoadRef.current = onLoad
  useEffect(() => {
    if (client) onLoadRef.current?.(client)
  }, [client])
  // once per error, for the same reason: a new `onError` that comes with another file is not told of the last one's
  const onErrorRef = useLatest(onError)
  useEffect(() => {
    if (error) onErrorRef.current?.(error)
  }, [error, onErrorRef])
  useEffect(() => {
    if (held?.error) onErrorRef.current?.(held.error)
  }, [held, onErrorRef])
  // Each part of the viewer has a boundary of its own (see `Guard`): one that fails as it is drawn leaves the others and
  // the open document, with its edits, as they are. The host is told once of what failed in several parts at a time.
  const faults = useRef(new Set<string>())
  const partFault = (e: Error) => {
    if (faults.current.has(e.message)) return
    faults.current.add(e.message)
    setTimeout(() => faults.current.clear())
    tellHost(() => onErrorRef.current?.(e))
  }
  /** the document whose view failed: what is made of the view cannot be had while there is none */
  const noView = useRef<DocumentClient | null>(null)

  /** the room's session, while the document is in one */
  const room = useRef(collab.collab?.session)
  room.current = collab.collab?.session
  // The host is told of a change once, from where it happened (an effect, an event): not from inside a state updater,
  // which React runs while rendering (twice in StrictMode), where a host that sets its own state is in the wrong.
  const dirtyNow = useRef(dirty)
  const onDirtyRef = useRef(onDirtyChange)
  onDirtyRef.current = onDirtyChange
  /** says whether the document has unsaved changes, where that changed: nothing sets it, the revisions tell */
  const publish = useCallback(() => {
    const d = saveSession.revision !== saveSession.stored
    if (dirtyNow.current === d) return
    dirtyNow.current = d
    setDirtyState(d)
    onDirtyRef.current?.(d)
  }, [saveSession])
  useIsoLayoutEffect(() => {
    saveSession.view = { publish, setSaving }
  }, [saveSession, publish])
  // (another document: the host is told it is not unsaved)
  useEffect(publish, [publish])
  /** counts the edits, over every document shown: one made while another file is opened is seen by it */
  const edits = useRef(0)
  /** an edit: called once what it changed is where a save reads it, or goes before the save does */
  const setDirty = useCallback(
    (d: boolean) => {
      if (!d || !saveSession.live) return
      saveSession.revision++
      edits.current++
      if (!room.current) saveSession.local = saveSession.revision
      publish()
    },
    [publish, saveSession],
  )
  // an edit in the document: its source (Markdown / HTML) is built again when shown or saved
  const setDocDirty = useCallback(
    (d: boolean) => {
      if (d) lastEdit.current = 'doc'
      setDirty(d)
    },
    [setDirty],
  )
  // a comment is part of the file: unsaved like an edit, in every editor
  useEffect(() => {
    if (!cmCtl) return
    cmCtl.onWrite = () => setDocDirty(true)
    return () => {
      cmCtl.onWrite = null
    }
  }, [cmCtl, setDocDirty])
  // ---- work that is stored nowhere else ----
  // a cell being typed in is not an edit of the document yet, and is lost like one; so is a slide's text not yet written
  const [, setTypingState] = useState(false)
  const typingNow = useRef(false)
  const [noText, setNoText] = useState(false)
  const setTyping = useCallback((typing: boolean) => setTypingState((typingNow.current = typing)), [])
  /** renders again as the room's operations are acknowledged, or wait */
  const [, setUnsent] = useState(0)
  useEffect(() => {
    const session = collab.collab?.session
    setUnsent(session?.pending ?? 0)
    return session?.on('pending', setUnsent)
  }, [collab.collab])
  /**
   * Whether there is work that would be lost with the document, as of now: the one answer to it, for all that could take
   * the document away. In a room what the room has acknowledged is stored, whether or not it was saved as a file here.
   */
  const holdsWork = () => {
    const unsaved = saveSession.revision !== saveSession.stored
    return typingNow.current || (room.current ? room.current.pending > 0 || saveSession.local > saveSession.stored : unsaved)
  }
  untouched.current = () => !saveSession.revision && !typingNow.current
  const codeFile = isCode ? cleanName(unpackedName(clientName ?? '') ?? clientName ?? '') : ''
  // (`Dockerfile` has no extension, nor has `.gitignore`: it is all its name, and what is typed for it is too)
  const bareName = isCode && (/(?:^|[/\\])\.[^./\\]+$/.test(codeFile) || (!extOf(codeFile) && !!languageOfName(codeFile)))
  // the Office file as it is saved: a workbook with macros stays an .xlsm, a template an .xltx (named otherwise, Excel refuses it)
  const officeExt = client ? (client.info?.ext ? `.${client.info.ext}` : EXT[client.kind]) : ''
  // what Save writes: the Office file, or a Markdown / HTML / SVG / source file in its own format (a source file keeps its extension)
  const codeLanguage = LANGUAGE_NAME[languageOf(codeLang) ?? codeLang] ?? codeLang
  const codeExt = isCode ? extOf(codeFile) || LANGUAGE_EXT[languageOf(codeLang) ?? ''] || 'txt' : ''
  // the name as it is now (File → Rename's is one Save writes: the file's base and extension)
  const given = cleanName(renamed ?? (clientName || 'document'))
  const named = saveFormat && !isCode ? fileNameAs(given, saveFormat) : null
  // a gzip-compressed source file is saved as one (`main.py.gz`), its own extension as it is written
  const codeZip = isCode ? (clientName ?? '').slice((unpackedName(clientName ?? '') ?? clientName ?? '').length) : ''
  const codeSaved = !isCode || bareName ? '' : extOf(codeFile) ? codeFile.slice(-codeExt.length - 1) : `.${codeExt}`
  const saveExt = isCode ? codeSaved + codeZip : named ? named.ext : officeExt
  const baseName = named
    ? named.base
    : bareName
      ? renamed === null
        ? codeFile
        : codeZip && given.endsWith(codeZip) ? given.slice(0, -codeZip.length) : given
      : // (of a source file or a diagram that came compressed, the name inside: `flow.mmd.gz` is "flow")
        (isCode || srcFormat ? unpackedName(given) ?? given : given).replace(/\.[^.]+$/, '')
  const fileName = baseName + officeExt
  const saveName = baseName + saveExt
  /**
   * The text of a file saved in its own format: the source as edited, or built from the edited document; `reading`:
   * called as it is read; `aside`: for a copy (a download), which leaves what the viewer holds as it is
   */
  const sourceText = useCallback(async (reading?: () => void, aside = false): Promise<string> => {
    if (!client) return ''
    // (in a room too when nothing was typed here: the document holds the others' edits, which the file does not)
    const built = lastEdit.current === 'doc' || (!!props.collab && lastEdit.current !== 'source')
    if (rebuilds && built && fileOps.current) {
      // (from the file the document was built from, not from an earlier save: see markdown/save.ts and plainmerge.ts)
      const base = ((await client.call('plain.source')) as string | null) ?? undefined
      // (the document is read as the call is made)
      const at = saveSession.revision
      reading?.()
      const text = (await fileOps.current.text(saveFormat === 'html' ? 'html' : 'md', base)) as string
      if (aside) return text
      // (edited meanwhile: still to be built from the document)
      if (saveSession.revision === at) lastEdit.current = null
      setSource(text)
      return text
    }
    // (the source there is lacks the edits: it is not what was asked for)
    if (rebuilds && built && noView.current === client) throw new Error(`${tRef.current.bar.cannotShow} ${tRef.current.bar.changesKept}`)
    reading?.()
    return codeNow.current ?? ((await client.call('plain.source')) as string | null) ?? ''
  }, [client, rebuilds, saveFormat, props.collab, saveSession, setSource, tRef])
  /** the Word document of the source as it is now, for when its preview is still to come (the source is read at once) */
  const fromSource = async () => {
    const fmt = srcFormat!
    const text = new Blob([codeNow.current!], { type: `${PLAIN_FILE[fmt].mime};charset=utf-8` })
    const built = await DocumentClient.open(text, { name: asFormat(clientName || `document.${PLAIN_FILE[fmt].ext}`, fmt), worker })
    try {
      // (it is read to its end before it can be written)
      await built.call('docx.start')
      return await built.call('save', undefined, saveMark())
    } finally {
      built.destroy()
    }
  }
  /**
   * The text as a file: in the encoding, byte order mark and line breaks of the one opened (see core/textfile.ts).
   * `said` tells of one that could not stay in its encoding, once the file is where it goes.
   */
  const textBlob = useCallback(
    async (text: string, mime: string, name: string): Promise<{ blob: Blob; said?: () => void }> => {
      const file = await textFile.current
      if (!file) return { blob: await packedAs(new Blob([text], { type: `${mime};charset=utf-8` }), name) }
      const { bytes, encoding, unfit } = writeText(new Uint8Array(await file.bytes.arrayBuffer()), file.form, text)
      // when it happens, not with every save of a host that saves after every change
      const said = () => {
        if (unfit && !saidUtf8.current) setToast(tRef.current.source.savedUtf8(unfit))
        saidUtf8.current = !!unfit
      }
      // a source file keeps the type it came with (`application/json`…)
      const type = (isCode && file.bytes.type.replace(/\s*;\s*charset=[^;]*/i, '')) || mime
      return { blob: await packedAs(new Blob([bytes as BlobPart], { type: `${type};charset=${encoding}` }), name), said }
    },
    [tRef, isCode],
  )
  const downloadText = async (text: string, mime: string, name: string) => {
    const { blob, said } = await textBlob(text, mime, name)
    download(blob, name)
    said?.()
  }
  // saving without onSave means downloading (a PDF file has nothing to save: it is downloaded as it is)
  const canSave = allowSave && (!!onSave || allowDownload) && !isPdf
  /** the protected document whose saved file was said to have no password */
  const [toldUnprotected] = useState(() => new WeakSet<DocumentClient>())
  /** what a save says of itself: when its edits were first saved, and who edits, when the host said so (never the "Me" of its comments) */
  const saveMark = () => {
    const by = givenName((props.comments || undefined)?.user) ?? givenName(props.collab?.user)
    // (a save with no edit since the last one gives the same time, so the same file: a host may save on a timer)
    // (in a room: the last batch of the others, not the revision, which one's own edit acknowledged moves on too)
    const of = `${saveSession.revision}.${room.current?.context(1)[0]?.seq ?? 0}`
    if (saveSession.marked?.of !== of) saveSession.marked = { of, time: new Date() }
    // (a source that was edited: what is built from it is new, though no edit reached the document itself)
    return { time: saveSession.marked.time, ...(by ? { by } : {}), ...(saveSession.source ? { edited: true } : {}) }
  }
  /** builds the file and hands it over: rejects when it was not stored */
  const writeFile = async (original: boolean, run: Running, keepTyped: boolean) => {
    // (not an error of the document shown: nothing is said of it)
    const closed = () => new Error('The document was closed before it was saved')
    try {
      await fileOps.current?.flush?.(keepTyped)
      if (!saveSession.live) throw closed()
      // the revision the file holds: noted again by what is read only after something else (see `sourceText`)
      let revision = 0
      const reading = () => {
        revision = saveSession.revision
        // (a download of the original is no save of what was edited)
        if (!original) run.read = revision
      }
      reading()
      // a source file as a Word document: its code as it is now, one code paragraph
      const { blob, said }: { blob: Blob; said?: () => void } =
        original && isCode
          ? { blob: await codeDocx(await sourceText(reading), codeLang) }
          : !original && saveFormat
            ? await textBlob(await sourceText(reading), PLAIN_FILE[saveFormat].mime, saveName)
            : { blob: await (saveSession.source && (previewStale() || !whole.has(client!)) ? fromSource() : client!.call('save', undefined, saveMark())) }
      if (!saveSession.live) throw closed()
      if (!original && onSave) await onSave(blob, saveName)
      else download(blob, original ? fileName : saveName)
      // (of a document that is closed nothing is shown any more: whoever waits for the save is told at once)
      if (saveSession.live && !original && !saveFormat) saveSession.core = await coreXml(blob)
      if (saveSession.live && (!original || !onSave)) {
        saveSession.stored = Math.max(saveSession.stored, revision)
        setUnsigned(signatureGone.current)
        saveSession.view?.publish()
      }
      if (saveSession.live) said?.()
      // said once for each document: a host may save after every change
      if (saveSession.live && client!.info?.encrypted && !toldUnprotected.has(client!)) {
        toldUnprotected.add(client!)
        setToast(tRef.current.password.savedWithout)
      }
    } catch (e) {
      if (saveSession.live) {
        onError?.(e as Error)
        console.error('[office-engine] save failed', e)
        setToast(errorText(e as Error))
      }
      throw e
    }
  }
  const startSave = (original: boolean, keepTyped = false) => {
    const run: Running = { done: Promise.resolve() }
    saveSession.running = run
    saveSession.view?.setSaving(true)
    run.done = writeFile(original, run, keepTyped)
      .finally(() => {
        saveSession.running = null
        if (saveSession.live) saveSession.view?.setSaving(false)
      })
      .then(() => {
        // (edited while it ran: still unsaved, which a host that saves when told so has to hear again)
        if (saveSession.live && dirtyNow.current && run.read !== undefined && run.read !== saveSession.revision) onDirtyRef.current?.(true)
      })
    return run.done
  }
  /** what is being typed, written: it is then an edit like any other (`keepTyped`: it is left where it is typed) */
  const written = (keepTyped?: boolean) => Promise.resolve(fileOps.current?.flush?.(keepTyped)).catch(() => {})
  /**
   * Settles when the work held now is stored, and rejects when it was not. A call while a save runs waits for it; if
   * there were edits since that save read the document, one more save follows, shared by all who waited. What is being
   * typed at the call is part of the work held then; what is typed later is not, and stays where it is typed.
   */
  const saveFile = (original = false, keepTyped = false): Promise<void> => {
    const { running } = saveSession
    const lost = (why: string) => Promise.reject(new Error(`${why}: the changes are not saved`))
    // nothing is open: nothing is held (a preview that failed leaves the source edited, and no document)
    if (!client || !saveSession.live) return saveSession.live && holdsWork() ? lost('No document is open') : Promise.resolve()
    if (original) return !running && allowDownload ? startSave(true) : Promise.resolve()
    if (!canSave) return holdsWork() ? lost('Saving is not allowed') : Promise.resolve()
    if (!running) return startSave(false, keepTyped)
    if (typingNow.current && !keepTyped) saveSession.held = written()
    return (saveSession.next ??= running.done
      .catch(() => {})
      .then(() => saveSession.held)
      .then(() => {
        saveSession.next = null
        if (running.read === saveSession.revision) return running.done
        if (!saveSession.live) throw new Error('The document was closed before it was saved')
        // (the latest: a preview of the edited source may have replaced the client since)
        return saveLatest.current(false, true)
      }))
  }
  const saveLatest = useLatest(saveFile)
  /** the viewer's own buttons and keys: a failure is said by the toast and the `error` event, not thrown at the page */
  const save = useCallback(() => saveLatest.current().catch(() => {}), [saveLatest])
  const selectAll = useRef<((fromPage: boolean) => void) | null>(null)
  const find = useRef<(() => void) | null>(null)
  // next to its source, the document is a preview: it is edited through the source (a source file's code is edited as text)
  // (and not while the document shown is older than the source: the preview to come would take the edit away)
  const docEditable = editing && canEdit && !codeShown && !isCode && !(hasSource && previewStale())
  /** set by a view that pictures can be dropped on (see useDropPictures) */
  const pictures = useRef<DropPictures | null>(null)
  const autoLinks = props.autoFormat !== false && props.autoFormat?.links !== false
  const autoLists = props.autoFormat !== false && props.autoFormat?.lists !== false
  const typography = props.autoFormat !== false && !!props.autoFormat?.typography
  const kept = useRef<KeptView>({})
  const api = useMemo<ViewerApi>(
    () => ({ bar: barEl, editable: docEditable, setDirty: setDocDirty, save, canDownload: allowDownload, client, fileOps, selectAll, find, ctl: viewCtl, headless, setTyping, setNoText, pictures, currency: props.currency, autoLinks, autoLists, typography, rebuilt, kept }),
    [barEl, docEditable, setDocDirty, save, allowDownload, client, viewCtl, headless, setTyping, props.currency, autoLinks, autoLists, typography, rebuilt],
  )

  const editSource = (text: string) => {
    setSource(text)
    saveSession.source++
    lastEdit.current = 'source'
    // (each time: saved since the last one, the source is unsaved again. Last: a host may save as it is told)
    setDirty(true)
    clearTimeout(reloadTimer.current)
    // (by the time it runs the host may have given another name: what it is built with is read then, not now)
    if (srcFormat) reloadTimer.current = setTimeout(() => previewLatest.current(text), 350)
  }
  /** the document built from the source as it is now takes the place of the one shown, once it is built */
  const showPreview = (text: string) => {
    const fmt = srcFormat!
    // opened as what it is, whatever its name says
    const n = asFormat(clientName || `document.${PLAIN_FILE[fmt].ext}`, fmt)
    const preview = new Blob([text], { type: `${PLAIN_FILE[fmt].mime};charset=utf-8` })
    // (the same document, shown anew: neither an edit of it nor a save)
    builtFrom.set(preview, saveSession.source)
    setOpened({ src: preview, name: n, label: clientName, picked: !!opened && (!opened.live || opened.picked), converted: true, live: true })
  }
  const previewLatest = useLatest(showPreview)
  // the pane closed while the page was held at an earlier text: the text as it is, whatever it shows. What cannot be
  // opened at all stays held, and the page says so (see below)
  useEffect(() => {
    if (!codeOpen && held && !held.error) showPreview(codeNow.current!)
  }, [codeOpen]) // eslint-disable-line react-hooks/exhaustive-deps
  // a source file's code as shown and edited: in LF, as a textarea holds it (saved in the file's own line breaks)
  const shownCode = useMemo(() => (isCode && code !== null ? code.replace(/\r\n?/g, '\n') : null), [isCode, code])
  /** an edit of a source file's code: what is saved (nothing is built from it) */
  const editCode = (text: string) => {
    setSource(text)
    setDirty(true)
  }
  // the source as a file of its own: what Save writes, or (a diagram) with the extension the file came with
  const sourceName = () => (saveFormat ? saveName : baseName + fileNameAs(clientName || 'document', srcFormat ?? 'text').ext)
  const dragSplit = (e: React.PointerEvent<HTMLDivElement>) => {
    const body = bodyRef.current
    if (!body) return
    e.preventDefault()
    const handle = e.currentTarget
    handle.setPointerCapture(e.pointerId)
    const r = body.getBoundingClientRect()
    const move = (ev: PointerEvent) => setSplit(Math.min(0.85, Math.max(0.15, stacked ? (ev.clientY - r.top) / r.height : (ev.clientX - r.left) / r.width)))
    const up = () => {
      handle.removeEventListener('pointermove', move)
      handle.removeEventListener('pointerup', up)
      handle.removeEventListener('pointercancel', up)
    }
    handle.addEventListener('pointermove', move)
    handle.addEventListener('pointerup', up)
    handle.addEventListener('pointercancel', up)
  }
  const rootRef = useRef<HTMLDivElement>(null)
  useCopiedPictures(rootRef, allowDownload)
  useFontsThere(rootRef, fonts)
  /**
   * A click on Save leaves the focus in the field it is in. What that field writes as it loses the focus is written
   * first, as when the button took the focus: a cell or a sheet's name being typed, a font size, the word an IME is
   * composing. Then the focus goes back to the field, unless its blur put it elsewhere (a cell gives it to its grid)
   * or the field went away with its edit (a sheet's name).
   */
  const saveFromBar = async () => {
    const root = rootRef.current
    const scope = root?.getRootNode() as Document | ShadowRoot | undefined
    const field = scope?.activeElement as HTMLElement | null | undefined
    if (root && field && root.contains(field) && isTextEntry(field)) {
      field.blur()
      // the field's edit renders before the focus goes back
      await new Promise((r) => setTimeout(r))
      const now = scope!.activeElement
      if ((!now || !root.contains(now)) && field.isConnected) field.focus({ preventScroll: true })
    }
    await save()
  }
  // ---- leaving the page ----
  // listened for only while there is something to lose: a listener that is always there keeps the page out of the
  // browser's back / forward cache
  const leaving = (props.warnBeforeLeaving ?? true) && (canSave || !!collab.collab) && holdsWork()
  useEffect(() => {
    if (!leaving) return
    const win = rootRef.current?.ownerDocument.defaultView ?? window
    const ask = (e: BeforeUnloadEvent) => {
      e.preventDefault()
      // (what browsers before `preventDefault` sufficed ask by)
      e.returnValue = ''
    }
    win.addEventListener('beforeunload', ask)
    return () => win.removeEventListener('beforeunload', ask)
  }, [leaving])
  // captureSelectAll: Ctrl/⌘+A from the rest of the page too (the viewer's own keys are handled in onKeyDown below)
  useEffect(() => {
    const root = rootRef.current
    if (!captureSelectAll || !root) return
    const on = (e: KeyboardEvent) => {
      if (e.defaultPrevented || !cmd(e) || e.altKey || e.shiftKey || keyOf(e) !== 'a') return
      const target = (e.composedPath()[0] ?? e.target) as Node | null
      if ((target && root.contains(target)) || isTextEntry(target) || !selectAll.current) return
      e.preventDefault()
      // from the page: selected, but the focus stays where it is (a host button, say)
      selectAll.current(true)
    }
    const doc = root.ownerDocument
    doc.addEventListener('keydown', on)
    return () => doc.removeEventListener('keydown', on)
  }, [captureSelectAll])

  // Ctrl/⌘+F after a click on something of the viewer that takes no focus (its title): the key goes to the page then. It is
  // the viewer's only when the reader was last in the viewer: the page around it keeps the browser's find.
  useEffect(() => {
    const root = rootRef.current
    if (!root) return
    const doc = root.ownerDocument
    let here = false
    const on = (e: Event) => {
      here = e.composedPath().includes(root)
    }
    const key = (e: KeyboardEvent) => {
      if (!here || e.defaultPrevented || !cmd(e) || e.altKey || e.shiftKey || keyOf(e) !== 'f') return
      if ((e.target !== doc.body && e.target !== doc.documentElement) || !find.current) return
      e.preventDefault()
      find.current()
    }
    doc.addEventListener('pointerdown', on, true)
    doc.addEventListener('focusin', on, true)
    doc.addEventListener('keydown', key)
    return () => {
      doc.removeEventListener('pointerdown', on, true)
      doc.removeEventListener('focusin', on, true)
      doc.removeEventListener('keydown', key)
    }
  }, [])

  // Ctrl/⌘+Alt+M: comment on the selection — from the viewer, or the page around it when nothing else has the focus
  // (a click on a slide shape leaves it on the page)
  const cmRef = useRef(cmCtl)
  cmRef.current = cmCtl
  useEffect(() => {
    const root = rootRef.current
    if (!root) return
    const on = (e: KeyboardEvent) => {
      const ctl = cmRef.current
      if (e.defaultPrevented || !cmd(e) || !e.altKey || e.shiftKey || keyOf(e) !== 'm' || !ctl?.canComment) return
      const target = (e.composedPath()[0] ?? e.target) as Node | null
      const doc = root.ownerDocument
      if (!(target && root.contains(target)) && target !== doc.body && target !== doc.documentElement) return
      e.preventDefault()
      ctl.start()
    }
    const doc = root.ownerDocument
    doc.addEventListener('keydown', on)
    return () => doc.removeEventListener('keydown', on)
  }, [])

  // ---- File menu ----
  const [toast, setToast] = useState<string | null>(null)
  const clearToast = useCallback(() => setToast(null), [])
  // the file opened but not whole (a CSV with more columns than a sheet holds): what is missing is said, not left to be found
  useEffect(
    () =>
      client?.on('warning', (w) => {
        if (w.unsigned) signatureGone.current = client
        setToast(w.text)
      }),
    [client],
  )
  // (a workbook's view says why any edit was not made; a picture put in a document or a slide has nobody else to say it)
  useEffect(() => (client?.kind === 'xlsx' ? undefined : collab.collab?.on('error', (e) => e.message === TOO_LARGE && setToast(tRef.current.collab.tooLarge))), [client, collab.collab, tRef])
  // a protected file is saved without its password: said when it opens, before anything is saved from it
  const unprotects = !!client?.info?.encrypted && canSave
  useEffect(() => {
    if (unprotects) setToast(tRef.current.password.notKept)
  }, [client, unprotects, tRef])
  const [confirm, setConfirm] = useState<{ message: string; run: () => void } | null>(null)
  const [renaming, setRenaming] = useState(false)
  const [details, setDetails] = useState(false)
  const [about, setAbout] = useState(false)
  const holdsWorkNow = useLatest(holdsWork)
  /** replaces the document, after confirmation when work would be lost */
  const replace = (message: string, run: () => void) => {
    const of = saveSession
    void written().then(() => {
      // (the host put another document there meanwhile)
      if (of.live) holdsWorkNow.current() ? setConfirm({ message, run }) : run()
    })
  }
  const show = useCallback((doc: Imported, edit = false) => {
    setRenamed(null)
    setOpened(doc)
    if (edit) setEditing(true)
  }, [])
  // a file opened to see whether it can be shown (File → Open, with unsaved changes) is given up with the document shown
  const trial = useRef<AbortController | null>(null)
  // (and so is the question whether to replace that document)
  useEffect(() => {
    if (opened?.live) return
    trial.current?.abort()
    setConfirm(null)
  }, [src, opened])
  useEffect(() => () => trial.current?.abort(), [])
  const canOpen = allowOpen && !props.collab
  /** a file dropped replaces the document only where the reader can do that by the File menu */
  const canDropOpen = toolbar && fileMenu && canOpen && allowEdit
  /** File → Open, also for a file dropped */
  const openFile = (file: File) =>
    replace(t.bar.replaceOpen(file.name), () => {
      // The document stays in use until the file is open (a password may be asked for, and take its time to check):
      // edits made meanwhile are not those that were agreed to be lost, so they are asked about too.
      const agreed = edits.current
      const showUnlessEdited = (doc: Imported) =>
        holdsWorkNow.current() && (edits.current !== agreed || typingNow.current) ? setConfirm({ message: t.bar.replaceOpen(file.name), run: () => show(doc) }) : show(doc)
      importFile(file, t.file.unsupported)
        .then(async (doc) => {
          // Unsaved changes go with the document shown: not for a file that does not open (a damaged one, a
          // protected one), of which the error would be all that is left. It is opened once to see, then shown.
          if (!holdsWorkNow.current()) return showUnlessEdited(doc)
          trial.current?.abort()
          const { signal } = (trial.current = new AbortController())
          try {
            const { client, password } = await openAsking(doc.src, { name: doc.name, worker, nativeOdf: props.nativeOdf, signal }, askPassword)
            client.destroy()
            if (!signal.aborted) showUnlessEdited({ ...doc, password })
          } catch (e) {
            if (!signal.aborted) throw e
          }
        })
        .catch((e: Error) => setToast(errorText(e)))
    })
  // while the page is held at an earlier text, what is made of the page is made of the text as typed, under the
  // reason it is not drawn. (An edit whose build is still to come is not held: until then, the 350 ms after the last
  // key and the build, print and downloads that go through the view give the page before it.)
  const heldOps = held && {
    get current(): FileOps | null {
      const ops = fileOps.current
      return (
        ops && {
          ...ops,
          print: undefined,
          printable: async () => ({
            size: 'auto',
            margin: '2cm',
            node: (
              <>
                <p style={{ color: '#9c2a2a', fontStyle: 'italic' }}>{held.why}</p>
                <pre style={{ whiteSpace: 'pre-wrap', fontFamily: "'Courier New', monospace" }}>{codeNow.current}</pre>
              </>
            ),
          }),
          text: async () => `${held.why}\n\n${codeNow.current}`,
        }
      )
    },
  }
  const fileActions = useFileActions({
    kind: client?.kind,
    ext: officeExt,
    base: baseName,
    canOpen,
    canImport: allowEdit && canEdit,
    canSave,
    canDownload: allowDownload && !!client,
    ops: heldOps || fileOps,
    noText,
    source: rebuilds
      ? { action: saveFormat === 'html' ? 'html' : 'text:md', ext: saveExt, download: async () => downloadText(await sourceText(undefined, true), PLAIN_FILE[saveFormat].mime, saveName) }
      : undefined,
    create: (kind: DocKind) =>
      replace(t.bar.replaceNew(t.newWhat[kind]), () => {
        const author = (props.comments || undefined)?.user?.name ?? props.collab?.user?.name
        newFile(kind, { author, ...props.newFile }, [t.locale, navigator.language]).then((src) => show({ src, name: t.untitled[kind] + EXT[kind], converted: false }, allowEdit), (e: Error) => setToast(e.message))
      }),
    open: openFile,
    save,
    downloadOriginal: () => saveFile(true).catch(() => {}),
    office: nativeOdt
      ? async () => {
          await fileOps.current?.flush?.()
          download(await client!.call('save', 'docx', saveMark()), `${baseName}.docx`)
        }
      : undefined,
    picture: isPicture
      ? {
          label: t.file.picture,
          ext: saveExt,
          download: async () => downloadText(await sourceText(), 'image/svg+xml', saveName),
        }
      : undefined,
    attachments: client?.info?.mail?.attachments.map((a, i) => ({
      name: a.name,
      size: fmtBytes(a.size),
      in: a.in,
      download: async () => download((await client.call('mail.attachment', i)) as Blob, a.name),
    })),
    rename: () => setRenaming(true),
    details: () => setDetails(true),
    about: props.about === false ? undefined : () => setAbout(true),
    close: props.onClose,
    extra: props.fileMenuItems ?? [],
    notify: setToast,
  })
  /** the document as it is now, from where its view failed: a document in its Office format, with the edits it has */
  const downloadUnseen = () => {
    const own = isCode ? PLAIN_FILE.text.mime : isPicture ? 'image/svg+xml' : undefined
    return (own ? sourceText(undefined, true).then((text) => downloadText(text, own, saveName)) : saveFile(true)).catch((e: Error) => {
      // (a failed save says so itself)
      if (own) setToast(errorText(e))
    })
  }
  // ---- files dragged onto the viewer ----
  // a file the viewer does not take, the browser opens in place of the page, with what was unsaved in it
  const onFileDrag = (e: DragEvent) => {
    const data = e.dataTransfer
    const root = rootRef.current
    // (the host took it, or what is dragged is no file: text and HTML are left to the editor)
    if (!root || !data || e.defaultPrevented || !Array.from(data.types).includes('Files') || !e.composedPath().includes(root)) return
    const target = e.composedPath()[0] as HTMLInputElement
    if (target.tagName === 'INPUT' && target.type === 'file') return
    e.preventDefault()
    // (an SVG file is a picture and a file that opens: a picture, to a document being edited)
    const isPicture = (type: string) => type.startsWith('image/')
    const opens = (type: string) => !isPicture(type) || (type === 'image/svg+xml' && !docEditable)
    // (under a dialog nothing is done; a picture goes only where it is dropped on the pages, a slide or the grid)
    const dialog = !!root.querySelector('.de-dialog-back, [aria-modal="true"]')
    const onDocument = e.composedPath().some((el) => (el as Element).hasAttribute?.('data-drop'))
    const canDrop = canDropOpen && !dialog
    const sheetPictures = docEditable && client?.kind === 'xlsx'
    const takesPictures = !dialog && onDocument && docEditable && (sheetPictures || !!pictures.current)
    if (e.type === 'dragover') {
      const items = Array.from(data.items).filter((i) => i.kind === 'file')
      data.dropEffect = items.some((i) => (takesPictures && isPicture(i.type)) || (canDrop && opens(i.type))) ? 'copy' : 'none'
      return
    }
    const files = Array.from(data.files)
    const dropped = takesPictures ? files.filter((f) => isPicture(f.type)) : []
    if (dropped.length) {
      if (sheetPictures) return setToast(t.file.dropSheet)
      if (dropped.length < files.length) setToast(t.file.dropPicturesOnly)
      pictures.current!(dropped, { x: e.clientX, y: e.clientY }).catch((err: Error) => setToast(err.message))
      return
    }
    const file = files.find((f) => opens(f.type))
    if (!file || !canDrop) return
    if (files.length > 1) setToast(t.file.dropOne(file.name))
    openFile(file)
  }
  const fileDrag = useLatest(onFileDrag)
  // on the window, as the events come up: a host that handles a drop, or stops it, on anything inside the window has
  // done so by then. (A listener of its own on the window added after this one runs after it, and is too late to.)
  useEffect(() => {
    const doc = rootRef.current?.ownerDocument
    const win = doc?.defaultView
    if (!doc || !win) return
    // a drag begun in this page is not a file from outside (a picture moved in the document has 'Files' too)
    let within = false
    const begun = () => (within = true)
    // (no pointer moves during a drag: one that does says it is over, also where `dragend` never came)
    const over = () => (within = false)
    const on = (e: DragEvent) => {
      if (!within) fileDrag.current(e)
    }
    doc.addEventListener('dragstart', begun, true)
    doc.addEventListener('dragend', over, true)
    doc.addEventListener('pointermove', over, true)
    win.addEventListener('dragover', on)
    win.addEventListener('drop', on)
    return () => {
      doc.removeEventListener('dragstart', begun, true)
      doc.removeEventListener('dragend', over, true)
      doc.removeEventListener('pointermove', over, true)
      win.removeEventListener('dragover', on)
      win.removeEventListener('drop', on)
    }
  }, [fileDrag])

  useEffect(() => {
    if (rootRef.current) watchInput(rootRef.current)
  }, [])
  /** whether `el` is in something of the viewer that `selector` names (a dialog of the host around the viewer is none) */
  const inside = (root: Element, el: Element, selector: string) => root.contains(el.closest(selector))
  // from one part of the viewer to another: in capture, before the view's or a field's own keys
  const onKeyDownCapture = (e: React.KeyboardEvent) => {
    const root = rootRef.current
    const target = e.target as HTMLElement
    // (an input method has its own use for F6 and the like)
    if (e.nativeEvent.isComposing) return
    // (a dialog of the viewer keeps the keyboard, and so does the show)
    if (!root?.contains(target) || inside(root, target, '.de-dialog-back, [role="dialog"], [role="alertdialog"], .de-present')) return
    const cycle = e.key === 'F6' && !e.altKey && !e.metaKey
    if (!cycle && !toolbarKey(e, isApple())) return
    if (cycle ? cycleRegion(root, e.shiftKey, undefined, true) : focusToolbar(root)) {
      e.preventDefault()
      e.stopPropagation()
    }
  }

  const onKeyDown = (e: React.KeyboardEvent) => {
    const root = rootRef.current
    // Escape on a bar or a panel: back to the document. (A popup open from a control there has the key first.)
    if (e.key === 'Escape' && !e.defaultPrevented && !e.nativeEvent.isComposing && root) {
      const at = e.target as HTMLElement
      const beside = at.closest('.de-bar, .de-ebar-host, .de-cm-panel, .de-tab-bar, .de-zoom, .de-outline')
      if (beside && !inside(root, at, '[role="dialog"], .de-tb-pop') && !at.closest('.de-tb-color')?.querySelector('[aria-expanded="true"]') && focusDocument(root) && activeIn(at) !== at) {
        // (used up only where it moved the keyboard: else it is a dialog's around the viewer)
        e.preventDefault()
        e.stopPropagation()
        return
      }
    }
    if (e.defaultPrevented || !cmd(e) || e.altKey || e.shiftKey) return
    const k = keyOf(e)
    // Ctrl/⌘+S in the source: the viewer's Save. And anywhere else in the viewer while a document is edited, where the
    // view did not take the key itself: on a sheet tab, a thumbnail, a button of the bar (never the browser's "save page").
    if (k === 's' && ((e.target as HTMLElement).closest?.('.de-src') || (editing && canSave && !!client))) {
      e.preventDefault()
      void save()
      return
    }
    // Ctrl/⌘+R that no editor took (a cell being typed in, a selected shape, a button of the bar has the keyboard): the page
    // is not loaded again over what is being edited, by a key that Word, Excel and PowerPoint give another meaning. A file
    // that is only shown (a PDF, a mail, a room still connecting) leaves the key to the browser
    if (k === 'r' && editing && canEdit && allowEdit) {
      e.preventDefault()
      return
    }
    if (k === 'a') {
      // from the viewer's own chrome: the document, not the whole page (text fields keep their own select-all)
      if (isTextEntry(e.target) || !selectAll.current) return
      e.preventDefault()
      selectAll.current(false)
    } else if (k === 'f') {
      // not from a dialog (it keeps the keyboard), nor from the source beside the document (it is not what the bar searches)
      if (!find.current || (e.target as HTMLElement).closest?.('[role=dialog], .de-src')) return
      e.preventDefault()
      find.current()
    } else if (k === 'p' && !allowDownload) {
      // with downloads disabled, the browser must not print (save) the page either: with or without the File menu
      e.preventDefault()
    } else if (!fileMenu) return
    else if (k === 'p') {
      e.preventDefault()
      fileActions.run('print')
    } else if (k === 'o' && canOpen) {
      e.preventDefault()
      fileActions.run('open')
    }
  }

  const pct = progress && progress.total > 0 ? Math.min(100, (progress.loaded / progress.total) * 100) : 0
  const busy = loading || (!!progress && pct < 100)
  // (a source file is shown as a document: it is not called one)
  const title = cleanName(renamed ?? clientName ?? (typeof src === 'string' ? decodeURIComponent(src.split(/[?#]/)[0].split('/').pop() ?? '') : (src as File | undefined)?.name) ?? '')

  // ---- controller: the viewer's part of the state, and its commands ----
  const editAllowed = !readOnly && !locked && !codeShown
  useEffect(() => {
    ctl.update({ kind: client?.kind ?? null, loading: busy, editing: docEditable, canEdit: !!client && editAllowed && canEdit, dirty, saving })
  }, [ctl, client, busy, docEditable, editAllowed, canEdit, dirty, saving])
  const commands = useRef({ editAllowed, commentsOnly, save: saveFile, fileActions, cmCtl })
  commands.current = { editAllowed, commentsOnly, save: () => saveFile(), fileActions, cmCtl }
  useIsoLayoutEffect(() => {
    return ctl.attachViewer({
      setEditing: (on) => {
        if (!on || commands.current.editAllowed || commands.current.commentsOnly) setEditing(on)
      },
      save: () => commands.current.save(),
      fileAction: (id) => commands.current.fileActions.run(id),
      toggleComments: (open) => commands.current.cmCtl?.toggle(open),
    })
  }, [ctl])
  useIsoLayoutEffect(() => viewCtl.activate(), [viewCtl])

  /** what the file is, in a word (the badge of the bar): "docx", "doc", "csv", "pages"… */
  const format = client && (client.info?.from ?? client.info?.converted ?? (isCode ? codeExt : client.info?.imported ? IMPORTED_BADGE[client.info.imported] : client.kind))

  // which dialogs are open; one that fails is closed, and what it was to do is said not to have been done
  const dialogs = [!!confirm, passwordPrompt?.n, renaming, details, about].join()
  const dialogFault = (e: Error) => {
    setConfirm(null)
    setRenaming(false)
    setDetails(false)
    setAbout(false)
    setPasswordPrompt(null)
    passwordPrompt?.spec.onCancel?.()
    setToast(e.message)
    partFault(e)
  }

  let body: ReactNode
  if (error) {
    body = (
      <div className="de-center">
        <div className="de-error" role="alert" lang={langOf(t)}>
          <strong>{t.bar.cannotOpen}</strong>
          <div>{errorText(error)}</div>
          {error instanceof PasswordError && (
            <PasswordButton onClick={retry} />
          )}
        </div>
      </div>
    )
  } else if (!client) {
    body = src || opened ? (
      <div className="de-center">
        <div className="de-spinner" />
        <div lang={langOf(t)}>{progress?.phase === 'download' && progress.total ? t.bar.downloading(fmtBytes(progress.loaded), fmtBytes(progress.total)) : t.bar.opening}</div>
      </div>
    ) : (
      <div className="de-center" lang={langOf(t)}>{t.bar.noDocument}</div>
    )
  } else if (isPicture) body = <PictureView key={clientKey(client)} client={client} />
  else if (isPdf) body = <PdfView key={clientKey(client)} client={client} pdfjs={props.pdfjs} initialZoom={zoom} notes={props.comments !== false} />
  else if (isCode)
    body =
      code === null || shownCode === null ? (
        <div className="de-center">
          <div className="de-spinner" />
        </div>
      ) : (
        <CodeView
          key={clientKey(client)}
          text={shownCode}
          language={codeLang}
          readOnly={!(editing && canEdit && allowEdit)}
          onChange={editCode}
          onCopy={() =>
            navigator.clipboard?.writeText(code).then(
              () => setToast(t.bar.codeCopied),
              () => setToast(t.bar.cannotCopy),
            )
          }
        />
      )
  else if (client.kind === 'docx') body = <DocxView key={clientKey(client)} client={client} initialZoom={zoom} />
  else if (client.kind === 'xlsx') body = <XlsxView client={client} />
  else body = <PptxView client={client} initialZoom={zoom} thumbnails={thumbnails} />

  return (
    <IconsProvider icons={props.icons}>
    <UIComponentsProvider components={props.components}>
    <div ref={rootRef} className={root.className + (headless ? ' de-headless' : '') + (className ? ` ${className}` : '')} style={root.style} onKeyDown={onKeyDown} onKeyDownCapture={onKeyDownCapture} onFocus={(e) => noteFocus(e.currentTarget, e.target)}>
      {toolbar && (
        <div className="de-bar">
          {/* (what the host puts in the bar is not in a boundary of the viewer: it may have its own around the viewer) */}
          <Guard of={client} onFault={partFault}>
          {client && <span className={`de-badge de-badge-${client.kind}`}>{format}</span>}
          {fileMenu && <FileMenu actions={fileActions} />}
          <span className="de-title" title={title}>
            {title}
          </span>
          <span className="de-status" lang={langOf(t)} ref={setStatusEl} hidden={!client} />
          {client && client.size > 0 && <span className="de-status" lang={langOf(t)}>{fmtBytes(client.size)}</span>}
          {client && props.collab && <CollabBar client={client} state={collab} />}
          </Guard>
          {toolbarExtra}
          <Guard of={client} onFault={partFault}>
          {client && hasSource && (
            <button
              type="button"
              lang={langOf(t)}
              className={'de-mode' + (codeShown ? ' de-mode-on' : '')}
              onClick={() => {
                // (a text older than the document is not offered for typing: what is typed into it would take the
                // document's edits away. The pane waits for the text built from the document)
                if (!codeShown && rebuilds && (lastEdit.current === 'doc' || (!!props.collab && lastEdit.current !== 'source'))) setSource(null)
                setCodeOpen((v) => !v)
              }}
              aria-pressed={codeShown}
              title={codeShown ? t.bar.codeHide : t.bar.codeShow}
              data-testid="de-code-toggle"
            >
              <Icon name="code" size={16} />
              {t.bar.code}
            </button>
          )}
          {cmCtl && (
            <button
              type="button"
              lang={langOf(t)}
              className={'de-mode de-cm-toggle' + (cmState.open ? ' de-mode-on' : '')}
              onClick={() => cmCtl.toggle()}
              title={cmCtl.canComment ? t.bar.commentsTitle(commentKeys(t)) : t.bar.comments}
              aria-pressed={cmState.open}
              data-testid="de-comments-toggle"
            >
              <Icon name="comment" size={16} />
              {t.bar.comments}
              {cmCount > 0 && <span className="de-cm-n">{cmCount}</span>}
            </button>
          )}
          {client && allowEdit && !readOnly && (!locked || (commentsOnly && !!cmCtl && cmOpts.canComment === undefined)) && !codeShown && (
            <button type="button" lang={langOf(t)} className={editing ? 'de-mode de-mode-on' : 'de-mode'} onClick={() => setEditing((v) => !v)} title={editing ? t.bar.toView : commentsOnly ? t.bar.toComment : t.bar.toEdit}>
              <Icon name={editing ? 'view' : commentsOnly ? 'commentAdd' : 'edit'} size={16} />
              {editing ? t.bar.view : commentsOnly ? t.edit.comment : t.bar.edit}
            </button>
          )}
          {client && canSave && ((editing && !readOnly && !locked) || dirty) && (
            // a click leaves the focus in the document (as the toolbar's buttons do), so Ctrl/⌘+Z goes on undoing there;
            // aria-disabled, not disabled, while it saves: a disabled button loses the focus to the page, out of the viewer
            // (a second click waits for the save that runs: see saveFile)
            <button
              type="button"
              lang={langOf(t)}
              className={dirty ? 'de-mode de-save-dirty' : 'de-mode'}
              aria-disabled={saving}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => void saveFromBar()}
              title={t.bar.saveTitle.replace('Ctrl+S', shortcut('mod+s', t))}
            >
              <Icon name="save" size={16} />
              {saving ? t.bar.saving : dirty || onSave ? t.bar.save : t.bar.download}
            </button>
          )}
          </Guard>
          <div className="de-progress" style={{ width: `${busy ? Math.max(pct, 3) : 100}%`, opacity: busy ? 1 : 0 }} />
        </div>
      )}
      {(toolbar || headless) && client && docEditable && <div className="de-ebar-host" ref={setBarEl} />}
      {/* with the pane closed, for as long as the page is not of the text there is: why, when that is the text which failed
          to open (not one since corrected, whose document is still to come) */}
      {!codeShown && held?.error && builtFrom.get(held.of as object) === saveSession.source && (
        <div className="de-src-notice" role="status" lang={langOf(t)}>
          {t.bar.pageHeld(held.why)}
        </div>
      )}
      {/* what the file says of its changes, where it is offered for editing */}
      {client && allowEdit && !readOnly && !codeShown && (locked || editing) && (protection || signed) && (
        <div className="de-src-notice de-protected" role="status">
          {[protection && t.bar.protectedBy[protection], signed && !locked && t.bar.signed].filter(Boolean).join(' ')}
          {/* (where the button that edits would be: without the bar the host has taken editing out) */}
          {locked && toolbar && !client.info?.protection?.password && (
            <button
              type="button"
              className="de-btn"
              onClick={() => {
                client.unlocked = true
                setUnlocked(client)
                setEditing(true)
              }}
            >
              {t.bar.editAnyway}
            </button>
          )}
        </div>
      )}
      <div className={'de-body' + (codeShown && stacked ? ' de-body-stacked' : '')} ref={bodyRef}>
        <Guard of={codeShown} onFault={partFault}>
        {codeShown && (
          <div className="de-src-pane" style={stacked ? { height: `${split * 100}%` } : { width: `${split * 100}%` }}>
            {code === null ? (
              <div className="de-center">
                <div className="de-spinner" />
              </div>
            ) : (
              <SourceEditor
                text={code}
                language={SOURCE_LANG[srcFormat!]?.[0] ?? 'text'}
                label={SOURCE_LANG[srcFormat!]?.[1]}
                onChange={editSource}
                readOnly={!allowEdit || !!props.collab}
                notice={held?.why ?? (lastEdit.current === 'doc' ? t.bar.sourceStale : undefined)}
                onCopy={() =>
                  navigator.clipboard?.writeText(code).then(
                    () => setToast(t.bar.sourceCopied),
                    () => setToast(t.bar.cannotCopy),
                  )
                }
                onDownload={allowDownload ? () => void downloadText(code, PLAIN_FILE[srcFormat!].mime, sourceName()).catch((e: Error) => setToast(e.message)) : undefined}
              />
            )}
          </div>
        )}
        {codeShown && (
          <div
            className="de-split-handle"
            lang={langOf(t)}
            role="separator"
            aria-orientation={stacked ? 'horizontal' : 'vertical'}
            aria-label={t.bar.resizeSource}
            aria-valuenow={Math.round(split * 100)}
            aria-valuemin={15}
            aria-valuemax={85}
            tabIndex={0}
            onPointerDown={dragSplit}
            onKeyDown={(e) => {
              const d = e.key === (stacked ? 'ArrowUp' : 'ArrowLeft') ? -0.05 : e.key === (stacked ? 'ArrowDown' : 'ArrowRight') ? 0.05 : 0
              if (!d) return
              e.preventDefault()
              setSplit((v) => Math.min(0.85, Math.max(0.15, v + d)))
            }}
          />
        )}
        </Guard>
        <div className="de-main" ref={mainRef}>
          <ViewerContext.Provider value={api}>
            <CommentsContext.Provider value={cmCtl}>
              <StatusContext.Provider value={statusEl}>
                <FontsContext.Provider value={fonts}>
                  <Guard
                    of={`${client ? clientKey(client) : ''} ${docEditable}`}
                    onFault={(e) => {
                      noView.current = client
                      partFault(e)
                    }}
                    fallback={(e, again, box) => <DrawFault error={e} again={again} box={box} edited={dirty && allowDownload} download={client && allowDownload ? () => void downloadUnseen() : undefined} />}
                  >
                    {body}
                  </Guard>
                </FontsContext.Provider>
              </StatusContext.Provider>
            </CommentsContext.Provider>
          </ViewerContext.Provider>
        </div>
        <Guard of={client} onFault={partFault}>
          {client && collab.collab && <PeerOverlay client={client} collab={collab.collab} />}
        </Guard>
        <Guard of={cmState.open} onFault={partFault}>
          {cmCtl && cmState.open && <CommentsPanel ctl={cmCtl} />}
        </Guard>
      </div>
      <Guard of={toast} onFault={partFault}>{toast && <Toast text={toast} onDone={clearToast} />}</Guard>
      {fileActions.cancel && (
        <div className="de-toast de-preparing" role="status">
          {t.file.preparing}
          <button type="button" className="de-btn" onClick={fileActions.cancel}>
            {t.common.cancel}
          </button>
        </div>
      )}
      <Guard of={dialogs} onFault={dialogFault}>
      {confirm && <ConfirmDialog title={t.bar.discardTitle} message={confirm.message} ok={t.bar.discardOk} onOk={confirm.run} onClose={() => setConfirm(null)} />}
      {passwordPrompt && <PromptDialog key={passwordPrompt.n} spec={passwordPrompt.spec} onClose={() => setPasswordPrompt(null)} />}
      {renaming && client && (
        <PromptDialog
          spec={{
            title: t.bar.renameTitle,
            label: t.bar.renameLabel,
            initial: baseName,
            ok: t.bar.renameOk,
            onOk: (v) => {
              const typed = v.trim().replace(/[\\/:*?"<>|]+/g, ' ')
              // (the extension typed along is not doubled; one that is another of the file's format is the one meant)
              const own = saveFormat && !isCode ? fileNameAs(typed, saveFormat) : null
              const meant = own && own.base && own.base + own.ext === typed
              const ends = [officeExt, saveExt].find((e) => e && typed.toLowerCase().endsWith(e.toLowerCase()))
              const base = bareName || meant || !ends ? typed : typed.slice(0, -ends.length)
              if (!base) return
              const next = meant || bareName ? base : base + saveExt
              setRenamed(next)
              props.onRename?.(next)
            },
          }}
          onClose={() => setRenaming(false)}
        />
      )}
      {details && client && (
        <DetailsDialog
          saved={saveSession.core}
          client={client}
          file={[
            [t.details.name, saveName, true],
            [
              t.details.type,
              client.info?.from
                ? t.details.viewOnly(t.from[client.info.from])
                : client.info?.converted && !nativeOdt
                  ? t.details.openedAs(t.converted[client.info.converted], t.kind[client.kind])
                  : isCode
                    ? codeLanguage ? `${t.imported.code} (${codeLanguage})` : t.imported.code
                    : client.info?.imported
                      ? t.details.openedAs(t.imported[client.info.imported], t.kind[client.kind])
                      : nativeOdt
                        ? t.converted.odt
                        : t.kind[client.kind],
            ],
            ...(client.size > 0 ? [[t.details.fileSize, fmtBytes(client.size)] as [string, string]] : []),
            ...(client.info?.encrypted ? [[t.password.detail, t.password.detailValue] as [string, string]] : []),
            ...(dirty ? [[t.details.status, t.details.unsaved] as [string, string]] : []),
          ]}
          stats={fileOps.current?.stats() ?? []}
          onClose={() => setDetails(false)}
        />
      )}
      {about && <AboutDialog format={client && format ? (format === client.kind ? format : `${format}, shown as ${client.kind}`) : undefined} onClose={() => setAbout(false)} />}
      </Guard>
    </div>
    </UIComponentsProvider>
    </IconsProvider>
  )
}
