import { createElement } from 'react'
import { HandoffContext, type DocumentHandoff } from './react/documentHandoff'
import { createRoot, type Root } from 'react-dom/client'
import { DocViewer, type DocViewerProps } from './react/DocViewer'
import type { Icons } from './react/edit/Toolbar'
import { resolveStrings, type StringsOverride } from './react/strings'
import { createViewerController, type ViewerController } from './react/controller'
import type { FontSource } from './core/fonts'
import type { PdfJsSource } from './react/pdf/source'
import { unnamedUser } from './react/unnamed'

export type MountOptions = Omit<DocViewerProps, 'styleTarget'>

const THEMES = ['light', 'dark', 'auto'] as const

export interface MountedViewer {
  /** the viewer's state and commands (the one passed in `options.controller`, else its own) */
  controller: ViewerController
  update(next: Partial<MountOptions>): void
  destroy(): void
}

/** `detail` of the `save` event of `<office-viewer save="host">` */
export interface SaveEventDetail {
  /** the saved file, as DocViewer's `onSave` receives it */
  file: Blob
  /** its name, extension included */
  name: string
  /**
   * The page takes the file, and it counts as saved when `stored` resolves (rejected: the changes stay unsaved, and the
   * viewer says so). Only while the event is handled; a page that has the file at once may call `preventDefault()` instead.
   */
  waitUntil(stored: Promise<unknown>): void
}

/** Framework-free embedding: renders the viewer into `el`. */
export function mount(el: HTMLElement, options: MountOptions): MountedViewer {
  return mountViewer(el, options)
}

function mountViewer(el: HTMLElement, options: MountOptions, handoff?: DocumentHandoff): MountedViewer {
  let root: Root | null = createRoot(el)
  let props = options
  const ownController = createViewerController()
  let controller = options.controller ?? ownController
  const shadow = el.getRootNode() instanceof ShadowRoot ? (el.getRootNode() as ShadowRoot) : undefined
  const render = () => {
    const view = createElement(DocViewer, { ...props, controller, styleTarget: shadow })
    root?.render(handoff ? createElement(HandoffContext.Provider, { value: handoff }, view) : view)
  }
  render()
  return {
    get controller() { return controller },
    update(next) {
      props = { ...props, ...next }
      controller = props.controller ?? ownController
      render()
    },
    destroy() {
      root?.unmount()
      root = null
    },
  }
}

/**
 * Where there is no DOM (a server that imports the module to render the page it is used on) the class is still
 * defined, on a stand-in: importing must not throw. It is never constructed there (`defineElement` registers nothing).
 */
const ElementBase: typeof HTMLElement = typeof HTMLElement === 'undefined' ? (class {} as unknown as typeof HTMLElement) : HTMLElement

/**
 * `<office-viewer src="/file.xlsx" style="height:600px"></office-viewer>`
 * Rendered inside a shadow root so host page CSS cannot leak in.
 * Attributes: src, name, language (a source file's: "typescript", "py"…), editable, toolbar / thumbnails / save / download /
 * file-menu / open / about / capture-select-all / warn-before-leaving ("false" to turn off), native-odf (OpenDocument text files are saved as .odt), theme ("light" | "dark" | "auto"),
 * save="host" (the page receives the saved file, by the `save` event, in place of a download),
 * locale (BCP 47 tag for number/date formatting and numeric input: "de-DE" reads 1,5), fonts (a JSON list of `{ family, src, weight?, style?, unicodeRange? }` with URLs);
 * date-order ("dmy" | "mdy": which comes first in the dates of a CSV / TSV file that does not say it; see DocViewer `dateOrder`);
 * auto-format (what a document changes as it is typed: "links", "lists", "typography"; "false": nothing; without it: links and lists);
 * pdfjs (the address of pdf.js's module file, `…/build/pdf.min.mjs`, for PDF files);
 * real-time collaboration: collab (hub WebSocket URL), room, user (display name), base (snapshot seq `src` was opened at), keep-unsent ("false":
 * changes the room does not have yet are not kept on the device).
 * Properties: `file` (File/Blob/ArrayBuffer) for local data; `icons` (map or resolver, as DocViewer's `icons`);
 * `fonts` (as DocViewer's `fonts`, bytes too; over the attribute); `strings` (texts replacing the optional enclosing table or English).
 * `controller` (ViewerController) for state and commands; `headless` displays the document alone; `pdfjs` (as
 * DocViewer's `pdfjs`: the module, a function importing it, `{ module, assets }`; over the attribute).
 * Events: `load`, `error`, `comment`, `dirty` (`detail.dirty`: whether there are unsaved changes), `rename` (`detail.name`)
 * and, with `save="host"`, `save` (`SaveEventDetail`).
 */
export class OfficeViewerElement extends ElementBase {
  static observedAttributes = ['src', 'name', 'language', 'toolbar', 'thumbnails', 'editable', 'save', 'download', 'file-menu', 'open', 'about', 'capture-select-all', 'warn-before-leaving', 'theme', 'collab', 'room', 'user', 'base', 'keep-unsent', 'comments', 'locale', 'fonts', 'headless', 'pdfjs', 'native-odf', 'auto-format', 'date-order']
  private viewer?: MountedViewer
  private mountedIn?: Document
  private readonly handoff: DocumentHandoff = { moving: false }
  // a moved element's scroll containers start again from 0, and nothing can be read once it is out of the document
  private readonly scrolled = new WeakMap<Element, [number, number]>()
  private readonly onScroll = (e: Event) => {
    const el = e.target as Element
    this.scrolled.set(el, [el.scrollTop, el.scrollLeft])
  }
  private _file?: Blob | ArrayBuffer
  private _icons?: Icons
  private _strings?: StringsOverride
  private _fonts?: readonly FontSource[]
  private _pdfjs?: PdfJsSource
  // one function each for the element's life: a new one with every update would run the viewer's load effect again (a `load` event per update)
  private readonly onLoad: NonNullable<MountOptions['onLoad']> = (client) => this.dispatchEvent(new CustomEvent('load', { detail: { kind: client.kind, name: client.name } }))
  private readonly onError: NonNullable<MountOptions['onError']> = (error) => this.dispatchEvent(new CustomEvent('error', { detail: error }))
  private readonly onComment = (e: unknown) => this.dispatchEvent(new CustomEvent('comment', { detail: e }))
  /** what the last `dirty` event said */
  private dirty = false
  private readonly onDirtyChange: NonNullable<MountOptions['onDirtyChange']> = (dirty) => {
    this.dirty = dirty
    this.dispatchEvent(new CustomEvent('dirty', { detail: { dirty } }))
  }
  private readonly onRename: NonNullable<MountOptions['onRename']> = (name) => this.dispatchEvent(new CustomEvent('rename', { detail: { name } }))
  /** hands the saved file to the page: rejects when nobody takes it, so that work given to no one is not called saved */
  private readonly onSave: NonNullable<MountOptions['onSave']> = async (file, name) => {
    const waits: Promise<unknown>[] = []
    let handled = false
    const waitUntil = (stored: Promise<unknown>) => {
      if (handled) throw new Error('waitUntil was called after the save event was handled')
      waits.push(Promise.resolve(stored))
    }
    const detail: SaveEventDetail = { file, name, waitUntil }
    const taken = !this.dispatchEvent(new CustomEvent('save', { detail, cancelable: true })) || waits.length > 0
    handled = true
    // the viewer shows an error's message: the page's own where it gives one
    const notStored = (cause: unknown) => new Error(resolveStrings(this.getAttribute('locale') ?? undefined, this._strings).bar.notStored, { cause })
    if (!taken) {
      const why = 'No listener of the save event took the file (call preventDefault() or detail.waitUntil(promise) while it is handled)'
      console.error(`[office-engine] ${why}`)
      throw notStored(why)
    }
    await Promise.all(waits).catch((e: unknown) => {
      throw e instanceof Error && e.message ? e : typeof e === 'string' && e ? new Error(e) : notStored(e)
    })
  }
  /** the viewer's state and commands, the same object for the element's whole life */
  readonly controller = createViewerController()

  get file() {
    return this._file
  }
  set file(v: Blob | ArrayBuffer | undefined) {
    this._file = v
    this.sync()
  }

  get icons() {
    return this._icons
  }
  set icons(v: Icons | undefined) {
    this._icons = v
    this.sync()
  }
  get strings() {
    return this._strings
  }
  set strings(v: StringsOverride | undefined) {
    this._strings = v
    this.sync()
  }

  get fonts() {
    return this._fonts
  }
  set fonts(v: readonly FontSource[] | undefined) {
    this._fonts = v
    this.sync()
  }

  get pdfjs() {
    return this._pdfjs
  }
  set pdfjs(v: PdfJsSource | undefined) {
    this._pdfjs = v
    this.sync()
  }

  connectedCallback() {
    this.upgradeProperties()
    if (this.viewer) {
      if (this.mountedIn === this.ownerDocument) return this.restoreScroll()
      // another document: the viewer's listeners and selection belong to the old one
      this.handoff.moving = true
      this.unmount()
      this.handoff.moving = false
    }
    this.mountedIn = this.ownerDocument
    const shadow = this.shadowRoot ?? this.attachShadow({ mode: 'open' })
    const host = document.createElement('div')
    host.style.cssText = 'width:100%;height:100%'
    shadow.innerHTML = '<style>:host{display:block;height:480px;position:relative}</style>'
    shadow.appendChild(host)
    this.viewer = mountViewer(host, this.props(), this.handoff)
    shadow.addEventListener('scroll', this.onScroll, true) // added once: the same function again is ignored
  }

  disconnectedCallback() {
    // a move disconnects and connects again at once: tear down only what is still out of the document
    queueMicrotask(() => {
      if (!this.isConnected) this.unmount()
    })
  }

  private restoreScroll() {
    for (const el of this.shadowRoot!.querySelectorAll('*')) {
      const at = this.scrolled.get(el)
      if (at) [el.scrollTop, el.scrollLeft] = at
    }
  }

  private unmount() {
    this.viewer?.destroy()
    this.viewer = undefined
    if (this.shadowRoot) this.shadowRoot.innerHTML = ''
    if (!this.handoff.moving) this.closeDocument()
  }

  private closeDocument() {
    // a second move or a removal may come before React has taken the document
    if (this.handoff.current) {
      this.handoff.current.saveSession.live = false
      this.handoff.current.client.destroy()
      this.handoff.current = undefined
    }
    if (this.dirty) this.onDirtyChange(false)
  }

  /** a property set before the element was defined is an own property that hides the accessor: hand it over */
  private upgradeProperties() {
    const self = this as unknown as Record<string, unknown>
    for (const name of ['file', 'icons', 'strings', 'fonts', 'pdfjs']) {
      if (!Object.prototype.hasOwnProperty.call(this, name)) continue
      const value = self[name]
      delete self[name]
      self[name] = value
    }
  }

  attributeChangedCallback() {
    this.sync()
  }

  private props(): MountOptions {
    const src = this._file ?? this.getAttribute('src')
    if (this.handoff.current && this.handoff.current.src !== src) this.closeDocument()
    return {
      src,
      name: this.getAttribute('name') ?? undefined,
      language: this.getAttribute('language') || undefined,
      toolbar: this.hasAttribute('toolbar') ? this.getAttribute('toolbar') !== 'false' : undefined,
      thumbnails: this.getAttribute('thumbnails') !== 'false',
      editable: this.hasAttribute('editable') && this.getAttribute('editable') !== 'false',
      allowSave: this.getAttribute('save') !== 'false',
      allowDownload: this.getAttribute('download') !== 'false',
      fileMenu: this.getAttribute('file-menu') !== 'false',
      allowOpen: this.getAttribute('open') !== 'false',
      about: this.getAttribute('about') !== 'false',
      captureSelectAll: this.getAttribute('capture-select-all') !== 'false',
      warnBeforeLeaving: this.getAttribute('warn-before-leaving') !== 'false',
      nativeOdf: this.hasAttribute('native-odf') ? this.getAttribute('native-odf') !== 'false' : undefined,
      dateOrder: (['dmy', 'mdy'] as const).find((o) => o === this.getAttribute('date-order')),
      autoFormat: formatAttr(this.getAttribute('auto-format')),
      theme: THEMES.find((t) => t === this.getAttribute('theme')),
      icons: this._icons,
      locale: this.getAttribute('locale') ?? undefined,
      strings: this._strings,
      headless: this.hasAttribute('headless') && this.getAttribute('headless') !== 'false',
      controller: this.controller,
      fonts: this._fonts ?? fontsAttr(this.getAttribute('fonts')),
      pdfjs: this._pdfjs ?? (this.getAttribute('pdfjs') || undefined),
      collab:
        this.getAttribute('collab') && this.getAttribute('room')
          ? {
              transport: this.getAttribute('collab')!,
              room: this.getAttribute('room')!,
              base: Number(this.getAttribute('base')) || 0,
              user: this.getAttribute('user') ? { name: this.getAttribute('user')! } : unnamedUser('Guest'),
              keepUnsent: this.getAttribute('keep-unsent') !== 'false',
            }
          : undefined,
      comments:
        this.getAttribute('comments') === 'false'
          ? false
          : {
              user: this.getAttribute('user') ? { name: this.getAttribute('user')! } : undefined,
              onEvent: this.onComment,
            },
      onLoad: this.onLoad,
      onError: this.onError,
      onDirtyChange: this.onDirtyChange,
      onRename: this.onRename,
      onSave: this.getAttribute('save') === 'host' ? this.onSave : undefined,
    }
  }

  private sync() {
    this.viewer?.update(this.props())
  }
}

/** the `auto-format` attribute: the names of what is changed as it is typed */
function formatAttr(v: string | null): MountOptions['autoFormat'] {
  if (v === null) return undefined
  const names = v.toLowerCase().split(/[\s,]+/)
  return { links: names.includes('links'), lists: names.includes('lists'), typography: names.includes('typography') }
}

/** the `fonts` attribute: a JSON list of fonts by URL; anything else is ignored, with a warning */
function fontsAttr(v: string | null): FontSource[] | undefined {
  if (!v) return undefined
  try {
    const list = JSON.parse(v) as unknown
    if (Array.isArray(list)) return list.filter((f): f is FontSource => !!f && typeof f.family === 'string' && typeof f.src === 'string')
  } catch {
    // reported below
  }
  console.warn('[office-engine] the fonts attribute is not a JSON list of { family, src } objects; it is ignored')
  return undefined
}

export function defineElement(tag = 'office-viewer') {
  if (typeof customElements !== 'undefined' && !customElements.get(tag)) customElements.define(tag, OfficeViewerElement)
}

defineElement()

export { DocViewer }
export { VERSION } from './about'
