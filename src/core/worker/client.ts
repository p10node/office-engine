import { passwordError } from '../filetype'
import { opaque } from '../draw/opaque'
import { isCfb } from '../legacy/cfb'
import { isWebImage } from '../opc'
import { drawsStored, storedPixels } from '../stored'
import { pictureUrl } from '../svgfile'
import { sourceError, type DocSource } from '../source'
import type { Events, Evt, FileKind, Methods, OpenParams, OpenResult, Req, Res } from './protocol'
import { Engine } from './engine'
import { defaultWorker } from '#default-worker'

export interface OpenOptions extends OpenParams {
  /** Custom worker factory (e.g. for strict CSP setups). Pass `false` to run on the main thread. */
  worker?: (() => Worker) | false
  /** Download / parse progress, including progress emitted while opening. */
  onProgress?: (p: Events['progress']) => void
  /**
   * Gives up an open that is under way: its worker is ended (and with it the download and the reading), the promise
   * rejects. Nothing happens once the document is open: it is closed with `destroy()`.
   */
  signal?: AbortSignal
}

type Listener<K extends keyof Events> = (data: Events[K]) => void

/**
 * `src` as its whole address, from the page's. What is no address stays as written: its file then fails alone, when
 * text first asks for it (`font:error`), and the other files of the call are set.
 */
function wholeAddress(src: string): string {
  try {
    return new URL(src, document.baseURI).href
  } catch {
    return src
  }
}

// The bundled worker in a browser build, none elsewhere (see `default-worker.ts`).
let defaultWorkerFactory: (() => Worker) | undefined = defaultWorker

/** Registers the worker factory used when none is passed to `DocumentClient.open`. */
export function setDefaultWorker(factory: () => Worker) {
  defaultWorkerFactory = factory
}

/**
 * Main-thread handle to a document living in a Web Worker.
 * Parsing, unzipping and formatting never block the UI thread.
 */
export class DocumentClient {
  kind!: FileKind
  name?: string
  size = 0
  info!: OpenResult
  /** `OpenParams.dateOrder` of the file opened: what an import into it takes too (the viewer's) */
  dateOrder?: 'dmy' | 'mdy'
  /** that order is this reader's own (the viewer's locale), not one the host gives everyone */
  readerDateOrder?: boolean
  private worker?: Worker
  private engine?: Engine
  private seq = 0
  private pending = new Map<number, { resolve: (v: unknown) => void; reject: (e: Error) => void }>()
  private listeners = new Map<keyof Events, Set<(d: unknown) => void>>()
  private urls = new Map<string, Promise<string>>()
  private destroyed = false

  /** the document was closed (`destroy`): every call now fails with "Document closed" */
  get closed(): boolean {
    return this.destroyed
  }

  private constructor(opts: OpenOptions) {
    const factory = opts.worker === false ? undefined : opts.worker ?? defaultWorkerFactory
    if (factory) {
      this.worker = factory()
      this.worker.onmessage = (e: MessageEvent<Res | Evt>) => this.onMessage(e.data)
      this.worker.onerror = (e) => {
        const err = new Error(e.message || 'Worker failed to start')
        for (const p of this.pending.values()) p.reject(err)
        this.pending.clear()
      }
    } else {
      this.engine = new Engine((event, data) => this.onMessage({ event, data }))
    }
  }

  static async open(src: DocSource, opts: OpenOptions = {}): Promise<DocumentClient> {
    const client = new DocumentClient(opts)
    const { worker: _w, onProgress, signal, ...params } = opts
    if (onProgress) client.on('progress', onProgress)
    let payload: Blob | ArrayBuffer | string
    if (typeof src === 'string' || src instanceof URL) payload = new URL(String(src), globalThis.location?.href).href
    else if (src instanceof Uint8Array) payload = src.slice().buffer as ArrayBuffer
    // (the worker takes the buffer over: a file that may ask for a password is copied, to be opened again with one)
    else payload = src instanceof ArrayBuffer && src.byteLength >= 8 && isCfb(new Uint8Array(src, 0, 8)) ? src.slice(0) : src
    // (ending the worker rejects the call below)
    const abort = () => client.destroy()
    if (signal?.aborted) abort()
    else signal?.addEventListener('abort', abort, { once: true })
    try {
      client.dateOrder = params.dateOrder
      client.info = await client.call('open', payload, params)
      // (given up while an engine on this thread, which cannot be ended, went on reading)
      if (client.destroyed) throw new Error('Document closed')
    } catch (e) {
      client.destroy()
      throw e
    } finally {
      signal?.removeEventListener('abort', abort)
    }
    client.kind = client.info.kind
    client.name = client.info.name
    client.size = client.info.size
    return client
  }

  private onMessage(msg: Res | Evt) {
    if ('event' in msg) {
      const set = this.listeners.get(msg.event)
      if (set) for (const fn of set) fn(msg.data)
      return
    }
    const p = this.pending.get(msg.id)
    if (!p) return
    this.pending.delete(msg.id)
    if (msg.ok) p.resolve(msg.result)
    else p.reject(passwordError(msg.code) ?? sourceError(msg.code, msg.error) ?? new Error(msg.error))
  }

  /**
   * Set by a collaboration session: sees every call first and handles the ones that change the
   * document (returns a promise), or returns undefined to let the call through unchanged.
   */
  interceptor?: (method: keyof Methods, args: unknown[]) => Promise<unknown> | undefined

  /**
   * A protected document (`info.protection`) is changed all the same: set by *Edit anyway*. Its tracked changes are
   * accepted and rejected as a whole (`docx.settle`) only then, whoever asks
   */
  unlocked = false

  call<M extends keyof Methods>(method: M, ...args: Parameters<Methods[M]>): Promise<ReturnType<Methods[M]>> {
    if (method === 'docx.settle' && args[1] !== null && this.info?.protection && !this.unlocked) return Promise.reject(new Error('The document is protected: its tracked changes are not accepted or rejected'))
    if (this.interceptor && !this.destroyed) {
      const r = this.interceptor(method, args)
      if (r) return r as Promise<ReturnType<Methods[M]>>
    }
    return this.direct(method, ...args)
  }

  /**
   * Set by a collaboration session: whether what has to wait for the others can be made now, and word of it changing;
   * when what came in from them so far is in the document, and told; how many changes made here wait for the others
   * (their callers are not answered until then), and word of the changes on their way being more or fewer
   */
  link?: { live(): boolean; watch(fn: (live: boolean) => void): () => void; idle(): Promise<void>; ordering(): number; pending(fn: () => void): () => void }

  /** calls the engine directly, bypassing `interceptor` */
  direct<M extends keyof Methods>(method: M, ...args: Parameters<Methods[M]>): Promise<ReturnType<Methods[M]>> {
    if (this.destroyed) return Promise.reject(new Error('Document closed'))
    // a worker has no page to resolve an address against: font files are named by their whole address
    if (method === 'fonts.set' && typeof document !== 'undefined' && Array.isArray(args[0])) {
      const fonts = args[0] as Parameters<Methods['fonts.set']>[0]
      ;(args as unknown[])[0] = fonts.map((f) => (typeof f?.src === 'string' ? { ...f, src: wholeAddress(f.src) } : f))
    }
    if (this.engine) return this.engine.call(method, args) as Promise<ReturnType<Methods[M]>>
    const id = ++this.seq
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve: resolve as (v: unknown) => void, reject })
      const transfer = args[0] instanceof ArrayBuffer ? [args[0]] : []
      this.worker!.postMessage({ id, method, args } satisfies Req, transfer)
    })
  }

  /** dispatches an event to listeners on this thread (e.g. remote changes applied by a collaboration session) */
  notify<K extends keyof Events>(event: K, data: Events[K]) {
    this.onMessage({ event, data })
  }

  on<K extends keyof Events>(event: K, fn: Listener<K>): () => void {
    let set = this.listeners.get(event)
    if (!set) this.listeners.set(event, (set = new Set()))
    set.add(fn as (d: unknown) => void)
    return () => set!.delete(fn as (d: unknown) => void)
  }

  /** of the addresses `mediaUrl` gave, those of pictures with no clear pixels */
  readonly opaque = new Set<string>()

  /**
   * Object URL for a package part (images, media). Cached per client; revoked on destroy. A photo of an Office document
   * comes without its EXIF turn: the stored pixels are what is meant there, on the screen and in any canvas.
   */
  mediaUrl(path: string): Promise<string> {
    let p = this.urls.get(path)
    if (!p) {
      p = this.call('part', path).then(async (blob) => {
        const url = await pictureUrl(drawsStored(this.info) ? await storedPixels(blob) : blob)
        if (opaque(new Uint8Array(await blob.slice(0, 65536).arrayBuffer()))) this.opaque.add(url)
        return url
      })
      this.urls.set(path, p)
    }
    return p
  }

  static canRender(path: string) {
    return isWebImage(path)
  }

  destroy() {
    if (this.destroyed) return
    this.destroyed = true
    this.worker?.terminate()
    this.engine?.dispose()
    for (const p of this.pending.values()) p.reject(new Error('Document closed'))
    this.pending.clear()
    for (const u of this.urls.values()) u.then((url) => URL.revokeObjectURL(url)).catch(() => {})
    this.urls.clear()
    this.listeners.clear()
  }
}
