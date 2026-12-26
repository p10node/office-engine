import { useEffect, useRef, useState } from 'react'
import { passwordError, PasswordError } from '../core/filetype'
import type { DocSource } from '../core/source'
import { DocumentClient, type OpenOptions } from '../core/worker/client'
import type { Events } from '../core/worker/protocol'

export interface DocumentState {
  client: DocumentClient | null
  error: Error | null
  loading: boolean
  progress: Events['progress'] | null
}

/**
 * Asks for the password of a file: `wrong` after one that did not fit. Null when none is given (the dialog was
 * cancelled), and once `signal` aborts: the file is no longer the one being opened.
 */
export type AskPassword = (wrong: boolean, signal: AbortSignal) => Promise<string | null>

/** `DocumentClient.open`, asking for a password until it fits; not given one, it fails with 'password-required' */
export async function openAsking(src: DocSource, options: OpenOptions & { signal: AbortSignal }, ask: AskPassword): Promise<{ client: DocumentClient; password?: string }> {
  let password = options.password
  for (;;) {
    try {
      return { client: await DocumentClient.open(src, { ...options, password }), password }
    } catch (e) {
      if (!(e instanceof PasswordError) || options.signal.aborted) throw e
      const given = await ask(e.code === 'wrong-password', options.signal)
      if (given === null) throw passwordError('password-required')
      password = given
    }
  }
}

/**
 * Opens a document in a worker and closes it on unmount / source change.
 * `keep`: on a source change, the document shown stays (and usable) until the next one is open — the live preview
 * of an edited source.
 * `ask`: asked for the password of a protected file (the document is `loading` meanwhile). Without it the state's `error`
 * is a `PasswordError`; set `options.password` to open the file again with one.
 */
export function useDocument(src: DocSource | null | undefined, options: OpenOptions = {}, keep = false, ask?: AskPassword): DocumentState {
  const [state, setState] = useState<DocumentState>({ client: null, error: null, loading: !!src, progress: null })
  const { name, worker, credentials, language, password, nativeOdf } = options
  const headersKey = options.headers ? JSON.stringify(options.headers) : ''
  const mailKey = options.mail ? JSON.stringify(options.mail) : ''
  const shown = useRef<DocumentClient | null>(null)
  // the mail texts and locale: the latest are what a document is opened with; a change opens a mail message shown
  // again (in the new words; it holds no edits), never another document, whose edits would be lost
  const mailRef = useRef(mailKey)
  mailRef.current = mailKey
  const openedMail = useRef(mailKey)
  const [mailReload, setMailReload] = useState(0)
  // how OpenDocument files are saved is settled when one is opened: a change opens nothing again (its edits would be lost)
  const odfRef = useRef(nativeOdf)
  odfRef.current = nativeOdf
  const keepRef = useRef(keep)
  keepRef.current = keep
  const askRef = useRef(ask)
  askRef.current = ask
  // the password typed for `src`, for as long as that is the source: opened again (other headers, another worker), the
  // file does not ask a second time. In memory only, and never given for another file, nor once the host gives another
  // password or takes its own back (`option`).
  const typed = useRef<{ src: DocSource; option?: string; password: string } | null>(null)
  /** the client shown from now on; the one before it is closed */
  const show = (c: DocumentClient | null) => {
    if (shown.current && shown.current !== c) shown.current.destroy()
    shown.current = c
  }
  useEffect(() => () => show(null), [])
  useEffect(() => {
    if (typed.current?.src !== src || typed.current?.option !== password) typed.current = null
    if (!src) {
      show(null)
      setState({ client: null, error: null, loading: false, progress: null })
      return
    }
    let live = true
    const mail = (openedMail.current = mailRef.current)
    if (keepRef.current && shown.current) setState((s) => ({ ...s, error: null, loading: true }))
    else {
      show(null)
      setState({ client: null, error: null, loading: true, progress: null })
    }
    // a load given up (another source, the viewer gone) ends its worker: a large file is not downloaded and read to the end for nothing
    const giveUp = new AbortController()
    const params = {
      name,
      worker,
      credentials,
      language,
      nativeOdf: odfRef.current,
      headers: headersKey ? JSON.parse(headersKey) : undefined,
      mail: mail ? JSON.parse(mail) : undefined,
      password: typed.current?.password ?? password,
      onProgress: (p: Events['progress']) => live && setState((s) => ({ ...s, progress: p })),
      signal: giveUp.signal,
    }
    const asking: AskPassword = (wrong, signal) => {
      setState((s) => ({ ...s, progress: null }))
      return askRef.current!(wrong, signal)
    }
    const opening = askRef.current ? openAsking(src, params, asking) : DocumentClient.open(src, params).then((client) => ({ client, password: params.password }))
    opening.then(
      ({ client: c, password: fits }) => {
        if (!live) return c.destroy()
        typed.current = fits === undefined || fits === password ? null : { src, option: password, password: fits }
        show(c)
        c.on('progress', (p) => live && shown.current === c && setState((s) => ({ ...s, progress: p })))
        setState((s) => ({ ...s, client: c, loading: false }))
      },
      (e: Error) => {
        if (!live) return
        typed.current = null
        show(null)
        setState({ client: null, error: e, loading: false, progress: null })
      },
    )
    return () => {
      live = false
      giveUp.abort()
    }
  }, [src, name, worker, credentials, headersKey, language, password, mailReload])
  // a mail message shown, opened in other words than the viewer's now (changed since, or while it was loading)
  useEffect(() => {
    if (state.client?.info?.mail && state.client === shown.current && openedMail.current !== mailKey) setMailReload((n) => n + 1)
  }, [mailKey, state.client])
  return state
}
