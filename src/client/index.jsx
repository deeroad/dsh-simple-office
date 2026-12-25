/**
 * Browser half of dsh-simple-office.
 *
 * The right-sidebar document preview selects this renderer for `.docx` files.
 * It reads the document's bytes through the existing authorized workspace-file
 * Remote, loads the heavy DOCX editor as a package-local lazy chunk, and hands
 * the bytes to the editor without touching the host page's DOM or theme.
 */
import * as React from 'react'
import shellCss from './shell.css'
import { en, zh } from './strings.js'

/** Locale namespace and document-preview implementation id. */
const NS = 'simpleOffice'
const IMPL_ID = 'dsh-simple-office/docx'
const DOCX_CHUNK = './client.docx.js'
const FILE_PREFIX = 'dsh-resource://file/'

export const inject = [
  'slots',
  'locale',
  'documentPreviews',
  'remote',
  'remote.workspaceFiles',
  'theme',
]

/** One shared lazy-chunk request; a failed load is forgotten so Retry can fetch again. */
let editorModulePromise

function loadEditorModule() {
  if (editorModulePromise !== undefined) return editorModulePromise
  const pending = Promise.resolve()
    .then(() => require.async(DOCX_CHUNK))
    .catch((error) => {
      if (editorModulePromise === pending) editorModulePromise = undefined
      throw error
    })
  editorModulePromise = pending
  return pending
}

/**
 * Read the session file named by a `dsh-resource://file/session/...` address
 * without depending on host runtime packages.
 * @param {string} address - Complete file resource address.
 * @returns {{ sessionId: string, path: string } | null} Session and decoded path, or null.
 */
export function parseSessionFileAddress(address) {
  try {
    if (typeof address !== 'string' || !address.startsWith(FILE_PREFIX)) return null
    const end = address.search(/[?#]/)
    const parts = address.slice(FILE_PREFIX.length, end === -1 ? undefined : end).split('/')
    if (parts[0] !== 'session') return null
    const [encodedId, ...segments] = parts.slice(1)
    if (!encodedId || segments.length === 0) return null
    return { sessionId: decodeURIComponent(encodedId), path: segments.map(decodeURIComponent).join('/') }
  } catch {
    return null
  }
}

function errorMessage(error) {
  if (error instanceof Error) return error.message
  if (typeof error === 'string') return error
  if (error && typeof error.message === 'string') return error.message
  return ''
}

class EditorErrorBoundary extends React.Component {
  constructor(props) {
    super(props)
    this.state = { error: null }
  }

  static getDerivedStateFromError(error) {
    return { error }
  }

  componentDidCatch(error) {
    console.error('[dsh-simple-office] DOCX view crashed', error)
  }

  render() {
    if (this.state.error !== null) return this.props.fallback(this.state.error)
    return this.props.children
  }
}

function LoadingState({ label }) {
  return (
    <div className="dsh-simple-office-state" role="status" aria-live="polite">
      <span className="dsh-simple-office-spinner" aria-hidden="true" />
      <span>{label}</span>
    </div>
  )
}

function StateMessage({ title, hint, detail, actionLabel, onAction }) {
  return (
    <div className="dsh-simple-office-state" role="alert">
      <div className="dsh-simple-office-state-title">{title}</div>
      {hint ? <p className="dsh-simple-office-hint">{hint}</p> : null}
      {detail ? <code className="dsh-simple-office-detail">{detail}</code> : null}
      {onAction && actionLabel ? (
        <button type="button" className="dsh-simple-office-retry" onClick={onAction}>
          {actionLabel}
        </button>
      ) : null}
    </div>
  )
}

/**
 * Register the DOCX document-preview definition and its body.
 * @param {import('@deepseek-ai/cordis').Context} ctx - Client context carrying the injected services.
 */
export function apply(ctx) {
  ctx.effect(() => ctx.locale.register(NS, { zh, en }), 'dsh-simple-office: dictionaries')
  const boundT = ctx.locale.bind(NS)

  ctx.effect(() => ctx.documentPreviews.register({
    id: IMPL_ID,
    extensions: ['docx'],
    binaryExtensions: ['docx'],
    priority: 'extension',
    title: () => boundT('renderer.title'),
    loading: 'renderer',
    wrap: false,
  }), 'dsh-simple-office: docx preview definition')

  const theme = {
    subscribe: listener => ctx.on('theme/change', () => { listener() }),
    get: () => (ctx.theme.getTheme().active.colorScheme === 'dark' ? 'dark' : 'light'),
  }

  function DocxDocumentBody(props) {
    const { resourceAddress, content, t: injectedT } = props
    const tabInfo = props.useTabInfo()
    const tabSignal = tabInfo.tab.signal
    const colorMode = React.useSyncExternalStore(theme.subscribe, theme.get, theme.get)
    const t = React.useMemo(() => {
      if (typeof injectedT === 'function') return injectedT
      return (key) => {
        const dict = ctx.locale.getLocale().active.toLowerCase().startsWith('zh') ? zh : en
        return dict[key] ?? key
      }
    }, [injectedT])

    const request = content && content.kind === 'renderer' ? content : null
    const revision = request === null ? -1 : request.revision
    const contentKind = content ? content.kind : 'none'
    const requestRef = React.useRef(request)
    requestRef.current = request

    const [view, setView] = React.useState({
      phase: 'loading', bytes: null, error: '', revision: -1, problem: '',
    })
    const [editor, setEditor] = React.useState({ phase: 'loading', Component: null, error: '', retryable: false })
    const [editorAttempt, setEditorAttempt] = React.useState(0)

    React.useEffect(() => {
      let active = true
      setEditor({ phase: 'loading', Component: null, error: '', retryable: false })
      loadEditorModule().then(
        (module) => {
          if (!active) return
          const Component = module && module.DocxEditorBody
          if (typeof Component !== 'function') {
            // The chunk is already materialized and cached by DSH; retrying the same build cannot fix a missing export.
            setEditor({
              phase: 'error', Component: null, retryable: false,
              error: 'client.docx.js did not export DocxEditorBody',
            })
            return
          }
          setEditor({ phase: 'ready', Component, error: '', retryable: false })
        },
        (error) => {
          if (active) setEditor({ phase: 'error', Component: null, error: errorMessage(error), retryable: true })
        },
      )
      return () => { active = false }
    }, [editorAttempt])

    React.useEffect(() => {
      if (request === null) return undefined
      let active = true
      const controller = new AbortController()
      const abortFromTab = () => { controller.abort() }
      if (tabSignal.aborted) abortFromTab()
      else tabSignal.addEventListener('abort', abortFromTab, { once: true })

      setView({ phase: 'loading', bytes: null, error: '', revision: request.revision, problem: '' })
      const file = parseSessionFileAddress(resourceAddress)
      if (file === null) {
        if (requestRef.current) requestRef.current.failed()
        setView({ phase: 'error', bytes: null, error: '', revision: request.revision, problem: 'address' })
      } else {
        ctx.remote.workspaceFiles.readBytes(file.sessionId, file.path, {}, controller.signal).then(
          (result) => {
            if (!active || controller.signal.aborted) return
            if (result.ok) {
              if (requestRef.current) requestRef.current.loaded(result.value.version)
              setView({ phase: 'ready', bytes: result.value.data, error: '', revision: request.revision, problem: '' })
            } else {
              if (requestRef.current) requestRef.current.failed()
              setView({
                phase: 'error', bytes: null, error: errorMessage(result.error && result.error.message),
                revision: request.revision, problem: 'read',
              })
            }
          },
          (error) => {
            if (!active || controller.signal.aborted) return
            if (requestRef.current) requestRef.current.failed()
            setView({
              phase: 'error', bytes: null, error: errorMessage(error),
              revision: request.revision, problem: 'read',
            })
          },
        )
      }

      return () => {
        active = false
        controller.abort()
        tabSignal.removeEventListener('abort', abortFromTab)
      }
    }, [contentKind, revision, resourceAddress, tabSignal])

    const reloadDocument = () => {
      if (requestRef.current) requestRef.current.reload()
    }

    let body
    if (view.phase === 'error') {
      const addressProblem = view.problem === 'address'
      body = (
        <StateMessage
          title={t(addressProblem ? 'docx.badAddressTitle' : 'docx.readFailedTitle')}
          hint={t(addressProblem ? 'docx.badAddressHint' : 'docx.readFailedHint')}
          detail={view.error}
          actionLabel={addressProblem ? undefined : t('docx.retry')}
          onAction={addressProblem ? undefined : reloadDocument}
        />
      )
    } else if (view.phase === 'loading') {
      body = <LoadingState label={t('docx.loading')} />
    } else if (editor.phase === 'error') {
      body = (
        <StateMessage
          title={t('docx.editorFailedTitle')}
          hint={t('docx.editorFailedHint')}
          detail={editor.error}
          actionLabel={editor.retryable ? t('docx.retry') : undefined}
          onAction={editor.retryable ? () => { setEditorAttempt(value => value + 1) } : undefined}
        />
      )
    } else if (editor.phase === 'loading') {
      body = <LoadingState label={t('docx.loadingEditor')} />
    } else {
      const EditorBody = editor.Component
      body = (
        <EditorErrorBoundary
          key={`${view.revision}:${resourceAddress}`}
          fallback={error => (
            <StateMessage
              title={t('docx.crashedTitle')}
              hint={t('docx.crashedHint')}
              detail={errorMessage(error)}
              actionLabel={t('docx.retry')}
              onAction={reloadDocument}
            />
          )}
        >
          <EditorBody bytes={view.bytes} colorMode={colorMode} />
        </EditorErrorBoundary>
      )
    }

    return (
      <div className="dsh-simple-office-root">
        <style data-dsh-simple-office="shell">{shellCss}</style>
        {body}
      </div>
    )
  }

  ctx.effect(() => ctx.slots.inject('sidebar.right.tab.document', () => ctx.slots.register({
    name: 'sidebar.right.tab.document',
    key: IMPL_ID,
    locale: NS,
  }, DocxDocumentBody)), 'dsh-simple-office: docx preview body')
}
