/**
 * Browser half of dsh-simple-office.
 *
 * The right-sidebar document preview selects this renderer for `.docx` files.
 * It reads the file's bytes through the existing authorized workspace-file
 * Remote, loads the DOCX editor as a package-local lazy chunk, and saves edits
 * back through the plugin's authenticated Host route. The live editor is kept
 * across automatic preview reloads while it has unsaved edits, so those reloads
 * surface as an explicit keep/reload choice instead of discarding work.
 */
import * as React from 'react'
import shellCss from './shell.css'
import { en, zh } from './strings.js'

/** Locale namespace and document-preview implementation id. */
const NS = 'simpleOffice'
const IMPL_ID = 'dsh-simple-office/docx'
const DOCX_CHUNK = './client.docx.js'
const FILE_PREFIX = 'dsh-resource://file/'
const SAVE_ROUTE = 'api/simple-office/save'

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
        <button type="button" className="dsh-simple-office-button outline" onClick={onAction}>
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
  const locale = {
    subscribe: listener => ctx.on('locale/change', () => { listener() }),
    get: () => ctx.locale.getLocale().active,
  }

  function DocxDocumentBody(props) {
    const { resourceAddress, content, t: injectedT } = props
    const tabInfo = props.useTabInfo()
    const tabSignal = tabInfo.tab.signal
    const colorMode = React.useSyncExternalStore(theme.subscribe, theme.get, theme.get)
    const activeLocale = React.useSyncExternalStore(locale.subscribe, locale.get, locale.get)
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

    const [view, setView] = React.useState({
      phase: 'loading', bytes: null, error: '', problem: '',
    })
    const viewRef = React.useRef(view)
    viewRef.current = view

    const [editor, setEditor] = React.useState({
      phase: 'loading', Component: null, error: '', retryable: false,
    })
    const [editorAttempt, setEditorAttempt] = React.useState(0)

    const [dirty, setDirty] = React.useState(false)
    const dirtyRef = React.useRef(false)
    const [saving, setSaving] = React.useState(false)
    const savingRef = React.useRef(false)
    const [saveError, setSaveError] = React.useState('')
    const [externalChange, setExternalChange] = React.useState(false)
    const [conflictBusy, setConflictBusy] = React.useState(false)
    const conflictBusyRef = React.useRef(false)
    conflictBusyRef.current = conflictBusy

    const requestRef = React.useRef(request)
    requestRef.current = request
    const pendingRequestRef = React.useRef(null)
    const editorRef = React.useRef(null)
    const baseVersionRef = React.useRef(undefined)
    const loadedAddressRef = React.useRef(null)

    // Load the editor chunk lazily and independently from the file bytes.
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

    // Read the current content revision, unless an editor with local edits must stay mounted.
    React.useEffect(() => {
      if (request === null) return undefined

      const sameAddress = loadedAddressRef.current === resourceAddress
      if (viewRef.current.phase === 'ready' && sameAddress) {
        if (savingRef.current) {
          pendingRequestRef.current = request
          return undefined
        }
        if (dirtyRef.current) {
          // The preview's automatic refresh replaced the content request. Keep the editor alive
          // and let the user choose between the external file and the local edits.
          pendingRequestRef.current = request
          setExternalChange(true)
          return undefined
        }
      }

      let active = true
      const controller = new AbortController()
      const abortFromTab = () => { controller.abort() }
      if (tabSignal.aborted) abortFromTab()
      else tabSignal.addEventListener('abort', abortFromTab, { once: true })

      dirtyRef.current = false
      savingRef.current = false
      conflictBusyRef.current = false
      pendingRequestRef.current = null
      editorRef.current = null
      baseVersionRef.current = undefined
      setDirty(false)
      setSaving(false)
      setExternalChange(false)
      setSaveError('')
      setConflictBusy(false)
      setView({ phase: 'loading', bytes: null, error: '', problem: '' })

      const file = parseSessionFileAddress(resourceAddress)
      if (file === null) {
        if (requestRef.current) requestRef.current.failed()
        loadedAddressRef.current = resourceAddress
        setView({ phase: 'error', bytes: null, error: '', problem: 'address' })
      } else {
        ctx.remote.workspaceFiles.readBytes(file.sessionId, file.path, {}, controller.signal).then(
          (result) => {
            if (!active || controller.signal.aborted) return
            if (result.ok) {
              baseVersionRef.current = result.value.version
              loadedAddressRef.current = resourceAddress
              pendingRequestRef.current = null
              if (requestRef.current) requestRef.current.loaded(result.value.version)
              setView({ phase: 'ready', bytes: result.value.data, error: '', problem: '' })
            } else {
              if (requestRef.current) requestRef.current.failed()
              loadedAddressRef.current = resourceAddress
              setView({
                phase: 'error', bytes: null, error: errorMessage(result.error && result.error.message),
                problem: 'read',
              })
            }
          },
          (error) => {
            if (!active || controller.signal.aborted) return
            if (requestRef.current) requestRef.current.failed()
            loadedAddressRef.current = resourceAddress
            setView({
              phase: 'error', bytes: null, error: errorMessage(error), problem: 'read',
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

    // Warn before a page reload/close would drop unsaved edits.
    React.useEffect(() => {
      if (!dirty || typeof window === 'undefined') return undefined
      const onBeforeUnload = (event) => {
        event.preventDefault()
        event.returnValue = ''
      }
      window.addEventListener('beforeunload', onBeforeUnload)
      return () => window.removeEventListener('beforeunload', onBeforeUnload)
    }, [dirty])

    const handleEditorReady = React.useCallback((instance) => {
      editorRef.current = instance
    }, [])

    const handleEditorChange = React.useCallback((change) => {
      // Load/refresh/recovery replacements are not local edits.
      if (change && change.source) return
      if (!dirtyRef.current) {
        dirtyRef.current = true
        setDirty(true)
      }
      setSaveError('')
    }, [])

    const reloadDocument = () => {
      if (savingRef.current || conflictBusyRef.current) return
      dirtyRef.current = false
      editorRef.current = null
      baseVersionRef.current = undefined
      pendingRequestRef.current = null
      setDirty(false)
      setExternalChange(false)
      setSaveError('')
      setView({ phase: 'loading', bytes: null, error: '', problem: '' })
      if (requestRef.current) requestRef.current.reload()
    }

    const keepLocalEdits = () => {
      if (savingRef.current || conflictBusyRef.current) return
      const file = parseSessionFileAddress(resourceAddress)
      if (file === null) {
        setSaveError(t('docx.badAddress'))
        return
      }
      conflictBusyRef.current = true
      setConflictBusy(true)
      ctx.remote.workspaceFiles.stat(file.sessionId, file.path, tabSignal).then(
        (result) => {
          if (tabSignal.aborted) return
          conflictBusyRef.current = false
          setConflictBusy(false)
          if (!result.ok) {
            console.error('[dsh-simple-office] could not read the external file version', result.error)
            setSaveError(t('docx.versionUnavailable'))
            return
          }
          baseVersionRef.current = result.value.version
          pendingRequestRef.current = null
          if (requestRef.current) requestRef.current.loaded(result.value.version)
          setExternalChange(false)
          setSaveError('')
        },
        (error) => {
          if (tabSignal.aborted) return
          conflictBusyRef.current = false
          setConflictBusy(false)
          console.error('[dsh-simple-office] could not read the external file version', error)
          setSaveError(t('docx.versionUnavailable'))
        },
      )
    }

    async function saveDocument() {
      if (!dirtyRef.current || savingRef.current || conflictBusyRef.current || externalChange) return
      const editor = editorRef.current
      const file = parseSessionFileAddress(resourceAddress)
      const expectedVersion = baseVersionRef.current
      if (!editor || typeof editor.save !== 'function') {
        setSaveError(t('docx.editorNotReady'))
        return
      }
      if (file === null) {
        setSaveError(t('docx.badAddress'))
        return
      }
      if (typeof expectedVersion !== 'string' || expectedVersion === '') {
        setSaveError(t('docx.versionUnavailable'))
        return
      }

      let before = null
      try {
        before = typeof editor.getDocumentHandle === 'function' ? editor.getDocumentHandle() : null
      } catch {
        before = null
      }

      savingRef.current = true
      setSaving(true)
      setSaveError('')
      let failureCode = ''

      try {
        const buffer = await editor.save()
        if (!(buffer instanceof ArrayBuffer) || buffer.byteLength === 0) {
          throw new Error('the editor returned no DOCX bytes')
        }
        const params = new URLSearchParams({
          sessionId: file.sessionId,
          path: file.path,
          expectedVersion,
        })
        const response = await fetch(`${SAVE_ROUTE}?${params.toString()}`, {
          method: 'POST',
          headers: { 'content-type': 'application/octet-stream' },
          body: buffer,
          signal: tabSignal,
        })
        let payload = null
        try {
          payload = await response.json()
        } catch {
          payload = null
        }
        if (!response.ok || !payload || payload.ok !== true) {
          failureCode = payload && typeof payload.code === 'string' ? payload.code : ''
          if (failureCode !== 'stale') {
            if (failureCode === 'sandbox' || failureCode === 'permission') {
              setSaveError(t('docx.saveDenied'))
            } else if (failureCode === 'not-found') {
              setSaveError(t('docx.fileMissing'))
            } else {
              const raw = payload && typeof payload.message === 'string' && payload.message !== ''
                ? payload.message
                : `HTTP ${response.status}`
              setSaveError(`${t('docx.saveFailed')} (${raw})`)
            }
          }
          console.error('[dsh-simple-office] save failed', {
            status: response.status,
            code: failureCode,
            message: payload && payload.message,
          })
          return
        }

        const newVersion = payload.version
        if (typeof newVersion !== 'string' || newVersion === '') {
          throw new Error('the save response did not include a new file version')
        }
        baseVersionRef.current = newVersion
        pendingRequestRef.current = null
        if (requestRef.current) requestRef.current.loaded(newVersion)

        let after = null
        try {
          after = editorRef.current && typeof editorRef.current.getDocumentHandle === 'function'
            ? editorRef.current.getDocumentHandle()
            : null
        } catch {
          after = null
        }
        // Edits made while the save was in flight belong to the next save.
        const unchanged = before !== null && after !== null
          && before.loadId === after.loadId && before.revision === after.revision
        if (unchanged) {
          dirtyRef.current = false
          setDirty(false)
        }
        setSaveError('')
      } catch (error) {
        if (tabSignal.aborted) return
        if (failureCode === '') {
          console.error('[dsh-simple-office] save request failed', error)
          setSaveError(t('docx.saveFailed'))
        }
      } finally {
        savingRef.current = false
        if (!tabSignal.aborted) {
          setSaving(false)
          // A content revision that arrived during the save is now either our own write
          // (settled through `loaded` above) or an external change that needs a choice.
          if (failureCode === 'stale' || pendingRequestRef.current !== null) {
            pendingRequestRef.current = null
            setExternalChange(true)
          }
        }
      }
    }

    const handleKeyDownCapture = (event) => {
      if (!(event.ctrlKey || event.metaKey) || event.altKey || event.shiftKey) return
      if (event.key.toLowerCase() !== 's') return
      event.preventDefault()
      event.stopPropagation()
      void saveDocument()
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
          key={resourceAddress}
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
          <EditorBody
            bytes={view.bytes}
            colorMode={colorMode}
            locale={activeLocale}
            onReady={handleEditorReady}
            onChange={handleEditorChange}
          />
        </EditorErrorBoundary>
      )
    }

    const editorReady = view.phase === 'ready' && editor.phase === 'ready'
    const saveDisabled = !dirty || saving || conflictBusy || externalChange

    return (
      <div className="dsh-simple-office-root" onKeyDownCapture={handleKeyDownCapture}>
        <style data-dsh-simple-office="shell">{shellCss}</style>
        {editorReady ? (
          <div className="dsh-simple-office-bar">
            <div className="dsh-simple-office-status">
              <span
                className="dsh-simple-office-dot"
                data-dirty={dirty ? 'true' : undefined}
                data-saving={saving ? 'true' : undefined}
                aria-hidden="true"
              />
              <span>{saving ? t('docx.saving') : dirty ? t('docx.unsaved') : t('docx.saved')}</span>
            </div>
            <button
              type="button"
              className="dsh-simple-office-button primary"
              onClick={() => { void saveDocument() }}
              disabled={saveDisabled}
              aria-keyshortcuts="Control+S Meta+S"
            >
              {saving ? t('docx.saving') : t('docx.save')}
            </button>
          </div>
        ) : null}
        {externalChange ? (
          <div className="dsh-simple-office-conflict" role="alert">
            <div className="dsh-simple-office-conflict-title">{t('docx.externalChangeTitle')}</div>
            <p className="dsh-simple-office-conflict-hint">{t('docx.externalChangeHint')}</p>
            <div className="dsh-simple-office-conflict-actions">
              <button
                type="button"
                className="dsh-simple-office-button outline"
                onClick={reloadDocument}
                disabled={saving || conflictBusy}
              >
                {t('docx.reloadDiscard')}
              </button>
              <button
                type="button"
                className="dsh-simple-office-button primary"
                onClick={keepLocalEdits}
                disabled={saving || conflictBusy}
              >
                {conflictBusy ? t('docx.conflictBusy') : t('docx.keepMine')}
              </button>
            </div>
          </div>
        ) : null}
        {saveError ? <div className="dsh-simple-office-save-error" role="alert">{saveError}</div> : null}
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
