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
const AI_QUOTE_LIMIT = 8000
const APPLY_FILE_STORAGE_KEY = 'dsh-simple-office:ai-apply-file'

function readApplyFilePreference() {
  try {
    if (typeof localStorage === 'undefined') return true
    return localStorage.getItem(APPLY_FILE_STORAGE_KEY) !== 'false'
  } catch {
    return true
  }
}

function writeApplyFilePreference(value) {
  try {
    if (typeof localStorage !== 'undefined') {
      localStorage.setItem(APPLY_FILE_STORAGE_KEY, value ? 'true' : 'false')
    }
  } catch {
    // Storage can be unavailable in private or restricted webviews.
  }
}

export const inject = [
  'slots',
  'locale',
  'documentPreviews',
  'remote',
  'remote.workspaceFiles',
  'theme',
  'sessions',
  'conversation',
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

/**
 * Shared selection + composer-action state between the document body, the
 * session-scoped composer bridge, and the root-scoped AI overlay.
 */
function createAiStore() {
  let snapshot = { selection: null, actionsRevision: 0 }
  const listeners = new Set()
  const actionSets = new Map()
  const fileReferences = new Map()
  const emit = () => {
    for (const listener of [...listeners]) listener()
  }
  return {
    subscribe(listener) {
      listeners.add(listener)
      return () => { listeners.delete(listener) }
    },
    getSnapshot() { return snapshot },
    setSelection(selection) {
      if (snapshot.selection === selection) return
      snapshot = { ...snapshot, selection }
      emit()
    },
    clearSelection(owner) {
      if (snapshot.selection === null) return
      if (owner !== undefined && snapshot.selection.owner !== owner) return
      snapshot = { ...snapshot, selection: null }
      emit()
    },
    setActions(sessionId, value) {
      const current = actionSets.get(sessionId)
      if (value === undefined) {
        if (current === undefined) return
        actionSets.delete(sessionId)
      } else {
        if (current === value) return
        actionSets.set(sessionId, value)
      }
      snapshot = { ...snapshot, actionsRevision: snapshot.actionsRevision + 1 }
      emit()
    },
    clearActions(sessionId, value) {
      if (actionSets.get(sessionId) !== value) return
      actionSets.delete(sessionId)
      snapshot = { ...snapshot, actionsRevision: snapshot.actionsRevision + 1 }
      emit()
    },
    actionsFor(sessionId) { return actionSets.get(sessionId) },
    setFileReference(sessionId, present) {
      if (!sessionId) return
      if (present) fileReferences.set(sessionId, true)
      else fileReferences.delete(sessionId)
    },
    clearFileReference(sessionId, present) {
      if (!sessionId || !present) return
      fileReferences.delete(sessionId)
    },
    hasFileReference(sessionId) { return fileReferences.get(sessionId) === true },
  }
}

/**
 * Insert a clearly labeled quote + instruction block at the composer's current
 * caret/selection end (DSH's insertQuote semantics), without replacing selected
 * draft text and without submitting. The sent block reads:
 *
 *   > <selected text>
 *   修改意见：<instruction>
 *
 * A source-file reference, when enabled, is inserted separately as a real DSH
 * reference chip before this block. The labeled instruction stays OUTSIDE the
 * atomic quote chip so the model can tell the quoted passage from the request.
 * @param {object} actions - The session's InputActions.
 * @param {{ text: string, summary?: object, instruction: string, instructionPrefix: string, truncatedNotice?: string }} payload - Selected text, composer summary, labeled instruction and optional truncation notice.
 * @returns {boolean} True when the quote (and, normally, the instruction) reached the draft.
 */
export function appendQuoteToComposer(actions, payload) {
  if (!actions) return false
  const text = String((payload && payload.text) || '').trim()
  const instruction = String((payload && payload.instruction) || '').trim()
  const prefix = String((payload && payload.instructionPrefix) || '').trim()
  if (text === '' || instruction === '') return false
  const truncation = (payload && payload.truncatedNotice) ? `\n${payload.truncatedNotice}` : ''
  const instructionLine = `${prefix}${instruction}${truncation}`
  try {
    const capture = () => {
      try {
        return typeof actions.captureInsertion === 'function' ? actions.captureInsertion() : null
      } catch {
        return null
      }
    }
    // Never pass a non-collapsed composer selection to insertText: DSH retains
    // the composer's selection when it loses focus, and replacing that span
    // would delete draft text the user did not ask us to touch.
    const collapse = (span) => {
      if (!span) return null
      const end = typeof span.end === 'number' ? span.end : span.start
      if (typeof end !== 'number') return span
      return { ...span, start: end, end }
    }
    const insertPlain = (text) => {
      if (typeof actions.insertText !== 'function') return false
      for (let attempt = 0; attempt < 2; attempt += 1) {
        const span = collapse(capture())
        if (!span) return false
        if (actions.insertText(text, span) !== false) return true
      }
      return false
    }
    // A separator is needed when there is draft content before the insertion
    // point (or a non-collapsed selection). We insert it after the selection
    // with a collapsed span, preserving that selection.
    const hasContentBeforeInsertion = () => {
      const span = capture()
      return Boolean(span && (
        (typeof span.start === 'number' && span.start > 0)
        || (typeof span.start === 'number' && typeof span.end === 'number' && span.end > span.start)
      ))
    }

    if (hasContentBeforeInsertion()) insertPlain('\n')

    let inserted = false
    if (typeof actions.insertQuote === 'function') {
      try {
        inserted = actions.insertQuote(text, payload && payload.summary) !== false
      } catch (error) {
        console.error('[dsh-simple-office] insertQuote failed', error)
        inserted = false
      }
    }
    if (inserted) {
      if (typeof actions.insertText === 'function') {
        let added = false
        for (let attempt = 0; attempt < 3 && !added; attempt += 1) {
          const span = collapse(capture())
          if (!span) break
          added = actions.insertText(`\n${instructionLine}`, span) !== false
        }
        if (!added) {
          console.error('[dsh-simple-office] quote was added but the instruction was not; it can be typed after the quote')
        }
      }
      return true
    }

    // A command claim or another composer lock can refuse the atomic chip; keep
    // the same content as plain text rather than losing the request.
    const quoted = text.split('\n').map(line => (line ? `> ${line}` : '>')).join('\n')
    return insertPlain(`${quoted}\n${instructionLine}`)
  } catch (error) {
    console.error('[dsh-simple-office] adding the quote failed', error)
    return false
  }
}

/**
 * Spell a path using DSH's `@file` mention grammar. Whitespace needs quotes;
 * characters the grammar cannot represent safely return null.
 * @param {string} value - Path from the opened document address.
 * @returns {string | null} `@path`/`@"path with spaces"`, or null when unrepresentable.
 */
export function formatFileMentionForPath(value) {
  const path = typeof value === 'string' ? value : ''
  if (path === '' || /[\u0000-\u001f\u007f-\u009f"]/u.test(path)) return null
  return /\s/u.test(path) ? `@"${path}"` : `@${path}`
}

function truncateSelectionText(text, limit) {
  if (text.length <= limit) return text
  let end = limit
  const unit = text.charCodeAt(end - 1)
  // Do not cut a UTF-16 surrogate pair in half.
  if (unit >= 0xD800 && unit <= 0xDBFF) end -= 1
  return text.slice(0, end)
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
  const ai = createAiStore()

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

    const file = React.useMemo(() => parseSessionFileAddress(resourceAddress), [resourceAddress])
    const selectionOwnerId = React.useId()
    const selectionContextRef = React.useRef({})
    selectionContextRef.current = {
      owner: selectionOwnerId,
      sessionId: props.sessionId ?? (file === null ? null : file.sessionId),
      visible: tabInfo.tab.visible,
      filePath: file === null ? 'document.docx' : file.path,
      fileName: file === null ? 'document.docx' : (file.path.split('/').pop() || file.path),
    }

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

    const publishSelection = React.useCallback((instance) => {
      const context = selectionContextRef.current
      if (!instance || !context.visible || !context.sessionId) {
        ai.clearSelection(context.owner)
        return
      }
      let text = ''
      let rect = null
      try {
        const range = typeof instance.getSelectionRange === 'function' ? instance.getSelectionRange() : null
        const collapsed = range !== null
          && range.anchor.blockId === range.head.blockId
          && range.anchor.offset === range.head.offset
        if (!range || collapsed) {
          ai.clearSelection(context.owner)
          return
        }
        text = typeof instance.query === 'function' ? instance.query({ type: 'selectedText' }) : ''
        rect = typeof instance.getCaretRect === 'function' ? instance.getCaretRect() : null
      } catch (error) {
        console.error('[dsh-simple-office] reading the selection failed', error)
        ai.clearSelection(context.owner)
        return
      }
      const normalized = typeof text === 'string' ? text.trim() : ''
      if (normalized === '' || !rect) {
        ai.clearSelection(context.owner)
        return
      }
      const truncated = normalized.length > AI_QUOTE_LIMIT
      const retain = typeof instance.retainSelection === 'function'
        ? () => {
            try {
              return instance.retainSelection()
            } catch (error) {
              console.error('[dsh-simple-office] retaining the selection failed', error)
              return null
            }
          }
        : null
      const release = typeof instance.releaseSelection === 'function'
        ? (pin) => {
            try {
              instance.releaseSelection(pin)
            } catch (error) {
              console.error('[dsh-simple-office] releasing the selection failed', error)
            }
          }
        : null
      ai.setSelection({
        owner: context.owner,
        sessionId: context.sessionId,
        filePath: context.filePath,
        fileName: context.fileName,
        text: truncated ? truncateSelectionText(normalized, AI_QUOTE_LIMIT) : normalized,
        originalLength: normalized.length,
        truncated,
        rect: { x: rect.x, y: rect.y, width: rect.width, height: rect.height, top: rect.top, right: rect.right, bottom: rect.bottom, left: rect.left },
        retain,
        release,
      })
    }, [])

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
      ai.clearSelection(selectionOwnerId)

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
    }, [contentKind, revision, resourceAddress, tabSignal, selectionOwnerId])

    // A hidden tab or a replaced editor must not leave a stale floating trigger.
    React.useEffect(() => () => {
      ai.clearSelection(selectionOwnerId)
    }, [view.phase, editor.phase, tabInfo.tab.visible, selectionOwnerId, ai])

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
      ai.clearSelection(selectionOwnerId)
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

    const canSave = dirty && !saving && !conflictBusy && !externalChange
    const handleEditorSave = () => { void saveDocument() }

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
            onSelectionChange={publishSelection}
            onSave={handleEditorSave}
            canSave={canSave}
          />
        </EditorErrorBoundary>
      )
    }

    const editorReady = view.phase === 'ready' && editor.phase === 'ready'
    const saveDisabled = !canSave
    const handleScrollCapture = () => {
      ai.clearSelection(selectionOwnerId)
    }

    return (
      <div className="dsh-simple-office-root" onKeyDownCapture={handleKeyDownCapture} onScrollCapture={handleScrollCapture}>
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
            <div className="dsh-simple-office-bar-actions">
            <button
              type="button"
              className="dsh-simple-office-icon-button"
              title={t('docx.refresh')}
              aria-label={t('docx.refresh')}
              onClick={reloadDocument}
              disabled={saving || conflictBusy}
            >
              <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" focusable="false">
                <path d="M20 11a8 8 0 0 0-13.7-5.7L4 8" />
                <path d="M4 4v4h4" />
                <path d="M4 13a8 8 0 0 0 13.7 5.7L20 16" />
                <path d="M20 20v-4h-4" />
              </svg>
            </button>
            <button
              type="button"
              className="dsh-simple-office-icon-button is-save"
              title={saving ? t('docx.saving') : t('docx.save')}
              aria-label={saving ? t('docx.saving') : t('docx.save')}
              disabled={saveDisabled}
              aria-keyshortcuts="Control+S Meta+S"
              onClick={() => { void saveDocument() }}
            >
              {saving ? (
                <span className="dsh-simple-office-spinner" aria-hidden="true" />
              ) : (
                <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" focusable="false">
                  <path d="M5 3h11l3 3v15H5z" />
                  <path d="M8 3v6h7V3" />
                  <rect x="8" y="13" width="8" height="8" rx="1" />
                </svg>
              )}
            </button>
            </div>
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

  function ComposerActionsBridge(props) {
    const sessionId = props.sessionId
    const inputActions = props.inputActions
    const hasFileReference = props.useInput(state => state.occurrences.some(occurrence => occurrence.appearance === 'file'))
    React.useEffect(() => {
      if (!sessionId || !inputActions) return undefined
      ai.setActions(sessionId, inputActions)
      return () => { ai.clearActions(sessionId, inputActions) }
    }, [sessionId, inputActions])
    React.useEffect(() => {
      if (!sessionId) return undefined
      ai.setFileReference(sessionId, hasFileReference)
      return () => { ai.clearFileReference(sessionId, hasFileReference) }
    }, [sessionId, hasFileReference])
    return null
  }

  function AiOverlay(props) {
    const snapshot = React.useSyncExternalStore(ai.subscribe, ai.getSnapshot, ai.getSnapshot)
    const t = typeof props.t === 'function'
      ? props.t
      : (key) => {
          const dict = ctx.locale.getLocale().active.toLowerCase().startsWith('zh') ? zh : en
          return dict[key] ?? key
        }
    // The renderer's global standard prop portals the modal beside the app root.
    const Portal = typeof props.useDocumentPortal === 'function' ? props.useDocumentPortal() : null
    const [dialog, setDialog] = React.useState(null)
    const [instruction, setInstruction] = React.useState('')
    const [dialogError, setDialogError] = React.useState('')
    const [applyFile, setApplyFile] = React.useState(readApplyFilePreference)
    const layerRef = React.useRef(null)
    const textareaRef = React.useRef(null)
    const previousFocusRef = React.useRef(null)
    const restoreFocusRef = React.useRef(false)
    const selectionPinRef = React.useRef(null)
    const titleId = React.useId()

    const selection = snapshot.selection
    const actions = selection === null ? undefined : ai.actionsFor(selection.sessionId)

    // A pinned selection keeps the original highlight visible while the dialog's
    // textarea has focus, so the user can still see what they are editing.
    const releaseSelectionPin = React.useCallback(() => {
      const held = selectionPinRef.current
      selectionPinRef.current = null
      if (held && typeof held.selection.release === 'function') held.selection.release(held.pin)
    }, [])

    React.useEffect(() => () => { releaseSelectionPin() }, [releaseSelectionPin])

    React.useEffect(() => {
      if (!dialog) return undefined
      previousFocusRef.current = typeof document === 'undefined' ? null : document.activeElement
      const frame = typeof requestAnimationFrame === 'function'
        ? requestAnimationFrame(() => { textareaRef.current?.focus() })
        : null
      return () => {
        if (frame !== null && typeof cancelAnimationFrame === 'function') cancelAnimationFrame(frame)
      }
    }, [dialog])

    React.useEffect(() => {
      if (dialog || !restoreFocusRef.current) return undefined
      restoreFocusRef.current = false
      const previous = previousFocusRef.current
      previousFocusRef.current = null
      if (previous && previous.isConnected && typeof previous.focus === 'function') previous.focus()
      return undefined
    }, [dialog])

    const openDialog = () => {
      if (!selection || !actions) return
      releaseSelectionPin()
      const pin = typeof selection.retain === 'function' ? selection.retain() : null
      selectionPinRef.current = pin === null || pin === undefined ? null : { selection, pin }
      setInstruction('')
      setDialogError('')
      restoreFocusRef.current = false
      setDialog(selection)
    }

    const closeDialog = (restoreFocus) => {
      releaseSelectionPin()
      restoreFocusRef.current = restoreFocus
      setDialogError('')
      setDialog(null)
    }

    const confirm = (sendNow) => {
      if (!dialog) return
      const composerActions = ai.actionsFor(dialog.sessionId)
      if (!composerActions) {
        setDialogError(t('ai.composerUnavailable'))
        return
      }
      const note = instruction.trim()
      if (note === '') return
      const source = dialog.filePath || dialog.fileName || 'document.docx'
      if (applyFile && !ai.hasFileReference(dialog.sessionId)) {
        const mention = formatFileMentionForPath(source)
        let added = false
        if (mention !== null) {
          try {
            const binding = ctx.sessions.binding(dialog.sessionId)
            if (binding !== undefined) {
              const sessionInput = ctx.conversation.input.for(binding.ctx)
              added = sessionInput.addReferences([{
                source: 'reference',
                ref: mention,
                label: dialog.fileName || source,
                appearance: 'file',
                clipboardText: mention,
              }])
            }
          } catch (error) {
            console.error('[dsh-simple-office] adding the file reference failed', error)
          }
        }
        if (!added) {
          setDialogError(t('ai.referenceFailed'))
          return
        }
      }
      const preview = dialog.text.length > 160 ? `${dialog.text.slice(0, 160)}…` : dialog.text
      const summary = {
        label: t('ai.quoteLabel'),
        title: source,
        detail: `${t('ai.selectedText')} · ${dialog.originalLength} ${t('ai.charUnit')}`,
        body: preview,
      }
      const inserted = appendQuoteToComposer(composerActions, {
        text: dialog.text,
        summary,
        instruction: note,
        instructionPrefix: t('ai.instructionPrefix'),
        truncatedNotice: dialog.truncated ? t('ai.quoteTruncated') : '',
      })
      if (!inserted) {
        setDialogError(t('ai.insertFailed'))
        return
      }
      if (sendNow === true && typeof composerActions.submit === 'function') {
        try {
          composerActions.submit()
        } catch (error) {
          console.error('[dsh-simple-office] submitting the composer failed', error)
        }
      }
      releaseSelectionPin()
      ai.clearSelection(dialog.owner)
      restoreFocusRef.current = false
      setDialog(null)
      setInstruction('')
      setDialogError('')
    }

    // Named, argument-free click handlers: a React click event must never be
    // mistaken for the sendNow flag.
    const handleAddToComposer = () => { confirm(false) }
    const handleSendNow = () => { confirm(true) }

    const handleLayerKeyDown = (event) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        event.stopPropagation()
        closeDialog(true)
        return
      }
      if (event.key !== 'Tab') return
      const root = layerRef.current
      if (!root) return
      const nodes = Array.from(
        root.querySelectorAll('button:not([disabled]), textarea:not([disabled])'),
      ).filter(node => node instanceof HTMLElement)
      if (nodes.length === 0) {
        event.preventDefault()
        return
      }
      const first = nodes[0]
      const last = nodes[nodes.length - 1]
      const active = typeof document === 'undefined' ? null : document.activeElement
      const index = active === null ? -1 : nodes.indexOf(active)
      if (event.shiftKey) {
        if (index <= 0) {
          event.preventDefault()
          last.focus()
        }
      } else if (index === -1 || index === nodes.length - 1) {
        event.preventDefault()
        first.focus()
      }
    }

    let aiButton = null
    if (selection && actions && selection.rect) {
      const viewportWidth = typeof window === 'undefined' ? 1024 : window.innerWidth
      const viewportHeight = typeof window === 'undefined' ? 768 : window.innerHeight
      const rect = selection.rect
      const anchorRight = typeof rect.right === 'number' ? rect.right : rect.x + (rect.width || 0)
      const anchorBottom = typeof rect.bottom === 'number' ? rect.bottom : rect.y + (rect.height || 0)
      const left = Math.min(Math.max(8, anchorRight + 4), Math.max(8, viewportWidth - 76))
      let top = anchorBottom + 6
      if (top + 30 > viewportHeight - 8) top = Math.max(8, rect.y - 36)
      aiButton = (
        <button
          type="button"
          className="dsh-simple-office-ai-button"
          style={{ left: `${left}px`, top: `${top}px` }}
          aria-label={t('ai.buttonAria')}
          aria-haspopup="dialog"
          onPointerDown={(event) => { if (event.pointerType === 'mouse') event.preventDefault() }}
          onMouseDown={(event) => { event.preventDefault() }}
          onClick={openDialog}
        >
          <svg
            className="dsh-simple-office-ai-icon"
            viewBox="0 0 24 24"
            fill="none"
            stroke="currentColor"
            strokeWidth="2"
            strokeLinecap="round"
            strokeLinejoin="round"
            aria-hidden="true"
            focusable="false"
          >
            <path d="M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z" />
            <circle cx="8.5" cy="11.5" r="0.8" fill="currentColor" stroke="none" />
            <circle cx="12" cy="11.5" r="0.8" fill="currentColor" stroke="none" />
            <circle cx="15.5" cy="11.5" r="0.8" fill="currentColor" stroke="none" />
          </svg>
          {t('ai.buttonLabel')}
        </button>
      )
    }

    let dialogNode = null
    if (dialog) {
      dialogNode = (
        <div
          ref={layerRef}
          className="dsh-simple-office-ai-layer"
          role="presentation"
          onKeyDownCapture={handleLayerKeyDown}
        >
          <div
            className="dsh-simple-office-ai-mask"
            aria-hidden="true"
            onMouseDown={(event) => {
              if (event.target === event.currentTarget) closeDialog(true)
            }}
          />
          <div
            className="dsh-simple-office-ai-dialog"
            role="dialog"
            aria-modal="true"
            aria-labelledby={titleId}
            tabIndex={-1}
          >
            <div className="dsh-simple-office-ai-header">
              <h2 id={titleId} className="dsh-simple-office-ai-title">{t('ai.dialogTitle')}</h2>
              <button
                type="button"
                className="dsh-simple-office-ai-close"
                aria-label={t('ai.dialogClose')}
                onClick={() => closeDialog(true)}
              >
                <span aria-hidden="true">×</span>
              </button>
            </div>
            <p className="dsh-simple-office-ai-source">
              <span className="dsh-simple-office-ai-source-path">
                {dialog.filePath || dialog.fileName}
              </span>
              <label className="dsh-simple-office-ai-checkbox">
                <input
                  type="checkbox"
                  checked={applyFile}
                  onChange={(event) => {
                    const next = event.target.checked
                    setApplyFile(next)
                    writeApplyFilePreference(next)
                  }}
                />
                <span>{t('ai.applyFileLabel')}</span>
              </label>
            </p>
            <textarea
              ref={textareaRef}
              className="dsh-simple-office-ai-textarea"
              rows={4}
              aria-label={t('ai.instructionPlaceholder')}
              value={instruction}
              placeholder={t('ai.instructionPlaceholder')}
              onChange={(event) => {
                setInstruction(event.target.value)
                if (dialogError !== '') setDialogError('')
              }}
            />
            {dialogError !== '' ? (
              <p className="dsh-simple-office-ai-error" role="alert">{dialogError}</p>
            ) : null}
            <div className="dsh-simple-office-ai-footer">
              <div className="dsh-simple-office-ai-actions">
                <button
                  type="button"
                  className="dsh-simple-office-button outline"
                  onClick={() => closeDialog(true)}
                >
                  {t('ai.cancel')}
                </button>
                <button
                  type="button"
                  className="dsh-simple-office-button primary"
                  onClick={handleAddToComposer}
                  disabled={instruction.trim() === ''}
                >
                  {t('ai.confirm')}
                </button>
                <button
                  type="button"
                  className="dsh-simple-office-button primary"
                  onClick={handleSendNow}
                  disabled={instruction.trim() === '' || typeof ai.actionsFor(dialog.sessionId)?.submit !== 'function'}
                >
                  {t('ai.sendNow')}
                </button>
              </div>
            </div>
          </div>
        </div>
      )
    }

    if (aiButton === null && dialogNode === null) return null
    const dialogWithStyle = dialogNode === null ? null : (
      <>
        {/* Keep the plugin's classes styled if the document body unmounted with this dialog open. */}
        <style data-dsh-simple-office="overlay">{shellCss}</style>
        {dialogNode}
      </>
    )
    return (
      <>
        {aiButton}
        {dialogWithStyle === null ? null : (Portal === null ? dialogWithStyle : <Portal>{dialogWithStyle}</Portal>)}
      </>
    )
  }

  ctx.effect(() => ctx.slots.inject('sidebar.right.tab.document', () => ctx.slots.register({
    name: 'sidebar.right.tab.document',
    key: IMPL_ID,
    locale: NS,
  }, DocxDocumentBody)), 'dsh-simple-office: docx preview body')

  ctx.effect(() => ctx.slots.inject('conversation.composer.dock', () => ctx.slots.register({
    name: 'conversation.composer.dock',
    id: 'dsh-simple-office.composer-actions',
    order: 900,
  }, ComposerActionsBridge)), 'dsh-simple-office: composer actions bridge')

  ctx.effect(() => ctx.slots.inject('shell.overlay', () => ctx.slots.register({
    name: 'shell.overlay',
    id: 'dsh-simple-office.ai',
    order: 100,
    locale: NS,
  }, AiOverlay)), 'dsh-simple-office: AI selection overlay')
}
