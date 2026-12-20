import { Activity, StrictMode, useEffect, useRef, useState } from 'react'
import { createRoot } from 'react-dom/client'
import { RWord } from '@voffice/rword'
import { RExcel } from '@voffice/rexcel'
import { RPptx } from '@voffice/rpptx'
import {
  FileDropZone, StartCenter, useDirtyGuard, useI18n, useLook, useRecentFiles,
  type OfficeApi, type RecentFile, type SuiteApp,
} from '@voffice/react-shared'
import '@voffice/rword/styles'
import '@voffice/react-shared/styles'

const apps = [
  { id: 'word', label: 'Quire', Editor: RWord, accept: '.docx,.docm,.dotx,.dotm,.txt,.md,.html,.htm' },
  { id: 'excel', label: 'Ledger', Editor: RExcel, accept: '.xlsx,.xlsm,.xltx,.xltm,.csv,.tsv' },
  { id: 'pptx', label: 'Lectern', Editor: RPptx, accept: '.pptx,.pptm,.ppsx,.ppsm,.potx,.potm' },
] as const
const accept = apps.map(app => app.accept).join(',')
type Request = { app: SuiteApp; input?: File | string; name?: string }

function App() {
  const [app, setApp] = useState<SuiteApp>('word')
  const [start, setStart] = useState(false)
  const [busy, setBusy] = useState(false)
  const [dirty, setDirty] = useState({ word: false, excel: false, pptx: false })
  const { look, setLook } = useLook()
  const { recent, remember, remove } = useRecentFiles()
  const { t } = useI18n()
  const picker = useRef<HTMLInputElement>(null)
  const active = useRef<OfficeApi>(null)
  const [request, setRequest] = useState<Request | null>(null)
  const failed = useRef(false)
  useDirtyGuard(apps.some(({ id }) => id !== app && dirty[id]))

  function dispatch(next: Request) {
    if (busy || request) return
    if (dirty[next.app] && !window.confirm(t('Discard unsaved changes in {0}?', apps.find(a => a.id === next.app)!.label))) return
    setStart(false)
    setApp(next.app)
    setRequest(next)
  }

  useEffect(() => {
    const editor = active.current
    if (!request || !editor || request.app !== app) return
    setRequest(null)
    if (!request.input) {
      editor.newDocument()
      return
    }
    const input = request.input
    const name = typeof input === 'string' ? request.name! : input.name
    failed.current = false
    setBusy(true)
    void editor.open(input, name).then(() => {
      if (!failed.current) remember({ name, app, url: typeof input === 'string' ? input : undefined })
    }).finally(() => setBusy(false))
  }, [app, request, remember])

  function open(file?: File) {
    if (!file) return
    const target = apps.find(a => a.accept.split(',').some(ext => file.name.toLowerCase().endsWith(ext)))
    if (target) dispatch({ app: target.id, input: file })
  }

  function browse(file?: RecentFile) {
    if (file?.url) {
      dispatch({ app: file.app, input: file.url, name: file.name })
      return
    }
    if (!picker.current) return
    picker.current.accept = apps.find(a => a.id === file?.app)?.accept ?? accept
    picker.current.click()
  }

  function reportError(error: Error) {
    failed.current = true
    window.alert(error.message)
  }

  return <div className="vo-react-host" data-look={look}>
    <header className="vo-host-bar">
      <strong>VibeOffice React</strong>
      {apps.map(({ id, label }) => <button key={id} disabled={busy} className={app === id ? 'active' : ''}
        aria-pressed={app === id} onClick={() => setApp(id)}>{label}{dirty[id] && ' *'}</button>)}
      <span />
      <button disabled={busy} onClick={() => setStart(true)}>Start Center</button>
      <select value={look} onChange={e => setLook(e.target.value as typeof look)}>
        <option value="classic">Classic</option><option value="paper">Paper</option><option value="paper2016">Paper 2016</option>
      </select>
    </header>
    <FileDropZone accept={accept} onFiles={files => open(files[0])}>
      <div className="vo-react-pane" inert={busy || start}>
        {apps.map(({ id, Editor }) => <Activity key={id} mode={id === app ? 'visible' : 'hidden'}>
          <Editor ref={id === app ? active : null} onError={reportError}
            onChange={value => setDirty(old => old[id] === value ? old : { ...old, [id]: value })} />
        </Activity>)}
      </div>
    </FileDropZone>
    {start && <div className="vo-react-start">
      <button autoFocus onClick={() => setStart(false)}>{t('Close')}</button>
      <StartCenter recent={recent} onOpen={() => browse()} onCreate={id => dispatch({ app: id })}
        onRecent={browse} onRemove={remove} />
    </div>}
    <input id="react-host-file" ref={picker} hidden type="file" accept={accept} onChange={e => {
      open(e.target.files?.[0])
      e.target.value = ''
    }} />
  </div>
}

createRoot(document.getElementById('root')!).render(<StrictMode><App /></StrictMode>)
