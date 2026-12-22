import { forwardRef, useEffect, useImperativeHandle, useRef, useState } from 'react'
import {
  ContextMenu, Dialog, ErrorBoundary, MenuBar, OnlineDialog, Ribbon, StatusBar, Toolbar,
  FileSession, downloadBlob, fetchOnline, saveOnline, useDirtyGuard, useI18n,
  type MenuDef, type OfficeApi, type OfficeProps, type OpenInput, type SaveTarget, type Package,
} from '@voffice/react-shared'
import {
  addr, cloneWorkbook, getCell, newSheet, newWorkbook, normSel, parseAddr, parseCsv, readXlsx,
  recalc, setCell, shiftFormula, styleIndex, writeXlsx, type Cell, type Sheet, type Workbook,
} from './engine'
import { SheetGrid, origin } from './SheetGrid'
import '../../rshared/src/style.css'

export type { OfficeApi, OfficeProps, OpenInput, SaveTarget }
export interface RExcelProps extends OfficeProps {
  onReady?: () => void
  onChange?: (dirty: boolean) => void
  onError?: (error: Error) => void
}

function inputCell(value: string, s?: number): Cell {
  if (!value) return { s }
  if (value.startsWith('=') && value.length > 1) return { s, f: value.slice(1) }
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(value) && Number.isFinite(+value)) return { s, t: 'n', v: +value }
  return { s, t: 's', v: value }
}

function insertDimension(sheet: Sheet, axis: 'r' | 'c', index: number) {
  const shift = (n: number) => n >= index ? n + 1 : n
  const moved = new Map<string, Cell>()
  for (const [key, cell] of sheet.cells) {
    const pos = parseAddr(key)!
    pos[axis] = shift(pos[axis])
    moved.set(addr(pos.r, pos.c), cell)
  }
  sheet.cells = moved
  const sizes = axis === 'r' ? 'rowHeights' : 'colWidths'
  sheet[sizes] = new Map(Array.from(sheet[sizes], ([i, size]) => [shift(i), size]))
  for (const m of sheet.merges) {
    if (axis === 'r') { m.r1 = shift(m.r1); m.r2 = shift(m.r2) }
    else { m.c1 = shift(m.c1); m.c2 = shift(m.c2) }
  }
}

export const RExcel = forwardRef<OfficeApi, RExcelProps>(function RExcel(
  { src, fileName = 'Book1.xlsx', readonly = false, onReady, onChange, onSave, onError }, ref,
) {
  const { t } = useI18n()
  const [name, setName] = useState(fileName)
  const [wb, setWorkbook] = useState(newWorkbook)
  const [saved, setSaved] = useState(wb.sheets)
  const [cursor, select] = useState(origin)
  const [busy, setBusy] = useState(false)
  const [message, setMessage] = useState('')
  const [showGrid, setShowGrid] = useState(true)
  const [zoom, setZoom] = useState(1)
  const [context, setContext] = useState<{ x: number; y: number } | null>(null)
  const [dialog, setDialog] = useState<'open' | 'save' | 'about' | null>(null)
  const picker = useRef<HTMLInputElement>(null)
  const pkg = useRef<Package | null>(null)
  const parts = useRef<string[]>([])
  const source = useRef<OpenInput | null>(null)
  const history = useRef<Workbook[]>([])
  const future = useRef<Workbook[]>([])
  const dirty = wb.sheets !== saved
  const locked = readonly || busy
  const sheet = wb.sheets[wb.active]
  const { r, c } = cursor
  const cell = getCell(sheet, r, c)
  const cellStyle = wb.styles[cell?.s ?? 0]
  useDirtyGuard(dirty)
  const [session] = useState(() => new FileSession())
  useEffect(() => { onChange?.(dirty) }, [dirty])

  function reset(book: Workbook, filename: string, input: OpenInput | null, original: Package | null, sheetParts: string[]) {
    session.replace()
    setBusy(false)
    source.current = input
    pkg.current = original
    parts.current = sheetParts
    history.current = []
    future.current = []
    setWorkbook(book)
    setSaved(book.sheets)
    select(origin)
    setName(filename)
    setMessage('')
  }

  async function open(input: OpenInput, requestedName?: string) {
    const currentOpen = session.beginOpen()
    try {
      setBusy(true)
      const file = input instanceof Blob
        ? { blob: input, name: requestedName ?? (input instanceof File ? input.name : 'Book1.xlsx') }
        : await fetchOnline(typeof input === 'string' ? { kind: 'http', url: input } : input)
      const filename = requestedName ?? file.name
      if (/\.(csv|txt|tsv)$/i.test(filename)) {
        const book = parseCsv(await file.blob.text(), /\.csv$/i.test(filename) ? ',' : '\t')
        if (!currentOpen()) return
        reset(book, filename.replace(/\.[^.]+$/, '.xlsx'), null, null, [])
      } else {
        const result = await readXlsx(new Uint8Array(await file.blob.arrayBuffer()))
        if (!currentOpen()) return
        recalc(result.wb)
        reset(result.wb, filename, input, result.pkg, result.sheetParts)
      }
      onReady?.()
    } catch (error) {
      if (!currentOpen()) return
      const failure = error instanceof Error ? error : new Error(String(error))
      setMessage(failure.message)
      onError?.(failure)
    } finally { if (currentOpen()) setBusy(false) }
  }

  const getBlob = () => writeXlsx(wb, { pkg: pkg.current ?? undefined, sheetParts: parts.current, format: name.split('.').pop()?.toLowerCase() })
  async function saveAs(requestedName = name) {
    const currentSave = session.beginSave()
    const blob = await getBlob()
    if (!currentSave()) return blob
    downloadBlob(blob, /\.[a-z0-9]+$/i.test(requestedName) ? requestedName : `${requestedName}.xlsx`)
    setSaved(wb.sheets)
    return blob
  }
  async function save() {
    if (await session.save(readonly ? null : source.current, name, getBlob, onSave, onError)) setSaved(wb.sheets)
  }
  const newDocument = () => reset(newWorkbook(), 'Book1.xlsx', null, null, [])
  const confirmReplace = () => !dirty || window.confirm(t('Discard unsaved changes in {0}?', name))
  const create = () => { if (confirmReplace()) newDocument() }
  const browse = () => picker.current?.click()
  useImperativeHandle(ref, () => ({ open, newDocument, getBlob, save, saveAs, name, dirty,
    saveTo: async (target, filename) => saveOnline(target, await getBlob(), filename ?? name),
  }))
  const loaded = useRef<OpenInput | undefined>(undefined)
  useEffect(() => {
    if (src && src !== loaded.current) { loaded.current = src; void open(src) }
  }, [src])

  function change(apply: (next: Workbook, sheet: Sheet) => void, continuing = false) {
    if (locked) return
    const next = cloneWorkbook(wb)
    apply(next, next.sheets[next.active])
    recalc(next)
    if (!continuing || wb.sheets === saved) {
      history.current.push(wb)
      if (history.current.length > 50) history.current.shift()
    }
    future.current = []
    setMessage('')
    setWorkbook(next)
  }

  function restore(from: Workbook[], to: Workbook[]) {
    if (locked) return
    const next = from.pop()
    if (!next) return
    to.push(wb)
    setWorkbook(next)
    select(origin)
  }
  const undo = () => restore(history.current, future.current)
  const redo = () => restore(future.current, history.current)
  const edit = (value: string, continuing: boolean) => change((_, target) => {
    value.replace(/\r\n/g, '\n').replace(/\n$/, '').split('\n').forEach((line, row) => {
      line.split('\t').forEach((part, col) => {
        const style = getCell(target, r + row, c + col)?.s
        setCell(target, r + row, c + col, inputCell(part, style))
      })
    })
  }, continuing)
  const range = normSel(cursor)
  const clear = () => change((_, target) => {
    for (const [key, cell] of target.cells) {
      const pos = parseAddr(key)!
      if (pos.r >= range.r1 && pos.r <= range.r2 && pos.c >= range.c1 && pos.c <= range.c2) {
        setCell(target, pos.r, pos.c, { s: cell.s })
      }
    }
  })
  function copy() {
    const lines: string[] = []
    for (let row = range.r1; row <= range.r2; row++) {
      const values: string[] = []
      for (let col = range.c1; col <= range.c2; col++) {
        values.push(String(getCell(sheet, row, col)?.v ?? ''))
      }
      lines.push(values.join('\t'))
    }
    return lines.join('\n')
  }
  function switchSheet(active: number) {
    setWorkbook({ ...wb, active })
    select(origin)
  }
  function addSheet() {
    change(next => {
      let n = next.sheets.length + 1
      while (next.sheets.some(s => s.name.toLowerCase() === `sheet${n}`)) n++
      next.active = next.sheets.push(newSheet(`Sheet${n}`)) - 1
    })
    select(origin)
  }
  function insert(axis: 'r' | 'c') {
    const last = axis === 'r' ? 1048575 : 16383
    if (Array.from(sheet.cells.keys()).some(key => parseAddr(key)![axis] >= last) ||
        sheet.merges.some(m => (axis === 'r' ? m.r2 : m.c2) >= last)) {
      setMessage(t('There is no room to shift cells at the edge of the worksheet.'))
      return
    }
    try {
      change((next, target) => {
        for (const owner of next.sheets) {
          for (const cell of owner.cells.values()) {
            if (cell.f != null) cell.f = shiftFormula(cell.f, owner.name, target.name, axis, cursor[axis])
          }
        }
        insertDimension(target, axis, cursor[axis])
      })
    } catch {
      setMessage(t('Cannot insert rows or columns without updating formula references.'))
    }
  }
  function format(key: 'bold' | 'italic' | 'underline' | 'currency') {
    if ((range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1) > 100000) {
      setMessage(t('Select at most 100,000 cells to format at once.'))
      return
    }
    change((next, target) => {
      const styles = new Map<number, number>()
      for (let row = range.r1; row <= range.r2; row++) {
        for (let col = range.c1; col <= range.c2; col++) {
          const original = getCell(target, row, col)
          const index = original?.s ?? 0
          let s = styles.get(index)
          if (s === undefined) {
            const base = wb.styles[index]
            const style = key === 'currency'
              ? { ...base, numFmt: '$#,##0.00' }
              : { ...base, font: { ...base?.font, [key]: !cellStyle?.font?.[key] } }
            s = styleIndex(next, style)
            styles.set(index, s)
          }
          setCell(target, row, col, { ...original, s })
        }
      }
    })
  }

  function calculateNow() {
    const next = cloneWorkbook(wb)
    recalc(next)
    if (!dirty) setSaved(next.sheets)
    setWorkbook(next)
    setMessage('')
  }
  const calculations = [
    { id: 'calcNow', label: t('Calculate Now'), run: calculateNow, disabled: busy },
    { id: 'calcSheet', label: t('Calculate Sheet'), run: calculateNow, disabled: busy },
  ]
  useEffect(() => {
    function onKey(event: KeyboardEvent) {
      if (busy || dialog || event.isComposing) return
      if (event.key === 'F9' && !event.ctrlKey && !event.metaKey && !event.altKey) {
        event.preventDefault()
        calculateNow()
        return
      }
      if (!(event.ctrlKey || event.metaKey)) return
      const key = event.key.toLowerCase()
      if (!event.altKey && !event.shiftKey && ['b', 'i', 'u'].includes(key)) {
        event.preventDefault()
        if (!locked) format(key === 'b' ? 'bold' : key === 'i' ? 'italic' : 'underline')
        return
      }
      if (!['s', 'z', 'y', 'n', 'o'].includes(key)) return
      event.preventDefault()
      if (event.target instanceof HTMLInputElement) event.target.blur()
      if (key === 's') void save()
      else if (key === 'z' && !event.shiftKey) undo()
      else if (key === 'y' || key === 'z') redo()
      else if (key === 'n') create()
      else browse()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  })

  const inserts = [
    { id: 'rows', label: t('Insert Rows'), run: () => insert('r') },
    { id: 'cols', label: t('Insert Columns'), run: () => insert('c') },
    { id: 'sheet', label: t('New Sheet'), run: addSheet },
  ]
  const formats = [
    { id: 'bold', label: t('Bold'), checked: cellStyle?.font?.bold, run: () => format('bold') },
    { id: 'italic', label: t('Italic'), checked: cellStyle?.font?.italic, run: () => format('italic') },
    { id: 'underline', label: t('Underline'), checked: cellStyle?.font?.underline, run: () => format('underline') },
    { id: 'currency', label: t('Currency'), run: () => format('currency') },
  ].map(item => ({ ...item, disabled: !!locked }))
  const view = [
    { id: 'grid', label: t('Gridlines'), checked: showGrid, run: () => setShowGrid(!showGrid) },
    { id: 'in', label: t('Zoom In'), run: () => setZoom(Math.min(2, zoom + 0.1)) },
    { id: 'out', label: t('Zoom Out'), run: () => setZoom(Math.max(0.5, zoom - 0.1)) },
  ]
  const about = () => setDialog('about')
  const menus: MenuDef[] = [
    { label: t('File'), items: [
      { label: t('New'), run: create }, { label: t('Open…'), run: browse }, { sep: true, label: '' },
      { label: t('Save'), run: save }, { label: t('Save As…'), run: async () => { await saveAs() } },
      { label: t('Print…'), run: () => window.print() },
    ] },
    { label: t('Edit'), items: [
      { label: t('Undo'), run: undo, disabled: locked || !history.current.length },
      { label: t('Redo'), run: redo, disabled: locked || !future.current.length },
      { label: t('Clear Contents'), run: clear, disabled: locked },
    ] },
    { label: t('View'), items: view },
    { label: t('Insert'), items: inserts.map(item => ({ ...item, disabled: locked })) },
    { label: t('Format'), items: formats },
    { label: t('Tools'), items: calculations },
    { label: t('Help'), items: [{ label: t('About Ledger'), run: about }] },
  ]
  const tools = [
    { id: 'new', label: t('New'), run: create }, { id: 'open', label: t('Open'), run: browse },
    { id: 'online-open', label: t('Online Open'), run: () => setDialog('open') },
    { id: 'save', label: t('Save'), run: save }, { id: 'undo', label: t('Undo'), run: undo },
    { id: 'redo', label: t('Redo'), run: redo }, { id: 'online-save', label: t('Online Save'), run: () => setDialog('save') },
    { id: 'about', label: t('About'), run: about }, ...inserts, { id: 'print', label: t('Print'), run: () => window.print() },
  ]
  return <ErrorBoundary><div className="vo-office">
    <div className="vo-title">Ledger — {name}{dirty ? ' *' : ''}</div>
    <input id="rexcel-file" ref={picker} hidden type="file" accept=".xlsx,.xlsm,.xltx,.xltm,.csv,.tsv,.txt" onChange={event => {
      const file = event.target.files?.[0]
      if (file && confirmReplace()) void open(file)
      event.target.value = ''
    }} />
    <MenuBar menus={menus} /><Toolbar items={tools} />
    <Ribbon tabs={[{ id: 'home', label: t('Home'), items: [...tools, ...formats] }, { id: 'insert', label: t('Insert'), items: inserts }, { id: 'view', label: t('View'), items: view }, { id: 'formulas', label: t('Formulas'), items: calculations }]} />
    <SheetGrid key={wb.active} wb={wb} cursor={cursor} select={select} readonly={locked} edit={edit} undo={undo} copy={copy} clear={clear}
      zoom={zoom} showGrid={showGrid} switchSheet={switchSheet} context={setContext} />
    <StatusBar>{busy ? t('Opening…') : message || `${sheet.name} · ${addr(r, c)} · ${cell?.v ?? ''}`}</StatusBar>
    {context && <ContextMenu {...context} onClose={() => setContext(null)} items={[
      { label: t('Cut'), disabled: locked, run: async () => { await navigator.clipboard.writeText(copy()); clear() } },
      { label: t('Copy'), run: () => navigator.clipboard.writeText(copy()) },
      { label: t('Paste'), disabled: locked, run: async () => edit(await navigator.clipboard.readText(), false) },
      { label: t('Clear Contents'), run: clear, disabled: locked }, ...inserts.map(item => ({ ...item, disabled: locked })),
    ]} />}
    {dialog === 'open' && <OnlineDialog mode="open" onClose={() => setDialog(null)} onSubmit={url => {
      setDialog(null)
      if (confirmReplace()) void open(url)
    }} />}
    {dialog === 'save' && <OnlineDialog mode="save" fileName={name} onClose={() => setDialog(null)} onSubmit={url => {
      setDialog(null)
      void saveOnline({ kind: 'presigned', url, putUrl: url }, getBlob(), name)
    }} />}
    {dialog === 'about' && <Dialog title={t('About Ledger')} onClose={() => setDialog(null)}><p>{t('Ledger is the VibeOffice spreadsheet editor.')}</p></Dialog>}
  </div></ErrorBoundary>
})
export default RExcel
