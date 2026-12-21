import { forwardRef, useEffect, useImperativeHandle, useRef, useState } from 'react'
import { ContextMenu, Dialog, ErrorBoundary, MenuBar, OnlineDialog, Ribbon, StatusBar, Toolbar, downloadBlob, fetchOnline, saveOnline, useDirtyGuard, type MenuDef, type OfficeApi, type OfficeProps, type OpenInput, type SaveTarget, type Package } from '@voffice/react-shared'
import { emu, newPresentation, newSlide, newTextShape, readPptx, writePptx, type Para, type Presentation, type Shape } from './engine'
import { SlideView, editable, placeholderPrompt } from './SlideView'
import '../../rshared/src/style.css'
export type { OfficeApi, OfficeProps, OpenInput, SaveTarget }
export interface RPptxProps extends OfficeProps { onReady?: () => void; onChange?: (dirty: boolean) => void; onSave?: (blob: Blob, name: string) => void; onError?: (error: Error) => void }

type Snapshot = { pres: Presentation; slideIndex: number; textIndex: number }
type Change = { before: Snapshot; after: Snapshot }
const lineText = (p: Para) => p.runs.map(r => r.text).join('')
const shapeText = (s: Shape) => s.text?.map(lineText).join('\n') ?? ''
const textBox = (p: Presentation) => newTextShape(p.slideW / 12, p.slideH / 8, p.slideW * 5 / 6, p.slideH * 3 / 4)
function blank() {
  const pres = newPresentation()
  pres.slides[0].shapes.push(textBox(pres))
  return pres
}

// Replace only the changed span. Text outside it keeps its original run formatting.
function editLine(p: Para, value: string): Para {
  const old = lineText(p)
  if (old === value) return p
  let start = 0, end = old.length, nextEnd = value.length
  while (start < end && old[start] === value[start]) start++
  while (end > start && nextEnd > start && old[end - 1] === value[nextEnd - 1]) { end--; nextEnd-- }
  const inserted = value.slice(start, nextEnd)
  let offset = 0
  const runs = p.runs.flatMap((run, i) => {
    const left = offset
    offset += run.text.length
    if (offset < start || left > end) return [run]
    const anchor = (left <= start && start < offset) || (start === old.length && i === p.runs.length - 1)
    const text = run.text.slice(0, Math.max(0, start - left)) + (anchor ? inserted : '') + run.text.slice(Math.max(0, end - left))
    return text ? [{ ...run, text }] : []
  })
  return { ...p, runs: runs.length ? runs : [{ ...p.runs[0], text: value }] }
}

function editParagraphs(paras: Para[], value: string): Para[] {
  const lines = value.split('\n')
  // Match the unchanged tail before assigning styles to inserted lines.
  let from = paras.length, to = lines.length
  while (from && to && lineText(paras[from - 1]) === lines[to - 1]) { from--; to-- }
  const changed = lines.slice(0, to).map((line, i) => {
    if (i < from) return editLine(paras[i], line)
    const template = paras[Math.max(0, from - 1)]
    return { ...template, runs: [{ ...template?.runs.at(-1), text: line }] }
  })
  return changed.concat(paras.slice(from))
}

export const RPptx = forwardRef<OfficeApi, RPptxProps>(function RPptx({ src, fileName = 'Presentation.pptx', readonly, onReady, onChange, onSave, onError }, ref) {
  const [name, setName] = useState(fileName)
  const [busy, setBusy] = useState('')
  const [context, setContext] = useState<{ x: number; y: number } | null>(null)
  const [dialog, setDialog] = useState<'open' | 'save' | 'about' | null>(null)
  const [show, setShow] = useState<number | null>(null)
  const [current, setCurrent] = useState<Snapshot>(() => ({ pres: blank(), slideIndex: 0, textIndex: 0 }))
  const { pres, slideIndex, textIndex } = current
  // Imperative callers can request a blob immediately after awaiting open(), before React commits.
  const modelRef = useRef(pres)
  const [saved, setSaved] = useState(pres)
  const dirty = pres !== saved
  useDirtyGuard(dirty)
  const slide = pres.slides[slideIndex]
  const shapes = slide.shapes.filter(editable)
  const shape = shapes[textIndex]
  const cropDialog = useRef<HTMLDialogElement>(null)
  const history = useRef<Change[]>([])
  const future = useRef<Change[]>([])
  const pkgRef = useRef<Package | null>(null)
  const partsRef = useRef<string[]>([])
  const sourceRef = useRef<OpenInput | null>(null)
  const fileInput = useRef<HTMLInputElement>(null)
  const pictureInput = useRef<HTMLInputElement>(null)
  const shapeInput = useRef<HTMLSelectElement>(null)
  const canvas = useRef<HTMLDivElement>(null)
  const chooseFile = () => fileInput.current?.click()
  const choosePicture = () => pictureInput.current?.click()
  const reset = (model: Presentation, filename: string, source: OpenInput | null, pkg: Package | null, parts: string[]) => {
    modelRef.current = model
    pkgRef.current = pkg
    partsRef.current = parts
    sourceRef.current = source
    history.current = []
    future.current = []
    setCurrent({ pres: model, slideIndex: 0, textIndex: 0 })
    setSaved(model)
    setName(filename)
    onChange?.(false)
  }
  const newDocument = () => reset(blank(), 'Presentation.pptx', null, null, [])
  const open = async (input: OpenInput, requestedName?: string): Promise<void> => {
    try {
      setBusy('Opening…')
      const file = input instanceof Blob ? { blob: input, name: requestedName ?? (input instanceof File ? input.name : 'Presentation.pptx') } : await fetchOnline(typeof input === 'string' ? { kind: 'http', url: input } : input)
      const result = await readPptx(new Uint8Array(await file.blob.arrayBuffer()))
      reset(result.pres, file.name, input, result.pkg, result.slideParts)
      onReady?.()
    } catch (error) { onError?.(error instanceof Error ? error : new Error(String(error))) }
    finally { setBusy('') }
  }
  const getBlob = (): Promise<Blob> => writePptx(modelRef.current, { pkg: pkgRef.current ?? undefined, slideParts: partsRef.current, format: modelRef.current.format })
  const markSaved = (model: Presentation) => {
    if (modelRef.current !== model) return
    setSaved(model)
    onChange?.(false)
  }
  const saveAs = async (requestedName = name): Promise<Blob> => {
    const model = modelRef.current
    const blob = await getBlob()
    const output = /\.[a-z0-9]+$/i.test(requestedName) ? requestedName : `${requestedName}.pptx`
    downloadBlob(blob, output)
    markSaved(model)
    return blob
  }
  const save = async (): Promise<void> => {
    const source = sourceRef.current
    const model = modelRef.current
    const blob = await getBlob()
    if (source && typeof source !== 'string' && 'kind' in source && source.kind !== 'http') await saveOnline(source as SaveTarget, blob, name)
    else (onSave ?? downloadBlob)(blob, name)
    markSaved(model)
  }
  useImperativeHandle(ref, () => ({ open, newDocument, getBlob, save, saveAs, saveTo: async (target, requestedName) => saveOnline(target, await getBlob(), requestedName ?? name), get name() { return name }, get dirty() { return dirty } }))
  // Activity reconnects effects when shown. Do not reload an already edited source.
  const loaded = useRef<OpenInput | undefined>(undefined)
  useEffect(() => {
    if (src && src !== loaded.current) void open(src)
    loaded.current = src
  }, [src])

  const apply = (next: Snapshot) => {
    modelRef.current = next.pres
    setCurrent(next)
    onChange?.(next.pres !== saved)
  }
  const commit = (after: Snapshot) => {
    if (readonly || busy) return
    history.current.push({ before: current, after })
    if (history.current.length > 50) history.current.shift()
    future.current = []
    apply(after)
  }
  const undo = () => {
    if (readonly || busy) return
    const change = history.current.pop()
    if (!change) return
    future.current.push(change)
    apply(change.before)
  }
  const redo = () => {
    if (readonly || busy) return
    const change = future.current.pop()
    if (!change) return
    history.current.push(change)
    apply(change.after)
  }
  const updateShapes = (next: Shape[], index = textIndex) => {
    const slides = pres.slides.slice()
    slides[slideIndex] = { ...slide, shapes: next }
    commit({ ...current, textIndex: index, pres: { ...pres, slides } })
  }
  const editShape = (target: Shape, patch: Partial<Shape>) => {
    updateShapes(slide.shapes.map(s => s === target ? { ...s, ...patch } : s), shapes.indexOf(target))
  }
  const updateText = (value: string) => {
    if (!shape?.text || value === shapeText(shape)) return
    editShape(shape, { text: editParagraphs(shape.text, value) })
  }
  const insertTextBox = () => {
    const y = pres.slideH * (0.25 + (shapes.length % 4) * 0.12)
    updateShapes([...slide.shapes, newTextShape(pres.slideW / 4, y, pres.slideW / 2, pres.slideH / 8)], shapes.length)
  }
  const insertPicture = async (file: File) => {
    const url = await new Promise<string>((resolve, reject) => {
      const reader = new FileReader()
      reader.onload = () => resolve(String(reader.result))
      reader.onerror = () => reject(reader.error)
      reader.readAsDataURL(file)
    })
    const image = new Image()
    image.src = url
    await image.decode().catch(() => undefined)
    const naturalW = image.naturalWidth || 640, naturalH = image.naturalHeight || 360
    const scale = Math.min(1, (pres.slideW * 0.7) / emu(naturalW), (pres.slideH * 0.7) / emu(naturalH))
    const w = Math.max(emu(24), Math.round(emu(naturalW) * scale)), h = Math.max(emu(24), Math.round(emu(naturalH) * scale))
    const ext = file.name.split('.').pop()?.toLowerCase() || 'png'
    if (modelRef.current !== pres) return
    updateShapes([...slide.shapes, { id: `pic_${Date.now().toString(36)}`, kind: 'pic', x: (pres.slideW - w) / 2, y: (pres.slideH - h) / 2, w, h, image: { part: `ppt/media/image.${ext}`, rId: '', url }, name: file.name }], shapes.length)
    canvas.current?.focus()
  }
  const deleteShape = () => {
    if (shape) updateShapes(slide.shapes.filter(s => s !== shape), Math.max(0, textIndex - 1))
  }
  const nextSlide = () => setShow(index => index === null || index + 1 >= pres.slides.length ? null : index + 1)
  const addSlide = () => {
    const added = newSlide()
    added.shapes.push(textBox(pres))
    commit({ pres: { ...pres, slides: [...pres.slides, added] }, slideIndex: pres.slides.length, textIndex: 0 })
  }
  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.isComposing || dialog || cropDialog.current?.open) return
      if (event.key === 'F5' && !event.ctrlKey && !event.metaKey) {
        event.preventDefault()
        setShow(event.shiftKey ? slideIndex : 0)
        return
      }
      if (show !== null) {
        if (event.key === 'Escape') setShow(null)
        else if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter'].includes(event.key)) nextSlide()
        else if (['ArrowLeft', 'ArrowUp', 'PageUp'].includes(event.key)) setShow(Math.max(0, show - 1))
        else if (event.key === 'Home') setShow(0)
        else if (event.key === 'End') setShow(pres.slides.length - 1)
        else return
        event.preventDefault()
        return
      }
      if (event.key === 'Delete' && shape && !readonly && !busy &&
          (event.target === shapeInput.current || event.target === canvas.current)) {
        event.preventDefault()
        deleteShape()
        return
      }
      if (!(event.ctrlKey || event.metaKey)) return
      switch (event.key.toLowerCase()) {
        case 's': event.preventDefault(); void save(); break
        case 'z': event.preventDefault(); event.shiftKey ? redo() : undo(); break
        case 'y': event.preventDefault(); redo(); break
        case 'n': event.preventDefault(); newDocument(); break
        case 'o': event.preventDefault(); chooseFile(); break
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  })
  const insertSlide = { id: 'slide', label: 'New Slide', run: addSlide, disabled: !!readonly || !!busy }
  const textTool = { id: 'text', label: 'Text Box', run: insertTextBox, disabled: !!readonly || !!busy }
  const pictureTool = { id: 'picture', label: 'Picture…', run: choosePicture, disabled: !!readonly || !!busy }
  const pictureCommand = (id: string, label: string, patch: Partial<Shape>) => ({
    id, label, disabled: !!readonly || !!busy || shape?.kind !== 'pic',
    run: () => { if (shape?.kind === 'pic') editShape(shape, patch) },
  })
  const pictureTools = [
    pictureCommand('rotatePicture', 'Rotate Right 90°', { rot: ((shape?.rot ?? 0) + 90) % 360 }),
    pictureCommand('flipH', 'Flip Horizontal', { flipH: !shape?.flipH }),
    pictureCommand('flipV', 'Flip Vertical', { flipV: !shape?.flipV }),
    pictureCommand('resetOrientation', 'Reset Orientation', { rot: 0, flipH: false, flipV: false }),
  ]
  const adjustPicture = (key: 'brightness' | 'contrast', delta: number) => {
    const value = shape?.[key] ?? 0
    const next = Math.min(100, Math.max(-100, value + delta))
    const label = `${delta > 0 ? 'More' : 'Less'} ${key === 'brightness' ? 'Brightness' : 'Contrast'}`
    const tool = pictureCommand(key + (delta > 0 ? 'Up' : 'Down'), label, { [key]: next })
    return { ...tool, disabled: tool.disabled || next === value }
  }
  const corrections = [
    { id: 'crop', label: 'Crop…', disabled: !!readonly || !!busy || shape?.kind !== 'pic', run: () => {
      cropDialog.current?.querySelectorAll('input').forEach(input => input.setCustomValidity(''))
      cropDialog.current?.querySelector('form')?.reset()
      cropDialog.current?.showModal()
    } },
    { ...pictureCommand('resetCrop', 'Reset Crop', { crop: undefined }), disabled: !!readonly || !!busy || !shape?.crop },
    adjustPicture('brightness', 10), adjustPicture('brightness', -10),
    adjustPicture('contrast', 10), adjustPicture('contrast', -10),
    pictureCommand('grayscale', 'Grayscale', { grayscale: !shape?.grayscale }),
    pictureCommand('resetCorrections', 'Reset Corrections', { brightness: 0, contrast: 0, grayscale: false }),
  ]
  const removeTool = { label: 'Delete Shape', run: deleteShape, disabled: !!readonly || !!busy || !shape }
  const fromStart = { id: 'start', label: 'From Beginning', key: 'F5', run: () => setShow(0) }
  const fromCurrent = { id: 'current', label: 'From Current Slide', key: 'Shift+F5', run: () => setShow(slideIndex) }
  const menus: MenuDef[] = [
    { label: 'File', items: [{ label: 'New', run: newDocument }, { label: 'Open…', run: chooseFile }, { sep: true, label: '' }, { label: 'Save', run: save }, { label: 'Save As…', run: async () => { await saveAs() } }] },
    { label: 'Edit', items: [{ label: 'Undo', run: undo, disabled: readonly || !history.current.length }, { label: 'Redo', run: redo, disabled: readonly || !future.current.length }, { sep: true, label: '' }, removeTool] },
    { label: 'View', items: [{ label: 'Fit to Window', disabled: true }, { label: 'Zoom In', disabled: true }, { label: 'Slide Show', run: fromStart.run }] },
    { label: 'Insert', items: [insertSlide, { label: 'Duplicate Slide', disabled: true }, textTool, pictureTool, { label: 'Shape', disabled: true }] },
    { label: 'Format', items: [...pictureTools, ...corrections, { label: 'Bold' }, { label: 'Italic' }, { label: 'Shape Fill' }, { label: 'Slide Background…' }] },
    { label: 'Slide Show', items: [fromStart, fromCurrent] },
    { label: 'Help', items: [{ label: 'About Lectern', run: () => setDialog('about') }] }
  ]
  const tools = [{ id: 'new', label: 'New', run: newDocument }, { id: 'open', label: 'Open', run: chooseFile }, { id: 'online-open', label: 'Online Open', run: () => setDialog('open') }, { id: 'save', label: 'Save', run: save }, { id: 'undo', label: 'Undo', run: undo }, { id: 'redo', label: 'Redo', run: redo }, { id: 'online-save', label: 'Online Save', run: () => setDialog('save') }, { id: 'about', label: 'About', run: () => setDialog('about') }, insertSlide, textTool, pictureTool, ...pictureTools, { id: 'show', label: 'Slide Show', run: fromStart.run }]
  return <ErrorBoundary><div className="vo-office">
    <div className="vo-title">Lectern — {name}{dirty ? ' *' : ''}</div>
    <input ref={pictureInput} id="rpptx-picture" hidden type="file" accept="image/*" onChange={event => {
      const file = event.target.files?.[0]
      event.target.value = ''
      if (file) void insertPicture(file)
    }} />
    <input ref={fileInput} id="rpptx-file" hidden type="file" accept=".pptx,.pptm,.ppsx,.ppsm,.potx,.potm" onChange={event => {
      const file = event.target.files?.[0]
      event.target.value = ''
      if (file) void open(file)
    }} />
    <MenuBar menus={menus} /><Toolbar items={tools} />
    <Ribbon tabs={[{ id: 'home', label: 'Home', items: tools }, { id: 'insert', label: 'Insert', items: [insertSlide, textTool, pictureTool] }, { id: 'pictureFormat', label: 'Picture Format', items: [...pictureTools, ...corrections] }, { id: 'show', label: 'Slide Show', items: [fromStart, fromCurrent] }]} />
    {shape?.kind === 'pic' && <dialog key={shape.id} ref={cropDialog} aria-label="Crop Picture">
      <form method="dialog" onSubmit={event => {
        const form = event.currentTarget
        const data = new FormData(form)
        const edge = (key: string) => Math.round(Number(data.get(key)) * 1000)
        const crop = { l: edge('l'), t: edge('t'), r: edge('r'), b: edge('b') }
        if (crop.l + crop.r >= 100000 || crop.t + crop.b >= 100000) {
          event.preventDefault()
          const field = form.querySelector<HTMLInputElement>(crop.l + crop.r >= 100000 ? '[name=r]' : '[name=b]')!
          field.setCustomValidity('Opposite sides must total less than 100%.')
          field.reportValidity()
          return
        }
        if (!readonly && !busy) editShape(shape, { crop })
      }}>
        <fieldset style={{ display: 'grid', gap: 8 }}>
          <legend>Crop from original (%)</legend>
          {(['Left', 'Top', 'Right', 'Bottom'] as const).map(label => {
            const key = label[0].toLowerCase() as 'l' | 't' | 'r' | 'b'
            return <label key={key} style={{ display: 'flex', justifyContent: 'space-between', gap: 12 }}>{label}
              <input type="number" required name={key} min="-100" max="100" step="0.001" defaultValue={(shape.crop?.[key] ?? 0) / 1000}
                onInput={e => e.currentTarget.form?.querySelectorAll('input').forEach(input => input.setCustomValidity(''))} />
            </label>
          })}
        </fieldset>
        <button type="submit">Apply</button>
        <button type="button" onClick={() => cropDialog.current?.close()}>Cancel</button>
      </form>
    </dialog>}
    <main className="vo-editor">
      <div style={{ display: 'flex', gap: 12, flexWrap: 'wrap', alignItems: 'center', margin: '0 auto 14px', maxWidth: '8.5in' }}>
        <label>Slide <select aria-label="Slide" value={slideIndex} onChange={e => setCurrent({ pres, slideIndex: +e.target.value, textIndex: 0 })}>
          {pres.slides.map((s, i) => <option key={s.id} value={i}>Slide {i + 1}</option>)}
        </select></label>
        <label>Shape <select ref={shapeInput} aria-label="Shape" disabled={!shape} style={{ maxWidth: '45vw' }} value={textIndex} onChange={e => setCurrent({ ...current, textIndex: +e.target.value })}>
          {!shape && <option value={0}>No text shapes</option>}
          {shapes.map((s, i) => <option key={s.id} value={i}>{i + 1}. {s.kind === 'pic' ? (s.name || 'Picture') : (s.name || 'Text Box')} — {s.kind === 'pic' ? 'Picture' : shapeText(s).slice(0, 32)}</option>)}
        </select></label>
        <button type="button" disabled={insertSlide.disabled} onClick={addSlide}>New Slide</button>
      </div>
      <div ref={canvas} tabIndex={0} onPointerDownCapture={() => canvas.current?.focus()} style={{ width: `min(100%, ${Math.max(1, pres.slideW / pres.slideH) * 48}vh)`, aspectRatio: `${pres.slideW} / ${pres.slideH}`, margin: '0 auto 12px' }}>
        <SlideView key={slide.id} pres={pres} index={slideIndex} selected={shape}
          select={s => setCurrent({ ...current, textIndex: shapes.indexOf(s) })}
          move={readonly || busy ? undefined : (target, x, y) => editShape(target, { x, y })}
          resize={readonly || busy ? undefined : editShape} />
      </div>
      <textarea key={shape?.id ?? slide.id} readOnly={readonly || !!busy || !shape?.text} value={shape ? shapeText(shape) : ''} placeholder={shape ? (readonly ? '' : placeholderPrompt(shape)) : 'This slide has no editable shapes.'}
        style={{ minHeight: 60, height: '12vh', boxSizing: 'border-box', padding: 8 }}
        onContextMenu={event => { event.preventDefault(); setContext({ x: event.clientX, y: event.clientY }) }}
        onChange={event => updateText(event.target.value)} aria-label="Presentation editor" />
    </main>
    <StatusBar>{busy || `Slide ${slideIndex + 1} of ${pres.slides.length} · Shape ${shape ? textIndex + 1 : 0} of ${shapes.length}`}</StatusBar>
    {context && <ContextMenu x={context.x} y={context.y} onClose={() => setContext(null)} items={[{ label: 'Cut', disabled: true }, { label: 'Copy', disabled: true }, { label: 'Paste', disabled: true }, { sep: true, label: '' }, removeTool, insertSlide]} />}
    {dialog === 'open' && <OnlineDialog mode="open" onClose={() => setDialog(null)} onSubmit={url => { setDialog(null); void open(url) }} />}
    {dialog === 'save' && <OnlineDialog mode="save" fileName={name} onClose={() => setDialog(null)} onSubmit={url => { setDialog(null); void saveOnline({ kind: 'presigned', url, putUrl: url }, getBlob(), name) }} />}
    {dialog === 'about' && <Dialog title="About Lectern" onClose={() => setDialog(null)}><p>Lectern is the VibeOffice presentation editor.</p></Dialog>}
    {show !== null && <div className="vo-show" role="dialog" aria-modal="true" aria-label="Slide show" tabIndex={-1}
      ref={el => { el?.focus() }} onClick={nextSlide}>
      <SlideView pres={pres} index={show} />
    </div>}
  </div></ErrorBoundary>
})
export default RPptx
