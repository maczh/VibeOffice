import { forwardRef, useEffect, useImperativeHandle, useRef, useState } from 'react'
import { ContextMenu, Dialog, ErrorBoundary, MenuBar, OnlineDialog, Ribbon, StatusBar, Toolbar, FileSession, downloadBlob, fetchOnline, saveOnline, useDirtyGuard, useI18n, type MenuDef, type OfficeApi, type OfficeProps, type OpenInput, type SaveTarget, type Package } from '@voffice/react-shared'
import { emu, resizeTile, newPresentation, newSlide, newTextShape, readPptx, uid, writePptx, type Para, type Presentation, type Shape, type Slide } from './engine'
import { SlideView, editable, placeholderPrompt } from './SlideView'
import '../../rshared/src/style.css'
export type { OfficeApi, OfficeProps, OpenInput, SaveTarget }
export interface RPptxProps extends OfficeProps { onReady?: () => void; onChange?: (dirty: boolean) => void; onError?: (error: Error) => void }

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

type TextFlag = 'bold' | 'italic' | 'underline'
function flagAt(paras: Para[], pos: number, key: TextFlag) {
  for (const p of paras) {
    const length = lineText(p).length
    if (pos > length) { pos -= length + 1; continue }
    let offset = 0
    const run = p.runs.find(r => (offset += r.text.length) > pos) ?? p.runs.at(-1)
    return run?.rPr?.[key] ?? p.defaults?.[key] ?? p.inherited?.defaults?.[key] ?? false
  }
  return false
}

function formatRange(paras: Para[], start: number, end: number, props: Partial<Record<TextFlag, boolean>>) {
  let offset = 0, changed = false
  const result = paras.map(p => {
    const runs = p.runs.flatMap(run => {
      const from = Math.max(0, start - offset), to = Math.min(run.text.length, end - offset)
      offset += run.text.length
      if (from >= to) return [run]
      changed = true
      return [
        ...(from ? [{ ...run, text: run.text.slice(0, from) }] : []),
        { ...run, text: run.text.slice(from, to), rPr: { ...run.rPr, ...props } },
        ...(to < run.text.length ? [{ ...run, text: run.text.slice(to) }] : []),
      ]
    })
    offset++
    return { ...p, runs }
  })
  return changed ? result : paras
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
  const [blankScreen, setBlankScreen] = useState<'black' | 'white' | null>(null)
  const [zoom, setZoom] = useState(1)
  const [current, setCurrent] = useState<Snapshot>(() => ({ pres: blank(), slideIndex: 0, textIndex: 0 }))
  const { pres, slideIndex, textIndex } = current
  // Imperative callers can request a blob immediately after awaiting open(), before React commits.
  const modelRef = useRef(pres)
  const [saved, setSaved] = useState(pres)
  const dirty = pres !== saved
  useDirtyGuard(dirty)
  const [session] = useState(() => new FileSession())
  const slide = pres.slides[slideIndex]
  const shapes = slide.shapes.filter(editable)
  const shape = shapes[textIndex]
  const { t } = useI18n()
  const fillDialog = useRef<HTMLDialogElement>(null)
  const fillTool = {
    id: 'shapeFill', label: t('Shape Fill'), disabled: !!readonly || !!busy || shape?.kind !== 'sp',
    run: () => {
      const dialog = fillDialog.current
      if (!dialog) return
      dialog.querySelector('input')!.value = shape.fill?.color ?? '#ffffff'
      dialog.showModal()
    },
  }
  const imageDialog = useRef<HTMLDialogElement>(null)
  const [imageMode, setImageMode] = useState<'background' | 'picture' | 'backgroundDuo' | 'pictureDuo' | null>(null)
  const forBackground = imageMode === 'background' || imageMode === 'backgroundDuo'
  const choosingColors = imageMode === 'backgroundDuo' || imageMode === 'pictureDuo'
  const imageTarget = forBackground ? slide.backgroundImage : shape
  useEffect(() => {
    if (imageMode) imageDialog.current?.showModal()
  }, [imageMode])
  const history = useRef<Change[]>([])
  const future = useRef<Change[]>([])
  const pkgRef = useRef<Package | null>(null)
  const partsRef = useRef<string[]>([])
  const sourceRef = useRef<OpenInput | null>(null)
  const fileInput = useRef<HTMLInputElement>(null)
  const pictureInput = useRef<HTMLInputElement>(null)
  const shapeInput = useRef<HTMLSelectElement>(null)
  const canvas = useRef<HTMLDivElement>(null)
  const [clipboard, setClipboard] = useState<Shape | null>(null)
  const chooseFile = () => fileInput.current?.click()
  const choosePicture = () => pictureInput.current?.click()
  const reset = (model: Presentation, filename: string, source: OpenInput | null, pkg: Package | null, parts: string[]) => {
    session.replace()
    setBusy('')
    setBlankScreen(null)
    setShow(null)
    setContext(null)
    setClipboard(null)
    setImageMode(null)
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
  const confirmReplace = () => !dirty || window.confirm(t('Discard unsaved changes in {0}?', name))
  const newDocument = () => reset(blank(), 'Presentation.pptx', null, null, [])
  const create = () => { if (confirmReplace()) newDocument() }
  const open = async (input: OpenInput, requestedName?: string): Promise<void> => {
    const currentOpen = session.beginOpen()
    try {
      setBusy('Opening…')
      const file = input instanceof Blob ? { blob: input, name: requestedName ?? (input instanceof File ? input.name : 'Presentation.pptx') } : await fetchOnline(typeof input === 'string' ? { kind: 'http', url: input } : input)
      const result = await readPptx(new Uint8Array(await file.blob.arrayBuffer()))
      if (!currentOpen()) return
      reset(result.pres, requestedName ?? file.name, input, result.pkg, result.slideParts)
      onReady?.()
    } catch (error) { if (currentOpen()) onError?.(error instanceof Error ? error : new Error(String(error))) }
    finally { if (currentOpen()) setBusy('') }
  }
  const getBlob = (): Promise<Blob> => writePptx(modelRef.current, { pkg: pkgRef.current ?? undefined, slideParts: partsRef.current, format: modelRef.current.format })
  const markSaved = (model: Presentation) => {
    setSaved(model)
    onChange?.(modelRef.current !== model)
  }
  const saveAs = async (requestedName = name): Promise<Blob> => {
    const currentSave = session.beginSave()
    const model = modelRef.current
    const blob = await getBlob()
    const output = /\.[a-z0-9]+$/i.test(requestedName) ? requestedName : `${requestedName}.pptx`
    if (!currentSave()) return blob
    downloadBlob(blob, output)
    markSaved(model)
    return blob
  }
  const save = async (): Promise<void> => {
    const model = modelRef.current
    if (await session.save(readonly ? null : sourceRef.current, name, getBlob, onSave, onError)) markSaved(model)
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
  const editor = useRef<HTMLTextAreaElement>(null)
  const [selection, setSelection] = useState<{ shapeId: string; start: number; end: number }>()
  const typing = useRef<{ shape: Shape; pos: number; props: Partial<Record<TextFlag, boolean>> } | null>(null)
  const activeRange = selection?.shapeId === shape?.id ? selection : undefined
  const formatText = (key: TextFlag) => {
    if (!shape?.text || readonly || busy) return
    const start = activeRange?.start ?? 0, end = activeRange?.end ?? shapeText(shape).length
    if (activeRange && start === end) {
      const props = typing.current?.shape === shape && typing.current.pos === start ? typing.current.props : {}
      typing.current = { shape, pos: start, props: { ...props, [key]: !(props[key] ?? flagAt(shape.text, start, key)) } }
    } else {
      const text = formatRange(shape.text, start, end, { [key]: !flagAt(shape.text, start, key) })
      if (text !== shape.text) editShape(shape, { text })
    }
    if (activeRange) editor.current?.focus()
  }
  const textTools = (['bold', 'italic', 'underline'] as const).map(id => ({
    id, label: t(id[0].toUpperCase() + id.slice(1)), disabled: !!readonly || !!busy || !shape?.text,
    run: () => formatText(id),
  }))
  const updateText = (value: string) => {
    if (!shape?.text || value === shapeText(shape)) return
    let text = editParagraphs(shape.text, value)
    const pending = typing.current
    const end = editor.current?.selectionEnd ?? 0
    typing.current = null
    if (pending?.shape === shape && end > pending.pos && end - pending.pos === value.length - shapeText(shape).length) {
      text = formatRange(text, pending.pos, end, pending.props)
      const next = { ...shape, text }
      typing.current = { ...pending, shape: next, pos: end }
      updateShapes(slide.shapes.map(s => s === shape ? next : s))
    } else editShape(shape, { text })
  }
  const insertTextBox = () => {
    const y = pres.slideH * (0.25 + (shapes.length % 4) * 0.12)
    updateShapes([...slide.shapes, newTextShape(pres.slideW / 4, y, pres.slideW / 2, pres.slideH / 8)], shapes.length)
  }
  const insertShape = () => {
    if (readonly || busy) return
    const y = pres.slideH * (0.2 + (shapes.length % 4) * 0.15)
    const next = newTextShape(pres.slideW / 3, y, pres.slideW / 3, pres.slideH / 6)
    next.fill = { color: '#d9eaf7' }
    next.line = { color: '#4472c4', width: 1 }
    updateShapes([...slide.shapes, next], shapes.length)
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
  const copyShape = () => {
    if (!shape || busy) return
    setClipboard(structuredClone(shape))
    canvas.current?.focus()
  }
  const cutShape = () => {
    if (!shape || readonly || busy) return
    copyShape()
    deleteShape()
  }
  const pasteShape = () => {
    const source = clipboard
    if (!source || readonly || busy) return
    const pasted = structuredClone(source)
    canvas.current?.focus()
    pasted.id = uid('sh')
    pasted.x = Math.min(Math.max(0, pasted.x + 20000), Math.max(0, pres.slideW - pasted.w))
    pasted.y = Math.min(Math.max(0, pasted.y + 20000), Math.max(0, pres.slideH - pasted.h))
    updateShapes([...slide.shapes, pasted], shapes.length)
  }
  const nextSlide = () => {
    if (blankScreen) setBlankScreen(null)
    else setShow(index => index === null || index + 1 >= pres.slides.length ? null : index + 1)
  }
  const insertAfterCurrent = (added: Slide) => {
    const slides = pres.slides.slice()
    slides.splice(slideIndex + 1, 0, added)
    commit({ pres: { ...pres, slides }, slideIndex: slideIndex + 1, textIndex: 0 })
  }
  const addSlide = () => insertAfterCurrent({ ...newSlide(), shapes: [textBox(pres)] })
  const copySource = slide.part ?? slide.copiedFrom
  const unsupportedCopy = slide.shapes.some(s => s.raw || (s.kind === 'pic' && !s.image)) ||
    (copySource && pkgRef.current?.relsOf(copySource).some(rel => !/\/(slideLayout|image)$/.test(rel.type)))
  const duplicateSlide = {
    id: 'duplicateSlide', label: t('Duplicate Slide'), disabled: !!readonly || !!busy || !!unsupportedCopy,
    run: () => insertAfterCurrent({ ...slide, id: uid('sl'), part: undefined, copiedFrom: copySource,
      shapes: slide.shapes.map(s => ({ ...s, id: uid('sh') })) }),
  }
  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.isComposing || dialog || fillDialog.current?.open || imageDialog.current?.open) return
      if (event.key === 'F5' && !event.ctrlKey && !event.metaKey) {
        event.preventDefault()
        setShow(event.shiftKey ? slideIndex : 0)
        return
      }
      if (show !== null) {
        if (event.ctrlKey || event.metaKey || event.altKey) return
        if (event.key === 'Escape' || event.key === '-') {
          setBlankScreen(null)
          setShow(null)
        } else if (['b', 'B', '.', 'w', 'W', ','].includes(event.key)) {
          const color = ['b', 'B', '.'].includes(event.key) ? 'black' : 'white'
          setBlankScreen(previous => previous === color ? null : color)
        } else if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter', 'n', 'N'].includes(event.key)) nextSlide()
        else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace', 'p', 'P'].includes(event.key)) {
          if (blankScreen) setBlankScreen(null)
          else setShow(Math.max(0, show - 1))
        }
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
      const key = event.key.toLowerCase()
      const shapeTarget = event.target === shapeInput.current || event.target === canvas.current
      if (shapeTarget && !event.shiftKey && !event.altKey && key === 'c') {
        event.preventDefault()
        copyShape()
        return
      }
      if (shapeTarget && !event.shiftKey && !event.altKey && key === 'x') {
        event.preventDefault()
        cutShape()
        return
      }
      if (shapeTarget && !event.shiftKey && !event.altKey && key === 'v') {
        event.preventDefault()
        pasteShape()
        return
      }
      if (!event.shiftKey && !event.altKey && ['b', 'i', 'u'].includes(key)) {
        event.preventDefault()
        formatText(key === 'b' ? 'bold' : key === 'i' ? 'italic' : 'underline')
        return
      }
      switch (key) {
        case 's': event.preventDefault(); void save(); break
        case 'z': event.preventDefault(); event.shiftKey ? redo() : undo(); break
        case 'y': event.preventDefault(); redo(); break
        case 'n': event.preventDefault(); create(); break
        case 'm': event.preventDefault(); addSlide(); break
        case 'o': event.preventDefault(); chooseFile(); break
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  })
  const insertSlide = { id: 'slide', label: 'New Slide', run: addSlide, disabled: !!readonly || !!busy }
  const textTool = { id: 'text', label: 'Text Box', run: insertTextBox, disabled: !!readonly || !!busy }
  const pictureTool = { id: 'picture', label: 'Picture…', run: choosePicture, disabled: !!readonly || !!busy }
  const shapeTool = { id: 'shape', label: 'Shape', run: insertShape, disabled: !!readonly || !!busy }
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
  const blueDuotone: [string, string] = ['#17365d', '#dbeef4']
  const editBackground = (patch: Pick<Shape, 'crop' | 'brightness' | 'contrast' | 'grayscale' | 'opacity' | 'threshold' | 'duotone'>) => {
    if (readonly || busy || !slide.backgroundImage) return
    const slides = pres.slides.slice()
    const image = { ...slide.backgroundImage, ...patch }
    if (image.tile && 'crop' in patch) image.tile = resizeTile(image.tile, slide.backgroundImage.crop, patch.crop)
    slides[slideIndex] = { ...slide, backgroundImage: image }
    commit({ ...current, pres: { ...pres, slides } })
  }
  const background = slide.backgroundImage
  const noBackground = !!readonly || !!busy || !background
  const noCrop = noBackground || (!!background?.tiled && !background.tile)
  const backgroundAdjustment = (key: 'brightness' | 'contrast', delta: number) => {
    const value = background?.[key] ?? 0
    const next = Math.min(100, Math.max(-100, value + delta))
    const label = `${delta > 0 ? 'More' : 'Less'} Background ${key === 'brightness' ? 'Brightness' : 'Contrast'}`
    return { id: key + (delta > 0 ? 'Up' : 'Down'), label, disabled: noBackground || next === value, run: () => editBackground({ [key]: next }) }
  }
  const transparency = (isBackground: boolean, more: boolean) => {
    const currentOpacity = (isBackground ? background : shape)?.opacity ?? 1
    const opacity = Math.min(1, Math.max(0, Math.round((currentOpacity + (more ? -0.1 : 0.1)) * 100000) / 100000))
    const label = `${more ? 'More' : 'Less'} ${isBackground ? 'Background ' : ''}Transparency`
    const id = more ? 'transparencyUp' : 'transparencyDown'
    const tool = isBackground ? { id, label, disabled: noBackground, run: () => editBackground({ opacity }) } : pictureCommand(id, label, { opacity })
    return { ...tool, disabled: tool.disabled || opacity === currentOpacity }
  }
  const backgroundTools = [
    { id: 'crop', label: 'Crop Background…', disabled: noCrop, run: () => setImageMode('background') },
    { id: 'resetCrop', label: 'Reset Background Crop', disabled: noCrop || !background?.crop, run: () => editBackground({ crop: undefined }) },
    backgroundAdjustment('brightness', 10), backgroundAdjustment('brightness', -10),
    backgroundAdjustment('contrast', 10), backgroundAdjustment('contrast', -10),
    transparency(true, true), transparency(true, false),
    { id: 'grayscale', label: 'Background Grayscale', disabled: noBackground, run: () => editBackground({ grayscale: !background?.grayscale, threshold: undefined, duotone: null }) },
    { id: 'blackWhite', label: 'Background Black and White', disabled: noBackground, run: () => editBackground({ grayscale: false, duotone: null, threshold: background?.threshold === undefined ? 0.5 : undefined }) },
    { id: 'duotone', label: 'Background Blue Duotone', disabled: noBackground, run: () => editBackground({ grayscale: false, threshold: undefined, duotone: background?.duotone ? null : blueDuotone }) },
    { id: 'customDuotone', label: 'Custom Background Duotone…', disabled: noBackground, run: () => setImageMode('backgroundDuo') },
    { id: 'resetCorrections', label: 'Reset Background Corrections', disabled: noBackground, run: () => editBackground({ grayscale: false, duotone: null, threshold: undefined, brightness: 0, contrast: 0 }) },
  ]
  const corrections = [
    { id: 'crop', label: 'Crop…', disabled: !!readonly || !!busy || shape?.kind !== 'pic', run: () => setImageMode('picture') },
    { ...pictureCommand('resetCrop', 'Reset Crop', { crop: undefined }), disabled: !!readonly || !!busy || !shape?.crop },
    adjustPicture('brightness', 10), adjustPicture('brightness', -10),
    adjustPicture('contrast', 10), adjustPicture('contrast', -10),
    transparency(false, true), transparency(false, false),
    pictureCommand('grayscale', 'Grayscale', { grayscale: !shape?.grayscale, threshold: undefined, duotone: null }),
    pictureCommand('blackWhite', 'Black and White', { grayscale: false, duotone: null, threshold: shape?.threshold === undefined ? 0.5 : undefined }),
    pictureCommand('duotone', 'Blue Duotone', { grayscale: false, threshold: undefined, duotone: shape?.duotone ? null : blueDuotone }),
    { id: 'customDuotone', label: 'Custom Duotone…', disabled: !!readonly || !!busy || shape?.kind !== 'pic', run: () => setImageMode('pictureDuo') },
    pictureCommand('resetCorrections', 'Reset Corrections', { brightness: 0, contrast: 0, grayscale: false, threshold: undefined, duotone: null }),
  ]
  const removeTool = { label: 'Delete Shape', run: deleteShape, disabled: !!readonly || !!busy || !shape }
  const cutTool = { label: 'Cut', run: cutShape, disabled: !!readonly || !!busy || !shape }
  const copyTool = { label: 'Copy', run: copyShape, disabled: !!busy || !shape }
  const pasteTool = { label: 'Paste', run: pasteShape, disabled: !!readonly || !!busy || !clipboard }
  const fromStart = { id: 'start', label: 'From Beginning', key: 'F5', run: () => setShow(0) }
  const fromCurrent = { id: 'current', label: 'From Current Slide', key: 'Shift+F5', run: () => setShow(slideIndex) }
  const menus: MenuDef[] = [
    { label: 'File', items: [{ label: 'New', run: create }, { label: 'Open…', run: chooseFile }, { sep: true, label: '' }, { label: 'Save', run: save }, { label: 'Save As…', run: async () => { await saveAs() } }] },
    { label: 'Edit', items: [{ label: 'Undo', run: undo, disabled: readonly || !history.current.length }, { label: 'Redo', run: redo, disabled: readonly || !future.current.length }, { sep: true, label: '' }, cutTool, copyTool, pasteTool, { sep: true, label: '' }, removeTool] },
    { label: 'View', items: [
      { label: 'Fit to Window', run: () => setZoom(1) },
      { label: 'Zoom In', run: () => setZoom(value => Math.min(2, value + 0.2)) },
      { label: 'Zoom Out', run: () => setZoom(value => Math.max(0.5, value - 0.2)) },
      { label: 'Slide Show', run: fromStart.run },
    ] },
    { label: 'Insert', items: [insertSlide, duplicateSlide, textTool, pictureTool, shapeTool] },
    { label: 'Format', items: [...pictureTools, ...corrections, ...textTools, fillTool, ...backgroundTools] },
    { label: 'Slide Show', items: [fromStart, fromCurrent] },
    { label: 'Help', items: [{ label: 'About Lectern', run: () => setDialog('about') }] }
  ]
  const tools = [{ id: 'new', label: 'New', run: create }, { id: 'open', label: 'Open', run: chooseFile }, { id: 'online-open', label: 'Online Open', run: () => setDialog('open') }, { id: 'save', label: 'Save', run: save }, { id: 'undo', label: 'Undo', run: undo }, { id: 'redo', label: 'Redo', run: redo }, { id: 'online-save', label: 'Online Save', run: () => setDialog('save') }, { id: 'about', label: 'About', run: () => setDialog('about') }, insertSlide, textTool, pictureTool, ...pictureTools, shapeTool, { id: 'show', label: 'Slide Show', run: fromStart.run }]
  return <ErrorBoundary><div className="vo-office vo-lectern">
    <div className="vo-title">Lectern — {name}{dirty ? ' *' : ''}</div>
    <input ref={pictureInput} id="rpptx-picture" hidden type="file" accept="image/*" onChange={event => {
      const file = event.target.files?.[0]
      event.target.value = ''
      if (file) void insertPicture(file)
    }} />
    <input ref={fileInput} id="rpptx-file" hidden type="file" accept=".pptx,.pptm,.ppsx,.ppsm,.potx,.potm" onChange={event => {
      const file = event.target.files?.[0]
      event.target.value = ''
      if (file && confirmReplace()) void open(file)
    }} />
    <MenuBar menus={menus} /><Toolbar items={tools} />
    <Ribbon tabs={[{ id: 'home', label: 'Home', items: [...tools, ...textTools, fillTool] }, { id: 'insert', label: 'Insert', items: [insertSlide, duplicateSlide, textTool, pictureTool, shapeTool] }, { id: 'pictureFormat', label: 'Picture Format', items: [...pictureTools, ...corrections] }, { id: 'show', label: 'Slide Show', items: [fromStart, fromCurrent] }, { id: 'design', label: 'Design', items: backgroundTools }]} />
    {!imageMode && !fillTool.disabled && <dialog key={shape.id} ref={fillDialog} aria-label={fillTool.label}>
      <form method="dialog" onSubmit={event => {
        const data = new FormData(event.currentTarget, event.nativeEvent instanceof SubmitEvent ? event.nativeEvent.submitter : null)
        const color = String(data.get('color'))
        if (data.has('none')) {
          if (shape.fill !== null) editShape(shape, { fill: null })
        } else if (shape.fill?.color.toLowerCase() !== color) editShape(shape, { fill: { color, alpha: shape.fill?.alpha } })
      }}>
        <label>{fillTool.label} <input type="color" name="color" /></label>
        <button type="submit">{t('Apply')}</button>
        <button type="submit" name="none">{t('No Fill')}</button>
        <button type="button" onClick={() => fillDialog.current?.close()}>{t('Cancel')}</button>
      </form>
    </dialog>}
    {imageMode && imageTarget && <dialog ref={imageDialog} onClose={() => setImageMode(null)} aria-label={`${choosingColors ? 'Duotone' : 'Crop'} ${forBackground ? 'Background' : 'Picture'}`}>
      <form method="dialog" onSubmit={event => {
        const form = event.currentTarget
        const data = new FormData(form)
        if (choosingColors) {
          const duotone: [string, string] = [String(data.get('dark')), String(data.get('light'))]
          const patch = { duotone, threshold: undefined, grayscale: false }
          if (forBackground) editBackground(patch)
          else if (!readonly && !busy && shape?.kind === 'pic') editShape(shape, patch)
          return
        }
        const edge = (key: string) => Math.round(Number(data.get(key)) * 1000)
        const crop = { l: edge('l'), t: edge('t'), r: edge('r'), b: edge('b') }
        if (crop.l + crop.r >= 100000 || crop.t + crop.b >= 100000) {
          event.preventDefault()
          const field = form.querySelector<HTMLInputElement>(crop.l + crop.r >= 100000 ? '[name=r]' : '[name=b]')!
          field.setCustomValidity('Opposite sides must total less than 100%.')
          field.reportValidity()
          return
        }
        if (forBackground) editBackground({ crop })
        else if (!readonly && !busy && shape?.kind === 'pic') editShape(shape, { crop })
      }}>
        <fieldset style={{ display: 'grid', gap: 8 }}>
          <legend>{choosingColors ? 'Duotone colors' : 'Crop from original (%)'}</legend>
          {choosingColors ? (['dark', 'light'] as const).map((name, i) =>
            <label key={name} style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 12 }}>
              {i ? 'Highlights' : 'Shadows'}
              <input type="color" name={name} defaultValue={(imageTarget.duotone ?? blueDuotone)[i]} />
            </label>) : (['Left', 'Top', 'Right', 'Bottom'] as const).map(label => {
            const key = label[0].toLowerCase() as 'l' | 't' | 'r' | 'b'
            return <label key={key} style={{ display: 'flex', justifyContent: 'space-between', gap: 12 }}>{label}
              <input type="number" required name={key} min="-100" max="100" step="0.001" defaultValue={(imageTarget.crop?.[key] ?? 0) / 1000}
                onInput={e => e.currentTarget.form?.querySelectorAll('input').forEach(input => input.setCustomValidity(''))} />
            </label>
          })}
        </fieldset>
        <button type="submit">Apply</button>
        <button type="button" onClick={() => imageDialog.current?.close()}>Cancel</button>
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
      <div ref={canvas} tabIndex={0} onPointerDownCapture={() => canvas.current?.focus()}
        onContextMenu={event => {
          event.preventDefault()
          setContext({ x: event.clientX, y: event.clientY })
        }} style={{ width: `min(100%, ${Math.max(1, pres.slideW / pres.slideH) * 48 * zoom}vh)`, aspectRatio: `${pres.slideW} / ${pres.slideH}`, margin: '0 auto 12px' }}>
        <SlideView key={slide.id} pres={pres} index={slideIndex} selected={shape}
          select={s => setCurrent({ ...current, textIndex: shapes.indexOf(s) })}
          move={readonly || busy ? undefined : (target, x, y) => editShape(target, { x, y })}
          resize={readonly || busy ? undefined : editShape} />
      </div>
      <textarea ref={editor} onSelect={event => {
        if (!shape) return
        const { selectionStart: start, selectionEnd: end } = event.currentTarget
        if (typing.current?.pos !== start || start !== end) typing.current = null
        setSelection({ shapeId: shape.id, start, end })
      }} key={shape?.id ?? slide.id} readOnly={readonly || !!busy || !shape?.text} value={shape ? shapeText(shape) : ''} placeholder={shape ? (readonly ? '' : placeholderPrompt(shape)) : 'This slide has no editable shapes.'}
        style={{ minHeight: 60, height: '12vh', boxSizing: 'border-box', padding: 8 }}
        onKeyDown={event => {
          const input = event.currentTarget
          if (event.key !== 'Tab' || input.readOnly || event.shiftKey || event.ctrlKey || event.metaKey || event.altKey) return
          event.preventDefault()
          input.setRangeText('\t', input.selectionStart, input.selectionEnd, 'end')
          updateText(input.value)
        }}
        onChange={event => updateText(event.target.value)} aria-label="Presentation editor" />
    </main>
    <StatusBar>{busy || `Slide ${slideIndex + 1} of ${pres.slides.length} · Shape ${shape ? textIndex + 1 : 0} of ${shapes.length}`}</StatusBar>
    {context && <ContextMenu x={context.x} y={context.y} onClose={() => setContext(null)} items={[cutTool, copyTool, pasteTool, { sep: true, label: '' }, removeTool, insertSlide]} />}
    {dialog === 'open' && <OnlineDialog mode="open" onClose={() => setDialog(null)} onSubmit={url => { setDialog(null); if (confirmReplace()) void open(url) }} />}
    {dialog === 'save' && <OnlineDialog mode="save" fileName={name} onClose={() => setDialog(null)} onSubmit={url => { setDialog(null); void saveOnline({ kind: 'presigned', url, putUrl: url }, getBlob(), name) }} />}
    {dialog === 'about' && <Dialog title="About Lectern" onClose={() => setDialog(null)}><p>Lectern is the VibeOffice presentation editor.</p></Dialog>}
    {show !== null && <div className="vo-show" role="dialog" aria-modal="true" aria-label="Slide show" tabIndex={-1}
      style={{ backgroundColor: blankScreen ?? undefined }} ref={el => { el?.focus() }} onClick={nextSlide}>
      {!blankScreen && <SlideView pres={pres} index={show} />}
    </div>}
  </div></ErrorBoundary>
})
export default RPptx
