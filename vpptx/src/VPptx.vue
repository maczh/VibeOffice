<script setup lang="ts">
import { ref, computed, onMounted, onBeforeUnmount, watch, nextTick } from 'vue'
import {
  VoMenuBar, VoToolbar, VoStatusBar, VoDialog, VoToast, VoBusy, VoRibbon, VoOnlineDialog,
  useLook, t, pickFile, downloadBlob, fetchOnline, saveOnline,
  type MenuDef, type ToolbarItem, type RibbonTab, type StatusCell, type Look,
  type OnlineSource, type SaveTarget, type OfficeApi, type Package,
} from '@voffice/shared'
import { type Presentation, type Slide, type Shape, type RPr, newPresentation, newSlide, newTextShape, uid, px, emu, clonePresentation, EMU_PER_PX } from './engine/model'
import { presetSvg, PRESETS } from './engine/shapes'
import { slideHtml, tableHtml } from './engine/render'
import { newTable } from './engine/tables'
import { chartSvg, canEditChart, type ChartPreview } from './engine/charts'
import ChartData from './ChartData.vue'
import { setEntrance, type Entrance } from './engine/animations'
import { resizePlaceholder, type Bounds } from './engine/model'
import { visibleSlide, displayShapes, applySlideLayout, slideBackground } from './engine/model'
import { readPptx } from './engine/pptx-read'
import { writePptx } from './engine/pptx-write'

const props = defineProps<{ src?: string | File | Blob | OnlineSource; fileName?: string; look?: Look; readonly?: boolean }>()
const emit = defineEmits<{ ready: []; change: [dirty: boolean]; save: [blob: Blob, name: string]; error: [err: Error]; openRequest: []; saveRequest: [] }>()
const { look, layout } = useLook(props.look)
watch(() => props.look, (l) => { if (l) look.value = l })

const root = ref<HTMLElement | null>(null)
const editorWrap = ref<HTMLElement | null>(null)
const pres = ref<Presentation>(newPresentation())
const cur = ref(0)
const selected = ref<string | null>(null)
const editingText = ref<string | null>(null)
const zoom = ref(60)
const tool = ref<'select' | 'textbox' | string>('select')
const fileName = ref(props.fileName || 'Presentation')
const dirty = ref(false)
const busy = ref('')
const toast = ref('')
const show = ref(false)
const showIndex = ref(0)
const showStep = ref(0)
const dlg = ref<'' | 'online-open' | 'online-save' | 'bg' | 'about' | 'transition' | 'animation'>('')
const bgColor = ref('#ffffff')
let pkg: Package | null = null
let slideParts: string[] = []
let onlineSource: OnlineSource | null = null
let onlineWritable = false
const undoStack: Presentation[] = []
const redoStack: Presentation[] = []

const slide = computed(() => pres.value.slides[cur.value])
const slideWpx = computed(() => px(pres.value.slideW))
const slideHpx = computed(() => px(pres.value.slideH))
const scale = computed(() => zoom.value / 100)
const selShape = computed(() => slide.value.shapes.find((s) => s.id === selected.value) || null)

/** fit the slide to the editor area (as the original does on open) */
function fitZoom() {
  const el = editorWrap.value
  if (!el) return
  const w = el.clientWidth - 48, h = el.clientHeight - 48
  if (w <= 0 || h <= 0) return
  zoom.value = Math.max(20, Math.min(200, Math.floor(Math.min(w / slideWpx.value, h / slideHpx.value) * 100)))
}
let fitRo: ResizeObserver | null = null

function notify(m: string) { toast.value = m; setTimeout(() => { if (toast.value === m) toast.value = '' }, 5000) }
function setDirty(d: boolean) { if (dirty.value !== d) { dirty.value = d; emit('change', d) } }
function snapshot() { undoStack.push(clonePresentation(pres.value)); if (undoStack.length > 50) undoStack.shift(); redoStack.length = 0 }
function restore(p: Presentation) {
  const index = p.slides.findIndex(s => s.id === slide.value.id)
  cur.value = index < 0 ? Math.min(cur.value, p.slides.length - 1) : index
  pres.value = p; selected.value = null; setDirty(true)
}
function undo() { const s = undoStack.pop(); if (!s) return; redoStack.push(clonePresentation(pres.value)); restore(s) }
function redo() { const s = redoStack.pop(); if (!s) return; undoStack.push(clonePresentation(pres.value)); restore(s) }

/* ---------- shape geometry helpers ---------- */
function shapeStyle(s: Shape) {
  return {
    left: px(s.x) * scale.value + 'px', top: px(s.y) * scale.value + 'px',
    width: px(s.w) * scale.value + 'px', height: px(s.h) * scale.value + 'px',
    transform: s.rot ? `rotate(${s.rot}deg)` : undefined,
  }
}
function shapeSvg(s: Shape): string {
  return presetSvg(s.preset || 'rect', px(s.w), px(s.h), s.fill ? s.fill.color : null, s.line ? s.line.color : null, s.line?.width || 1)
}
function textHtml(s: Shape): string {
  return (s.text || []).map((p) => `<div style="text-align:${p.align || 'left'};min-height:1em">${p.bullet ? '• ' : ''}${p.runs.map((r) => `<span style="${r.rPr?.bold ? 'font-weight:bold;' : ''}${r.rPr?.italic ? 'font-style:italic;' : ''}${r.rPr?.size ? `font-size:${r.rPr.size}px;` : ''}${r.rPr?.color ? `color:${r.rPr.color};` : ''}">${r.text.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</span>`).join('')}</div>`).join('')
}

/* ---------- drag: move / resize / create ---------- */
interface Drag { mode: 'move' | 'resize' | 'create'; id: string; handle?: string; sx: number; sy: number; ox: number; oy: number; ow: number; oh: number; preset?: string }
let drag: Drag | null = null
function startMove(s: Shape, e: MouseEvent) {
  if (props.readonly) return
  if (tool.value !== 'select') return
  selected.value = s.id
  if (editingText.value && editingText.value !== s.id) commitText()
  snapshot()
  drag = { mode: 'move', id: s.id, sx: e.clientX, sy: e.clientY, ox: s.x, oy: s.y, ow: s.w, oh: s.h }
  e.stopPropagation()
}
function startResize(s: Shape, handle: string, e: MouseEvent) {
  snapshot()
  drag = { mode: 'resize', id: s.id, handle, sx: e.clientX, sy: e.clientY, ox: s.x, oy: s.y, ow: s.w, oh: s.h }
  e.stopPropagation(); e.preventDefault()
}
function canvasDown(e: MouseEvent) {
  if (props.readonly) return
  if (tool.value === 'select') { selected.value = null; commitText(); return }
  // create a shape by dragging
  const rect = (e.currentTarget as HTMLElement).getBoundingClientRect()
  const x = (e.clientX - rect.left) / scale.value, y = (e.clientY - rect.top) / scale.value
  snapshot()
  const preset = tool.value === 'textbox' ? 'rect' : tool.value
  const s: Shape = tool.value === 'textbox'
    ? newTextShape(emu(x), emu(y), emu(10), emu(10), '')
    : { id: uid('sh'), kind: 'sp', x: emu(x), y: emu(y), w: emu(10), h: emu(10), preset, fill: tool.value === 'line' ? null : { color: '#4472c4' }, line: { color: '#2f5597', width: 1 }, text: [] }
  slide.value.shapes.push(s)
  selected.value = s.id
  drag = { mode: 'create', id: s.id, sx: e.clientX, sy: e.clientY, ox: s.x, oy: s.y, ow: 0, oh: 0, preset }
  tool.value = 'select'
  setDirty(true)
}
function onMove(e: MouseEvent) {
  if (!drag) return
  const s = slide.value.shapes.find((x) => x.id === drag!.id)
  if (!s) return
  const dx = emu((e.clientX - drag.sx) / scale.value), dy = emu((e.clientY - drag.sy) / scale.value)
  if (!dx && !dy && s.placeholder && !s.w && !s.h) return
  if (s.placeholder && !s.w && !s.h) Object.assign(s,{x:drag.ox,y:drag.oy,w:drag.ow,h:drag.oh})
  if (drag.mode === 'move') { s.x = drag.ox + dx; s.y = drag.oy + dy }
  else if (drag.mode === 'create') { s.w = Math.max(emu(8), dx); s.h = Math.max(emu(8), dy) }
  else if (drag.mode === 'resize') {
    const h = drag.handle!
    let { ox, oy, ow, oh } = drag
    if (h.includes('e')) s.w = Math.max(emu(8), ow + dx)
    if (h.includes('s')) s.h = Math.max(emu(8), oh + dy)
    if (h.includes('w')) { s.x = ox + dx; s.w = Math.max(emu(8), ow - dx) }
    if (h.includes('n')) { s.y = oy + dy; s.h = Math.max(emu(8), oh - dy) }
  }
  setDirty(true)
}
function onUp() { if (drag) { drag = null } }
const tableSize = ref<{ rows:number; cols:number } | null>(null)
const tableEdit = ref<{ row:number; col:number; text:string } | null>(null)
function openTable() {
  if (!props.readonly) tableSize.value = { rows:3, cols:3 }
}
function insertTable() {
  if (props.readonly || !tableSize.value) return
  const { rows, cols } = tableSize.value
  if (![rows,cols].every(n => Number.isInteger(n) && n >= 1 && n <= 50)) return
  const shape = newTable(rows,cols,pres.value.slideW,pres.value.slideH)
  snapshot(); slide.value.shapes.push(shape); selected.value = shape.id
  tableSize.value = null; tool.value = 'select'; setDirty(true); nextTick(() => root.value?.focus())
}
function applyCell() {
  const table = selShape.value?.table
  if (!tableEdit.value || !table || table.locked || props.readonly) return
  const { row, col, text } = tableEdit.value
  if (table.rows[row][col] !== text) { snapshot(); table.rows[row][col] = text; setDirty(true) }
  tableEdit.value = null; nextTick(() => root.value?.focus())
}
const chartEdit = ref<ChartPreview|null>(null)
const chartCopies = computed(() => pres.value.slides.flatMap(s => s.shapes).filter(s => s.chart && s.chart.part === chartEdit.value?.part))
function applyChart(values:number[][],order:number[]) {
  const chart = chartEdit.value
  if (!chart || props.readonly) return
  if (values.some((column,j) => order[j] !== j || column.some((v,i) => v !== chart.series[j].values[i]))) {
    snapshot()
    for (const shape of chartCopies.value) {
      const copy = shape.chart!
      copy.series = order.map(j => ({...copy.series[j],values:values[j].slice()}))
      copy.edited = true
    }
    setDirty(true)
  }
  chartEdit.value = null; nextTick(() => root.value?.focus())
}
async function dblShape(s: Shape, e: MouseEvent) {
  if (props.readonly) return
  if (s.chart) {
    const source = pkg
    if (!source || !await canEditChart(source,s.chart)) { notify(t('This chart has no editable embedded numeric range.')); return }
    if (source === pkg && slide.value.shapes.includes(s)) chartEdit.value = s.chart
    return
  }
  if (s.table) {
    if (s.table.locked) { notify(t('Tables with merged cells or fields are read-only.')); return }
    const cell = (e.target as HTMLElement).closest('td')
    if (!cell) return
    const row = Number(cell.dataset.row), col = Number(cell.dataset.col)
    selected.value = s.id; tableEdit.value = { row, col, text:s.table.rows[row][col] }
    return
  }
  if (s.kind === 'pic' || s.raw != null) return
  selected.value = s.id
  editingText.value = s.id
  if (!s.text) s.text = [{ runs: [] }]
  nextTick(() => {
    const el = root.value?.querySelector<HTMLElement>(`[data-text="${s.id}"]`)
    el?.focus()
  })
  e.stopPropagation()
}
function commitText() {
  if (!editingText.value) return
  const s = slide.value.shapes.find((x) => x.id === editingText.value)
  const el = root.value?.querySelector<HTMLElement>(`[data-text="${editingText.value}"]`)
  if (s && el) {
    const lines = el.innerText.replace(/\n$/, '').split('\n')
    const baseRPr = s.text?.[0]?.runs[0]?.rPr
    s.text = lines.map((ln) => ({ align: s.text?.[0]?.align, runs: ln ? [{ text: ln, rPr: baseRPr }] : [] }))
    setDirty(true)
  }
  editingText.value = null
}

/* ---------- shape / slide ops ---------- */
const entrance = ref<Entrance|''>(''), position = ref(0)
const positions = computed(() => 1 + (slide.value.entrances ?? []).filter(id => id !== selShape.value?.sourceId).length)
function openAnimation() {
  if (props.readonly) return
  if (!selShape.value) { notify(t('Select an object first.')); return }
  if (slide.value.timingLocked) { notify(t('This animation sequence cannot be edited here.')); return }
  const id = selShape.value.sourceId
  entrance.value = id && slide.value.effects?.[id] || ''
  position.value = id && entrance.value ? slide.value.entrances!.indexOf(id) : positions.value-1
  dlg.value = 'animation'
}
function applyAnimation() {
  const shape = selShape.value
  if (!shape || props.readonly) return
  const id = shape.sourceId
  if ((id && slide.value.effects?.[id] || '') !== entrance.value || (entrance.value && slide.value.entrances?.[position.value] !== id)) {
    snapshot()
    if (setEntrance(slide.value,shape,entrance.value || undefined,position.value)) setDirty(true)
  }
  dlg.value = ''; nextTick(() => root.value?.focus())
}
function deleteShape() {
  const shape = selShape.value
  if (!shape || props.readonly) return
  if (slide.value.timingLocked && shape.sourceId && slide.value.timingTargets?.includes(shape.sourceId)) {
    notify(t('This object is used by an imported animation.')); return
  }
  snapshot(); setEntrance(slide.value,shape,undefined,0)
  slide.value.shapes = slide.value.shapes.filter(s => s.id !== shape.id)
  selected.value = null; setDirty(true)
}
function addSlide() { snapshot(); pres.value.slides.splice(cur.value + 1, 0, newSlide()); cur.value++; selected.value = null; setDirty(true) }
function dupSlide() {
  snapshot()
  const c = clonePresentation(pres.value).slides[cur.value]
  c.id = uid('sl'); c.duplicateOf = c.part ?? c.duplicateOf; delete c.part
  pres.value.slides.splice(cur.value + 1, 0, c); cur.value++; setDirty(true)
}
function deleteSlide() { if (pres.value.slides.length <= 1) return; snapshot(); pres.value.slides.splice(cur.value, 1); cur.value = Math.min(cur.value, pres.value.slides.length - 1); selected.value = null; setDirty(true) }
function moveSlide(i: number, dir: number) { const j = i + dir; if (j < 0 || j >= pres.value.slides.length) return; snapshot(); const [s] = pres.value.slides.splice(i, 1); pres.value.slides.splice(j, 0, s); cur.value = j; setDirty(true) }
function selectSlide(i: number) { commitText(); cur.value = i; selected.value = null }
async function insertPicture() {
  const files = await pickFile('image/*')
  if (!files[0]) return
  const url = await new Promise<string>((res) => { const fr = new FileReader(); fr.onload = () => res(fr.result as string); fr.readAsDataURL(files[0]) })
  const img = new Image(); await new Promise((res) => { img.onload = res; img.src = url })
  const w = Math.min(px(pres.value.slideW) * 0.5, img.width)
  const h = img.height * (w / img.width)
  snapshot()
  slide.value.shapes.push({ id: uid('sh'), kind: 'pic', x: emu(px(pres.value.slideW) / 2 - w / 2), y: emu(px(pres.value.slideH) / 2 - h / 2), w: emu(w), h: emu(h), image: { part: '', rId: '', url } })
  setDirty(true)
}
function setFill(color: string | null) { if (!selShape.value) return; snapshot(); selShape.value.fill = color ? { color } : null; setDirty(true) }
function setLine(color: string | null) { if (!selShape.value) return; snapshot(); selShape.value.line = color ? { color, width: 1 } : null; setDirty(true) }
const placeholderBox = computed(() => {
  const ph = selShape.value?.placeholder
  return ph && pres.value.layouts?.find(l => l.part === slide.value.layoutPart)?.boxes[ph.index]
})
const boundsDraft = ref<Bounds|null>(null)
const dimensions = {x:t('Left'),y:t('Top'),w:t('Width'),h:t('Height')}
function openBounds() {
  if (props.readonly) return
  const box = placeholderBox.value
  if (!box?.owner) { notify(t('Select a placeholder with master or layout dimensions.')); return }
  const {x,y,w,h} = box
  boundsDraft.value = {x:px(x),y:px(y),w:px(w),h:px(h)}
}
function applyBounds() {
  const box = placeholderBox.value, draft = boundsDraft.value
  if (props.readonly || !box || !draft) return
  const {x,y,w,h} = draft
  const bounds = {x:emu(x),y:emu(y),w:emu(w),h:emu(h)}
  if (![x,y,w,h].every(Number.isFinite) || bounds.w <= 0 || bounds.h <= 0 || Object.values(bounds).some(n => Math.abs(n)>2147483647)) {
    notify(t('Enter valid coordinates and positive dimensions.')); return
  }
  snapshot(); resizePlaceholder(pres.value,box,bounds); setDirty(true); boundsDraft.value = null
  nextTick(() => root.value?.focus())
}
const currentMaster = computed(() => {
  const layout = pres.value.layouts?.find(l => l.part === slide.value.layoutPart)
  return layout && pres.value.masters?.[layout.master]
})
const editMaster = ref(false)
function openBackground() {
  if (props.readonly) return
  editMaster.value = false
  bgColor.value = slideBackground(pres.value,slide.value)
  dlg.value = 'bg'
}
function applyBg() {
  if (props.readonly) return
  snapshot()
  if (editMaster.value && currentMaster.value) Object.assign(currentMaster.value,{background:bgColor.value,edited:true})
  else slide.value.background = bgColor.value
  setDirty(true); dlg.value = ''; nextTick(() => root.value?.focus())
}
function fmtText(mut: (r: RPr) => void) {
  if (!selShape.value?.text) return
  snapshot()
  for (const p of selShape.value.text) for (const r of p.runs) { const rp = r.rPr || (r.rPr = {}); mut(rp) }
  setDirty(true)
}

/* ---------- slideshow ---------- */
const effect = ref<'' | 'fade' | 'push' | 'wipe'>('')
const seconds = ref(0)
function openTransition() {
  if (props.readonly) return
  if (slide.value.transition === 'other') { notify(t('This transition cannot be edited here.')); return }
  effect.value = slide.value.transition || ''
  seconds.value = (slide.value.advanceMs || 0) / 1000
  dlg.value = 'transition'
}
function applyTransition() {
  if (!Number.isFinite(seconds.value) || seconds.value < 0 || seconds.value > 86400) return
  snapshot()
  slide.value.transition = effect.value || undefined
  slide.value.advanceMs = seconds.value ? Math.round(seconds.value * 1000) : undefined
  slide.value.advanceClick = true; slide.value.transitionEdited = true
  dlg.value = ''; setDirty(true); nextTick(() => root.value?.focus())
}
function toggleHidden() {
  if (props.readonly) return
  snapshot(); slide.value.hidden = !slide.value.hidden; setDirty(true)
  nextTick(() => root.value?.focus())
}
function startShow(from?:number) {
  const index = from ?? visibleSlide(pres.value.slides,0,1)
  if (index < 0) { notify(t('All slides are hidden.')); return }
  showStep.value = 0; showIndex.value = index; show.value = true; nextTick(() => root.value?.focus())
}
watch([show, showIndex, showStep], (_, __, cleanup) => {
  if (!show.value) return
  if (showStep.value < (pres.value.slides[showIndex.value]?.entrances?.length ?? 0)) return
  const delay = pres.value.slides[showIndex.value]?.advanceMs
  if (delay == null || delay < 0 || delay > 2147483647) return
  const timer = window.setTimeout(showNext, delay)
  cleanup(() => window.clearTimeout(timer))
})
function showNext() {
  if (showStep.value < (pres.value.slides[showIndex.value].entrances?.length ?? 0)) { showStep.value++; return }
  showStep.value = 0
  const next = visibleSlide(pres.value.slides,showIndex.value+1,1)
  if (next < 0) show.value = false; else showIndex.value = next
}
function showPrev() {
  if (showStep.value) { showStep.value--; return }
  const prev = visibleSlide(pres.value.slides,showIndex.value-1,-1)
  if (prev >= 0) { showIndex.value = prev; showStep.value = pres.value.slides[prev].entrances?.length ?? 0 }
}
function onShowKey(e: KeyboardEvent) {
  if (e.key === 'Escape') show.value = false
  else if (['ArrowRight', 'ArrowDown', ' ', 'PageDown', 'Enter'].includes(e.key)) showNext()
  else if (['ArrowLeft', 'ArrowUp', 'PageUp'].includes(e.key)) showPrev()
}
const showHtml = computed(() => show.value ? slideHtml(pres.value.slides[showIndex.value], pres.value, Math.min(innerWidth, innerHeight * (pres.value.slideW / pres.value.slideH)),showStep.value) : '')

/* ---------- open / save ---------- */
async function openBytes(bytes: Uint8Array, name: string) {
  const res = await readPptx(bytes)
  pres.value = res.pres; pkg = res.pkg; slideParts = res.slideParts
  fileName.value = name.replace(/\.(pptx|pptm|ppsx|ppsm|potx|potm)$/i, '')
  cur.value = 0; selected.value = null; undoStack.length = 0; redoStack.length = 0; show.value = false
  setDirty(false); emit('ready')
}
async function open(input: File | Blob | string | OnlineSource, name?: string) {
  busy.value = 'Opening…'
  try {
    onlineSource = null; onlineWritable = false
    if (typeof input === 'string') { const f = await fetchOnline({ kind: 'http', url: input }); await openBytes(new Uint8Array(await f.blob.arrayBuffer()), name || f.name) }
    else if (input instanceof Blob) { await openBytes(new Uint8Array(await input.arrayBuffer()), name || (input instanceof File ? input.name : 'Presentation.pptx')) }
    else { const f = await fetchOnline(input); onlineSource = input; onlineWritable = input.kind === 'webdav' || input.kind === 's3' || (input.kind === 'presigned' && !!input.putUrl); await openBytes(new Uint8Array(await f.blob.arrayBuffer()), name || f.name) }
  } catch (e) { emit('error', e as Error); notify((e as Error).message) }
  finally { busy.value = '' }
}
function newDocument() { pres.value = newPresentation(); pkg = null; slideParts = []; fileName.value = 'Presentation'; cur.value = 0; selected.value = null; undoStack.length = 0; redoStack.length = 0; show.value = false; setDirty(false); emit('ready') }
async function getBlob(): Promise<Blob> { return writePptx(pres.value, { pkg: pkg || undefined, slideParts, format: pres.value.format }) }
async function save() {
  busy.value = 'Saving…'
  try {
    const blob = await getBlob(); const name = fileName.value + '.' + pres.value.format
    if (onlineSource && onlineWritable) { await saveOnline(onlineSource as SaveTarget, blob, name); setDirty(false); notify('Saved.') }
    else { emit('save', blob, name); setDirty(false) }
  } catch (e) { emit('error', e as Error); notify((e as Error).message) }
  finally { busy.value = '' }
}
async function saveAs(name?: string): Promise<Blob> { const b = await getBlob(); downloadBlob(b, (name || fileName.value) + '.' + pres.value.format); setDirty(false); return b }
async function saveTo(target: SaveTarget, name?: string) { busy.value = 'Saving…'; try { await saveOnline(target, await getBlob(), (name || fileName.value) + '.' + pres.value.format); setDirty(false); notify('Saved.') } catch (e) { emit('error', e as Error); notify((e as Error).message) } finally { busy.value = '' } }

/* ---------- menus / toolbars ---------- */
const fileMenu: MenuDef = { label: t('File'), items: [
  { label: t('New'), icon: 'new', key: 'Ctrl+N', run: newDocument },
  { label: t('Open…'), icon: 'open', key: 'Ctrl+O', run: async () => { const f = await pickFile('.pptx,.pptm,.ppsx,.ppsm,.potx,.potm'); if (f[0]) open(f[0]) } },
  { label: t('Open from Online…'), icon: 'open', run: () => { dlg.value = 'online-open' } },
  { sep: true },
  { label: t('Save'), icon: 'save', key: 'Ctrl+S', run: save },
  { label: t('Save As…'), icon: 'save', run: () => saveAs() },
  { label: t('Save to Online…'), icon: 'save', run: () => { dlg.value = 'online-save' } },
] }
const editMenu: MenuDef = { label: t('Edit'), items: [
  { label: t('Undo'), icon: 'undo', key: 'Ctrl+Z', run: undo }, { label: t('Redo'), icon: 'redo', key: 'Ctrl+Y', run: redo },
  { sep: true }, { label: t('Delete Shape'), icon: 'close', key: 'Del', run: deleteShape },
] }
const viewMenu: MenuDef = { label: t('View'), items: [
  { label: t('Fit to Window'), icon: 'zoom', run: fitZoom },
  { label: t('Zoom In'), icon: 'zoom', run: () => { zoom.value = Math.min(200, zoom.value + 10) } },
  { label: t('Zoom Out'), icon: 'zoom', run: () => { zoom.value = Math.max(20, zoom.value - 10) } },
  { label: t('Slide Show'), icon: 'slideshow', key: 'F5', run: () => startShow(cur.value) },
] }
const insertMenu: MenuDef = { label: t('Insert'), items: [
  { label: t('Table…'), icon:'table', run:openTable },
  { label: t('New Slide'), icon: 'newSlide', key: 'Ctrl+M', run: addSlide },
  { label: t('Duplicate Slide'), icon: 'copy', run: dupSlide },
  { label: t('Text Box'), icon: 'textbox', run: () => { tool.value = 'textbox' } },
  { label: t('Picture…'), icon: 'picture', run: insertPicture },
  { label: t('Shape'), icon: 'rect', sub: PRESETS.map((p) => ({ label: p, run: () => { tool.value = p } })) },
] }
const layoutChoice = ref<string|null>(null)
const displayed = computed(() => displayShapes(pres.value,slide.value))
function openLayout() {
  if (props.readonly) return
  const layouts = pres.value.layouts
  if (!layouts?.length) { notify(t('This presentation has no imported layouts.')); return }
  layoutChoice.value = slide.value.layoutPart ?? layouts[0].part
}
function applyLayout() {
  if (props.readonly || !layoutChoice.value) return
  if (slide.value.layoutPart !== layoutChoice.value) {
    snapshot(); applySlideLayout(pres.value,slide.value,layoutChoice.value); setDirty(true)
  }
  layoutChoice.value = null; nextTick(() => root.value?.focus())
}
const formatMenu: MenuDef = { label: t('Format'), items: [
  { label:t('Slide Layout…'), icon:'design', run:openLayout },
  { label:t('Placeholder Dimensions…'), icon:'design', run:openBounds },
  { label: t('Bold'), icon: 'bold', run: () => fmtText((r) => { r.bold = !r.bold }) },
  { label: t('Italic'), icon: 'italic', run: () => fmtText((r) => { r.italic = !r.italic }) },
  { label: t('Shape Fill'), icon: 'fillColor', run: () => setFill('#4472c4') },
  { label: t('No Fill'), icon: 'fillColor', run: () => setFill(null) },
  { label: t('Shape Outline'), icon: 'lineColor', run: () => setLine('#2f5597') },
  { label: t('Slide Background…'), icon: 'design', run:openBackground },
] }
const showMenu: MenuDef = { label: t('Slide Show'), items: [
  { label: t('Slide Transition…'), run: openTransition },
  { label: t('Object Animation…'), run: openAnimation },
  { label: t('Hide Slide'), run:toggleHidden },
  { label: t('From Beginning'), icon: 'slideshow', key: 'F5', run: () => startShow() },
  { label: t('From Current Slide'), icon: 'slideshow', run: () => startShow(cur.value) },
] }
const toolsMenu: MenuDef = { label: t('Tools'), items: [{ label: t('About VPptx'), icon: 'help', run: () => { dlg.value = 'about' } }] }
const helpMenu: MenuDef = { label: t('Help'), items: [{ label: t('About VPptx'), icon: 'help', run: () => { dlg.value = 'about' } }] }
const menus = computed(() => [fileMenu, editMenu, viewMenu, insertMenu, formatMenu, showMenu, toolsMenu, helpMenu])

const stdTools = computed<ToolbarItem[]>(() => [
  { kind: 'button', id: 'new', icon: 'new', run: newDocument },
  { kind: 'button', id: 'open', icon: 'open', run: async () => { const f = await pickFile('.pptx,.ppsx'); if (f[0]) open(f[0]) } },
  { kind: 'button', id: 'save', icon: 'save', run: save },
  { kind: 'sep' },
  { kind: 'button', id: 'newslide', icon: 'newSlide', tip: t('New Slide'), run: addSlide },
  { kind: 'button', id: 'undo', icon: 'undo', run: undo }, { kind: 'button', id: 'redo', icon: 'redo', run: redo },
  { kind: 'sep' },
  { kind: 'button', id: 'show', icon: 'slideshow', tip: t('Slide Show'), run: () => startShow(cur.value) },
])
const drawTools = computed<ToolbarItem[]>(() => [
  { kind: 'button', id: 'select', icon: 'select', tip: t('Select'), on: tool.value === 'select', run: () => { tool.value = 'select' } },
  { kind: 'button', id: 'textbox', icon: 'textbox', tip: t('Text Box'), on: tool.value === 'textbox', run: () => { tool.value = 'textbox' } },
  { kind: 'button', id: 'line', icon: 'line', tip: t('Line'), on: tool.value === 'line', run: () => { tool.value = 'line' } },
  { kind: 'button', id: 'rect', icon: 'rect', tip: t('Rectangle'), on: tool.value === 'rect', run: () => { tool.value = 'rect' } },
  { kind: 'button', id: 'oval', icon: 'oval', tip: t('Oval'), on: tool.value === 'ellipse', run: () => { tool.value = 'ellipse' } },
  { kind: 'button', id: 'arrow', icon: 'arrowTool', tip: t('Arrow'), on: tool.value === 'rightArrow', run: () => { tool.value = 'rightArrow' } },
  { kind: 'sep' },
  { kind: 'button', id: 'fill', icon: 'fillColor', tip: t('Fill'), run: () => setFill('#4472c4') },
  { kind: 'button', id: 'linecolor', icon: 'lineColor', tip: t('Line'), run: () => setLine('#2f5597') },
  { kind: 'button', id: 'pic', icon: 'picture', tip: t('Picture'), run: insertPicture },
])
const ribbonTabs = computed<RibbonTab[]>(() => [
  { id: 'home', label: t('Home'), groups: [ { label: t('Slides'), items: [ { kind: 'button', id: 'ns', icon: 'newSlide', label: t('New Slide'), run: addSlide },
    { kind:'button', id:'layout', icon:'design', label:t('Layout'), run:openLayout },
    { kind:'button', id:'bounds', icon:'design', label:t('Placeholder Dimensions'), run:openBounds } ] }, { label: t('Clipboard'), items: stdTools.value.slice(4, 7) } ] },
  { id: 'insert', label: t('Insert'), groups: [
    { label:t('Tables'), items:[{ kind:'button', id:'table', icon:'table', label:t('Table'), run:openTable }] },
    { label: t('Illustrations'), items: [ { kind: 'button', id: 'pic', icon: 'picture', label: t('Picture'), run: insertPicture }, { kind: 'button', id: 'shape', icon: 'rect', label: t('Shapes'), menu: PRESETS.map((p) => ({ label: p, run: () => { tool.value = p } })) }, { kind: 'button', id: 'tb', icon: 'textbox', label: t('Text Box'), run: () => { tool.value = 'textbox' } } ] } ] },
  { id: 'transitions', label: t('Transitions'), groups: [{ label: t('Transition to This Slide'), items: [{ kind: 'button', id: 'transition', icon: 'slideshow', label: t('Slide Transition'), run: openTransition }] }] },
  { id: 'animations', label: t('Animations'), groups: [{ label: t('Entrance'), items: [{ kind: 'button', id: 'animation', icon: 'slideshow', label: t('Object Animation'), run: openAnimation }] }] },
  { id: 'show', label: t('Slide Show'), groups: [ { label: t('Start'), items: [
    { kind: 'button', id: 'fs', icon: 'slideshow', label: t('From Start'), run: () => startShow() },
    { kind: 'button', id: 'fc', icon: 'slideshow', label: t('Current'), run: () => startShow(cur.value) },
    { kind: 'button', id: 'hidden', icon:'properties', label:t('Hide Slide'), on:!!slide.value.hidden, run:toggleHidden } ] } ] },
])
const statusCells = computed<StatusCell[]>(() => [
  { text: `Slide ${cur.value + 1} of ${pres.value.slides.length}`, grow: true },
  { text: zoom.value + '%', act: true, run: () => { zoom.value = zoom.value >= 200 ? 20 : zoom.value + 10 } },
])
function thumbHtml(s: Slide): string { return slideHtml(s, pres.value, 150) }

/* ---------- keyboard ---------- */
function onKey(e: KeyboardEvent) {
  if ((e.target as HTMLElement).closest('.dlg,textarea,input')) return
  if (show.value) { onShowKey(e); return }
  if (editingText.value) { if (e.key === 'Escape') { commitText(); nextTick(() => root.value?.focus()) } return }
  const mod = e.ctrlKey || e.metaKey
  const k = e.key.toLowerCase()
  if (mod) {
    const map: Record<string, () => void> = { s: save, o: async () => { const f = await pickFile('.pptx'); if (f[0]) open(f[0]) }, n: newDocument, z: () => (e.shiftKey ? redo() : undo()), y: redo, m: addSlide, d: dupSlide }
    if (map[k]) { e.preventDefault(); map[k]() }
    return
  }
  if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); deleteShape() }
  else if (e.key === 'F5') { e.preventDefault(); startShow() }
  else if (e.key === 'Escape') { selected.value = null }
  else if (selected.value && ['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(e.key)) {
    e.preventDefault()
    const s = selShape.value; const d = emu(e.shiftKey ? 10 : 1)
    if (props.readonly || !s) return
    snapshot()
    const box = displayed.value.find(item => item.id === s.id)
    if (box && box !== s) Object.assign(s,{x:box.x,y:box.y,w:box.w,h:box.h})
    if (e.key === 'ArrowUp') s.y -= d
    if (e.key === 'ArrowDown') s.y += d
    if (e.key === 'ArrowLeft') s.x -= d
    if (e.key === 'ArrowRight') s.x += d
    setDirty(true)
  }
}
function onOnlineSubmit(source: OnlineSource | SaveTarget) { if (dlg.value === 'online-open') { dlg.value = ''; open(source as OnlineSource) } else { dlg.value = ''; saveTo(source as SaveTarget) } }

onMounted(async () => {
  window.addEventListener('mousemove', onMove)
  window.addEventListener('mouseup', onUp)
  fitRo = new ResizeObserver(() => fitZoom())
  if (editorWrap.value) fitRo.observe(editorWrap.value)
  if (props.src) await open(props.src, props.fileName); else newDocument()
  nextTick(fitZoom)
  root.value?.focus()
})
onBeforeUnmount(() => { window.removeEventListener('mousemove', onMove); window.removeEventListener('mouseup', onUp); fitRo?.disconnect() })
watch(() => props.src, (s) => { if (s) open(s, props.fileName) })

defineExpose<OfficeApi>({ open, newDocument, getBlob, save, saveAs, saveTo, get name() { return fileName.value }, get dirty() { return dirty.value } })
</script>

<template>
  <div ref="root" class="vo-app" :data-look="look" :data-layout="layout" tabindex="0" @keydown="onKey">
    <div class="app">
      <div class="cmdbars">
        <div class="menurow"><VoMenuBar :menus="menus" /></div>
        <div class="toolbars"><div class="tb-row"><VoToolbar :items="stdTools" /></div></div>
        <VoRibbon :tabs="ribbonTabs" @file="dlg = 'online-open'" />
      </div>
      <div class="main">
        <div class="leftpane">
          <div class="thumbs">
            <div v-for="(s, i) in pres.slides" :key="s.id" class="thumb" :class="{ on: i === cur }" @click="selectSlide(i)">
              <div class="thumb-in" v-html="thumbHtml(s)"></div>
              <div class="thumb-n">{{ i + 1 }} {{ s.hidden ? t('Hidden') : '' }}</div>
            </div>
          </div>
        </div>
        <div class="center">
          <div ref="editorWrap" class="editor-wrap">
            <div class="slidecanvas" :style="{ width: slideWpx * scale + 'px', height: slideHpx * scale + 'px', background: slideBackground(pres,slide) }" @mousedown="canvasDown">
              <div v-for="s in displayed" :key="s.id" class="shape" :class="{ sel: selected === s.id }" :style="shapeStyle(s)"
                @mousedown="startMove(s, $event)" @dblclick="dblShape(s, $event)">
                <div v-if="s.table" style="height:100%;overflow:hidden" v-html="tableHtml(s.table,scale)"></div>
                <div v-else-if="s.chart" style="height:100%" v-html="chartSvg(s.chart)"></div>
                <img v-else-if="s.kind === 'pic' && s.image" :src="s.image.url" class="shape-img" draggable="false">
                <svg v-else-if="s.raw == null" :width="px(s.w)" :height="px(s.h)" :viewBox="`0 0 ${px(s.w)} ${px(s.h)}`" class="shape-svg" v-html="shapeSvg(s)"></svg>
                <div v-else class="shape-raw"></div>
                <div v-if="!s.table && s.kind !== 'pic' && s.raw == null" class="shape-text" :data-text="s.id"
                  :contenteditable="editingText === s.id" @input="setDirty(true)" @blur="commitText" v-html="textHtml(s)"></div>
                <template v-if="selected === s.id && editingText !== s.id">
                  <span v-for="h in ['nw','n','ne','e','se','s','sw','w']" :key="h" class="oh" :class="'oh-' + h" @mousedown="startResize(s, h, $event)"></span>
                </template>
              </div>
            </div>
          </div>
          <div class="notes">
            <textarea :key="slide.id" :readonly="readonly" :value="slide.notes || ''" placeholder="Click to add notes" @input="slide.notes = ($event.target as HTMLTextAreaElement).value; setDirty(true)"></textarea>
          </div>
        </div>
      </div>
      <div class="drawrow"><VoToolbar :items="drawTools" :grip="false" /></div>
      <VoStatusBar :cells="statusCells" />
    </div>

    <div v-if="show" class="slideshow" @click="(pres.slides[showIndex].advanceClick !== false || showStep < (pres.slides[showIndex].entrances?.length ?? 0)) && showNext()" tabindex="0">
      <div :key="showIndex" class="show-slide" :data-effect="pres.slides[showIndex].transition" v-html="showHtml"></div>
    </div>

    <VoDialog v-if="boundsDraft" :title="t('Placeholder Dimensions')" :width="390" @close="boundsDraft = null">
      <p>{{ placeholderBox?.owner === slide.layoutPart ? t('Applies to all slides inheriting this layout placeholder.') : t('Applies to all layouts and slides inheriting this master placeholder.') }}</p>
      <p v-for="(label,key) in dimensions" :key="key"><label>{{ label }} (px) <input v-model.number="boundsDraft[key]" type="number" step="any"></label></p>
      <template #foot><button class="btn primary" @click="applyBounds">{{ t('Apply') }}</button><button class="btn" @click="boundsDraft = null">{{ t('Cancel') }}</button></template>
    </VoDialog>
    <VoDialog v-if="layoutChoice != null" :title="t('Slide Layout')" :width="390" @close="layoutChoice = null">
      <select v-model="layoutChoice" size="8" style="width:100%" :aria-label="t('Layout')">
        <option v-for="layout in pres.layouts" :key="layout.part" :value="layout.part">{{ layout.name }} — {{ layout.master.split('/').pop() }}</option>
      </select>
      <p>{{ t('Applies the layout to existing placeholders. No new placeholders are added.') }}</p>
      <template #foot><button class="btn primary" @click="applyLayout">{{ t('OK') }}</button><button class="btn" @click="layoutChoice = null">{{ t('Cancel') }}</button></template>
    </VoDialog>
    <VoDialog v-if="tableSize" :title="t('Insert Table')" :width="320" @close="tableSize = null">
      <form id="insert-table" @submit.prevent="insertTable">
        <p><label>{{ t('Rows') }} <input v-model.number="tableSize.rows" type="number" min="1" max="50" required /></label></p>
        <label>{{ t('Columns') }} <input v-model.number="tableSize.cols" type="number" min="1" max="50" required /></label>
      </form>
      <template #foot><button class="btn primary" form="insert-table">{{ t('OK') }}</button><button class="btn" @click="tableSize = null">{{ t('Cancel') }}</button></template>
    </VoDialog>
    <ChartData v-if="chartEdit" :chart="chartEdit" :shared="chartCopies.length > 1" @close="chartEdit = null" @apply="applyChart" />
    <VoDialog v-if="tableEdit" :title="t('Edit Cell')" :width="360" @close="tableEdit = null">
      <textarea v-model="tableEdit.text" rows="4" style="width:100%" :aria-label="t('Cell text')" />
      <template #foot><button class="btn primary" @click="applyCell">{{ t('OK') }}</button><button class="btn" @click="tableEdit = null">{{ t('Cancel') }}</button></template>
    </VoDialog>
    <VoDialog v-if="dlg === 'animation'" :title="t('Object Animation')" :width="340" @close="dlg = ''">
      <p><label>{{ t('Entrance') }} <select v-model="entrance">
        <option value="">{{ t('None') }}</option><option value="appear">{{ t('Appear') }}</option><option value="fade">{{ t('Fade') }}</option>
      </select></label></p>
      <p v-if="entrance"><label>{{ t('Click order') }} <select v-model="position"><option v-for="i in positions" :key="i" :value="i-1">{{ i }}</option></select></label></p>
      <template #foot><button class="btn primary" @click="applyAnimation">{{ t('Apply') }}</button><button class="btn" @click="dlg = ''">{{ t('Cancel') }}</button></template>
    </VoDialog>
    <VoDialog v-if="dlg === 'transition'" :title="t('Slide Transition')" :width="340" @close="dlg = ''">
      <label>{{ t('Effect') }} <select v-model="effect">
        <option value="">{{ t('None') }}</option><option value="fade">{{ t('Fade') }}</option>
        <option value="push">{{ t('Push') }}</option><option value="wipe">{{ t('Wipe') }}</option>
      </select></label>
      <p><label>{{ t('Advance after (seconds, 0 for manual)') }} <input v-model.number="seconds" type="number" min="0" max="86400" step="0.1" /></label></p>
      <template #foot><button class="btn primary" @click="applyTransition">{{ t('Apply') }}</button><button class="btn" @click="dlg = ''">{{ t('Cancel') }}</button></template>
    </VoDialog>

    <VoDialog v-if="dlg === 'bg'" :title="t('Slide Background')" :width="300" @close="dlg = ''">
      <div class="field"><label>{{ t('Color') }}</label><input v-model="bgColor" type="color"></div>
      <label v-if="currentMaster"><input v-model="editMaster" type="checkbox"> {{ t('Replace the slide master background') }}</label>
      <p v-if="editMaster">{{ t('Applies to all slides inheriting this background. Slide and layout overrides take priority.') }}</p>
      <template #foot><button class="btn primary" @click="applyBg">{{ t('Apply') }}</button><button class="btn" @click="dlg = ''">{{ t('Cancel') }}</button></template>
    </VoDialog>
    <VoDialog v-if="dlg === 'about'" :title="t('About VPptx')" :width="360" @close="dlg = ''">
      <div class="about"><div class="about-head"><span class="about-name">VPptx</span></div><p>{{ t('A Vue 3 presentation editor that opens and saves PowerPoint files.') }}</p></div>
      <template #foot><button class="btn primary" @click="dlg = ''">{{ t('OK') }}</button></template>
    </VoDialog>
    <VoOnlineDialog v-if="dlg === 'online-open'" mode="open" @close="dlg = ''" @submit="onOnlineSubmit" />
    <VoOnlineDialog v-if="dlg === 'online-save'" mode="save" :file-name="fileName + '.pptx'" @close="dlg = ''" @submit="onOnlineSubmit" />
    <VoBusy v-if="busy" :label="busy" />
    <VoToast v-if="toast" :message="toast" @done="toast = ''" />
  </div>
</template>

<style scoped>
.vo-app { outline: none; }
.main { flex: 1; min-height: 0; display: flex; }
.leftpane { flex: none; width: 180px; background: var(--surface); border-right: 1px solid var(--chrome-line); overflow: auto; }
.thumbs { display: flex; flex-direction: column; align-items: center; gap: 10px; padding: 8px; }
.thumb { border: 1px solid var(--grid-line); background: #fff; cursor: pointer; position: relative; }
.thumb.on { outline: 3px solid var(--thumb-on); }
.thumb-in { width: 150px; height: 84px; overflow: hidden; pointer-events: none; }
.thumb-n { font-size: 10px; text-align: center; }
.center { flex: 1; min-width: 0; display: flex; flex-direction: column; }
.editor-wrap { flex: 1; min-height: 0; overflow: auto; background: var(--canvas); display: flex; align-items: center; justify-content: center; padding: 20px; }
.slidecanvas { position: relative; box-shadow: 0 0 0 1px #c9c9c9, 2px 2px 10px rgba(0,0,0,.3); flex: none; }
.shape { position: absolute; }
.shape.sel { outline: 1px solid rgba(0,0,0,.6); }
.shape-svg { position: absolute; inset: 0; overflow: visible; pointer-events: none; }
.shape-img { width: 100%; height: 100%; object-fit: fill; pointer-events: none; }
.shape-raw { position: absolute; inset: 0; border: 1px dashed #999; background: #eee; }
.shape-text { position: absolute; inset: 4px; overflow: hidden; font-size: 18px; color: #000; outline: none; }
.shape-text[contenteditable="true"] { cursor: text; background: rgba(255,255,255,.6); }
.oh { position: absolute; width: 7px; height: 7px; background: #fff; border: 1px solid #000; margin: -3.5px 0 0 -3.5px; }
.oh-nw { left: 0; top: 0; cursor: nwse-resize; } .oh-n { left: 50%; top: 0; cursor: ns-resize; } .oh-ne { left: 100%; top: 0; cursor: nesw-resize; }
.oh-e { left: 100%; top: 50%; cursor: ew-resize; } .oh-se { left: 100%; top: 100%; cursor: nwse-resize; } .oh-s { left: 50%; top: 100%; cursor: ns-resize; }
.oh-sw { left: 0; top: 100%; cursor: nesw-resize; } .oh-w { left: 0; top: 50%; cursor: ew-resize; }
.notes { flex: none; height: 70px; border-top: 1px solid var(--chrome-line); background: var(--surface); }
.notes textarea { width: 100%; height: 100%; border: 0; resize: none; padding: 4px 8px; font: 11px var(--ui-font); outline: none; }
.drawrow { flex: none; padding: 1px 2px; background: linear-gradient(90deg, var(--dock-a), var(--dock-b)); border-top: 1px solid var(--chrome-line); }
.slideshow { position: fixed; inset: 0; background: #000; z-index: 4000; display: flex; align-items: center; justify-content: center; outline: none; }
.show-slide { background: #fff; }
@media (prefers-reduced-motion: no-preference) {
  .show-slide[data-effect="fade"] { animation: slide-fade .5s; }
  .show-slide[data-effect="push"] { animation: slide-push .5s; }
  .show-slide[data-effect="wipe"] { animation: slide-wipe .5s; }
}
@keyframes slide-fade { from { opacity: 0; } }
@keyframes slide-push { from { transform: translateX(100%); } }
@keyframes slide-wipe { from { clip-path: inset(0 0 0 100%); } to { clip-path: inset(0); } }
</style>
