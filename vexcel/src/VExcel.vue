<script setup lang="ts">
import { ref, computed, onMounted, onBeforeUnmount, watch, nextTick } from 'vue'
import {
  VoMenuBar, VoToolbar, VoStatusBar, VoDialog, VoToast, VoBusy, VoRibbon, VoOnlineDialog,
  useLook, t, pickFile, downloadBlob, fetchOnline, saveOnline,
  type MenuDef, type MenuItem, type ToolbarItem, type RibbonTab, type StatusCell, type Look,
  type OnlineSource, type SaveTarget, type OfficeApi, type Package,
} from '@voffice/shared'
import { type Workbook, type Sheet, type Cell, type CfRule, type DvRule, type Comment, newWorkbook, newSheet, addr, parseAddr, colName, getCell, setCell, styleIndex, cloneWorkbook, cellText } from './engine/model'
import { recalc, renameDefinedName } from './engine/calc'
import { translateRefs } from './engine/formula'
import NameManager from './NameManager.vue'
import FilterDialog from './FilterDialog.vue'
import ChartDialog from './ChartDialog.vue'
import PivotSource from './PivotSource.vue'
import SlicerItems from './SlicerItems.vue'
import { selectSlicer } from './engine/slicers'
import { changePivotSource } from './engine/pivots'
import { createChart } from './engine/charts'
import { newThreadMessage, threadReply, type Chart } from './engine/model'
import { applyFilter, setFilterColumn } from './engine/filter'
import type { CfRange, FilterColumn } from './engine/model'
import { type DefinedName, renameWorksheet, removeWorksheet } from './engine/model'
import { formatValue } from './engine/numfmt'
import { computeLayout, drawGrid, pointToCell, cellRect, normSel, visibleStep, type Sel, type Layout } from './engine/grid'
import { readXlsx } from './engine/xlsx-read'
import { writeXlsx } from './engine/xlsx-write'
import { parseCsv, writeCsv } from './engine/csv'
import { dvAt, dvCheck, dvList, dvMessage, type DvItem } from './engine/dv'

const props = defineProps<{ src?: string | File | Blob | OnlineSource; fileName?: string; look?: Look; readonly?: boolean }>()
const emit = defineEmits<{ ready: []; change: [dirty: boolean]; save: [blob: Blob, name: string]; error: [err: Error]; openRequest: []; saveRequest: [] }>()
const { look, layout } = useLook(props.look)
watch(() => props.look, (l) => { if (l) look.value = l })

const root = ref<HTMLElement | null>(null)
const canvas = ref<HTMLCanvasElement | null>(null)
const wrap = ref<HTMLElement | null>(null)
const editor = ref<HTMLTextAreaElement | null>(null)

const wb = ref<Workbook>(newWorkbook())
const sel = ref<Sel>({ r: 0, c: 0, r2: 0, c2: 0 })
const scroll = ref({ x: 0, y: 0 })
const linkAddress = ref('')
const editing = ref<{ r: number; c: number; value: string } | null>(null)
const fileName = ref(props.fileName || 'Book1')
const dirty = ref(false)
const busy = ref('')
const toast = ref('')
const version = ref(0)
const wrapSize = ref({ w: 800, h: 500 })
let pkg: Package | null = null
let sheetParts: string[] = []
let sourceFormat = 'xlsx'
let onlineSource: OnlineSource | null = null
let onlineWritable = false
const undoStack: Workbook[] = []
const redoStack: Workbook[] = []
let clipboard: { cells: (Cell | undefined)[][]; baseR: number; baseC: number } | null = null
let dragging = false
const resizeCursor = ref<'col' | 'row' | ''>('')
let resizing: { axis: 'col' | 'row'; index: number; start: number; size: number; changed: boolean } | null = null
let headerDragging: { axis: 'row' | 'col'; anchor: number } | null = null

const sheet = computed(() => wb.value.sheets[wb.value.active])
const zoom = computed({ get: () => sheet.value.zoom ?? 100, set: (v: number) => { sheet.value.zoom = v } })
const showGrid = computed({ get: () => sheet.value.showGrid !== false, set: (v: boolean) => { sheet.value.showGrid = v } })
const scale = computed(() => zoom.value / 100)
const layoutCache = computed<Layout>(() => { version.value; return computeLayout(sheet.value) })
const totalW = computed(() => layoutCache.value.xs[layoutCache.value.nw])
const totalH = computed(() => layoutCache.value.ys[layoutCache.value.nh])
const activeCell = computed(() => getCell(sheet.value, sel.value.r, sel.value.c))
const formulaText = computed(() => activeCell.value?.f != null ? '=' + activeCell.value.f : (activeCell.value?.v != null ? String(activeCell.value.v) : ''))
const selStats = computed(() => {
  version.value
  const s = normSel(sel.value)
  let sum = 0, count = 0, n = 0
  for (let r = s.r1; r <= s.r2; r++) for (let c = s.c1; c <= s.c2; c++) {
    const cell = getCell(sheet.value, r, c)
    if (cell && typeof cell.v === 'number') { sum += cell.v; n++ }
    if (cell && cell.v != null && cell.v !== '') count++
  }
  return { sum, count, avg: n ? sum / n : 0, n }
})

const editorStyle = computed(() => {
  if (!editing.value) return {}
  const z = zoom.value / 100
  const rect = cellRect(layoutCache.value, sheet.value, editing.value.r, editing.value.c)
  return {
    left: (rect.x - scroll.value.x) * z + 'px',
    top: (rect.y - scroll.value.y) * z + 'px',
    width: Math.max(60, rect.w * z) + 'px',
    height: Math.max(20, rect.h * z) + 'px',
    fontSize: 11 * z + 'px',
  }
})

function notify(m: string) { toast.value = m; setTimeout(() => { if (toast.value === m) toast.value = '' }, 5000) }
function setDirty(d: boolean) { if (dirty.value !== d) { dirty.value = d; emit('change', d) } }
function redraw() {
  if (!canvas.value) return
  drawGrid(canvas.value, { sheet: sheet.value, wb: wb.value, layout: layoutCache.value, sel: sel.value, scrollX: scroll.value.x, scrollY: scroll.value.y, zoom: zoom.value / 100, showGrid: showGrid.value })
}
function refresh() { version.value++; nextTick(redraw) }
function snapshot() { undoStack.push(cloneWorkbook(wb.value)); if (undoStack.length > 50) undoStack.shift(); redoStack.length = 0 }
function undo() { const s = undoStack.pop(); if (!s) return; redoStack.push(cloneWorkbook(wb.value)); wb.value = s; recalc(wb.value); refresh(); setDirty(true) }
function redo() { const s = redoStack.pop(); if (!s) return; undoStack.push(cloneWorkbook(wb.value)); wb.value = s; recalc(wb.value); refresh(); setDirty(true) }

/* ---------- editing ---------- */
function commitEdit(move: 'down' | 'right' | 'none' = 'down') {
  if (!editing.value) return
  const { r, c, value } = editing.value
  if (!accepts(r, c, value)) return
  editing.value = null
  snapshot()
  if (!applyValue(r, c, value)) { undoStack.pop(); return }
  if (move !== 'none') {
    const row = visibleStep(layoutCache.value.ys, r, move === 'down' ? 1 : 0)
    const col = visibleStep(layoutCache.value.xs, c, move === 'right' ? 1 : 0)
    sel.value = { r: row, c: col, r2: row, c2: col }
    scrollIntoView(row, col)
  }
  refresh()
  nextTick(() => root.value?.focus())
}
/** a formula is checked after it is calculated; a plain value is checked as typed */
function accepts(r: number, c: number, text: string): boolean {
  if (text === '' || text.startsWith('=')) return true
  const num = Number(text)
  const isNum = text.trim() !== '' && !isNaN(num) && /^[-+]?[\d.,]+(e[-+]?\d+)?%?$/i.test(text.trim())
  const broken = dvCheck(wb.value, sheet.value, r, c, isNum ? num : text)
  if (!broken || broken.showError === false) return true
  notify(dvMessage(broken))
  // Excel's warning still offers to keep the entry; only an information alert lets it through here
  return broken.errorStyle === 'information' || broken.errorStyle === 'warning'
}
/** false when a calculated formula breaks the cell's validation and the old value is kept */
function applyValue(r: number, c: number, text: string): boolean {
  const prev = getCell(sheet.value, r, c)
  let cell: Cell | undefined
  if (text === '') cell = prev?.s != null ? { s: prev.s } : undefined
  else if (text.startsWith('=')) cell = { f: text.slice(1), s: prev?.s }
  else {
    const num = Number(text)
    const isNum = text.trim() !== '' && !isNaN(num) && /^[-+]?[\d.,]+(e[-+]?\d+)?%?$/i.test(text.trim())
    cell = isNum ? { v: num, t: 'n', s: prev?.s } : { v: text, t: 's', s: prev?.s }
  }
  setCell(sheet.value, r, c, cell)
  recalc(wb.value)
  if (cell?.f != null) {
    const got = getCell(sheet.value, r, c)
    const broken = dvCheck(wb.value, sheet.value, r, c, got?.v ?? '')
    if (broken && broken.errorStyle !== 'information' && broken.errorStyle !== 'warning') {
      setCell(sheet.value, r, c, prev)
      recalc(wb.value)
      notify(dvMessage(broken))
      return false
    }
  }
  setDirty(true)
  return true
}
function startEdit(initial?: string) {
  if (props.readonly) return
  const { r, c } = sel.value
  editing.value = { r, c, value: initial != null ? initial : (activeCell.value?.f != null ? '=' + activeCell.value.f : String(activeCell.value?.v ?? '')) }
  nextTick(() => { editor.value?.focus(); if (initial == null) editor.value?.select() })
}
function clearCells() {
  snapshot()
  const s = normSel(sel.value)
  for (let r = s.r1; r <= s.r2; r++) for (let c = s.c1; c <= s.c2; c++) {
    const prev = getCell(sheet.value, r, c)
    setCell(sheet.value, r, c, prev?.s != null ? { s: prev.s } : undefined)
  }
  recalc(wb.value); setDirty(true); refresh()
}
function fmtCell(mut: (s: import('./engine/model').CellStyle) => void) {
  snapshot()
  const s = normSel(sel.value)
  for (let r = s.r1; r <= s.r2; r++) for (let c = s.c1; c <= s.c2; c++) {
    const prev = getCell(sheet.value, r, c) || {}
    const style = { ...(prev.s != null ? wb.value.styles[prev.s] : {}) }
    mut(style)
    setCell(sheet.value, r, c, { ...prev, s: styleIndex(wb.value, style) })
  }
  setDirty(true); refresh()
}

/* ---------- conditional formatting ---------- */
const CF_PRESETS = [
  { label: 'Light Red Fill with Dark Red Text', fill: '#ffc7ce', color: '#9c0006' },
  { label: 'Yellow Fill with Dark Yellow Text', fill: '#ffeb9c', color: '#9c6500' },
  { label: 'Green Fill with Dark Green Text', fill: '#c6efce', color: '#006100' },
]
const cfKinds = [
  { id: 'greaterThan', label: t('Greater Than…') },
  { id: 'lessThan', label: t('Less Than…') },
  { id: 'between', label: t('Between…') },
  { id: 'equal', label: t('Equal To…') },
  { id: 'containsText', label: t('Text that Contains…') },
  { id: 'duplicateValues', label: t('Duplicate Values…') },
]
const cfDlg = ref<{ kind: string; v1: string; v2: string; preset: number } | null>(null)
function openCf(kind = 'greaterThan') {
  if (props.readonly) return
  cfDlg.value = { kind, v1: '', v2: '', preset: 0 }
}
function applyCf() {
  const d = cfDlg.value
  if (!d) return
  if (d.kind !== 'duplicateValues' && d.v1.trim() === '') { notify(t('Enter a value for the rule.')); return }
  if (d.kind === 'between' && d.v2.trim() === '') { notify(t('Enter both values for the rule.')); return }
  snapshot()
  const s = normSel(sel.value)
  const preset = CF_PRESETS[d.preset] || CF_PRESETS[0]
  const style = { fill: preset.fill, font: { color: preset.color } }
  const key = JSON.stringify(style)
  let dxfId = wb.value.dxfs.findIndex((x) => !x.raw && JSON.stringify(x.style) === key)
  if (dxfId < 0) { dxfId = wb.value.dxfs.length; wb.value.dxfs.push({ style }) }
  const priority = sheet.value.cf.length ? Math.min(...sheet.value.cf.map((r) => r.priority)) - 1 : 1
  const rule: CfRule = { type: 'cellIs', priority, dxfId, ranges: [s] }
  const operand = (v: string) => { const n = v.trim(); return n !== '' && !isNaN(Number(n)) ? n : JSON.stringify(v) }
  if (d.kind === 'duplicateValues') rule.type = 'duplicateValues'
  else if (d.kind === 'containsText') {
    rule.type = 'containsText'; rule.operator = 'containsText'; rule.text = d.v1
    rule.formulas = [`NOT(ISERROR(SEARCH(${JSON.stringify(d.v1)},${addr(s.r1, s.c1)})))`]
  } else {
    rule.operator = d.kind
    rule.formulas = d.kind === 'between' ? [operand(d.v1), operand(d.v2)] : [operand(d.v1)]
  }
  sheet.value.cf.push(rule)
  cfDlg.value = null
  setDirty(true); refresh()
}
function clearCf() {
  if (props.readonly) return
  const s = normSel(sel.value)
  const keep = sheet.value.cf.filter((r) => !r.ranges.some((g) => g.r1 <= s.r2 && g.r2 >= s.r1 && g.c1 <= s.c2 && g.c2 >= s.c1))
  if (keep.length === sheet.value.cf.length) return
  snapshot()
  sheet.value.cf = keep
  setDirty(true); refresh()
}
const cfMenuItems: MenuItem[] = [
  ...cfKinds.map((k) => ({ label: k.label, run: () => openCf(k.id) })),
  { sep: true },
  { label: t('Clear Rules from Selected Cells'), run: clearCf },
]

/* ---------- data validation ---------- */
const DV_TYPES = [
  { id: 'any', label: t('Any value') },
  { id: 'whole', label: t('Whole number') },
  { id: 'decimal', label: t('Decimal') },
  { id: 'list', label: t('List') },
  { id: 'date', label: t('Date') },
  { id: 'textLength', label: t('Text length') },
  { id: 'custom', label: t('Custom') },
]
const DV_OPS = [
  { id: 'between', label: t('between') },
  { id: 'notBetween', label: t('not between') },
  { id: 'equal', label: t('equal to') },
  { id: 'notEqual', label: t('not equal to') },
  { id: 'greaterThan', label: t('greater than') },
  { id: 'lessThan', label: t('less than') },
  { id: 'greaterThanOrEqual', label: t('greater than or equal to') },
  { id: 'lessThanOrEqual', label: t('less than or equal to') },
]
const dvDlg = ref<{ type: string; op: string; v1: string; v2: string; error: string } | null>(null)
const dvOpen = ref(false)
const dvItems = computed<DvItem[]>(() => {
  version.value
  const d = dvAt(sheet.value, sel.value.r, sel.value.c)
  if (!d || d.type !== 'list' || d.showDrop === false) return []
  return dvList(wb.value, sheet.value, d, sel.value.r, sel.value.c)
})
function openDv() {
  if (props.readonly) return
  const cur = dvAt(sheet.value, sel.value.r, sel.value.c)
  dvDlg.value = { type: cur?.type && cur.type !== 'none' ? cur.type : 'whole', op: cur?.operator || 'between', v1: cur?.f1 || '', v2: cur?.f2 || '', error: cur?.error || '' }
}
function applyDv() {
  const d = dvDlg.value
  if (!d) return
  if (d.type !== 'any' && d.type !== 'list' && d.v1.trim() === '') { notify(t('Enter a value for the rule.')); return }
  if (d.type === 'list' && d.v1.trim() === '') { notify(t('Enter the list, separated by commas.')); return }
  if ((d.op === 'between' || d.op === 'notBetween') && d.type !== 'list' && d.type !== 'custom' && d.v2.trim() === '') { notify(t('Enter both values for the rule.')); return }
  snapshot()
  const s = normSel(sel.value)
  sheet.value.dv = sheet.value.dv.filter((r) => !(r.ranges.length === 1 && r.ranges[0].r1 === s.r1 && r.ranges[0].r2 === s.r2 && r.ranges[0].c1 === s.c1 && r.ranges[0].c2 === s.c2))
  if (d.type !== 'any') {
    const rule: DvRule = { type: d.type, ranges: [s], allowBlank: true, showError: true }
    if (d.error.trim()) rule.error = d.error
    if (d.type === 'list') {
      const items = d.v1.split(',').map((x) => x.trim()).filter((x) => x !== '')
      rule.f1 = '"' + items.join(',') + '"'
    } else {
      rule.operator = d.type === 'custom' ? undefined : d.op
      rule.f1 = d.v1.trim().replace(/^=/, '')
      if (d.op === 'between' || d.op === 'notBetween') rule.f2 = d.v2.trim().replace(/^=/, '')
    }
    sheet.value.dv.push(rule)
  }
  dvDlg.value = null
  setDirty(true); refresh()
}
function clearDv() {
  if (props.readonly) return
  const s = normSel(sel.value)
  const keep = sheet.value.dv.filter((r) => !r.ranges.some((g) => g.r1 <= s.r2 && g.r2 >= s.r1 && g.c1 <= s.c2 && g.c2 >= s.c1))
  if (keep.length === sheet.value.dv.length) return
  snapshot()
  sheet.value.dv = keep
  setDirty(true); refresh()
}
function dvBox(): { left: string; top: string; width: string } | null {
  const z = zoom.value / 100
  const rect = cellRect(layoutCache.value, sheet.value, sel.value.r, sel.value.c)
  const left = (rect.x - scroll.value.x) * z
  const top = (rect.y - scroll.value.y) * z
  if (left + rect.w * z < 0 || top + rect.h * z < 0) return null
  return { left: left + rect.w * z - 16 + 'px', top: top + 'px', width: Math.max(80, rect.w * z) + 'px' }
}
const dvDropStyle = computed(() => { const b = dvItems.value.length ? dvBox() : null; return b ? { left: b.left, top: b.top } : {} })
const dvListStyle = computed(() => { const b = dvBox(); return b ? { left: (parseFloat(b.left) - Math.max(0, parseFloat(b.width) - 16)) + 'px', top: (parseFloat(b.top) + 16) + 'px', minWidth: b.width } : {} })
function pickDv(item: DvItem) {
  dvOpen.value = false
  const { r, c } = sel.value
  snapshot()
  applyValue(r, c, String(item.v))
  refresh()
}

/* ---------- mouse ---------- */
function evPoint(e: MouseEvent): { x: number; y: number } {
  const rect = wrap.value!.getBoundingClientRect()
  const x = (e.clientX - rect.left) / scale.value, y = (e.clientY - rect.top) / scale.value
  return { x: x < layoutCache.value.xs[0] ? x : x + scroll.value.x, y: y < layoutCache.value.ys[0] ? y : y + scroll.value.y }
}
function resizeHit(e: MouseEvent): { axis: 'col' | 'row'; index: number; point: number } | null {
  if (sheet.value.showHeaders === false) return null
  const { x, y } = evPoint(e)
  const l = layoutCache.value
  const hw = l.xs[0], hh = l.ys[0], tolerance = 4 / scale.value
  if (y >= 0 && y < hh && x >= hw) {
    for (let c = 0; c < l.nw; c++) {
      const edge = l.xs[c + 1]
      if (edge > l.xs[c] && Math.abs(x - edge) <= tolerance) return { axis: 'col', index: c, point: x }
    }
  }
  if (x >= 0 && x < hw && y >= hh) {
    for (let r = 0; r < l.nh; r++) {
      const edge = l.ys[r + 1]
      if (edge > l.ys[r] && Math.abs(y - edge) <= tolerance) return { axis: 'row', index: r, point: y }
    }
  }
  return null
}
function headerIndex(axis: 'row' | 'col', point: number): number | null {
  const edges = axis === 'row' ? layoutCache.value.ys : layoutCache.value.xs
  const start = axis === 'row' ? 1 : 1
  const end = edges.length - 1
  if (point < edges[start - 1]) return 0
  for (let i = start - 1; i < end; i++) if (point < edges[i + 1]) return i
  return end - 1
}
function setHeaderSelection(axis: 'row' | 'col', anchor: number, current: number) {
  const first = Math.min(anchor, current), last = Math.max(anchor, current)
  sel.value = axis === 'row'
    ? { r: first, c: 0, r2: last, c2: layoutCache.value.nw - 1 }
    : { r: 0, c: first, r2: layoutCache.value.nh - 1, c2: last }
  refresh()
}
function headerDragPoint(e: PointerEvent, axis: 'row' | 'col'): number {
  const rect = wrap.value!.getBoundingClientRect()
  const local = (axis === 'col' ? e.clientX - rect.left : e.clientY - rect.top) / scale.value
  // Column headers scroll horizontally with the sheet; row headers scroll vertically.
  return Math.max(axis === 'col' ? layoutCache.value.xs[0] : layoutCache.value.ys[0], local + (axis === 'col' ? scroll.value.x : scroll.value.y))
}
function onDown(e: PointerEvent) {
  if (editing.value) commitEdit('none')
  if (editing.value || e.button !== 0) return
  if (!props.readonly) {
    const hit = resizeHit(e)
    if (hit) {
      const size = hit.axis === 'col'
        ? (sheet.value.colWidths.get(hit.index) ?? sheet.value.defaultColWidth)
        : (sheet.value.rowHeights.get(hit.index) ?? sheet.value.defaultRowHeight)
      resizing = { axis: hit.axis, index: hit.index, start: hit.point, size, changed: false }
      resizeCursor.value = hit.axis
      e.currentTarget instanceof HTMLElement && e.currentTarget.setPointerCapture(e.pointerId)
      return
    }
  }
  const { x, y } = evPoint(e)
  const HDR_W = layoutCache.value.xs[0], HDR_H = layoutCache.value.ys[0]
  if (x < HDR_W && y < HDR_H) { sel.value = { r: 0, c: 0, r2: layoutCache.value.nh - 1, c2: layoutCache.value.nw - 1 }; refresh(); return }
  if (y < HDR_H) {
    const c = headerIndex('col', x)
    if (c == null) return
    headerDragging = { axis: 'col', anchor: c }
    setHeaderSelection('col', c, c)
    e.currentTarget instanceof HTMLElement && e.currentTarget.setPointerCapture(e.pointerId)
    return
  }
  if (x < HDR_W) {
    const r = headerIndex('row', y)
    if (r == null) return
    headerDragging = { axis: 'row', anchor: r }
    setHeaderSelection('row', r, r)
    e.currentTarget instanceof HTMLElement && e.currentTarget.setPointerCapture(e.pointerId)
    return
  }
  const rc = pointToCell(layoutCache.value, x, y)
  if (!rc) return
  if (!e.shiftKey) {
    const af = sheet.value.autoFilter
    if (af && rc.r === af.ref.r1 && rc.c >= af.ref.c1 && rc.c <= af.ref.c2 && x >= layoutCache.value.xs[rc.c + 1] - 15 && !af.cols.some(c => c.col === rc.c - af.ref.c1 && c.hiddenButton)) {
      openFilter(rc.c); return
    }
    const link = sheet.value.links.find((l) => l.ref.r1 <= rc.r && rc.r <= l.ref.r2 && l.ref.c1 <= rc.c && rc.c <= l.ref.c2)
    if (link && followLink(link)) return
  }
  if (e.shiftKey) sel.value = { ...sel.value, r2: rc.r, c2: rc.c }
  else sel.value = { r: rc.r, c: rc.c, r2: rc.r, c2: rc.c }
  dragging = true
  refresh()
}
function followLink(link: { target?: string; location?: string }): boolean {
  if (link.target) {
    linkAddress.value = link.target + (link.location ? '#' + link.location : '')
    return true
  }
  if (link.location) {
    const bang = link.location.lastIndexOf('!')
    const name = bang >= 0 ? link.location.slice(0, bang).replace(/^'(.*)'$/, '$1').replace(/''/g, "'") : sheet.value.name
    const reference = (bang >= 0 ? link.location.slice(bang + 1) : link.location).replace(/\$/g, '')
    const rc = parseAddr(reference)
    const index = wb.value.sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase())
    if (rc && index >= 0 && rc.r >= 0 && rc.r < layoutCache.value.nh && rc.c >= 0 && rc.c < layoutCache.value.nw) {
      wb.value.active = index
      sel.value = { r: rc.r, c: rc.c, r2: rc.r, c2: rc.c }
      nextTick(() => scrollIntoView(rc.r, rc.c))
      refresh()
      return true
    }
  }
  return false
}
function onMove(e: PointerEvent) {
  if (resizing) {
    const { x, y } = evPoint(e)
    const point = resizing.axis === 'col' ? x : y
    const next = Math.max(resizing.axis === 'col' ? 12 : 5, resizing.size + point - resizing.start)
    const current = resizing.axis === 'col'
      ? (sheet.value.colWidths.get(resizing.index) ?? sheet.value.defaultColWidth)
      : (sheet.value.rowHeights.get(resizing.index) ?? sheet.value.defaultRowHeight)
    if (next !== current) {
      if (!resizing.changed) { snapshot(); resizing.changed = true }
      if (resizing.axis === 'col') sheet.value.colWidths.set(resizing.index, next)
      else sheet.value.rowHeights.set(resizing.index, next)
      setDirty(true)
      refresh()
    }
    return
  }
  if (headerDragging) {
    const current = headerIndex(headerDragging.axis, headerDragPoint(e, headerDragging.axis))
    if (current != null) setHeaderSelection(headerDragging.axis, headerDragging.anchor, current)
    return
  }
  resizeCursor.value = resizeHit(e)?.axis || ''
  if (!dragging) return
  const { x, y } = evPoint(e)
  const rc = pointToCell(layoutCache.value, Math.max(layoutCache.value.xs[0], x), Math.max(layoutCache.value.ys[0], y))
  if (rc) { sel.value = { ...sel.value, r2: rc.r, c2: rc.c }; refresh() }
}
function onUp(e?: PointerEvent) {
  if (e?.currentTarget instanceof HTMLElement && e.currentTarget.hasPointerCapture(e.pointerId)) {
    e.currentTarget.releasePointerCapture(e.pointerId)
  }
  dragging = false; resizing = null; headerDragging = null; resizeCursor.value = ''
}
function onDblClick(e: MouseEvent) {
  const { x, y } = evPoint(e), rc = pointToCell(layoutCache.value, x, y)
  if (!rc || linkAddress.value || props.readonly) return
  const charts = sheet.value.charts
  for (let i = charts.length - 1; i >= 0; i--) {
    const { r, c, r2, c2 } = charts[i].anchor
    if (rc.r >= r && rc.r <= r2 && rc.c >= c && rc.c <= c2) {
      chartDialog.value = { chart: charts[i], index: i }; return
    }
  }
  startEdit()
}
function onScroll() { if (wrap.value) scroll.value = { x: wrap.value.scrollLeft / scale.value, y: wrap.value.scrollTop / scale.value }; redraw() }
watch(scale, onScroll, { flush: 'post' })

/* ---------- clipboard ---------- */
function copySel(cut = false) {
  const s = normSel(sel.value)
  const cells: (Cell | undefined)[][] = []
  for (let r = s.r1; r <= s.r2; r++) { const row: (Cell | undefined)[] = []; for (let c = s.c1; c <= s.c2; c++) row.push(getCell(sheet.value, r, c)); cells.push(row) }
  clipboard = { cells, baseR: s.r1, baseC: s.c1 }
  const tsv = cells.map((row) => row.map((cell) => cell ? String(cell.v ?? '') : '').join('\t')).join('\n')
  navigator.clipboard?.writeText(tsv).catch(() => {})
  if (cut) clearCells()
}
function paste() {
  if (!clipboard) return
  snapshot()
  const dr = sel.value.r - clipboard.baseR, dc = sel.value.c - clipboard.baseC
  clipboard.cells.forEach((row, i) => row.forEach((cell, j) => {
    if (!cell) return
    const r = sel.value.r + i, c = sel.value.c + j
    let nc: Cell = { ...cell }
    if (nc.f) nc.f = translateRefs(nc.f, dr, dc)
    setCell(sheet.value, r, c, nc)
  }))
  recalc(wb.value); setDirty(true); refresh()
}
async function onPasteEvent(e: ClipboardEvent) {
  if (props.readonly || (e.target as HTMLElement).closest('input, textarea, .dlg')) return
  const text = e.clipboardData?.getData('text/plain')
  if (!text || clipboard) return
  e.preventDefault()
  snapshot()
  const rows = text.replace(/\r/g, '').split('\n').filter((r, i, a) => !(r === '' && i === a.length - 1))
  rows.forEach((row, i) => row.split('\t').forEach((val, j) => { if (val !== '') applyValue(sel.value.r + i, sel.value.c + j, val) }))
  refresh()
}

/* ---------- sheets ---------- */
function addSheet() {
  if (props.readonly) return
  let n = wb.value.sheets.length + 1
  while (wb.value.sheets.some(s => s.name.toLowerCase() === 'sheet' + n)) n++
  snapshot(); wb.value.sheets.push(newSheet('Sheet' + n)); selectSheet(wb.value.sheets.length - 1); setDirty(true)
}
function selectSheet(i: number) {
  wb.value.active = i
  const first = pointToCell(layoutCache.value, layoutCache.value.xs[0], layoutCache.value.ys[0]) ?? { r: 0, c: 0 }
  sel.value = { ...first, r2: first.r, c2: first.c }
  scroll.value = { x: 0, y: 0 }; wrap.value?.scrollTo(0, 0); refresh()
}
function renamePrompt(i: number) {
  if (props.readonly) return
  const name = window.prompt(t('Sheet name'), wb.value.sheets[i].name)
  if (!name || name === wb.value.sheets[i].name) return
  snapshot()
  if (!renameWorksheet(wb.value, i, name)) { undoStack.pop(); notify(t('Invalid or duplicate sheet name.')); return }
  recalc(wb.value); setDirty(true); refresh()
}
function deleteSheet(i: number) {
  if (props.readonly || wb.value.sheets.length <= 1) return
  snapshot(); removeWorksheet(wb.value, i); recalc(wb.value); selectSheet(wb.value.active); setDirty(true)
}

/* ---------- open / save ---------- */
async function openBytes(bytes: Uint8Array, name: string) {
  const isCsv = /\.(csv|txt)$/i.test(name)
  if (isCsv) { wb.value = parseCsv(new TextDecoder().decode(bytes)); pkg = null; sheetParts = []; sourceFormat = 'csv' }
  else { const res = await readXlsx(bytes); wb.value = res.wb; pkg = res.pkg; sheetParts = res.sheetParts; sourceFormat = pkg.variant('xlsx') }
  recalc(wb.value)
  fileName.value = name.replace(/\.(xlsx|xlsm|xltx|xltm|csv|txt)$/i, '')
  selectSheet(wb.value.active)
  undoStack.length = 0; redoStack.length = 0
  setDirty(false); refresh(); emit('ready')
}
async function open(input: File | Blob | string | OnlineSource, name?: string) {
  busy.value = 'Opening…'
  try {
    onlineSource = null; onlineWritable = false
    if (typeof input === 'string') { const f = await fetchOnline({ kind: 'http', url: input }); await openBytes(new Uint8Array(await f.blob.arrayBuffer()), name || f.name) }
    else if (input instanceof Blob) { await openBytes(new Uint8Array(await input.arrayBuffer()), name || (input instanceof File ? input.name : 'Book1.xlsx')) }
    else { const f = await fetchOnline(input); onlineSource = input; onlineWritable = input.kind !== 'http' && input.kind !== 'presigned' || (input.kind === 'presigned' && !!input.putUrl); await openBytes(new Uint8Array(await f.blob.arrayBuffer()), name || f.name) }
  } catch (e) { emit('error', e as Error); notify((e as Error).message) }
  finally { busy.value = '' }
}
function newDocument() { wb.value = newWorkbook(); pkg = null; sheetParts = []; sourceFormat = 'xlsx'; fileName.value = 'Book1'; onlineSource = null; undoStack.length = 0; setDirty(false); refresh(); emit('ready') }
async function getBlob(): Promise<Blob> {
  if (sourceFormat === 'csv') return new Blob([writeCsv(wb.value, sheet.value)], { type: 'text/csv' })
  return writeXlsx(wb.value, { pkg: pkg || undefined, sheetParts, format: sourceFormat })
}
async function save() {
  busy.value = 'Saving…'
  try {
    const blob = await getBlob()
    const name = fileName.value + '.' + sourceFormat
    if (onlineSource && onlineWritable) { await saveOnline(onlineSource as SaveTarget, blob, name); setDirty(false); notify('Saved.') }
    else { emit('save', blob, name); setDirty(false) }
  } catch (e) { emit('error', e as Error); notify((e as Error).message) }
  finally { busy.value = '' }
}
async function saveAs(name?: string): Promise<Blob> { const blob = await getBlob(); downloadBlob(blob, (name || fileName.value) + '.' + sourceFormat); setDirty(false); return blob }
async function saveTo(target: SaveTarget, name?: string) { busy.value = 'Saving…'; try { await saveOnline(target, await getBlob(), (name || fileName.value) + '.' + sourceFormat); setDirty(false); notify('Saved.') } catch (e) { emit('error', e as Error); notify((e as Error).message) } finally { busy.value = '' } }

/* ---------- commands / menus ---------- */
const dlg = ref<'' | 'online-open' | 'online-save' | 'goto' | 'about' | 'comment' | 'print' | 'names'>('')
function openNames() { if (!props.readonly) dlg.value = 'names' }
function changeName(index: number, entry?: DefinedName) {
  if (props.readonly) return
  snapshot()
  if (entry && index < 0) wb.value.names.push(entry)
  else if (entry) {
    const previous = wb.value.names[index]
    previous.ref = entry.ref
    previous.comment = entry.comment
    if (previous.name !== entry.name) renameDefinedName(wb.value, index, entry.name)
  }
  else wb.value.names.splice(index, 1)
  dlg.value = ''
  recalc(wb.value); setDirty(true); refresh()
  nextTick(() => root.value?.focus())
}
const threadKey = ref('')
function openThread() {
  if (props.readonly) return
  const key = addr(sel.value.r,sel.value.c)
  if (!sheet.value.threads.has(key) && sheet.value.comments.has(key)) {
    notify(t('This cell already has a note.')); return
  }
  replyText.value = ''; threadKey.value = key
}
function closeThread() {
  threadKey.value = ''
  nextTick(() => root.value?.focus())
}
const replyText = ref(''), replyAuthor = ref('VExcel')
function sendReply() {
  if (props.readonly || !thread.value) return
  const reply = thread.value.length ? threadReply(thread.value,replyAuthor.value,replyText.value) : newThreadMessage(replyAuthor.value,replyText.value)
  if (!reply) return
  snapshot(); sheet.value.threads.set(threadKey.value,[...thread.value,reply]); replyText.value = ''; setDirty(true); refresh()
  nextTick(() => { const list = root.value?.querySelector('.conversation'); if (list) list.scrollTop = list.scrollHeight })
}
const thread = computed(() => threadKey.value ? sheet.value.threads.get(threadKey.value) ?? [] : undefined)
const canPost = computed(() => !props.readonly && thread.value && (!thread.value.length || (thread.value[0].id && !thread.value[0].parent && !thread.value[0].resolved)))
function resolveThread() {
  const first = thread.value?.[0]
  if (!first || first.parent || !first.id || props.readonly) return
  snapshot()
  first.resolved = !first.resolved; first.changed = true
  threadKey.value = ''; setDirty(true); refresh(); nextTick(() => root.value?.focus())
}
const commentDlg = ref<{ r: number; c: number; text: string; author: string } | null>(null)
function openComment() {
  const key = addr(sel.value.r, sel.value.c)
  if (sheet.value.threads.has(key)) { replyText.value = ''; threadKey.value = key; return }
  if (props.readonly) return
  const old = sheet.value.comments.get(addr(sel.value.r, sel.value.c))
  commentDlg.value = { r: sel.value.r, c: sel.value.c, text: old?.text || '', author: old?.author || 'VExcel' }
  dlg.value = 'comment'
}
function openPrint() {
  const p = sheet.value.print
  const area = wb.value.names.find((n) => n.name === '_xlnm.Print_Area' && n.scope === wb.value.active)
  printDlg.value = {
    orientation: p.orientation || 'portrait', gridLines: !!p.gridLines, headings: !!p.headings,
    horizontalCentered: !!p.horizontalCentered, verticalCentered: !!p.verticalCentered,
    scale: p.scale || 100, area: area?.ref.replace(/^.*?!/, '') || '',
  }
  dlg.value = 'print'
}
function applyComment() {
  const d = commentDlg.value
  if (!d) return
  snapshot()
  const key = addr(d.r, d.c)
  if (d.text.trim()) sheet.value.comments.set(key, { r: d.r, c: d.c, text: d.text, author: d.author.trim() || 'VExcel' })
  else sheet.value.comments.delete(key)
  commentDlg.value = null; dlg.value = ''; setDirty(true); refresh()
}
function applyPrint() {
  const p = sheet.value.print
  p.orientation = printDlg.value.orientation
  p.gridLines = printDlg.value.gridLines
  p.headings = printDlg.value.headings
  p.horizontalCentered = printDlg.value.horizontalCentered
  p.verticalCentered = printDlg.value.verticalCentered
  p.scale = Math.max(10, Math.min(400, +printDlg.value.scale || 100))
  const areaName = wb.value.names.find((n) => n.name === '_xlnm.Print_Area' && n.scope === wb.value.active)
  if (printDlg.value.area.trim()) {
    const ref = printDlg.value.area.trim().includes('!') ? printDlg.value.area.trim() : `${sheet.value.name}!${printDlg.value.area.trim()}`
    if (areaName) areaName.ref = ref
    else wb.value.names.push({ name: '_xlnm.Print_Area', ref, scope: wb.value.active })
  } else if (areaName) wb.value.names = wb.value.names.filter((n) => n !== areaName)
  setDirty(true); dlg.value = ''; refresh()
}
const printDlg = ref({ orientation: 'portrait' as 'portrait' | 'landscape', gridLines: false, headings: false, horizontalCentered: false, verticalCentered: false, scale: 100, area: '' })
function autoSum() {
  const { r, c } = sel.value
  let end = r - 1
  while (end >= 0 && typeof getCell(sheet.value, end, c)?.v === 'number') end--
  const start = end + 1
  if (start <= r - 1) { applyValue(r, c, `=SUM(${addr(start, c)}:${addr(r - 1, c)})`); refresh() }
  else { applyValue(r, c, '=SUM(' + addr(r, c) + ')'); refresh() }
}
function insertRows() { snapshot(); const s = normSel(sel.value); const n = s.r2 - s.r1 + 1; shiftCells(s.r1, n, 0); setDirty(true); refresh() }
function insertCols() { snapshot(); const s = normSel(sel.value); const n = s.c2 - s.c1 + 1; shiftCells(s.c1, 0, n); setDirty(true); refresh() }
function shiftCells(from: number, dr: number, dc: number) {
  const entries = [...sheet.value.cells.entries()]
  sheet.value.cells.clear()
  for (const [key, cell] of entries) {
    const rc = parseAddr(key)!
    const r = rc.r >= from && dr ? rc.r + dr : rc.r
    const c = rc.c >= from && dc ? rc.c + dc : rc.c
    sheet.value.cells.set(addr(r, c), cell)
  }
  recalc(wb.value)
}
const fileMenu: MenuDef = { label: t('File'), items: [
  { label: t('New'), icon: 'new', key: 'Ctrl+N', run: newDocument },
  { label: t('Open…'), icon: 'open', key: 'Ctrl+O', run: async () => { const f = await pickFile('.xlsx,.xlsm,.xltx,.xltm,.csv,.txt'); if (f[0]) open(f[0]) } },
  { label: t('Open from Online…'), icon: 'open', run: () => { dlg.value = 'online-open' } },
  { sep: true },
  { label: t('Save'), icon: 'save', key: 'Ctrl+S', run: save },
  { label: t('Save As…'), icon: 'save', run: () => saveAs() },
  { label: t('Save to Online…'), icon: 'save', run: () => { dlg.value = 'online-save' } },
  { sep: true },
  { label: t('Print…'), icon: 'print', key: 'Ctrl+P', run: () => window.print() },
] }
const editMenu: MenuDef = { label: t('Edit'), items: [
  { label: t('Undo'), icon: 'undo', key: 'Ctrl+Z', run: undo }, { label: t('Redo'), icon: 'redo', key: 'Ctrl+Y', run: redo },
  { sep: true },
  { label: t('Cut'), icon: 'cut', key: 'Ctrl+X', run: () => copySel(true) }, { label: t('Copy'), icon: 'copy', key: 'Ctrl+C', run: () => copySel() }, { label: t('Paste'), icon: 'paste', key: 'Ctrl+V', run: paste },
  { sep: true },
  { label: t('Clear Contents'), icon: 'close', key: 'Del', run: clearCells },
] }
const viewMenu: MenuDef = { label: t('View'), items: [
  { label: t('Gridlines'), icon: 'grid', checked: showGrid.value, run: () => { showGrid.value = !showGrid.value; redraw() } },
  { label: t('Zoom In'), icon: 'zoom', run: () => { zoom.value = Math.min(200, zoom.value + 10); redraw() } },
  { label: t('Zoom Out'), icon: 'zoom', run: () => { zoom.value = Math.max(50, zoom.value - 10); redraw() } },
] }
const chartDialog = ref<{ chart: Chart; index: number } | null>(null)
function insertChart() {
  if (props.readonly) return
  try {
    const chart = createChart(sheet.value, normSel(sel.value), 'bar', '')
    chartDialog.value = { chart, index: -1 }
  } catch (e) {
    if (!(e instanceof RangeError)) throw e
    notify(t('Select a header row, category column and 1–255 data columns, up to 1,048,576 values.'))
  }
}
function changeChart(title?: string, type?: Chart['type'], source?:Chart) {
  if (props.readonly || !chartDialog.value) return
  const { chart, index } = chartDialog.value
  const charts = sheet.value.charts
  snapshot()
  if (title == null) charts.splice(index, 1)
  else {
    const updated = { ...(source ?? chart), type: type ?? chart.type, title, titleEdited: chart.titleEdited || title !== (chart.title || '') }
    if (index < 0) charts.push(updated)
    else charts[index] = updated
  }
  chartDialog.value = null; setDirty(true); refresh(); nextTick(() => root.value?.focus())
}
const insertMenu: MenuDef = { label: t('Insert'), items: [
  { label: t('Chart…'), run: insertChart },
  { label: t('Name Manager'), key: 'Ctrl+F3', run: openNames },
  { label: t('Rows'), icon: 'table', run: insertRows }, { label: t('Columns'), icon: 'table', run: insertCols },
  { label: t('Comment…'), icon: 'comment', key: 'Shift+F2', run: openComment },
  { label:t('New Threaded Comment…'), icon:'comment', run:openThread },
  { label: t('Sheet'), icon: 'new', run: addSheet },
] }
const printMenu: MenuDef = { label: t('Page Layout'), items: [
  { label: t('Print Setup…'), icon: 'print', run: openPrint },
] }
const formatMenu: MenuDef = { label: t('Format'), items: [
  { label: t('Bold'), icon: 'bold', run: () => fmtCell((s) => { s.font = { ...s.font, bold: !s.font?.bold } }) },
  { label: t('Italic'), icon: 'italic', run: () => fmtCell((s) => { s.font = { ...s.font, italic: !s.font?.italic } }) },
  { label: t('Underline'), icon: 'underline', run: () => fmtCell((s) => { s.font = { ...s.font, underline: !s.font?.underline } }) },
  { sep: true },
  { label: t('Align Left'), icon: 'alignLeft', run: () => fmtCell((s) => { s.align = { ...s.align, h: 'left' } }) },
  { label: t('Center'), icon: 'alignCenter', run: () => fmtCell((s) => { s.align = { ...s.align, h: 'center' } }) },
  { label: t('Align Right'), icon: 'alignRight', run: () => fmtCell((s) => { s.align = { ...s.align, h: 'right' } }) },
  { sep: true },
  { label: t('Number'), icon: 'properties', run: () => fmtCell((s) => { s.numFmt = '0.00' }) },
  { label: t('Percent'), icon: 'properties', run: () => fmtCell((s) => { s.numFmt = '0%' }) },
  { label: t('Currency'), icon: 'properties', run: () => fmtCell((s) => { s.numFmt = '$#,##0.00' }) },
  { sep: true },
  { label: t('Conditional Formatting'), icon: 'fillColor', sub: cfMenuItems },
] }
const filterDialog = ref<{ range: CfRange; initial: number } | null>(null)
function openFilter(column = sel.value.c) {
  if (props.readonly) return
  const af = sheet.value.autoFilter
  if (af?.unsupported) { notify(t('This filter uses criteria that cannot be edited here.')); return }
  const range = af?.ref ?? normSel(sel.value)
  if (range.r1 === range.r2 || range.r2 >= 1048576 || range.c2 >= 16384) { notify(t('Select a header and at least one row of data.')); return }
  filterDialog.value = { range, initial: Math.min(range.c2, Math.max(range.c1, column)) }
}
function changeFilter(col?: number, criterion?: FilterColumn) {
  if (!filterDialog.value || props.readonly) return
  snapshot()
  if (col == null) applyFilter(sheet.value)
  else setFilterColumn(sheet.value, filterDialog.value.range, col, criterion)
  const { r1, c1 } = filterDialog.value.range
  if (sheet.value.hiddenRows.has(sel.value.r)) sel.value = { r: r1, c: c1, r2: r1, c2: c1 }
  filterDialog.value = null; setDirty(true); refresh()
  nextTick(() => { root.value?.focus(); scrollIntoView(sel.value.r, sel.value.c) })
}
const reportsOpen = ref(false)
function updateSlicer(index:number,indexes:number[]) {
  if (props.readonly) return
  const copy = cloneWorkbook(wb.value), report = copy.sheets[copy.active].reports?.[index]
  if (!report || !selectSlicer(copy,report,indexes)) { notify(t('Check the slicer source and select at least one item.')); return }
  snapshot(); wb.value = copy; setDirty(true); refresh()
  reportsOpen.value = false; nextTick(() => root.value?.focus())
}
function updateCaption(index:number,event:Event) {
  const report = sheet.value.reports?.[index], input = event.target as HTMLInputElement
  if (props.readonly || !report?.source || report.kind === 'pivot') return
  const name = input.value.trim()
  if (!name || name === report.name) { input.value = report.name; return }
  snapshot(); report.name = name; report.captionEdited = true; setDirty(true); refresh()
}
function updatePivot(index:number,range:string,operation?:string,rebuild=false) {
  if (props.readonly) return
  const copy = cloneWorkbook(wb.value), report = copy.sheets[copy.active].reports?.[index]
  if (!report || !changePivotSource(copy,report,range,operation,rebuild)) {
    notify(rebuild ? t('Use matching headers and up to 100,000 text and number pairs without formulas or blanks.') : t('Use a range with matching headers that does not overlap a PivotTable.')); return
  }
  snapshot(); wb.value = copy; setDirty(true); refresh()
  reportsOpen.value = false; nextTick(() => root.value?.focus())
}
function locateReport(location:string) {
  const pos = parseAddr(location.split(':')[0].replace(/\$/g,''))
  if (!pos || pos.r < 0 || pos.r >= layoutCache.value.nh || pos.c >= layoutCache.value.nw) { notify(t('Outside the visible grid.')); return }
  sel.value = { ...pos, r2:pos.r, c2:pos.c }; reportsOpen.value = false
  scrollIntoView(pos.r,pos.c); refresh(); nextTick(() => root.value?.focus())
}
const dataMenu: MenuDef = { label: t('Data'), items: [
  { label:t('PivotTables and Slicers…'), run:() => { reportsOpen.value = true } },
  { label: t('Filter…'), key: 'Ctrl+Shift+L', run: () => openFilter() },
  { label: t('Sort Ascending'), icon: 'numbering', run: () => sortRange(1) },
  { label: t('Sort Descending'), icon: 'numbering', run: () => sortRange(-1) },
  { sep: true },
  { label: t('Validation…'), icon: 'validation', run: openDv },
  { label: t('Clear Validation'), icon: 'validation', run: clearDv },
] }
function sortRange(dir: number) {
  snapshot()
  const s = normSel(sel.value)
  const rows: (Cell | undefined)[][] = []
  for (let r = s.r1; r <= s.r2; r++) { const row: (Cell | undefined)[] = []; for (let c = s.c1; c <= s.c2; c++) row.push(getCell(sheet.value, r, c)); rows.push(row) }
  rows.sort((a, b) => { const av = a[0]?.v; const bv = b[0]?.v; if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * dir; return String(av ?? '').localeCompare(String(bv ?? '')) * dir })
  rows.forEach((row, i) => row.forEach((cell, j) => setCell(sheet.value, s.r1 + i, s.c1 + j, cell)))
  recalc(wb.value); setDirty(true); refresh()
}
const toolsMenu: MenuDef = { label: t('Tools'), items: [{ label: t('About VExcel'), icon: 'help', run: () => { dlg.value = 'about' } }] }
const helpMenu: MenuDef = { label: t('Help'), items: [{ label: t('About VExcel'), icon: 'help', run: () => { dlg.value = 'about' } }] }
const menus = computed(() => [fileMenu, editMenu, viewMenu, insertMenu, formatMenu, dataMenu, printMenu, toolsMenu, helpMenu])

const fonts = ['Calibri', 'Arial', 'Times New Roman', 'Courier New', 'Georgia', 'Verdana']
const sizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36]
const curFont = ref('Calibri'); const curSize = ref(11)
const stdTools = computed<ToolbarItem[]>(() => [
  { kind: 'button', id: 'new', icon: 'new', tip: t('New'), run: newDocument },
  { kind: 'button', id: 'open', icon: 'open', tip: t('Open'), run: async () => { const f = await pickFile('.xlsx,.xlsm,.csv'); if (f[0]) open(f[0]) } },
  { kind: 'button', id: 'save', icon: 'save', tip: t('Save'), run: save },
  { kind: 'button', id: 'print', icon: 'print', tip: t('Print'), run: () => window.print() },
  { kind: 'sep' },
  { kind: 'button', id: 'cut', icon: 'cut', run: () => copySel(true) }, { kind: 'button', id: 'copy', icon: 'copy', run: () => copySel() }, { kind: 'button', id: 'paste', icon: 'paste', run: paste },
  { kind: 'sep' },
  { kind: 'button', id: 'undo', icon: 'undo', run: undo }, { kind: 'button', id: 'redo', icon: 'redo', run: redo },
  { kind: 'sep' },
  { kind: 'button', id: 'sum', icon: 'numbering', tip: t('AutoSum'), run: autoSum },
  { kind: 'button', id: 'sort', icon: 'numbering', tip: t('Sort'), run: () => sortRange(1) },
])
const fmtTools = computed<ToolbarItem[]>(() => [
  { kind: 'combo', id: 'font', value: curFont.value, width: 120, editable: true, items: fonts.map((f) => ({ label: f })), onChange: (v) => { curFont.value = v; fmtCell((s) => { s.font = { ...s.font, name: v } }) } },
  { kind: 'combo', id: 'size', value: String(curSize.value), width: 46, editable: true, items: sizes.map((s) => ({ label: String(s) })), onChange: (v) => { curSize.value = +v; fmtCell((s) => { s.font = { ...s.font, size: +v } }) } },
  { kind: 'sep' },
  { kind: 'button', id: 'bold', icon: 'bold', run: () => fmtCell((s) => { s.font = { ...s.font, bold: !s.font?.bold } }) },
  { kind: 'button', id: 'italic', icon: 'italic', run: () => fmtCell((s) => { s.font = { ...s.font, italic: !s.font?.italic } }) },
  { kind: 'button', id: 'underline', icon: 'underline', run: () => fmtCell((s) => { s.font = { ...s.font, underline: !s.font?.underline } }) },
  { kind: 'sep' },
  { kind: 'button', id: 'left', icon: 'alignLeft', run: () => fmtCell((s) => { s.align = { ...s.align, h: 'left' } }) },
  { kind: 'button', id: 'center', icon: 'alignCenter', run: () => fmtCell((s) => { s.align = { ...s.align, h: 'center' } }) },
  { kind: 'button', id: 'right', icon: 'alignRight', run: () => fmtCell((s) => { s.align = { ...s.align, h: 'right' } }) },
  { kind: 'sep' },
  { kind: 'button', id: 'fill', icon: 'fillColor', tip: t('Fill Color'), run: () => fmtCell((s) => { s.fill = s.fill ? undefined : '#ffff00' }) },
  { kind: 'button', id: 'border', icon: 'tablesBorders', tip: t('Borders'), run: () => fmtCell((s) => { s.border = s.border ? undefined : { top: '#000', bottom: '#000', left: '#000', right: '#000' } }) },
])
const ribbonTabs = computed<RibbonTab[]>(() => [
  { id: 'home', label: t('Home'), groups: [ { label: t('Clipboard'), items: stdTools.value.slice(5, 10) }, { label: t('Font'), items: fmtTools.value.slice(0, 7) }, { label: t('Alignment'), items: fmtTools.value.slice(8, 13) }, { label: t('Styles'), items: [ { kind: 'button', id: 'cf', icon: 'fillColor', label: t('Conditional Formatting'), menu: cfMenuItems } ] }, { label: t('Cells'), items: [ { kind: 'button', id: 'sum', icon: 'numbering', label: t('AutoSum'), run: autoSum } ] } ] },
  { id: 'insert', label: t('Insert'), groups: [ { label: t('Charts'), items: [{ kind: 'button', id: 'chart', icon: 'properties', label: t('Chart'), run: insertChart }] }, { label: t('Cells'), items: [ { kind: 'button', id: 'rows', icon: 'table', label: t('Rows'), run: insertRows }, { kind: 'button', id: 'cols', icon: 'table', label: t('Columns'), run: insertCols }, { kind: 'button', id: 'sheet', icon: 'new', label: t('Sheet'), run: addSheet } ] } ] },
  { id: 'data', label: t('Data'), groups: [ { label: t('Sort & Filter'), items: [ { kind: 'button', id: 'asc', icon: 'numbering', label: t('A→Z'), run: () => sortRange(1) }, { kind: 'button', id: 'desc', icon: 'numbering', label: t('Z→A'), run: () => sortRange(-1) }, { kind: 'button', id: 'filter', icon: 'properties', label: t('Filter'), run: () => openFilter() } ] }, { label: t('Data Tools'), items: [
    { kind:'button', id:'reports', icon:'table', label:t('PivotTables and Slicers'), run:() => { reportsOpen.value = true } },
    { kind: 'button', id: 'validation', icon: 'validation', label: t('Validation'), run: openDv } ] } ] },
  { id: 'formulas', label: t('Formulas'), groups: [{ label: t('Defined Names'), items: [{ kind: 'button', id: 'names', icon: 'properties', label: t('Name Manager'), run: openNames }] }] },
  { id:'review', label:t('Review'), groups:[{ label:t('Comments'), items:[{kind:'button',id:'thread',icon:'comment',label:t('New Threaded Comment'),run:openThread}] }] },
])
const statusCells = computed<StatusCell[]>(() => {
  const s = selStats.value
  return [
    { text: t('Ready'), grow: true },
    ...(s.n ? [{ text: `Sum: ${formatValue(s.sum)}` }, { text: `Avg: ${formatValue(s.avg)}` }, { text: `Count: ${s.count}` }] : []),
    { text: zoom.value + '%', act: true, run: () => { zoom.value = zoom.value >= 200 ? 50 : zoom.value + 10; redraw() } },
  ]
})

/* ---------- keyboard ---------- */
function onKey(e: KeyboardEvent) {
  if ((e.target as HTMLElement).closest('.dlg')) return
  if (editing.value) {
    if (e.key === 'Enter') { e.preventDefault(); commitEdit(e.shiftKey ? 'none' : 'down') }
    else if (e.key === 'Tab') { e.preventDefault(); commitEdit('right') }
    else if (e.key === 'Escape') { editing.value = null; refresh(); nextTick(() => root.value?.focus()) }
    return
  }
  const mod = e.ctrlKey || e.metaKey
  const k = e.key.toLowerCase()
  if (mod) {
    if (e.shiftKey && k === 'l') { e.preventDefault(); openFilter(); return }
    const map: Record<string, () => void> = {
      f3: openNames,
      s: save, o: async () => { const f = await pickFile('.xlsx,.xlsm,.csv'); if (f[0]) open(f[0]) }, n: newDocument, p: () => window.print(),
      z: () => (e.shiftKey ? redo() : undo()), y: redo, c: () => copySel(), x: () => copySel(true), v: paste,
      b: () => fmtCell((s) => { s.font = { ...s.font, bold: !s.font?.bold } }), i: () => fmtCell((s) => { s.font = { ...s.font, italic: !s.font?.italic } }),
      home: () => { sel.value = { r: 0, c: 0, r2: 0, c2: 0 }; scroll.value = { x: 0, y: 0 }; refresh() },
    }
    if (map[k]) { e.preventDefault(); map[k]() }
    return
  }
  if (e.key === 'F2' && e.shiftKey) { e.preventDefault(); openComment(); return }
  const move = (dr: number, dc: number, extend = false) => {
    if (extend) {
      const r2 = visibleStep(layoutCache.value.ys, sel.value.r2, dr), c2 = visibleStep(layoutCache.value.xs, sel.value.c2, dc)
      sel.value = { ...sel.value, r2, c2 }
      scrollIntoView(r2, c2)
    } else {
      const r = visibleStep(layoutCache.value.ys, sel.value.r, dr), c = visibleStep(layoutCache.value.xs, sel.value.c, dc)
      sel.value = { r, c, r2: r, c2: c }
      scrollIntoView(r, c)
    }
    refresh()
  }
  switch (e.key) {
    case 'ArrowUp': e.preventDefault(); move(-1, 0, e.shiftKey); break
    case 'ArrowDown': e.preventDefault(); move(1, 0, e.shiftKey); break
    case 'ArrowLeft': e.preventDefault(); move(0, -1, e.shiftKey); break
    case 'ArrowRight': e.preventDefault(); move(0, 1, e.shiftKey); break
    case 'Tab': e.preventDefault(); move(0, e.shiftKey ? -1 : 1); break
    case 'Enter': e.preventDefault(); startEdit(); break
    case 'F2': e.preventDefault(); startEdit(); break
    case 'Delete': case 'Backspace': e.preventDefault(); clearCells(); break
    case 'PageDown': e.preventDefault(); move(20, 0, e.shiftKey); break
    case 'PageUp': e.preventDefault(); move(-20, 0, e.shiftKey); break
    default:
      if (e.key.length === 1 && !e.altKey) { e.preventDefault(); startEdit(e.key) }
  }
}
function scrollIntoView(r: number, c: number) {
  const rect = cellRect(layoutCache.value, sheet.value, r, c)
  const vw = wrapSize.value.w / scale.value, vh = wrapSize.value.h / scale.value
  const HDR_W = layoutCache.value.xs[0], HDR_H = layoutCache.value.ys[0]
  let { x, y } = scroll.value
  if (rect.x - x < HDR_W) x = rect.x - HDR_W
  if (rect.x + rect.w - x > vw) x = rect.x + rect.w - vw
  if (rect.y - y < HDR_H) y = rect.y - HDR_H
  if (rect.y + rect.h - y > vh) y = rect.y + rect.h - vh
  scroll.value = { x: Math.max(0, x), y: Math.max(0, y) }
  if (wrap.value) { wrap.value.scrollLeft = scroll.value.x * scale.value; wrap.value.scrollTop = scroll.value.y * scale.value }
}
function onOnlineSubmit(source: OnlineSource | SaveTarget) { if (dlg.value === 'online-open') { dlg.value = ''; open(source as OnlineSource) } else { dlg.value = ''; saveTo(source as SaveTarget) } }

let ro: ResizeObserver | null = null
onMounted(async () => {
  ro = new ResizeObserver(() => { if (wrap.value) { wrapSize.value = { w: wrap.value.clientWidth, h: wrap.value.clientHeight }; redraw() } })
  if (wrap.value) ro.observe(wrap.value)
  if (props.src) await open(props.src, props.fileName); else newDocument()
  root.value?.focus()
  refresh()
})
onBeforeUnmount(() => ro?.disconnect())
watch(() => props.src, (s) => { if (s) open(s, props.fileName) })

defineExpose<OfficeApi>({ open, newDocument, getBlob, save, saveAs, saveTo, get name() { return fileName.value }, get dirty() { return dirty.value } })
</script>

<template>
  <div ref="root" class="vo-app" :data-look="look" :data-layout="layout" tabindex="0" @keydown="onKey" @paste="onPasteEvent">
    <div class="app">
      <div class="cmdbars">
        <div class="menurow"><VoMenuBar :menus="menus" /></div>
        <div class="toolbars">
          <div class="tb-row"><VoToolbar :items="stdTools" /></div>
          <div class="tb-row"><VoToolbar :items="fmtTools" /></div>
        </div>
        <VoRibbon :tabs="ribbonTabs" @file="dlg = 'online-open'" />
      </div>
      <div class="formulabar">
        <input class="namebox" :value="addr(sel.r, sel.c)" readonly @focus="($event.target as HTMLInputElement).select()">
        <span class="fx">fx</span>
        <input class="finput" :value="editing ? editing.value : formulaText" @input="editing ? editing.value = ($event.target as HTMLInputElement).value : (editing = { r: sel.r, c: sel.c, value: ($event.target as HTMLInputElement).value })" @keydown.enter="commitEdit('down')" @focus="!editing && (editing = { r: sel.r, c: sel.c, value: formulaText })">
      </div>
      <div class="main">
        <div class="center">
          <div class="gridarea" :class="{ 'cur-colres': resizeCursor === 'col', 'cur-rowres': resizeCursor === 'row' }">
            <canvas ref="canvas" class="gridcanvas"></canvas>
            <div ref="wrap" class="gridscroll" @scroll="onScroll" @pointerdown="onDown" @pointermove="onMove" @pointerup="onUp" @pointercancel="onUp" @dblclick="onDblClick">
              <div class="gridsizer" :style="{ width: totalW * scale + 'px', height: totalH * scale + 'px' }"></div>
            </div>
            <textarea v-if="editing" ref="editor" class="celleditor" :value="editing.value"
              @input="editing.value = ($event.target as HTMLTextAreaElement).value"
              :style="editorStyle"></textarea>
            <button v-if="!editing && dvItems.length" class="dv-drop" :style="dvDropStyle" @mousedown.stop="dvOpen = !dvOpen">▾</button>
            <ul v-if="dvOpen && dvItems.length" class="dv-list" :style="dvListStyle">
              <li v-for="(it, i) in dvItems" :key="i" @mousedown.prevent="pickDv(it)">{{ it.v }}</li>
            </ul>
          </div>
        </div>
      </div>
      <div class="stabrow">
        <button class="stab add" title="New sheet" @click="addSheet">＋</button>
        <button v-for="(s, i) in wb.sheets" :key="i" class="stab" :class="{ on: i === wb.active }"
          @click="selectSheet(i)" @dblclick="renamePrompt(i)"
          @contextmenu.prevent="deleteSheet(i)">{{ s.name }}</button>
      </div>
      <VoStatusBar :cells="statusCells" />
    </div>

     <ChartDialog v-if="chartDialog" v-bind="chartDialog" :sheet="sheet" @close="chartDialog = null" @apply="changeChart" @remove="changeChart()" />
     <FilterDialog v-if="filterDialog" :sheet="sheet" v-bind="filterDialog" @close="filterDialog = null" @apply="changeFilter" @remove="changeFilter()" />
     <NameManager v-if="dlg === 'names'" :workbook="wb" :selection="sel" @close="dlg = ''" @change="changeName" />
     <VoDialog v-if="linkAddress" :title="t('Hyperlink')" :width="440" @close="linkAddress = ''">
       <input readonly :aria-label="t('Address')" :value="linkAddress" style="width:100%" @focus="($event.target as HTMLInputElement).select()" />
       <template #foot><button class="btn" @click="linkAddress = ''">{{ t('Close') }}</button></template>
     </VoDialog>
     <VoDialog v-if="dlg === 'about'" :title="t('About VExcel')" :width="360" @close="dlg = ''">
      <div class="about"><div class="about-head"><span class="about-name">VExcel</span></div>
        <p>{{ t('A Vue 3 spreadsheet with a formula engine that opens and saves Excel workbooks.') }}</p></div>
      <template #foot><button class="btn primary" @click="dlg = ''">{{ t('OK') }}</button></template>
     </VoDialog>
     <VoDialog v-if="reportsOpen" :title="t('PivotTables and Slicers')" :width="440" @close="reportsOpen = false">
       <p>{{ sheet.reports?.length ? t('Grid cells show saved results. Open the exported file in Excel to refresh the PivotTable.') : t('No PivotTables or slicers on this sheet.') }}</p>
       <div class="conversation">
         <article v-for="(report,i) in sheet.reports" :key="i">
           <strong>{{ report.kind === 'pivot' ? t('PivotTable') : report.kind === 'timeline' ? t('Timeline') : t('Slicer') }}: {{ report.name }}</strong>
           <button v-if="report.location" class="btn" @click="locateReport(report.location)">{{ report.location }}</button>
           <p v-if="report.source">{{ t('Source') }}: {{ report.sourceSheet ? report.sourceSheet + '!' : '' }}{{ report.source }}</p>
           <p v-if="report.fields?.length">{{ t('Fields') }}: {{ report.fields.join(', ') }}</p>
           <label v-if="report.kind !== 'pivot' && report.source && !readonly">{{ t('Caption') }} <input :value="report.name" maxlength="255" @change="updateCaption(i,$event)" /></label>
           <SlicerItems v-if="report.selection && !readonly" :state="report.selection" @apply="updateSlicer(i,$event)" />
           <PivotSource v-if="report.refreshOnLoad != null" :report="report" :workbook="wb" :readonly="readonly" @change="(range,operation,rebuild) => updatePivot(i,range,operation,rebuild)" />
         </article>
       </div>
       <template #foot><button class="btn primary" @click="reportsOpen = false">{{ t('Close') }}</button></template>
     </VoDialog>
     <VoDialog v-if="thread" :title="t('Comments') + ' — ' + threadKey" :width="420" @close="closeThread">
       <div class="conversation">
         <p v-if="thread[0]?.resolved">{{ t('Resolved') }}</p>
         <article v-for="message in thread" :key="message.id">
           <strong>{{ message.author }}</strong> <small>{{ message.date }}</small>
           <p>{{ message.text }}</p>
         </article>
       </div>
       <template v-if="canPost">
         <label>{{ t('Author') }} <input v-model="replyAuthor" maxlength="255" /></label>
         <textarea v-model="replyText" rows="3" style="width:100%" maxlength="32767" :aria-label="thread.length ? t('Reply') : t('Comment')" />
       </template>
       <template #foot>
         <button v-if="canPost" class="btn" :disabled="!replyText.trim() || !replyAuthor.trim()" @click="sendReply">{{ thread.length ? t('Reply') : t('Post') }}</button>
         <button v-if="!readonly && thread[0]?.id && !thread[0].parent" class="btn" @click="resolveThread">{{ thread[0].resolved ? t('Reopen') : t('Resolve') }}</button>
         <button class="btn primary" @click="closeThread">{{ t('Close') }}</button>
       </template>
     </VoDialog>
     <VoDialog v-if="dlg === 'comment' && commentDlg" :title="t('Comment')" :width="420" @close="dlg = ''; commentDlg = null">
       <div class="cf-form">
         <label class="cf-row"><span>{{ t('Author') }}</span><input v-model="commentDlg.author"></label>
         <label class="cf-row comment-text"><span>{{ t('Text') }}</span><textarea v-model="commentDlg.text" rows="5"></textarea></label>
         <small>{{ t('Leave the text empty to remove this comment.') }}</small>
       </div>
       <template #foot>
         <button class="btn primary" @click="applyComment">{{ t('OK') }}</button>
         <button class="btn" @click="dlg = ''; commentDlg = null">{{ t('Cancel') }}</button>
       </template>
     </VoDialog>
     <VoDialog v-if="dlg === 'print'" :title="t('Print Setup')" :width="420" @close="dlg = ''">
       <div class="cf-form">
         <label class="cf-row"><span>{{ t('Orientation') }}</span><select v-model="printDlg.orientation"><option value="portrait">{{ t('Portrait') }}</option><option value="landscape">{{ t('Landscape') }}</option></select></label>
         <label class="cf-row"><span>{{ t('Scale (%)') }}</span><input v-model.number="printDlg.scale" type="number" min="10" max="400"></label>
         <label class="cf-row"><span>{{ t('Print area') }}</span><input v-model="printDlg.area" placeholder="A1:D20"></label>
         <label class="check-row"><input v-model="printDlg.gridLines" type="checkbox"> {{ t('Print gridlines') }}</label>
         <label class="check-row"><input v-model="printDlg.headings" type="checkbox"> {{ t('Print row and column headings') }}</label>
         <label class="check-row"><input v-model="printDlg.horizontalCentered" type="checkbox"> {{ t('Center horizontally') }}</label>
         <label class="check-row"><input v-model="printDlg.verticalCentered" type="checkbox"> {{ t('Center vertically') }}</label>
       </div>
       <template #foot><button class="btn primary" @click="applyPrint">{{ t('OK') }}</button><button class="btn" @click="dlg = ''">{{ t('Cancel') }}</button></template>
     </VoDialog>
    <VoDialog v-if="dvDlg" :title="t('Data Validation')" :width="420" @close="dvDlg = null">
      <div class="cf-form">
        <label class="cf-row"><span>{{ t('Allow') }}</span>
          <select v-model="dvDlg.type">
            <option v-for="k in DV_TYPES" :key="k.id" :value="k.id">{{ k.label }}</option>
          </select>
        </label>
        <label v-if="dvDlg.type !== 'any' && dvDlg.type !== 'list' && dvDlg.type !== 'custom'" class="cf-row"><span>{{ t('Data') }}</span>
          <select v-model="dvDlg.op">
            <option v-for="k in DV_OPS" :key="k.id" :value="k.id">{{ k.label }}</option>
          </select>
        </label>
        <label v-if="dvDlg.type !== 'any'" class="cf-row"><span>{{ dvDlg.type === 'list' ? t('Source') : dvDlg.type === 'custom' ? t('Formula') : t('Value') }}</span>
          <input v-model="dvDlg.v1" @keydown.enter="applyDv">
        </label>
        <label v-if="(dvDlg.op === 'between' || dvDlg.op === 'notBetween') && dvDlg.type !== 'any' && dvDlg.type !== 'list' && dvDlg.type !== 'custom'" class="cf-row"><span>{{ t('and') }}</span>
          <input v-model="dvDlg.v2" @keydown.enter="applyDv">
        </label>
        <label v-if="dvDlg.type !== 'any'" class="cf-row"><span>{{ t('Error') }}</span>
          <input v-model="dvDlg.error" :placeholder="t('Message when the entry is rejected')">
        </label>
      </div>
      <template #foot>
        <button class="btn primary" @click="applyDv">{{ t('OK') }}</button>
        <button class="btn" @click="dvDlg = null">{{ t('Cancel') }}</button>
      </template>
    </VoDialog>
    <VoDialog v-if="cfDlg" :title="t('Conditional Formatting')" :width="400" @close="cfDlg = null">
      <div class="cf-form">
        <label class="cf-row"><span>{{ t('Rule') }}</span>
          <select v-model="cfDlg.kind">
            <option v-for="k in cfKinds" :key="k.id" :value="k.id">{{ k.label }}</option>
          </select>
        </label>
        <label v-if="cfDlg.kind !== 'duplicateValues'" class="cf-row"><span>{{ cfDlg.kind === 'containsText' ? t('Text') : t('Value') }}</span>
          <input v-model="cfDlg.v1" @keydown.enter="applyCf">
        </label>
        <label v-if="cfDlg.kind === 'between'" class="cf-row"><span>{{ t('and') }}</span>
          <input v-model="cfDlg.v2" @keydown.enter="applyCf">
        </label>
        <label class="cf-row"><span>{{ t('Format') }}</span>
          <select v-model="cfDlg.preset">
            <option v-for="(p, i) in CF_PRESETS" :key="i" :value="i">{{ t(p.label) }}</option>
          </select>
        </label>
      </div>
      <template #foot>
        <button class="btn primary" @click="applyCf">{{ t('OK') }}</button>
        <button class="btn" @click="cfDlg = null">{{ t('Cancel') }}</button>
      </template>
    </VoDialog>
    <VoOnlineDialog v-if="dlg === 'online-open'" mode="open" @close="dlg = ''" @submit="onOnlineSubmit" />
    <VoOnlineDialog v-if="dlg === 'online-save'" mode="save" :file-name="fileName + '.' + sourceFormat" @close="dlg = ''" @submit="onOnlineSubmit" />
    <VoBusy v-if="busy" :label="busy" />
    <VoToast v-if="toast" :message="toast" @done="toast = ''" />
  </div>
</template>

<script lang="ts">
export default { name: 'VExcel' }
</script>

<style scoped>
.vo-app { outline: none; display: flex; flex-direction: column; }
.app { display: flex; flex-direction: column; height: 100%; }
.formulabar { flex: none; display: flex; align-items: center; gap: 4px; padding: 2px 4px; background: var(--dock-b); border-bottom: 1px solid var(--chrome-line); }
.namebox { width: 70px; border: 1px solid var(--field-border); background: var(--surface); height: 20px; padding: 0 4px; text-align: center; }
.fx { color: var(--muted); font-style: italic; padding: 0 4px; }
.finput { flex: 1; border: 1px solid var(--field-border); background: var(--surface); height: 20px; padding: 0 4px; }
.main { flex: 1; min-height: 0; display: flex; }
.center { flex: 1; min-width: 0; display: flex; flex-direction: column; }
.gridarea { position: relative; flex: 1; min-height: 0; overflow: hidden; background: var(--surface); }
.gridarea.cur-colres { cursor: col-resize; }
.gridarea.cur-rowres { cursor: row-resize; }
.gridcanvas { position: absolute; inset: 0; width: 100%; height: 100%; }
.gridscroll { position: absolute; inset: 0; overflow: auto; }
.gridsizer { pointer-events: none; }
.celleditor { position: absolute; z-index: 5; border: 2px solid var(--sel-line, #1b3d7a); background: #fff; padding: 0 3px; font: 11px Calibri, Carlito, sans-serif; resize: none; overflow: hidden; outline: none; }
.stabrow { flex: none; display: flex; align-items: center; gap: 2px; padding: 2px 4px; background: var(--dock-b); border-top: 1px solid var(--chrome-line); overflow-x: auto; }
.stab { border: 1px solid var(--sheet-tab-edge); background: var(--face-2); padding: 0 12px; height: 20px; cursor: default; }
.stab.on { background: var(--surface); font-weight: bold; }
.stab.add { padding: 0 8px; }
.cf-form { display: flex; flex-direction: column; gap: 8px; padding: 4px 0; }
.cf-row { display: flex; align-items: center; gap: 8px; }
.cf-row span { width: 64px; flex: none; }
.cf-row input, .cf-row select { flex: 1; height: 22px; border: 1px solid var(--field-border); background: var(--surface); padding: 0 4px; }
.comment-text { align-items: flex-start; }
.conversation { max-height: 50vh; overflow: auto; overflow-wrap: anywhere; }
.conversation p { white-space: pre-wrap; }
.comment-text textarea { flex: 1; min-height: 90px; border: 1px solid var(--field-border); background: var(--surface); padding: 4px; resize: vertical; }
.check-row { display: flex; align-items: center; gap: 6px; }
.dv-drop { position: absolute; z-index: 4; width: 16px; height: 16px; padding: 0; line-height: 14px; border: 1px solid var(--field-border); background: var(--surface); cursor: default; }
.dv-list { position: absolute; z-index: 6; margin: 0; padding: 0; list-style: none; min-width: 80px; max-height: 160px; overflow: auto; border: 1px solid var(--field-border); background: var(--surface); box-shadow: var(--menu-shadow, 1px 1px 3px rgba(0,0,0,.3)); }
.dv-list li { padding: 1px 8px; cursor: default; }
.dv-list li:hover { background: var(--sel-b, #316ac5); color: var(--sel-ink, #fff); }
</style>
