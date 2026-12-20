<script setup lang="ts">
import { ref, computed, onMounted, watch, nextTick } from 'vue'
import {
  VoMenuBar, VoToolbar, VoStatusBar, VoDialog, VoToast, VoBusy, VoRibbon, VoOnlineDialog,
  useLook, t, icon, pickFile, downloadBlob, fetchOnline, saveOnline,
  type MenuDef, type ToolbarItem, type RibbonTab, type StatusCell, type Look,
  type OnlineSource, type SaveTarget, type OfficeApi,
} from '@voffice/shared'
import { type Doc, type Block, type Para, type Table, newDoc, cloneDoc, emptyPara, uid, isPara, wordCount, paraText } from './engine/model'
import { readDocx } from './engine/docx-read'
import { commentParagraph, commentRange, type TextSelection, revisions, resolveRevision, resolveTextRevisions } from './engine/model'
import { trackable, trackText, trackBreak } from './engine/tracking'
import { updateSimpleFields } from './engine/fields'
import { writeDocx } from './engine/docx-write'
import { renderBlock, syncBlock } from './engine/render'
import { paginate, resolveMarkers, getCaret, restoreCaret, type Caret } from './engine/layout'

const props = defineProps<{ src?: string | File | Blob | OnlineSource; fileName?: string; look?: Look; readonly?: boolean }>()
const emit = defineEmits<{
  ready: []; change: [dirty: boolean]; save: [blob: Blob, name: string]; error: [err: Error]
  openRequest: []; saveRequest: []
}>()

const { look, layout } = useLook(props.look)
watch(() => props.look, (l) => { if (l) look.value = l })

const root = ref<HTMLElement | null>(null)
const scroller = ref<HTMLElement | null>(null)
const measure = ref<HTMLElement | null>(null)
const doc = ref<Doc>(newDoc())
const pages = ref<Block[][]>([[]])
const view = ref<'print' | 'web'>('print')
const zoom = ref(100)
const fileName = ref(props.fileName || 'Document')
const dirty = ref(false)
const busy = ref('')
const toast = ref('')
const version = ref(0)

let pkg: import('@voffice/shared').Package | null = null
let part = 'word/document.xml'
let onlineSource: OnlineSource | null = null
let onlineWritable = false
const undoStack: Doc[] = []
const redoStack: Doc[] = []
let lastSnap = 0

const PX = 96 / 1440
const pageW = computed(() => Math.round(doc.value.section.pageW * PX))
const pageH = computed(() => Math.round(doc.value.section.pageH * PX))
const contentW = computed(() => pageW.value - (doc.value.section.margins.left + doc.value.section.margins.right) * PX)
const footerProbe = ref<HTMLElement | null>(null)
const footerHeight = ref(0)
const firstPageH = computed(() => doc.value.section.differentFirst
  ? Math.max(1, pageH.value - (doc.value.section.margins.top + doc.value.section.margins.bottom) * PX)
  : contentH.value)
const contentH = computed(() => {
  const s = doc.value.section
  const reserve = s.footer ? (s.footerDistance ?? 720) * PX + footerHeight.value : 0
  return Math.max(1, pageH.value - s.margins.top * PX - Math.max(s.margins.bottom * PX, reserve))
})
const words = computed(() => { version.value; return wordCount(doc.value) })

function notify(msg: string) { toast.value = msg; setTimeout(() => { if (toast.value === msg) toast.value = '' }, 5000) }
function setDirty(d: boolean) { if (dirty.value !== d) { dirty.value = d; emit('change', d) } }

/* ---------- rendering ---------- */
async function renderPages(keepCaret?: Caret | null) {
  // Measure wrapping before pagination, outside the zoom transform. A first
  // page without a footer still needs the default footer on later pages.
  if (footerProbe.value) {
    footerProbe.value.style.width = contentW.value + 'px'
    footerProbe.value.textContent = doc.value.section.footer || ''
    footerHeight.value = footerProbe.value.getBoundingClientRect().height
  }
  if (view.value === 'print' && measure.value) {
    pages.value = paginate(doc.value, contentW.value, contentH.value, measure.value, firstPageH.value)
  } else {
    pages.value = [doc.value.blocks]
  }
  await nextTick()
  const bodies = root.value?.querySelectorAll<HTMLElement>('.pg-body, .flow-body') || []
  bodies.forEach((b) => resolveMarkers(b, doc.value))
  if (keepCaret) {
    const target = Array.from(bodies).find(body => Array.from(body.children).some(b => b.getAttribute('data-id') === keepCaret.id))
    if (target) restoreCaret(target, keepCaret)
  }
}

function pageHtml(blocks: Block[]): string { return blocks.map((b) => renderBlock(b, doc.value)).join('') }

/* ---------- model sync from the editing DOM ---------- */
function syncFromDOM() {
  const bodies = Array.from(root.value?.querySelectorAll<HTMLElement>('.pg-body, .flow-body') || [])
  const blocks: Block[] = []
  const prevById = new Map(doc.value.blocks.map((b) => [b.id, b]))
  for (const body of bodies) {
    for (const el of Array.from(body.children)) {
      const hel = el as HTMLElement
      if (!hel.hasAttribute?.('data-id') && hel.tagName !== 'TABLE' && !hel.classList.contains('p')) continue
      const id = hel.getAttribute('data-id') || undefined
      const prev = id ? prevById.get(id) : undefined
      if (prev && isPara(prev) && prev.runs.some(r => r.review?.localId != null)) blocks.push(prev)
      else blocks.push(syncBlock(hel, doc.value, prev))
    }
  }
  if (blocks.length) doc.value.blocks = blocks
  setDirty(true)
  version.value++
}

function snapshot(force = false) {
  const now = Date.now()
  if (!force && now - lastSnap < 600) return
  lastSnap = now
  undoStack.push(cloneDoc(doc.value))
  if (undoStack.length > 60) undoStack.shift()
  redoStack.length = 0
}

const tracking = ref(false)
function toggleTracking() {
  if (props.readonly) return
  tracking.value = !tracking.value
  lastSnap = 0
  notify(tracking.value ? t('Tracking text changes in simple body paragraphs.') : t('Text tracking off.'))
}
function beforeEdit(e:InputEvent) {
  const selection = window.getSelection(), body = e.currentTarget as HTMLElement
  if (!selection?.rangeCount) return
  const range = selection.getRangeAt(0)
  if (typingFont && !e.isComposing && (!range.collapsed || !typingFont.caret.isPointInRange(range.startContainer, range.startOffset) || !e.inputType.startsWith('insert'))) typingFont = null
  const block = (node:Node) => (node instanceof Element ? node : node.parentElement)?.closest('.p')
  const el = block(range.startContainer), p = doc.value.blocks.find(b => b.id === el?.getAttribute('data-id'))
  if (!tracking.value) {
    if (!changes.value.some(r => r.change.localId != null || r.index === -1)) return
    if (p && isPara(p) && !p.runs.some(r => r.review?.localId != null) && el === block(range.endContainer)) {
      const offset = getCaret(body)?.offset ?? 0
      if (!range.collapsed || !e.inputType.startsWith('delete') || offset > 0 && offset < paraText(p).length) return
    }
  }
  if (tracking.value && range.collapsed && el?.parentElement === body && p && isPara(p)) {
    const offset = getCaret(body)?.offset, i = doc.value.blocks.indexOf(p)
    const back = e.inputType === 'deleteContentBackward' && offset === 0
    const insert = e.inputType === 'insertParagraph'
    if (offset != null && (insert || back || e.inputType === 'deleteContentForward' && offset === paraText(p).length)) {
      e.preventDefault()
      const copy = cloneDoc(doc.value), target = copy.blocks[back ? i-1 : i]
      const caret = target && isPara(target) && trackBreak(copy,target,back ? paraText(target).length : offset,insert ? 'ins' : 'del',commentAuthor.value.trim() || 'VWord')
      if (!caret) { notify(t('This paragraph break cannot be tracked.')); return }
      snapshot(true); doc.value = copy; setDirty(true); version.value++; renderPages(caret)
      return
    }
  }
  if (tracking.value && el?.parentElement === body && el === block(range.endContainer) && p && isPara(p) && trackable(p) &&
      ['insertText','insertCompositionText','insertReplacementText','deleteContentBackward','deleteContentForward','deleteByCut'].includes(e.inputType)) {
    const offset = getCaret(body)?.offset ?? 0
    if (!range.collapsed || !(e.inputType === 'deleteContentBackward' && !offset || e.inputType === 'deleteContentForward' && offset === paraText(p).length)) return
  }
  e.preventDefault()
  notify(tracking.value ? t('Track text and simple paragraph breaks in body paragraphs.') : t('Review pending changes or turn tracking on to edit this paragraph.'))
}
function onInput(e:Event) {
  if (!tracking.value && e.type === 'compositionend' && !typingFont) return
  if (tracking.value) {
    if ((e as InputEvent).isComposing) return
    const body = e.currentTarget as HTMLElement, caret = getCaret(body)
    const p = doc.value.blocks.find(b => b.id === caret?.id)
    const el = Array.from(body.children).find(b => b.getAttribute('data-id') === caret?.id)
    if (!p || !isPara(p) || !el || !trackable(p)) return
    snapshot()
    trackText(doc.value,p,el.textContent ?? '',commentAuthor.value.trim() || 'VWord',caret?.offset)
    setDirty(true); version.value++; renderPages(caret)
    return
  }
  snapshot()
  const body = e.currentTarget as HTMLElement
  if (typingFont && !(e as InputEvent).isComposing) {
    const sel = window.getSelection()
    const text = sel?.focusNode
    const data = (e as InputEvent).data
    if (data && sel?.isCollapsed && text instanceof Text && body.contains(text) && sel.focusOffset >= data.length) {
      const inserted = document.createRange()
      inserted.setStart(text, sel.focusOffset - data.length)
      inserted.setEnd(text, sel.focusOffset)
      if (inserted.toString() === data) {
        const span = document.createElement('span')
        Object.assign(span.style, typingFont.style)
        inserted.surroundContents(span)
        sel.collapse(span.firstChild, data.length)
      }
    }
    typingFont = null
  }
  syncFromDOM()
  // re-flow only when a page overflows, preserving the caret
  const last = body.lastElementChild
  if (view.value === 'print' && last && last.getBoundingClientRect().bottom > body.getBoundingClientRect().bottom) {
    renderPages(getCaret(body))
  }
}

function undo() {
  const s = undoStack.pop()
  if (!s) return
  redoStack.push(cloneDoc(doc.value))
  doc.value = s
  renderPages()
  setDirty(true)
}
function redo() {
  const s = redoStack.pop()
  if (!s) return
  undoStack.push(cloneDoc(doc.value))
  doc.value = s
  renderPages()
  setDirty(true)
}

/* ---------- editing commands ---------- */
function activeBody(): HTMLElement | null {
  const sel = window.getSelection()
  let n: Node | null = sel?.anchorNode || null
  while (n && n !== root.value) {
    if (n.nodeType === 1 && ((n as HTMLElement).classList.contains('pg-body') || (n as HTMLElement).classList.contains('flow-body'))) return n as HTMLElement
    n = n.parentNode
  }
  return root.value?.querySelector<HTMLElement>('.pg-body, .flow-body') || null
}
function exec(cmd: string, val?: string) {
  if (props.readonly) return
  const body = activeBody()
  body?.focus()
  snapshot(true)
  document.execCommand(cmd, false, val)
  syncFromDOM()
}
const fontColors = [
  '#000000', '#444444', '#808080', '#AAAAAA', '#D9D9D9', '#FFFFFF',
  '#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050',
  '#008080', '#00B0F0', '#0070C0', '#002060', '#7030A0', '#FF00FF',
]
const fontColor = ref('#c00000')
const colorDraft = ref<string | null>(null)
const colorAnchor = ref<DOMRect>()
let toolbarRange: Range | null = null
function rememberSelection() {
  const sel = window.getSelection()
  const range = sel?.rangeCount ? sel.getRangeAt(0) : null
  const body = activeBody()
  if (range && body && root.value?.contains(body) && body.contains(range.commonAncestorContainer)) {
    toolbarRange = range.cloneRange()
  }
}
function restoreSelection() {
  const range = toolbarRange
  toolbarRange = null
  const sel = window.getSelection()
  if (!sel) return
  const node = range?.startContainer
  const body = node ? (node instanceof Element ? node : node.parentElement)?.closest<HTMLElement>('.pg-body, .flow-body')
    : root.value?.querySelector<HTMLElement>('.pg-body, .flow-body')
  if (!body || !root.value?.contains(body) || (range && !body.contains(range.commonAncestorContainer))) return
  body.focus({ preventScroll: true })
  if (range) {
    sel.removeAllRanges()
    sel.addRange(range)
  }
  return body
}
function openFontColor() {
  if (props.readonly) return
  rememberSelection()
  colorAnchor.value = document.activeElement?.closest('.tb-btn')?.getBoundingClientRect()
  colorDraft.value = fontColor.value
}
function closeFontColor(color?: string) {
  colorDraft.value = null
  if (!restoreSelection()) return
  if (!color || props.readonly) return
  fontColor.value = color
  // Chromium's default <font color> is not a CSS run. Request inline styles
  // just for this command so the editing DOM and the DOCX writer agree.
  const css = document.queryCommandState('styleWithCSS')
  if (!css) document.execCommand('styleWithCSS', false, 'true')
  try { exec('foreColor', color) }
  finally { if (!css) document.execCommand('styleWithCSS', false, 'false') }
}
function insertBlock(block: Block) {
  snapshot(true)
  const caret = getCaret(activeBody() || root.value!)
  const idx = caret ? doc.value.blocks.findIndex((b) => b.id === caret.id) : doc.value.blocks.length - 1
  doc.value.blocks.splice(idx + 1, 0, block)
  setDirty(true)
  renderPages({ id: block.id, offset: 0 })
}
function insertText(text: string) { exec('insertText', text) }

/* ---------- open / save ---------- */
async function openBytes(bytes: Uint8Array, name: string) {
  const res = await readDocx(bytes)
  doc.value = res.doc; pkg = res.pkg; part = res.part; tracking.value = false
  fileName.value = name.replace(/\.(docx|docm|dotx|dotm)$/i, '')
  undoStack.length = 0; redoStack.length = 0
  setDirty(false)
  await renderPages()
  emit('ready')
}
async function open(input: File | Blob | string | OnlineSource, name?: string) {
  busy.value = 'Opening…'
  try {
    onlineSource = null; onlineWritable = false
    if (typeof input === 'string') {
      const f = await fetchOnline({ kind: 'http', url: input })
      await openBytes(new Uint8Array(await f.blob.arrayBuffer()), name || f.name)
    } else if (input instanceof Blob) {
      const n = name || (input instanceof File ? input.name : 'Document.docx')
      await openBytes(new Uint8Array(await input.arrayBuffer()), n)
    } else {
      const f = await fetchOnline(input)
      onlineSource = input
      onlineWritable = input.kind === 'webdav' || input.kind === 's3' || (input.kind === 'presigned' && !!input.putUrl)
      await openBytes(new Uint8Array(await f.blob.arrayBuffer()), name || f.name)
    }
  } catch (e) { emit('error', e as Error); notify((e as Error).message) }
  finally { busy.value = '' }
}
function newDocument() {
  doc.value = newDoc(); pkg = null; part = 'word/document.xml'; tracking.value = false
  onlineSource = null; onlineWritable = false
  fileName.value = 'Document'; undoStack.length = 0; redoStack.length = 0
  setDirty(false); renderPages(); emit('ready')
}
async function getBlob(): Promise<Blob> { return writeDocx(doc.value, { pkg: pkg || undefined, part, format: doc.value.format }) }
async function save() {
  busy.value = 'Saving…'
  try {
    const blob = await getBlob()
    const name = fileName.value + '.' + (doc.value.format || 'docx')
    if (onlineSource && onlineWritable) {
      await saveOnline(onlineSource as SaveTarget, blob, name)
      setDirty(false); notify('Saved to ' + (onlineSource.kind === 's3' ? onlineSource.bucket : 'the online location') + '.')
    } else {
      emit('save', blob, name)
      setDirty(false)
    }
  } catch (e) { emit('error', e as Error); notify((e as Error).message) }
  finally { busy.value = '' }
}
async function saveAs(name?: string): Promise<Blob> {
  const blob = await getBlob()
  const n = (name || fileName.value) + '.' + (doc.value.format || 'docx')
  downloadBlob(blob, n)
  setDirty(false)
  return blob
}
async function saveTo(target: SaveTarget, name?: string) {
  busy.value = 'Saving…'
  try {
    const blob = await getBlob()
    await saveOnline(target, blob, (name || fileName.value) + '.' + (doc.value.format || 'docx'))
    setDirty(false); notify('Saved.')
  } catch (e) { emit('error', e as Error); notify((e as Error).message) }
  finally { busy.value = '' }
}

/* ---------- dialogs ---------- */
const dlg = ref<'' | 'find' | 'table' | 'link' | 'symbol' | 'about' | 'online-open' | 'online-save' | 'margins'>('')
const header = ref(''), footer = ref('')
function openMargins() {
  header.value = doc.value.section.header || ''; footer.value = doc.value.section.footer || ''
  dlg.value = 'margins'
}
function applyMargins() {
  if (props.readonly) return
  const section = doc.value.section
  snapshot(true)
  if (!section.headerLocked && header.value !== (section.header || '')) section.header = header.value
  if (!section.footerLocked && footer.value !== (section.footer || '')) section.footer = footer.value
  setDirty(true); dlg.value = ''
  renderPages()
}
const findText = ref(''); const replaceText = ref('')
const tblRows = ref(3); const tblCols = ref(3)
const linkUrl = ref('https://'); const linkText = ref('')
const symbols = '©®™°±×÷€£¥§¶†‡•…‰′″‹›«»←↑→↓↔∞≈≠≤≥√∑∏∫αβγδεπΩ∆'.split('')

function findNext() {
  if (!findText.value) return
  // @ts-ignore window.find is non-standard but works in Chromium
  const found = window.find(findText.value, false, false, true, false, true, false)
  if (!found) notify('No more matches for “' + findText.value + '”.')
}
function replaceOne() {
  const sel = window.getSelection()
  if (sel && sel.toString() === findText.value) { exec('insertText', replaceText.value) }
  findNext()
}
function replaceAll() {
  if (!findText.value) return
  if (tracking.value || changes.value.some(r => r.change.localId != null)) { notify(t('Finish reviewing tracked edits before replacing all.')); return }
  snapshot(true)
  let n = 0
  for (const b of doc.value.blocks) {
    if (!isPara(b)) continue
    for (const r of b.runs) {
      if (r.text && r.text.includes(findText.value)) { r.text = r.text.split(findText.value).join(replaceText.value); n++ }
    }
  }
  setDirty(true); renderPages(); notify(`Replaced ${n} occurrence(s).`)
}
function doInsertTable() {
  const widths = Array.from({ length: tblCols.value }, () => Math.round(contentW.value / tblCols.value))
  const rows = Array.from({ length: tblRows.value }, () =>
    Array.from({ length: tblCols.value }, () => ({ paras: [emptyPara()], width: widths[0] })))
  const tbl: Table = { kind: 'tbl', id: uid('t'), rows, widths }
  insertBlock(tbl); dlg.value = ''
}
function doInsertLink() {
  if (linkText.value) {
    insertBlock({ ...emptyPara(), runs: [{ text: linkText.value, hyperlink: { rId: '', url: linkUrl.value }, rPr: { color: '#0563c1', underline: true } }] })
  } else exec('createLink', linkUrl.value)
  dlg.value = ''
}
async function insertPicture() {
  const files = await pickFile('image/*')
  if (!files[0]) return
  const url = await new Promise<string>((res) => { const fr = new FileReader(); fr.onload = () => res(fr.result as string); fr.readAsDataURL(files[0]) })
  const img = new Image()
  await new Promise((res) => { img.onload = res; img.src = url })
  const w = Math.min(img.width, contentW.value)
  const h = Math.round(img.height * (w / img.width))
  insertBlock({ ...emptyPara(), runs: [{ image: { url, part: '', rId: '', w, h } }] })
}
function insertPageBreak() { insertBlock({ ...emptyPara(), pPr: { pageBreakBefore: true } }) }

/* ---------- menus / toolbars / ribbon ---------- */
const fileMenu: MenuDef = {
  label: t('File'), items: [
    { label: t('New'), icon: 'new', key: 'Ctrl+N', run: () => newDocument() },
    { label: t('Open…'), icon: 'open', key: 'Ctrl+O', run: async () => { const f = await pickFile('.docx,.docm,.dotx,.dotm'); if (f[0]) open(f[0]) } },
    { label: t('Open from Online…'), icon: 'open', run: () => { dlg.value = 'online-open' } },
    { sep: true },
    { label: t('Save'), icon: 'save', key: 'Ctrl+S', run: () => save() },
    { label: t('Save As…'), icon: 'save', run: () => saveAs() },
    { label: t('Save to Online…'), icon: 'save', run: () => { dlg.value = 'online-save' } },
    { sep: true },
    { label: t('Print…'), icon: 'print', key: 'Ctrl+P', run: () => window.print() },
  ],
}
const editMenu: MenuDef = {
  label: t('Edit'), items: [
    { label: t('Undo'), icon: 'undo', key: 'Ctrl+Z', run: undo },
    { label: t('Redo'), icon: 'redo', key: 'Ctrl+Y', run: redo },
    { sep: true },
    { label: t('Cut'), icon: 'cut', key: 'Ctrl+X', run: () => exec('cut') },
    { label: t('Copy'), icon: 'copy', key: 'Ctrl+C', run: () => exec('copy') },
    { label: t('Paste'), icon: 'paste', key: 'Ctrl+V', run: () => exec('paste') },
    { sep: true },
    { label: t('Find…'), icon: 'find', key: 'Ctrl+F', run: () => { dlg.value = 'find' } },
    { label: t('Replace…'), icon: 'replace', run: () => { dlg.value = 'find' } },
    { label: t('Select All'), key: 'Ctrl+A', run: () => exec('selectAll') },
  ],
}
const viewMenu: MenuDef = {
  label: t('View'), items: [
    { label: t('Print Layout'), icon: 'preview', checked: view.value === 'print', radio: true, run: () => { view.value = 'print'; renderPages() } },
    { label: t('Web Layout'), icon: 'normalView', checked: view.value === 'web', radio: true, run: () => { view.value = 'web'; renderPages() } },
    { sep: true },
    { label: t('Zoom In'), icon: 'zoom', run: () => { zoom.value = Math.min(200, zoom.value + 10) } },
    { label: t('Zoom Out'), icon: 'zoom', run: () => { zoom.value = Math.max(50, zoom.value - 10) } },
  ],
}
const insertMenu: MenuDef = {
  label: t('Insert'), items: [
    { label:t('Paragraph Comment…'), icon:'comment', run:openComment },
    { label: t('Header and Footer…'), run: openMargins },
    { label: t('Page Break'), icon: 'new', run: insertPageBreak },
    { label: t('Table…'), icon: 'table', run: () => { dlg.value = 'table' } },
    { label: t('Picture…'), icon: 'picture', run: insertPicture },
    { label: t('Hyperlink…'), icon: 'hyperlink', key: 'Ctrl+K', run: () => { dlg.value = 'link' } },
    { label: t('Symbol…'), icon: 'symbol', run: () => { dlg.value = 'symbol' } },
    { label: t('Date and Time'), icon: 'date', run: () => insertText(new Date().toLocaleDateString()) },
  ],
}
const formatMenu: MenuDef = {
  label: t('Format'), items: [
    { label: t('Bold'), icon: 'bold', key: 'Ctrl+B', run: () => exec('bold') },
    { label: t('Italic'), icon: 'italic', key: 'Ctrl+I', run: () => exec('italic') },
    { label: t('Underline'), icon: 'underline', key: 'Ctrl+U', run: () => exec('underline') },
    { sep: true },
    { label: t('Align Left'), icon: 'alignLeft', run: () => exec('justifyLeft') },
    { label: t('Center'), icon: 'alignCenter', run: () => exec('justifyCenter') },
    { label: t('Align Right'), icon: 'alignRight', run: () => exec('justifyRight') },
    { label: t('Justify'), icon: 'justify', run: () => exec('justifyFull') },
    { sep: true },
    { label: t('Bullets'), icon: 'bullets', run: () => exec('insertUnorderedList') },
    { label: t('Numbering'), icon: 'numbering', run: () => exec('insertOrderedList') },
    { label: t('Increase Indent'), icon: 'incIndent', run: () => exec('indent') },
    { label: t('Decrease Indent'), icon: 'decIndent', run: () => exec('outdent') },
  ],
}
const commentDraft = ref<{ id:string; text:string; preview:string; selection?:TextSelection } | null>(null)
const commentAuthor = ref('VWord')
function openComment() {
  if (props.readonly) return
  const caret = getCaret(activeBody() || root.value!)
  const p = doc.value.blocks.find(b => b.id === caret?.id)
  if (!p || !isPara(p) || p.raw || !paraText(p).trim()) { notify(t('Click in a body paragraph with text first.')); return }
  const sel = window.getSelection(), range = sel?.rangeCount ? sel.getRangeAt(0) : null
  let selection:TextSelection|undefined
  if (range && !range.collapsed && caret) {
    const container = range.endContainer
    const block = (container instanceof Element ? container : container.parentElement)?.closest<HTMLElement>('.p')
    if (!block?.dataset.id || !root.value?.contains(block)) { notify(t('Select ordinary body text.')); return }
    const prefix = range.cloneRange()
    prefix.selectNodeContents(block); prefix.setEnd(container,range.endOffset)
    selection = {start:caret.offset,end:prefix.toString().length,endId:block.dataset.id}
    const last = commentRange(doc.value,p,selection)
    if (!last || !range.toString().startsWith(paraText(p).slice(selection.start,last === p ? selection.end : undefined)) ||
        !range.toString().endsWith(paraText(last).slice(last === p ? selection.start : 0,selection.end))) {
      notify(t('Select ordinary body text.')); return
    }
  }
  commentDraft.value = {id:p.id,text:'',selection,preview:(selection ? range!.toString() : paraText(p)).slice(0,100)}
}
function addComment() {
  const draft = commentDraft.value
  if (props.readonly || !draft) return
  snapshot(true)
  if (!commentParagraph(doc.value,draft.id,commentAuthor.value,draft.text,draft.selection)) { undoStack.pop(); return }
  commentDraft.value = null; setDirty(true); version.value++; renderPages({id:draft.id,offset:0})
}
const reviewOpen = ref(false)
const changes = computed(() => revisions(doc.value))
function decide(index:number, accept:boolean) {
  if (props.readonly || !changes.value[index]?.change.replacement) return
  snapshot(true); resolveRevision(doc.value,index,accept); setDirty(true); version.value++; renderPages()
}
function decideAll(accept:boolean) {
  if (props.readonly || !changes.value.some(item => item.change.replacement)) return
  snapshot(true); resolveTextRevisions(doc.value,accept); setDirty(true); version.value++; renderPages()
}
function updateFields() {
  if (props.readonly || !measure.value) return
  const copy = cloneDoc(doc.value)
  const layout = paginate(copy,contentW.value,contentH.value,measure.value,firstPageH.value)
  const count = updateSimpleFields(layout,fileName.value+'.'+(copy.format || 'docx'))
  if (!count) { notify(t('No supported fields needed updating.')); return }
  snapshot(true); doc.value = copy; setDirty(true); version.value++; renderPages()
  notify(t('Fields updated')+': '+count)
}
const toolsMenu: MenuDef = {
  label: t('Tools'), items: [
    { label:t('Update Fields'), key:'F9', run:updateFields },
    { label:t('Track Text Changes'), key:'Ctrl+Shift+E', run:toggleTracking },
    { label:t('Comments and Changes…'), icon:'comment', run:() => { reviewOpen.value = true } },
    { label: t('Word Count'), icon: 'properties', run: () => notify(`${words.value} words`) },
    { label: t('About VWord'), icon: 'help', run: () => { dlg.value = 'about' } },
  ],
}
const helpMenu: MenuDef = { label: t('Help'), items: [{ label: t('About VWord'), icon: 'help', run: () => { dlg.value = 'about' } }] }
const menus = computed<MenuDef[]>(() => [fileMenu, editMenu, viewMenu, insertMenu, formatMenu, toolsMenu, helpMenu])

const fonts = ['Calibri', 'Arial', 'Times New Roman', 'Courier New', 'Georgia', 'Verdana', 'Tahoma', 'Cambria', 'Consolas']
const sizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72]
const curFont = ref('Calibri'); const curSize = ref(11)
const stdTools = computed<ToolbarItem[]>(() => [
  { kind: 'button', id: 'new', icon: 'new', tip: t('New'), run: () => newDocument() },
  { kind: 'button', id: 'open', icon: 'open', tip: t('Open'), run: async () => { const f = await pickFile('.docx,.docm,.dotx,.dotm'); if (f[0]) open(f[0]) } },
  { kind: 'button', id: 'save', icon: 'save', tip: t('Save'), run: () => save() },
  { kind: 'button', id: 'print', icon: 'print', tip: t('Print'), run: () => window.print() },
  { kind: 'sep' },
  { kind: 'button', id: 'cut', icon: 'cut', tip: t('Cut'), run: () => exec('cut') },
  { kind: 'button', id: 'copy', icon: 'copy', tip: t('Copy'), run: () => exec('copy') },
  { kind: 'button', id: 'paste', icon: 'paste', tip: t('Paste'), run: () => exec('paste') },
  { kind: 'sep' },
  { kind: 'button', id: 'undo', icon: 'undo', tip: t('Undo'), run: undo },
  { kind: 'button', id: 'redo', icon: 'redo', tip: t('Redo'), run: redo },
  { kind: 'sep' },
  { kind: 'button', id: 'find', icon: 'find', tip: t('Find'), run: () => { dlg.value = 'find' } },
])
const fmtTools = computed<ToolbarItem[]>(() => [
  { kind: 'combo', id: 'font', value: curFont.value, width: 130, editable: true, disabled: props.readonly, fontList: true, items: fonts.map((f) => ({ label: f })), onChange: (v) => applyFont('fontFamily', v) },
  { kind: 'combo', id: 'size', value: String(curSize.value), width: 48, editable: true, disabled: props.readonly, items: sizes.map((s) => ({ label: String(s) })), onChange: (v) => applyFont('fontSize', v) },
  { kind: 'sep' },
  { kind: 'button', id: 'bold', icon: 'bold', tip: t('Bold'), run: () => exec('bold') },
  { kind: 'button', id: 'italic', icon: 'italic', tip: t('Italic'), run: () => exec('italic') },
  { kind: 'button', id: 'underline', icon: 'underline', tip: t('Underline'), run: () => exec('underline') },
  { kind: 'button', id: 'color', icon: 'fontColor', tip: t('Font Color'), disabled: props.readonly, run: openFontColor },
  { kind: 'sep' },
  { kind: 'button', id: 'left', icon: 'alignLeft', tip: t('Align Left'), run: () => exec('justifyLeft') },
  { kind: 'button', id: 'center', icon: 'alignCenter', tip: t('Center'), run: () => exec('justifyCenter') },
  { kind: 'button', id: 'right', icon: 'alignRight', tip: t('Align Right'), run: () => exec('justifyRight') },
  { kind: 'button', id: 'justify', icon: 'justify', tip: t('Justify'), run: () => exec('justifyFull') },
  { kind: 'sep' },
  { kind: 'button', id: 'bullets', icon: 'bullets', tip: t('Bullets'), run: () => exec('insertUnorderedList') },
  { kind: 'button', id: 'numbering', icon: 'numbering', tip: t('Numbering'), run: () => exec('insertOrderedList') },
  { kind: 'button', id: 'decindent', icon: 'decIndent', tip: t('Decrease Indent'), run: () => exec('outdent') },
  { kind: 'button', id: 'incindent', icon: 'incIndent', tip: t('Increase Indent'), run: () => exec('indent') },
])
type FontStyle = Partial<Pick<CSSStyleDeclaration, 'fontFamily' | 'fontSize'>>
let typingFont: { caret: Range; style: FontStyle } | null = null
function applyFont(key: 'fontFamily' | 'fontSize', value: string) {
  if (props.readonly || tracking.value) return
  const body = restoreSelection()
  const sel = window.getSelection()
  if (!body || !sel?.rangeCount) return
  const range = sel.getRangeAt(0)
  if (!body.contains(range.commonAncestorContainer)) return
  const style: FontStyle = {}
  if (key === 'fontSize') {
    const pt = Number(value)
    if (!(pt >= 1 && pt <= 1638 && Number.isInteger(pt * 2))) return
    curSize.value = pt
    style.fontSize = `${pt}pt`
  } else {
    const family = value.trim()
    if (!/^[\p{L}\p{N} ._-]+$/u.test(family)) return
    curFont.value = family
    style.fontFamily = family
  }
  if (range.collapsed) {
    // Do not leave placeholder characters in saved documents.
    const previous = typingFont?.caret.isPointInRange(range.startContainer, range.startOffset) ? typingFont.style : {}
    typingFont = { caret:range.cloneRange(), style:{ ...previous, ...style } }
    return
  }
  typingFont = null
  // Wrap only the selected part of each text run, inside any existing style.
  // An outer span cannot override an imported run's explicit point size.
  const scope = range.commonAncestorContainer
  const walker = document.createTreeWalker(scope, NodeFilter.SHOW_TEXT)
  const parts: Range[] = []
  for (let node: Node | null = scope.nodeType === Node.TEXT_NODE ? scope : walker.nextNode(); node; node = walker.nextNode()) {
    if (!range.intersectsNode(node) || node.parentElement?.closest('[contenteditable=false]')) continue
    const part = document.createRange()
    part.selectNodeContents(node)
    if (node === range.startContainer) part.setStart(node, range.startOffset)
    if (node === range.endContainer) part.setEnd(node, range.endOffset)
    if (!part.collapsed) parts.push(part)
  }
  if (!parts.length) return
  snapshot(true)
  const spans = parts.map(part => {
    const span = document.createElement('span')
    Object.assign(span.style, style)
    part.surroundContents(span)
    return span
  })
  sel.setBaseAndExtent(spans[0].firstChild!, 0, spans[spans.length-1].firstChild!, spans[spans.length-1].textContent!.length)
  syncFromDOM()
  if (view.value === 'print' && body.lastElementChild && body.lastElementChild.getBoundingClientRect().bottom > body.getBoundingClientRect().bottom) {
    renderPages(getCaret(body))
  }
}
const ribbonTabs = computed<RibbonTab[]>(() => [
  { id: 'home', label: t('Home'), groups: [
    { label: t('Clipboard'), items: stdTools.value.slice(5, 11) },
    { label: t('Font'), items: fmtTools.value.slice(0, 7) },
    { label: t('Paragraph'), items: fmtTools.value.slice(8) },
  ] },
  { id: 'insert', label: t('Insert'), groups: [
    { label: t('Header & Footer'), items: [{ kind: 'button', id: 'headerFooter', icon: 'preview', label: t('Header and Footer'), run: openMargins }] },
    { label: t('Insert'), items: [
      { kind: 'button', id: 'tbl', icon: 'table', label: t('Table'), run: () => { dlg.value = 'table' } },
      { kind: 'button', id: 'pic', icon: 'picture', label: t('Picture'), run: insertPicture },
      { kind: 'button', id: 'lnk', icon: 'hyperlink', label: t('Link'), run: () => { dlg.value = 'link' } },
      { kind: 'button', id: 'sym', icon: 'symbol', label: t('Symbol'), run: () => { dlg.value = 'symbol' } },
      { kind: 'button', id: 'brk', icon: 'new', label: t('Page Break'), run: insertPageBreak },
    ] },
  ] },
  { id:'review', label:t('Review'), groups:[{ label:t('Review'), items:[
    { kind:'button',id:'fields',icon:'properties',label:t('Update Fields'),run:updateFields },
    { kind:'button', id:'tracking', icon:'properties', label:t('Track Text Changes'), on:tracking.value, run:toggleTracking },
    { kind:'button', id:'comment', icon:'comment', label:t('Paragraph Comment'), run:openComment },
    { kind:'button', id:'reviewChanges', icon:'comment', label:t('Comments and Changes'), run:() => { reviewOpen.value = true } }] }] },
  { id: 'view', label: t('View'), groups: [
    { label: t('Views'), items: [
      { kind: 'button', id: 'print', icon: 'preview', label: t('Print Layout'), on: view.value === 'print', run: () => { view.value = 'print'; renderPages() } },
      { kind: 'button', id: 'web', icon: 'normalView', label: t('Web Layout'), on: view.value === 'web', run: () => { view.value = 'web'; renderPages() } },
    ] },
  ] },
])
const statusCells = computed<StatusCell[]>(() => [
  ...(tracking.value ? [{text:t('Tracking'), act:true, run:toggleTracking}] : []),
  { text: `${words.value} words`, act: true, run: () => notify(`${words.value} words`) },
  { text: t(view.value === 'print' ? 'Print Layout' : 'Web Layout'), grow: true },
  { text: zoom.value + '%', act: true, run: () => { zoom.value = zoom.value >= 200 ? 50 : zoom.value + 10 } },
])

/* ---------- keyboard (scoped to the component root) ---------- */
function onKey(e: KeyboardEvent) {
  if ((e.target as HTMLElement).closest('.dlg')) return
  if (e.key === 'F9' && !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey) { e.preventDefault(); updateFields(); return }
  const mod = e.ctrlKey || e.metaKey
  if (!mod) return
  const k = e.key.toLowerCase()
  if (k === 'm' && e.altKey) { e.preventDefault(); openComment(); return }
  if (k === 'e' && e.shiftKey) { e.preventDefault(); toggleTracking(); return }
  const map: Record<string, () => void> = {
    s: () => save(), o: async () => { const f = await pickFile('.docx,.docm,.dotx,.dotm'); if (f[0]) open(f[0]) },
    n: () => newDocument(), p: () => window.print(), z: () => (e.shiftKey ? redo() : undo()), y: () => redo(),
    b: () => exec('bold'), i: () => exec('italic'), u: () => exec('underline'),
    f: () => { dlg.value = 'find' }, k: () => { dlg.value = 'link' },
  }
  if (map[k]) { e.preventDefault(); map[k]() }
}

function onOnlineSubmit(source: OnlineSource | SaveTarget) {
  if (dlg.value === 'online-open') { dlg.value = ''; open(source as OnlineSource) }
  else { dlg.value = ''; saveTo(source as SaveTarget) }
}

onMounted(async () => {
  if (props.src) await open(props.src, props.fileName)
  else { newDocument() }
  root.value?.focus()
})
watch(() => props.src, (s) => { if (s) open(s, props.fileName) })

defineExpose<OfficeApi>({
  open, newDocument, getBlob, save, saveAs, saveTo,
  get name() { return fileName.value }, get dirty() { return dirty.value },
})
</script>

<template>
  <div ref="root" class="vo-app" :data-look="look" :data-layout="layout" tabindex="0" @keydown="onKey">
    <div class="app" :class="{ readonly }">
      <div class="cmdbars" @mousedown.capture="rememberSelection">
        <div class="menurow"><VoMenuBar :menus="menus" /></div>
        <div class="toolbars">
          <div class="tb-row"><VoToolbar :items="stdTools" /></div>
          <div class="tb-row"><VoToolbar :items="fmtTools" /></div>
        </div>
        <VoRibbon :tabs="ribbonTabs" @file="dlg = 'online-open'" />
      </div>
      <div class="main">
        <div class="center">
          <div class="work">
            <div ref="scroller" class="scroller" tabindex="-1">
              <div class="sizer" :style="{ width: (view === 'print' ? pageW * zoom / 100 + 48 : contentW + 48) + 'px' }">
                <div v-if="view === 'print'" class="pages" :style="{ transform: `scale(${zoom / 100})`, transformOrigin: 'top center' }">
                    <div v-for="(pg, i) in pages" :key="i" class="pg" :style="{ width: pageW + 'px', height: pageH + 'px' }">
                      <template v-if="i || !doc.section.differentFirst">
                      <div class="page-margin page-header" :style="{ left: doc.section.margins.left * PX + 'px', right: doc.section.margins.right * PX + 'px', top: (doc.section.headerDistance ?? 720) * PX + 'px' }" @dblclick="openMargins">{{ doc.section.header }}</div>
                      <div class="page-margin page-footer" :style="{ left: doc.section.margins.left * PX + 'px', right: doc.section.margins.right * PX + 'px', bottom: (doc.section.footerDistance ?? 720) * PX + 'px' }" @dblclick="openMargins">{{ doc.section.footer }}</div>
                      </template>
                    <div class="pg-body" :contenteditable="!readonly" spellcheck="false" :style="{ left: doc.section.margins.left * PX + 'px', right: doc.section.margins.right * PX + 'px', top: doc.section.margins.top * PX + 'px', height: (i ? contentH : firstPageH) + 'px' }" @beforeinput="beforeEdit" @compositionend="onInput" @input="onInput" v-html="pageHtml(pg)"></div>
                  </div>
                </div>
                <div v-else class="flow" :style="{ transform: `scale(${zoom / 100})`, transformOrigin: 'top center' }">
                  <div class="flow-body" :contenteditable="!readonly" spellcheck="false" :style="{ width: contentW + 'px' }" @beforeinput="beforeEdit" @compositionend="onInput" @input="onInput" v-html="pageHtml(doc.blocks)"></div>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
      <VoStatusBar :cells="statusCells" />
    </div>

    <div ref="measure" class="measure" aria-hidden="true"></div>
    <div ref="footerProbe" class="measure page-margin" aria-hidden="true"></div>

    <VoDialog v-if="colorDraft !== null" :anchor="colorAnchor" :title="t('Font Color')" :width="240" @close="closeFontColor()">
      <div class="font-colors">
        <button v-for="color in fontColors" :key="color" :style="{ backgroundColor: color }"
          :title="color" :aria-label="color" @click="closeFontColor(color)"></button>
      </div>
      <label class="custom-color"><input type="color" v-model="colorDraft" :aria-label="t('Font Color')">{{ colorDraft.toUpperCase() }}</label>
      <template #foot>
        <button class="btn primary" @click="closeFontColor(colorDraft)">{{ t('OK') }}</button>
        <button class="btn" @click="closeFontColor()">{{ t('Cancel') }}</button>
      </template>
    </VoDialog>
    <VoDialog v-if="commentDraft" :title="commentDraft.selection ? t('Selection Comment') : t('Paragraph Comment')" :width="420" @close="commentDraft = null">
      <p style="overflow-wrap:anywhere">{{ commentDraft.preview }}</p>
      <label>{{ t('Author') }} <input v-model="commentAuthor" maxlength="255" /></label>
      <textarea v-model="commentDraft.text" :aria-label="t('Comment')" rows="4" class="margin-text" />
      <template #foot>
        <button class="btn primary" :disabled="!commentDraft.text.trim() || !commentAuthor.trim()" @click="addComment">{{ t('OK') }}</button>
        <button class="btn" @click="commentDraft = null">{{ t('Cancel') }}</button>
      </template>
    </VoDialog>
    <VoDialog v-if="reviewOpen" :title="t('Comments and Changes')" :width="460" @close="reviewOpen = false">
      <div style="max-height:55vh;overflow:auto;overflow-wrap:anywhere">
        <p v-if="!doc.comments?.length && !changes.length">{{ t('No comments or text changes.') }}</p>
        <article v-for="c in doc.comments" :key="c.id"><strong>[{{ c.id }}] {{ c.author }}</strong> {{ c.date }}<p style="white-space:pre-wrap">{{ c.text }}</p></article>
        <article v-for="({change},i) in changes" :key="i">
          <strong>{{ change.author }}</strong> {{ change.date }}
          <p>{{ change.kind === 'ins' ? t('Inserted') : t('Deleted') }}: {{ change.text }}</p>
          <template v-if="!readonly && change.replacement">
            <button class="btn" @click="decide(i,true)">{{ t('Accept') }}</button>
            <button class="btn" @click="decide(i,false)">{{ t('Reject') }}</button>
          </template>
        </article>
      </div>
      <template #foot>
        <template v-if="!readonly && changes.some(item => item.change.replacement)">
          <button class="btn" @click="decideAll(true)">{{ t('Accept All Editable Changes') }}</button>
          <button class="btn" @click="decideAll(false)">{{ t('Reject All Editable Changes') }}</button>
        </template>
        <button class="btn primary" @click="reviewOpen = false">{{ t('Close') }}</button>
      </template>
    </VoDialog>
    <VoDialog v-if="dlg === 'margins'" :title="t('Header and Footer')" :width="440" @close="dlg = ''">
      <label>{{ t('Header') }}<textarea class="margin-text" rows="2" v-model="header" :readonly="readonly || doc.section.headerLocked" /></label>
      <label>{{ t('Footer') }}<textarea class="margin-text" rows="2" v-model="footer" :readonly="readonly || doc.section.footerLocked" /></label>
      <p v-if="doc.section.headerLocked || doc.section.footerLocked">{{ t('Complex headers and footers are read-only.') }}</p>
      <template #foot>
        <button v-if="!readonly" class="btn primary" @click="applyMargins">{{ t('OK') }}</button>
        <button class="btn" @click="dlg = ''">{{ t('Cancel') }}</button>
      </template>
    </VoDialog>

    <VoDialog v-if="dlg === 'find'" :title="t('Find and Replace')" :width="420" @close="dlg = ''">
      <div class="field wide"><label>{{ t('Find what') }}</label><input v-model="findText" type="text" style="flex:1" @keydown.enter="findNext"></div>
      <div class="field wide"><label>{{ t('Replace with') }}</label><input v-model="replaceText" type="text" style="flex:1"></div>
      <template #foot>
        <button class="btn" @click="findNext">{{ t('Find Next') }}</button>
        <button class="btn" @click="replaceOne">{{ t('Replace') }}</button>
        <button class="btn" @click="replaceAll">{{ t('Replace All') }}</button>
        <button class="btn" @click="dlg = ''">{{ t('Close') }}</button>
      </template>
    </VoDialog>

    <VoDialog v-if="dlg === 'table'" :title="t('Insert Table')" :width="300" @close="dlg = ''">
      <div class="field"><label>{{ t('Columns') }}</label><input v-model.number="tblCols" type="number" min="1" max="12" style="width:70px"></div>
      <div class="field"><label>{{ t('Rows') }}</label><input v-model.number="tblRows" type="number" min="1" max="40" style="width:70px"></div>
      <template #foot>
        <button class="btn primary" @click="doInsertTable">{{ t('Insert') }}</button>
        <button class="btn" @click="dlg = ''">{{ t('Cancel') }}</button>
      </template>
    </VoDialog>

    <VoDialog v-if="dlg === 'link'" :title="t('Insert Hyperlink')" :width="420" @close="dlg = ''">
      <div class="field wide"><label>{{ t('Address') }}</label><input v-model="linkUrl" type="text" style="flex:1"></div>
      <div class="field wide"><label>{{ t('Text (optional)') }}</label><input v-model="linkText" type="text" style="flex:1"></div>
      <template #foot>
        <button class="btn primary" @click="doInsertLink">{{ t('Insert') }}</button>
        <button class="btn" @click="dlg = ''">{{ t('Cancel') }}</button>
      </template>
    </VoDialog>

    <VoDialog v-if="dlg === 'symbol'" :title="t('Symbol')" :width="460" @close="dlg = ''">
      <div class="sym-grid">
        <button v-for="s in symbols" :key="s" @click="insertText(s); dlg = ''">{{ s }}</button>
      </div>
      <template #foot><button class="btn" @click="dlg = ''">{{ t('Close') }}</button></template>
    </VoDialog>

    <VoDialog v-if="dlg === 'about'" :title="t('About VWord')" :width="360" @close="dlg = ''">
      <div class="about">
        <div class="about-head"><span class="about-name">VWord</span></div>
        <p>{{ t('A Vue 3 word processor that opens and saves Word documents.') }}</p>
        <p class="about-marks">{{ t('Part of the VibeOffice Vue component suite.') }}</p>
      </div>
      <template #foot><button class="btn primary" @click="dlg = ''">{{ t('OK') }}</button></template>
    </VoDialog>

    <VoOnlineDialog v-if="dlg === 'online-open'" mode="open" @close="dlg = ''" @submit="onOnlineSubmit" />
    <VoOnlineDialog v-if="dlg === 'online-save'" mode="save" :file-name="fileName + '.docx'" @close="dlg = ''" @submit="onOnlineSubmit" />

    <VoBusy v-if="busy" :label="busy" />
    <VoToast v-if="toast" :message="toast" @done="toast = ''" />
  </div>
</template>

<style scoped>
.measure { position: absolute; left: -99999px; top: 0; visibility: hidden; }
/* Never inherit the host toolbar's line-height in the pagination probes. */
.measure, .pg-body, .page-margin { font-size: 16px; line-height: normal; }
.scroller { overflow: auto; height: 100%; background: var(--canvas); padding: 24px 0; }
.sizer { margin: 0 auto; }
.pages { display: flex; flex-direction: column; align-items: center; gap: 24px; }
.pg { background: #fff; box-shadow: 0 0 0 1px #c9c9c9, 2px 2px 8px rgba(0,0,0,.25); }
.pg-body { position: absolute; outline: none; }
.measure, .pg-body { overflow-wrap: break-word; }
.pg { position: relative; }
.page-margin { position: absolute; white-space: pre-wrap; min-height: 1em; overflow-wrap: anywhere; }
.font-colors { display: grid; grid-template-columns: repeat(6, 1fr); gap: 5px; }
.font-colors button { height: 24px; border: 1px solid var(--swatch-line); cursor: pointer; }
.font-colors button:is(:hover, :focus-visible) { outline: 2px solid var(--ink); outline-offset: 1px; }
.custom-color { display: flex; align-items: center; gap: 8px; margin-top: 12px; }
.margin-text { display: block; width: 100%; margin: 4px 0 12px; }
.measure :deep(.p), .pg-body :deep(.p) { position: relative; min-height: 1em; }
.pg-body :deep(.lm) { color: inherit; }
.flow { background: #fff; padding: 24px; box-shadow: 0 0 0 1px #c9c9c9; }
.flow-body { outline: none; }
.flow-body :deep(.p) { position: relative; min-height: 1em; }
.vo-app { outline: none; }
</style>
