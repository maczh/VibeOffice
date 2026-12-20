/* VWord document model: a JSON-serialisable tree of blocks (paragraphs and tables).
 * Runs carry character formatting; unmodelable content keeps its raw XML for lossless write-back. */

export interface RPr {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  font?: string
  /** point size */
  size?: number
  color?: string
  highlight?: string
  vertAlign?: 'superscript' | 'subscript'
}

export interface ImageRef {
  rId: string
  part: string
  url: string
  /** display size in px */
  w: number
  h: number
}

export interface Run {
  review?: { kind:'ins' | 'del'; author:string; date:string; text:string; replacement?:Run[]; localId?:number }
  display?: string
  text?: string
  br?: boolean
  tab?: boolean
  image?: ImageRef
  hyperlink?: { rId: string; url: string }
  rPr?: RPr
  /** verbatim XML for content we do not model (fields, drawings, …) */
  raw?: string
}

export interface PPr {
  markRaw?:string
  mark?:Run['review']
  sectionRaw?: string
  align?: 'left' | 'center' | 'right' | 'justify'
  style?: string
  numId?: number
  ilvl?: number
  /** left indent in px */
  indent?: number
  hanging?: number
  pageBreakBefore?: boolean
  spaceBefore?: number
  spaceAfter?: number
  line?: number
}

export interface Para {
  kind: 'p'
  id: string
  runs: Run[]
  pPr?: PPr
  raw?: string
}

export interface Cell {
  paras: Para[]
  gridSpan?: number
  vMerge?: 'restart' | 'continue'
  fill?: string
  width?: number
  raw?: string
}

export interface Table {
  kind: 'tbl'
  id: string
  rows: Cell[][]
  /** column widths in px */
  widths: number[]
  raw?: string
}

export type Block = Para | Table

export interface Section {
  header?: string
  footer?: string
  sourceHeader?: string
  sourceFooter?: string
  headerLocked?: boolean
  footerLocked?: boolean
  differentFirst?: boolean
  headerDistance?: number
  footerDistance?: number
  /** twips (1/1440 inch) */
  pageW: number
  pageH: number
  margins: { top: number; right: number; bottom: number; left: number }
}

export interface StyleDef { id: string; name: string; basedOn?: string; rPr?: RPr; pPr?: PPr }

export interface Doc {
  nextRevision?: number
  comments?: { id:string; author:string; date:string; text:string; added?:boolean }[]
  sourceBlocks?: string
  blocks: Block[]
  section: Section
  styles: StyleDef[]
  defaultFont: string
  defaultSize: number
  /** numId → level-0 number format (bullet/decimal/…), from numbering.xml */
  numbering?: Record<number, string>
  format: string
}

let seq = 0
export const uid = (p = 'b'): string => `${p}${++seq}_${Math.random().toString(36).slice(2, 7)}`

export const emptyPara = (pPr?: PPr): Para => ({ kind: 'p', id: uid('p'), runs: [], pPr })

export const defaultSection = (): Section => ({
  pageW: 12240, pageH: 15840,
  margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
})

export const newDoc = (): Doc => ({
  blocks: [emptyPara()],
  section: defaultSection(),
  styles: [
    { id: 'Normal', name: 'Normal' },
    { id: 'Heading1', name: 'Heading 1', rPr: { bold: true, size: 16 }, pPr: { spaceBefore: 12, spaceAfter: 6 } },
    { id: 'Heading2', name: 'Heading 2', rPr: { bold: true, size: 13 }, pPr: { spaceBefore: 10, spaceAfter: 4 } },
    { id: 'Heading3', name: 'Heading 3', rPr: { bold: true, size: 12 }, pPr: { spaceBefore: 8, spaceAfter: 4 } },
  ],
  defaultFont: 'Calibri',
  defaultSize: 11,
  format: 'docx',
})

export const isPara = (b: Block): b is Para => b.kind === 'p'
export const isTable = (b: Block): b is Table => b.kind === 'tbl'

/** plain text of a block (for word count / find) */
export function blockText(b: Block): string {
  if (isTable(b)) return b.rows.map((r) => r.map((c) => c.paras.map(paraText).join(' ')).join('\t')).join('\n')
  return paraText(b)
}
export function paraText(p: Para): string {
  return p.runs.map((r) => r.text ?? (r.review?.kind === 'ins' ? r.review.text : r.tab ? '\t' : r.br ? '\n' : '')).join('')
}

export interface TextSelection { start:number; end:number; endId?:string }

export function canAnchorSelection(p:Para,{start,end}:TextSelection) {
  const text = paraText(p)
  return !p.raw && p.pPr?.numId == null && p.runs.every(r => r.text != null && !r.raw && !r.review && !r.hyperlink && !r.image && !r.br && !r.tab) &&
    Number.isInteger(start) && Number.isInteger(end) && start >= 0 && end <= text.length && start < end &&
    !/[\uDC00-\uDFFF]/.test(text.charAt(start)+text.charAt(end))
}

export function commentRange(doc:Doc, first:Para, selection:TextSelection) {
  const a = doc.blocks.indexOf(first), b = selection.endId ? doc.blocks.findIndex(p => p.id === selection.endId) : a
  if (a < 0 || b < a) return
  const last = doc.blocks[b]
  if (!isPara(last)) return
  if (a === b) return canAnchorSelection(first,selection) ? last : undefined
  if (!canAnchorSelection(first,{start:selection.start,end:paraText(first).length}) || !canAnchorSelection(last,{start:0,end:selection.end})) return
  if (doc.blocks.slice(a+1,b).some(p => !isPara(p) || p.raw || p.runs.some(r => r.review || r.raw))) return
  return last
}

function insertMarkers(p:Para, at:number, markers:Run[]) {
  for (let i=0;i<p.runs.length;i++) {
    const run = p.runs[i], text = run.text!
    if (at > text.length) { at -= text.length; continue }
    const before = at ? [{...run,text:text.slice(0,at)}] : []
    const after = at < text.length ? [{...run,text:text.slice(at)}] : []
    p.runs.splice(i,1,...before,...markers,...after)
    return
  }
}

/** Whole paragraphs retain opaque runs; a selection may split plain formatted runs. */
export function commentParagraph(doc: Doc, paragraphId: string, author: string, text: string, selection?:TextSelection) {
  const p = doc.blocks.find(b => b.id === paragraphId)
  if (!p || !isPara(p) || p.raw || !paraText(p).trim() || !author.trim() || !text.trim()) return false
  const last = selection ? commentRange(doc,p,selection) : p
  if (!last) return false
  const comments = doc.comments ??= []
  const used = new Set(comments.map(c => Number(c.id)))
  let id = 0
  while (used.has(id)) id++
  comments.push({ id:String(id), author:author.trim(), text, date:new Date().toISOString(), added:true })
  const start = {raw:`<w:commentRangeStart w:id="${id}"/>`, display:''}
  const end = [{raw:`<w:commentRangeEnd w:id="${id}"/>`, display:''},
    {raw:`<w:r><w:commentReference w:id="${id}"/></w:r>`, display:`[${id}]`}]
  if (!selection) p.runs = [start,...p.runs,...end]
  else {
    insertMarkers(last,selection.end,end)
    insertMarkers(p,selection.start,[start])
  }
  return true
}

export function revisions(doc: Doc) {
  const paras = doc.blocks.flatMap(b => isPara(b) ? [b] : b.rows.flatMap(row => row.flatMap(cell => cell.paras)))
  return paras.flatMap(p => {
    const result = p.runs.flatMap((run,index) => run.review ? [{ p, index, change:run.review }] : [])
    if (p.pPr?.mark) result.push({p,index:-1,change:p.pPr.mark})
    return result
  })
}

function decideRevision(doc:Doc,item:ReturnType<typeof revisions>[number],accept:boolean) {
  if (!item?.change.replacement) return false
  const keep = (item.change.kind === 'ins') === accept
  if (item.index === -1) {
    const i = doc.blocks.indexOf(item.p), next = doc.blocks[i+1]
    if (i < 0 || !next || !isPara(next) || !item.p.pPr) return false
    if (!keep) {
      item.p.runs.push(...next.runs); item.p.pPr = next.pPr
      doc.blocks.splice(i+1,1)
    } else {
      delete item.p.pPr.mark; delete item.p.pPr.markRaw
    }
    return true
  }
  item.p.runs.splice(item.index,1,...(keep ? item.change.replacement : []))
  return true
}
export function resolveRevision(doc: Doc, index: number, accept: boolean) {
  return decideRevision(doc,revisions(doc)[index],accept)
}
export function resolveTextRevisions(doc:Doc, accept:boolean) {
  let count = 0
  for (const item of revisions(doc).reverse()) if (decideRevision(doc,item,accept)) count++
  return count
}
export function docText(d: Doc): string { return d.blocks.map(blockText).join('\n') }

export function wordCount(d: Doc): number {
  const t = docText(d).trim()
  return t ? t.split(/\s+/).length : 0
}

/** deep clone via JSON (model is plain data; image blob URLs survive as strings) */
export const cloneDoc = (d: Doc): Doc => JSON.parse(JSON.stringify(d))
