/* XLSX → workbook model. Reads workbook, shared strings, styles and each sheet;
 * keeps the source Package for write-back of untouched parts. */
import { Package, NS, serializeXml, resolveTarget } from '@voffice/shared'
import type { El } from '@voffice/shared'
import { type Workbook, type Sheet, type Cell, type CellStyle, type CfRule, type CfRange, type CfValue, type DvRule, type DefinedName, type Dxf, type Comment, type Chart, type ChartSeries, type Hyperlink, type AutoFilter, newSheet, colIndex, addr, parseAddr, styleIndex } from './model'
import { parseSqref } from './condfmt'
import { translateRefs } from './formula'
import { classifyFilteredRows } from './filter'
import { readSlicers } from './slicers'
import { unx } from '@voffice/shared'

const S = NS.s
const R = NS.r
const kids = (el: El, l: string): El[] => el.children.filter((c) => c.localName === l)
const kid = (el: El, l: string): El | undefined => el.children.find((c) => c.localName === l)
const at = (el: El | undefined, n: string): string | null => (el ? el.getAttribute(n) : null)

const BUILTIN_FMT: Record<number, string> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 5: '#,##0;[Red]-#,##0',
  9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'm/d/yy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM',
  20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yy h:mm', 37: '#,##0;(#,##0)', 38: '#,##0;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 44: '_("$"* #,##0.00_)', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@',
}

function siText(si: El): string {
  const decode = (text: string) => unx(text.replace(/\r\n?/g, '\n'))
  const t = kid(si, 't')
  if (t) return decode(t.textContent)
  return kids(si, 'r').map((r) => decode(kid(r, 't')?.textContent || '')).join('')
}

interface StyleTables { fonts: El[]; fills: El[]; borders: El[]; xfs: El[]; numFmts: Map<number, string>; dxfs: Dxf[] }

function readStyles(pkg: Package): StyleTables {
  const t: StyleTables = { fonts: [], fills: [], borders: [], xfs: [], numFmts: new Map(), dxfs: [] }
  if (!pkg.has('xl/styles.xml')) return t
  const root = pkg.xml('xl/styles.xml')
  const nf = kid(root, 'numFmts')
  if (nf) for (const n of kids(nf, 'numFmt')) t.numFmts.set(+(at(n, 'numFmtId') || 0), at(n, 'formatCode') || 'General')
  const fo = kid(root, 'fonts'); if (fo) t.fonts = kids(fo, 'font')
  const fi = kid(root, 'fills'); if (fi) t.fills = kids(fi, 'fill')
  const bo = kid(root, 'borders'); if (bo) t.borders = kids(bo, 'border')
  const xf = kid(root, 'cellXfs'); if (xf) t.xfs = kids(xf, 'xf')
  const dx = kid(root, 'dxfs'); if (dx) t.dxfs = kids(dx, 'dxf').map((d) => ({ style: dxfToStyle(d), raw: serializeXml(d) }))
  return t
}

/** a differential style: font/fill/border overrides only; a solid dxf fill colours bgColor */
function dxfToStyle(d: El): CellStyle {
  const s: CellStyle = {}
  const font = kid(d, 'font')
  if (font) {
    const f: NonNullable<CellStyle['font']> = {}
    const sz = kid(font, 'sz'); if (sz) f.size = +(at(sz, 'val') || 11)
    const nm = kid(font, 'name'); if (nm) f.name = at(nm, 'val') || undefined
    if (kid(font, 'b')) f.bold = true
    if (kid(font, 'i')) f.italic = true
    if (kid(font, 'u')) f.underline = true
    const col = colorOf(kid(font, 'color')); if (col) f.color = col
    if (Object.keys(f).length) s.font = f
  }
  const fill = kid(d, 'fill')
  if (fill) {
    const pf = kid(fill, 'patternFill')
    const bg = colorOf(kid(pf || fill, 'bgColor')) || colorOf(kid(pf || fill, 'fgColor'))
    if (bg && at(pf, 'patternType') !== 'none') s.fill = bg
  }
  const bd = kid(d, 'border')
  if (bd) {
    const b: NonNullable<CellStyle['border']> = {}
    for (const side of ['left', 'right', 'top', 'bottom'] as const) {
      const e = kid(bd, side)
      if (e && at(e, 'style')) b[side] = colorOf(kid(e, 'color')) || '#000000'
    }
    if (Object.keys(b).length) s.border = b
  }
  return s
}

function colorOf(el: El | undefined): string | undefined {
  if (!el) return undefined
  const rgb = at(el, 'rgb')
  if (rgb && rgb.length === 8) return ('#' + rgb.slice(2)).toLowerCase()
  if (rgb && rgb.length === 6) return ('#' + rgb).toLowerCase()
  return undefined
}

function xfToStyle(xf: El | undefined, t: StyleTables): CellStyle {
  const s: CellStyle = {}
  if (!xf) return s
  const font = t.fonts[+(at(xf, 'fontId') || 0)]
  if (font) {
    const f: NonNullable<CellStyle['font']> = {}
    const sz = kid(font, 'sz'); if (sz) f.size = +(at(sz, 'val') || 11)
    const nm = kid(font, 'name'); if (nm) f.name = at(nm, 'val') || undefined
    if (kid(font, 'b')) f.bold = true
    if (kid(font, 'i')) f.italic = true
    if (kid(font, 'u')) f.underline = true
    const col = colorOf(kid(font, 'color')); if (col) f.color = col
    if (Object.keys(f).length) s.font = f
  }
  const fill = t.fills[+(at(xf, 'fillId') || 0)]
  if (fill) {
    const pf = kid(fill, 'patternFill')
    const fg = colorOf(kid(pf || fill, 'fgColor'))
    if (fg && at(pf, 'patternType') !== 'none') s.fill = fg
  }
  const bd = t.borders[+(at(xf, 'borderId') || 0)]
  if (bd) {
    const b: NonNullable<CellStyle['border']> = {}
    for (const side of ['left', 'right', 'top', 'bottom'] as const) {
      const e = kid(bd, side)
      if (e && at(e, 'style')) b[side] = colorOf(kid(e, 'color')) || '#000000'
    }
    if (Object.keys(b).length) s.border = b
  }
  const al = kid(xf, 'alignment')
  if (al) {
    const a: NonNullable<CellStyle['align']> = {}
    const h = at(al, 'horizontal'); if (h) a.h = h === 'general' ? undefined : (h as 'left' | 'center' | 'right')
    const v = at(al, 'vertical'); if (v) a.v = v === 'center' ? 'middle' : (v as 'top' | 'bottom')
    if (at(al, 'wrapText') === '1') a.wrap = true
    if (Object.keys(a).length) s.align = a
  }
  const numId = +(at(xf, 'numFmtId') || 0)
  const fmt = t.numFmts.get(numId) || BUILTIN_FMT[numId]
  if (fmt && fmt !== 'General') s.numFmt = fmt
  return s
}

export interface XlsxReadResult { wb: Workbook; pkg: Package; sheetParts: string[] }

// Only the cached cells in the package are available. Never follow externalLinkPath.
function externalSheets(pkg: Package, refs: El) {
  const result: { name: string; cells: Map<string, Cell> }[] = []
  kids(refs, 'externalReference').forEach((ref, index) => {
    const rel = pkg.rel('xl/workbook.xml', ref.getAttributeNS(R, 'id') || '')
    if (!rel || rel.mode === 'External' || rel.type !== NS.rel + '/externalLink') return
    const part = resolveTarget('xl/workbook.xml', rel.target)
    if (!pkg.has(part)) return
    const book = kid(pkg.xml(part), 'externalBook')
    if (!book) return
    const names = kids(kid(book, 'sheetNames') || book, 'sheetName').map(s => at(s, 'val'))
    for (const data of kids(kid(book, 'sheetDataSet') || book, 'sheetData')) {
      const name = names[Number(at(data, 'sheetId'))]
      if (!name || enabled(at(data, 'refreshError'))) continue
      const cells = new Map<string, Cell>()
      for (const row of kids(data, 'row')) for (const cell of kids(row, 'cell')) {
        const key = at(cell, 'r'), value = kid(cell, 'v')?.textContent, type = at(cell, 't')
        if (!key || value == null) continue
        if (type === 'b') cells.set(key, { t: 'b', v: enabled(value) })
        else if (type === 'e') cells.set(key, { t: 'e', v: value })
        else if (type === 'str' || type === 's') cells.set(key, { t: 's', v: unx(value) })
        else if (value && Number.isFinite(+value)) cells.set(key, { t: 'n', v: +value })
      }
      result.push({ name: `[${index + 1}]${name}`, cells })
    }
  })
  return result
}

export async function readXlsx(bytes: Uint8Array | ArrayBuffer): Promise<XlsxReadResult> {
  const pkg = await Package.open(bytes)
  const wbRoot = pkg.xml('xl/workbook.xml')
  const wbRels = pkg.relsOf('xl/workbook.xml')
  const shared: string[] = []
  if (pkg.has('xl/sharedStrings.xml')) {
    const sr = pkg.xml('xl/sharedStrings.xml')
    for (const si of kids(sr, 'si')) shared.push(siText(si))
  }
  const st = readStyles(pkg)
  const wb: Workbook = { sheets: [], styles: [{}], dxfs: st.dxfs, names: [], active: 0 }
  const external = kid(wbRoot, 'externalReferences')
  if (external) wb.externalSheets = externalSheets(pkg, external)
  if (st.xfs.length) {
    wb.styles = st.xfs.map(xf => xfToStyle(xf, st))
    wb.sourceStyles = wb.styles.map(style => JSON.stringify(style))
  }
  const sheetParts: string[] = []
  const sheetsEl = kid(wbRoot, 'sheets')
  const entries = sheetsEl ? kids(sheetsEl, 'sheet') : []
  for (const sh of entries) {
    const name = at(sh, 'name') || 'Sheet'
    const rid = sh.getAttributeNS(R, 'id') || at(sh, 'r:id') || ''
    const rel = wbRels.find((r) => r.id === rid)
    const part = rel ? resolveTarget('xl/workbook.xml', rel.target) : ''
    sheetParts.push(part)
    const sheet = newSheet(name)
    sheet.sourcePart = part
    if (part && pkg.has(part)) readSheet(pkg, part, sheet, shared, st, wb)
    if (part) readComments(pkg, part, sheet)
    if (part) readThreads(pkg, part, sheet)
    if (part) readCharts(pkg, part, sheet)
    if (part) readReports(pkg,part,sheet)
    wb.sheets.push(sheet)
  }
  if (!wb.sheets.length) { wb.sheets.push(newSheet('Sheet1')); sheetParts.push('xl/worksheets/sheet1.xml') }
  const av = at(kid(wbRoot, 'bookViews') && kid(kid(wbRoot, 'bookViews')!, 'workbookView'), 'activeTab')
  if (av) wb.active = Math.min(+av, wb.sheets.length - 1)
  const defs = kid(wbRoot, 'definedNames')
  if (defs) for (const d of kids(defs, 'definedName')) {
    const name = at(d, 'name')
    const ref = d.textContent.trim()
    if (!name || ref === '') continue
    const o: DefinedName = { name, ref: ref.replace(/^=/, '') }
    const scope = at(d, 'localSheetId')
    if (scope != null && +scope >= 0 && +scope < wb.sheets.length) o.scope = +scope
    if (at(d, 'hidden') === '1') o.hidden = true
    const comment = at(d, 'comment')
    if (comment) o.comment = unx(comment)
    wb.names.push(o)
  }
  readSlicers(pkg,wb,entries)
  return { wb, pkg, sheetParts }
}

function descendants(el: El, name: string): El[] {
  const out: El[] = []
  const visit = (x: El) => { if (x.localName === name) out.push(x); x.children.forEach(visit) }
  visit(el)
  return out
}

function firstDesc(el: El, name: string): El | undefined { return descendants(el, name)[0] }

function readChartPart(pkg: Package, part: string, anchor: Chart['anchor']): Chart {
  const root = pkg.xml(part)
  const plot = firstDesc(root, 'plotArea') || root
  const bar = firstDesc(plot, 'barChart')
  const line = firstDesc(plot, 'lineChart')
  const type: Chart['type'] = bar ? 'bar' : line ? 'line' : 'other'
  const chart: Chart = { part, type, series: [], anchor }
  const title = kid(kid(root, 'chart') || root, 'title')
  if (title) chart.title = descendants(title, 't').map((x) => x.textContent).join('')
  const group = bar || line
  chart.rangeEditable = !!group && !firstDesc(root,'pivotSource') && plot.children.filter(c => c.localName.endsWith('Chart')).length === 1 &&
    kids(group,'ser').every(ser => ['tx','cat','val'].every(tag => {
      const field = kid(ser,tag)?.children[0]
      return field?.localName === (tag === 'val' ? 'numRef' : 'strRef') && !!kid(field,'f') && !firstDesc(field,'extLst')
    }))
  if (group) for (const ser of kids(group, 'ser')) {
    const s: ChartSeries = {}
    const name = firstDesc(ser, 'tx'); if (name) s.name = descendants(name, 'v').map((x) => x.textContent).join('')
    if (name) s.nameRef = firstDesc(name, 'f')?.textContent
    const cat = firstDesc(ser, 'cat'); if (cat) s.categories = firstDesc(cat, 'f')?.textContent || undefined
    const val = firstDesc(ser, 'val'); if (val) s.values = firstDesc(val, 'f')?.textContent || undefined
    const solid = firstDesc(ser, 'srgbClr'); if (solid) s.color = '#' + (at(solid, 'val') || '5B9BD5')
    chart.series.push(s)
  }
  return chart
}

function readCharts(pkg: Package, sheetPart: string, sheet: Sheet): void {
  const drawing = pkg.related(sheetPart, NS.rel + '/drawing')[0]
  if (!drawing || !pkg.has(drawing)) return
  const root = pkg.xml(drawing)
  const rels = pkg.relsOf(drawing)
  for (const anchor of root.children.filter((x) => x.localName === 'twoCellAnchor' || x.localName === 'oneCellAnchor')) {
    const from = kid(anchor, 'from'); const to = kid(anchor, 'to')
    const fromCol = from ? kid(from, 'col') : undefined; const fromRow = from ? kid(from, 'row') : undefined
    const c = +(at(fromCol, 'value') || fromCol?.textContent || 0)
    const r = +(at(fromRow, 'value') || fromRow?.textContent || 0)
    const c2 = to ? +(kid(to, 'col')?.textContent || c + 8) : c + 8
    const r2 = to ? +(kid(to, 'row')?.textContent || r + 15) : r + 15
    const chartEl = firstDesc(anchor, 'chart')
    const rid = chartEl?.getAttributeNS(R, 'id') || at(chartEl, 'r:id')
    const rel = rid ? rels.find((x) => x.id === rid && x.type === NS.rel + '/chart') : undefined
    if (!rel) continue
    const part = resolveTarget(drawing, rel.target)
    if (pkg.has(part)) sheet.charts.push(readChartPart(pkg, part, { r, c, r2, c2 }))
  }
}

function readReports(pkg: Package, owner: string, sheet: Sheet) {
  for (const rel of pkg.relsOf(owner)) {
    if (rel.mode === 'External' || !/\/(pivotTable|slicer|timeline)$/.test(rel.type)) continue
    const part = resolveTarget(owner,rel.target)
    if (!pkg.has(part)) continue
    const root = pkg.xml(part), reports = sheet.reports ??= []
    if (rel.type === NS.rel + '/pivotTable') {
      const cachePart = pkg.related(part,NS.rel + '/pivotCacheDefinition')[0]
      const cache = cachePart && pkg.has(cachePart) ? pkg.xml(cachePart) : undefined
      const source = cache && firstDesc(cache,'worksheetSource')
      const fields = cache ? kids(kid(cache,'cacheFields') ?? cache,'cacheField').map(f => at(f,'name') || '') : []
      const external = !!source?.getAttributeNS(R,'id')
      const local = cache && source && !external && at(source,'ref') && at(source,'sheet') && !at(source,'name') &&
        !['0','false'].includes(at(cache,'enableRefresh') || '') && at(kid(cache,'cacheSource'),'type') === 'worksheet'
      const rows = kid(root,'rowFields')?.children, data = kid(root,'dataFields')?.children
      const simple = local && rows?.length === 1 && data?.length === 1 && !kid(root,'colFields') && !kid(root,'pageFields') &&
        !kid(root,'filters') && !firstDesc(root,'autoSortScope') && !firstDesc(cache,'fieldGroup') &&
        !descendants(root,'item').some(item => ['1','true'].includes(at(item,'h') || '')) && !at(data[0],'showDataAs')
      const row = Number(at(rows?.[0],'x') ?? -1), value = Number(at(data?.[0],'fld') ?? -1)
      const operation = at(data?.[0],'subtotal') || 'sum'
      // Only rebuild flat text/number records. Keep indexes of existing items
      // stable because pivot fields and slicers can refer to them by position.
      const columns = kid(cache ?? root,'cacheFields')?.children ?? []
      const labels = kid(columns[0] ?? root,'sharedItems')?.children ?? []
      const records = cachePart && pkg.related(cachePart,NS.rel+'/pivotCacheRecords')[0]
      const rebuild = simple && row === 0 && value === 1 && columns.length === 2 &&
        columns.every(c => c.children.length === 1 && c.children[0].localName === 'sharedItems' && !at(c,'formula') && !Number(at(c,'numFmtId'))) &&
        labels.every(c => c.localName === 's' && !c.children.length && at(c,'v') != null) && !columns[1].children[0].children.length &&
        (records ? pkg.has(records) && pkg.xml(records).children.every(r => r.localName === 'r' && r.children.length === 2 && r.children[0].localName === 'x' && r.children[1].localName === 'n') : !cache.getAttributeNS(R,'id'))
      reports.push({ kind:'pivot', part, name:at(root,'name') || '', location:at(kid(root,'location'),'ref') || undefined,
        cacheLabels:rebuild ? labels.map(c => at(c,'v')!) : undefined,
        external, refreshOnLoad:local ? ['1','true'].includes(at(cache,'refreshOnLoad') || '') : undefined,
        summary:simple && fields[row] && fields[value] && ['sum','count','countNums','average','min','max'].includes(operation) ? {row,value,operation} : undefined,
        cachePart, fields, source:at(source,'ref') || at(source,'name') || undefined, sourceSheet:at(source,'sheet') || undefined })
    } else {
      const kind = rel.type.endsWith('/timeline') ? 'timeline' : 'slicer'
      for (const [viewIndex,view] of kids(root,kind).entries()) reports.push({kind,part,viewIndex,name:at(view,'caption') || at(view,'name') || '',source:at(view,'cache') || undefined})
    }
  }
}

function readThreads(pkg: Package, owner: string, sheet: Sheet) {
  const rel = 'http://schemas.microsoft.com/office/2017/10/relationships/'
  const part = pkg.related(owner, rel + 'threadedComment')[0]
  if (!part || !pkg.has(part)) return
  const people = pkg.related('xl/workbook.xml', rel + 'person')[0]
  const names = new Map<string, string>()
  if (people && pkg.has(people)) for (const p of kids(pkg.xml(people), 'person')) names.set(at(p, 'id') || '', at(p, 'displayName') || '')
  const messages = kids(pkg.xml(part), 'threadedComment')
  const byId = new Map(messages.map(m => [at(m, 'id'), m]))
  for (const message of messages) {
    let current: El | undefined = message
    const seen = new Set<El>()
    while (current && !at(current, 'ref') && !seen.has(current)) {
      seen.add(current)
      current = byId.get(at(current, 'parentId'))
    }
    const pos = parseAddr(at(current, 'ref') || '')
    if (!pos) continue
    const key = addr(pos.r, pos.c), list = sheet.threads.get(key) ?? []
    const item = { id: at(message, 'id') || '', parent: at(message, 'parentId') || undefined,
      author: names.get(at(message, 'personId') || '') || '', date: at(message, 'dT') || '',
      text: kid(message, 'text')?.textContent || '', resolved: enabled(at(message, 'done')) }
    if (item.parent) list.push(item); else list.unshift(item)
    sheet.threads.set(key, list)
  }
}

function readComments(pkg: Package, sheetPart: string, sheet: Sheet): void {
  const commentsPart = pkg.related(sheetPart, NS.rel + '/comments')[0]
  if (!commentsPart || !pkg.has(commentsPart)) return
  const root = pkg.xml(commentsPart)
  const authors = kids(kid(root, 'authors') || root, 'author').map((a) => unx(a.textContent))
  const list = kid(root, 'commentList')
  if (!list) return
  for (const el of kids(list, 'comment')) {
    const pos = parseAddr(at(el, 'ref') || '')
    if (!pos) continue
    const textRoot = kid(el, 'text') || el
    const text = siText(textRoot)
    const authorId = +(at(el, 'authorId') || 0)
    const comment: Comment = { r: pos.r, c: pos.c, text, author: authors[authorId] || '' }
    sheet.comments.set(addr(pos.r, pos.c), comment)
  }
  sheet.sourceNotes = new Map([...sheet.comments].map(([key, note]) => [key, { ...note }]))
}

function readHyperlinks(pkg: Package, part: string, sheet: Sheet): void {
  const root = pkg.xml(part)
  const list = kid(root, 'hyperlinks')
  if (!list) return
  const rels = pkg.relsOf(part)
  for (const h of kids(list, 'hyperlink')) {
    const ref = at(h, 'ref') || ''
    const [a, b] = ref.split(':')
    const ra = parseAddr(a); const rb = parseAddr(b || a)
    if (!ra || !rb) continue
    const link: Hyperlink = { ref: { r1: ra.r, c1: ra.c, r2: rb.r, c2: rb.c } }
    const rid = h.getAttributeNS(R, 'id') || at(h, 'r:id') || undefined
    const rel = rid ? rels.find((x) => x.id === rid && x.type === NS.rel + '/hyperlink') : undefined
    if (rel) { link.target = rel.target; link.relId = rid }
    const location = at(h, 'location'); if (location != null) link.location = location
    const display = at(h, 'display'); if (display != null) link.display = display
    const tooltip = at(h, 'tooltip'); if (tooltip != null) link.tooltip = tooltip
    sheet.links.push(link)
  }
}

function readAutoFilter(root: El, sheet: Sheet): void {
  const af = kid(root, 'autoFilter')
  if (!af) return
  const [a, b] = (at(af, 'ref') || '').split(':')
  const ra = parseAddr(a); const rb = parseAddr(b || a)
  if (!ra || !rb) return
  const filter: AutoFilter = { ref: { r1: ra.r, c1: ra.c, r2: rb.r, c2: rb.c }, cols: [] }
  for (const fc of kids(af, 'filterColumn')) {
    const col = +(at(fc, 'colId') || 0)
    const out = { col, hiddenButton: enabled(at(fc, 'hiddenButton')) || disabled(at(fc, 'showButton')) } as AutoFilter['cols'][number]
    const fs = kid(fc, 'filters')
    if (fs) { out.values = kids(fs, 'filter').map((f) => at(f, 'val') || ''); out.blank = enabled(at(fs, 'blank')) }
    const custom = kid(fc, 'customFilters')
    if (custom) out.custom = { and: enabled(at(custom, 'and')), list: kids(custom, 'customFilter').map((f) => ({ op: at(f, 'operator') || undefined, val: at(f, 'val') || '' })) }
    if (fc.children.some(c => c !== fs && c !== custom) || fs?.children.some(c => c.localName !== 'filter')) filter.unsupported = true
    filter.cols.push(out)
  }
  filter.source = { xml: serializeXml(af), criteria: JSON.stringify({ ref: filter.ref, cols: filter.cols }) }
  filter.sortRaw = serializeXml(kid(af, 'sortState') ?? null)
  sheet.autoFilter = filter
  classifyFilteredRows(sheet)
}

const enabled = (v: string | null) => v === '1' || v === 'true'
const disabled = (v: string | null) => v === '0' || v === 'false'

function readSheet(pkg: Package, part: string, sheet: Sheet, shared: string[], st: StyleTables, wb: Workbook): void {
  const root = pkg.xml(part)
  const sheetPr = kid(root, 'sheetPr')
  if (sheetPr) sheet.sheetPrRaw = serializeXml(sheetPr)
  const format = kid(root, 'sheetFormatPr')
  if (format) {
    sheet.sheetFormatRaw = serializeXml(format)
    const height = Number(at(format, 'defaultRowHeight')), width = Number(at(format, 'defaultColWidth'))
    if (height > 0) sheet.defaultRowHeight = height
    if (width > 0) sheet.defaultColWidth = Math.round(width * 7 + 5)
  }
  sheet.rowBreaksRaw = serializeXml(kid(root, 'rowBreaks') ?? null)
  sheet.colBreaksRaw = serializeXml(kid(root, 'colBreaks') ?? null)
  sheet.legacyDrawingRaw = serializeXml(kid(root, 'legacyDrawing') ?? null)
  const cols = kid(root, 'cols')
  if (cols) for (const c of kids(cols, 'col')) {
    const min = +(at(c, 'min') || 1), max = +(at(c, 'max') || min)
    const w = +(at(c, 'width') || 8.43)
    for (let i = Math.max(1, min); i <= max && i <= 16384; i++) {
      if (at(c, 'width') != null) sheet.colWidths.set(i - 1, Math.round(w * 7 + 5))
      if (enabled(at(c, 'hidden'))) sheet.hiddenCols.add(i - 1)
    }
  }
  const sd = kid(root, 'sheetData')
  const masters = new Map<string, { r: number; c: number; formula: string }>()
  const followers: { r: number; c: number; id: string; cell: Cell }[] = []
  if (sd) for (const row of kids(sd, 'row')) {
    const r = +(at(row, 'r') || 1) - 1
    const ht = at(row, 'ht')
    if (ht) sheet.rowHeights.set(r, +ht)
    if (enabled(at(row, 'hidden'))) sheet.hiddenRows.add(r)
    for (const c of kids(row, 'c')) {
      const ref = at(c, 'r') || ''
      const rc = parseAddr(ref)
      if (!rc) continue
      const t = at(c, 't') || 'n'
      const sIdx = at(c, 's')
      const vEl = kid(c, 'v')
      const fEl = kid(c, 'f')
      const cell: Cell = {}
      if (fEl) {
        cell.f = unx(fEl.textContent)
        const id = at(fEl, 'si')
        if (at(fEl, 't') === 'shared' && id != null) {
          if (cell.f) masters.set(id, { ...rc, formula: cell.f })
          else followers.push({ ...rc, id, cell })
        }
      }
      if (t === 's') { cell.v = shared[+(vEl?.textContent || 0)] ?? ''; cell.t = 's' }
      else if (t === 'inlineStr') { const is = kid(c, 'is'); cell.v = is ? siText(is) : ''; cell.t = 's' }
      else if (t === 'str') { cell.v = vEl?.textContent || ''; cell.t = 's' }
      else if (t === 'b') { cell.v = vEl?.textContent === '1'; cell.t = 'b' }
      else if (t === 'e') { cell.v = vEl?.textContent || '#VALUE!'; cell.t = 'e' }
      else { const raw = vEl?.textContent; cell.v = raw != null && raw !== '' ? +raw : null; cell.t = 'n' }
      if (sIdx != null && st.xfs[+sIdx]) cell.s = +sIdx
      if (cell.v != null || cell.f != null || cell.s != null) sheet.cells.set(addr(rc.r, rc.c), cell)
    }
  }
  for (const { r, c, id, cell } of followers) {
    const master = masters.get(id)
    if (master) cell.f = translateRefs(master.formula, r - master.r, c - master.c)
    else delete cell.f
  }
  const mc = kid(root, 'mergeCells')
  if (mc) for (const m of kids(mc, 'mergeCell')) {
    const [a, b] = (at(m, 'ref') || '').split(':')
    const ra = parseAddr(a); const rb = parseAddr(b || a)
    if (ra && rb) sheet.merges.push({ r1: ra.r, c1: ra.c, r2: rb.r, c2: rb.c })
  }
  const sv = kid(root, 'sheetViews')
  const view = sv && kid(sv, 'sheetView')
  if (view && sv) {
    sheet.sheetViewRaw = serializeXml(sv)
    const zoom = Number(at(view, 'zoomScale'))
    if (zoom >= 10 && zoom <= 400) sheet.zoom = zoom
    sheet.showGrid = !disabled(at(view, 'showGridLines'))
    sheet.showHeaders = !disabled(at(view, 'showRowColHeaders'))
  }
  const pane = view && kid(view, 'pane')
  if (pane && ['frozen', 'frozenSplit'].includes(at(pane, 'state') || '')) {
    const x = +(at(pane, 'xSplit') || 0), y = +(at(pane, 'ySplit') || 0)
    if (x || y) sheet.frozen = { rows: y, cols: x }
  }
  const po = kid(root, 'printOptions')
  if (po) {
    sheet.print.gridLines = at(po, 'gridLines') === '1'
    sheet.print.headings = at(po, 'headings') === '1'
    sheet.print.horizontalCentered = at(po, 'horizontalCentered') === '1'
    sheet.print.verticalCentered = at(po, 'verticalCentered') === '1'
  }
  const pm = kid(root, 'pageMargins')
  if (pm) sheet.print.margins = {
    left: +(at(pm, 'left') || 0.75), right: +(at(pm, 'right') || 0.75), top: +(at(pm, 'top') || 1),
    bottom: +(at(pm, 'bottom') || 1), header: +(at(pm, 'header') || 0.5), footer: +(at(pm, 'footer') || 0.5),
  }
  const ps = kid(root, 'pageSetup')
  if (ps) {
    const orientation = at(ps, 'orientation')
    if (orientation === 'portrait' || orientation === 'landscape') sheet.print.orientation = orientation
    const paperSize = at(ps, 'paperSize'); if (paperSize) sheet.print.paperSize = +paperSize
    const scale = at(ps, 'scale'); if (scale) sheet.print.scale = +scale
    const fitW = at(ps, 'fitToWidth'); if (fitW) sheet.print.fitToWidth = +fitW
    const fitH = at(ps, 'fitToHeight'); if (fitH) sheet.print.fitToHeight = +fitH
  }
  for (const cf of kids(root, 'conditionalFormatting')) {
    const ranges = parseSqref(at(cf, 'sqref') || '')
    if (!ranges.length) continue
    for (const cr of kids(cf, 'cfRule')) sheet.cf.push(readCfRule(cr, ranges))
  }
  const dvs = kid(root, 'dataValidations')
  if (dvs) for (const d of kids(dvs, 'dataValidation')) { const o = readDV(d); if (o) sheet.dv.push(o) }
  const ext = kid(root, 'extLst')
  if (ext) for (const e of kids(ext, 'ext')) {
    const validations = e.children.find(c => c.localName === 'dataValidations' && c.namespaceURI === 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main')
    if (!validations) { sheet.extensionsRaw = (sheet.extensionsRaw || '') + serializeXml(e); continue }
    for (const d of kids(validations, 'dataValidation')) { const o = readDV(d, true); if (o) sheet.dv.push(o) }
  }
  readAutoFilter(root, sheet)
  const tableParts = kid(root, 'tableParts')
  if (tableParts) sheet.tablePartsRaw = serializeXml(tableParts)
  const protection = kid(root, 'sheetProtection')
  if (protection) sheet.sheetProtectionRaw = serializeXml(protection)
  const headerFooter = kid(root, 'headerFooter')
  if (headerFooter) sheet.headerFooterRaw = serializeXml(headerFooter)
  readHyperlinks(pkg, part, sheet)
}

const CF_TYPES = new Set(['cellIs', 'containsText', 'notContains', 'beginsWith', 'endsWith', 'duplicateValues', 'uniqueValues', 'top10', 'aboveAverage', 'expression', 'containsBlanks', 'notContainsBlanks', 'containsErrors', 'noErrors'])

function readCfRule(cr: El, ranges: CfRange[]): CfRule {
  const type = at(cr, 'type') || ''
  if (!CF_TYPES.has(type) && !['colorScale', 'dataBar', 'iconSet'].includes(type)) {
    return { type, priority: +(at(cr, 'priority') || 1), ranges, raw: serializeXml(cr) }
  }
  const rule: CfRule = { type, priority: +(at(cr, 'priority') || 1), ranges }
  const op = at(cr, 'operator'); if (op) rule.operator = op
  const dxfId = at(cr, 'dxfId'); if (dxfId != null) rule.dxfId = +dxfId
  if (at(cr, 'stopIfTrue') === '1') rule.stopIfTrue = true
  const text = at(cr, 'text'); if (text != null) rule.text = text
  const rank = at(cr, 'rank'); if (rank != null) rule.rank = +rank
  if (at(cr, 'percent') === '1') rule.percent = true
  if (at(cr, 'bottom') === '1') rule.bottom = true
  if (at(cr, 'aboveAverage') === '0') rule.aboveAverage = false
  if (at(cr, 'equalAverage') === '1') rule.equalAverage = true
  const sd = at(cr, 'stdDev'); if (sd != null) rule.stdDev = +sd
  const formulas = kids(cr, 'formula').map((f) => f.textContent)
  if (formulas.length) rule.formulas = formulas
  const scale = kid(cr, 'colorScale')
  if (scale) rule.colorScale = { cfvo: kids(scale, 'cfvo').map(readCfValue), colors: kids(scale, 'color').map((x) => colorOf(x) || '#FFFFFF') }
  const bar = kid(cr, 'dataBar')
  if (bar) rule.dataBar = {
    cfvo: kids(bar, 'cfvo').map(readCfValue), color: colorOf(kid(bar, 'color')) || '#638EC6',
    showValue: at(bar, 'showValue') !== '0', minLength: +(at(bar, 'minLength') || 10), maxLength: +(at(bar, 'maxLength') || 90),
    gradient: at(bar, 'gradient') !== '0',
  }
  const icons = kid(cr, 'iconSet')
  if (icons) rule.iconSet = {
    set: at(icons, 'iconSet') || '3TrafficLights1', cfvo: kids(icons, 'cfvo').map(readCfValue),
    reverse: at(icons, 'reverse') === '1', showValue: at(icons, 'showValue') !== '0', percent: at(icons, 'percent') !== '0',
  }
  return rule
}

function readCfValue(el: El): CfValue {
  const out: CfValue = { type: at(el, 'type') || 'num' }
  const value = at(el, 'val')
  if (value != null) out.value = value
  if (at(el, 'gte') != null) out.gte = at(el, 'gte') !== '0'
  return out
}

function readDV(d: El, x14 = false): DvRule | null {
  const sq = x14 ? (kid(d, 'sqref')?.textContent || '') : (at(d, 'sqref') || '')
  const ranges = parseSqref(sq)
  if (!ranges.length) return null
  const rule: DvRule = { type: at(d, 'type') || 'none', ranges }
  const op = at(d, 'operator'); if (op) rule.operator = op
  if (at(d, 'allowBlank') === '1') rule.allowBlank = true
  // the file stores showDropDown="1" to mean the arrow is hidden
  if (at(d, 'showDropDown') === '1') rule.showDrop = false
  if (at(d, 'showInputMessage') === '1') rule.showInput = true
  if (at(d, 'showErrorMessage') === '1') rule.showError = true
  const style = at(d, 'errorStyle'); if (style) rule.errorStyle = style
  for (const k of ['promptTitle', 'prompt', 'errorTitle', 'error'] as const) {
    const v = at(d, k)
    if (v != null) rule[k] = unx(v)
  }
  const f1 = x14 ? formulaX14(d, 'formula1') : kid(d, 'formula1')?.textContent
  const f2 = x14 ? formulaX14(d, 'formula2') : kid(d, 'formula2')?.textContent
  if (f1 != null && f1 !== '') rule.f1 = f1
  if (f2 != null && f2 !== '') rule.f2 = f2
  if (x14) rule.x14 = true
  return rule
}

function formulaX14(d: El, name: string): string | undefined {
  const f = kid(d, name)
  if (!f) return undefined
  const inner = f.children.find((c) => c.localName === 'f' && (c.namespaceURI === 'http://schemas.microsoft.com/office/excel/2006/main' || c.prefix === 'xm'))
  return (inner || kid(f, 'f'))?.textContent.trim()
}
