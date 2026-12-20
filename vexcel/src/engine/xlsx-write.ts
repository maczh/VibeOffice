/* workbook model → XLSX. Regenerates sheet parts, sharedStrings and styles; keeps every
 * other source part byte-for-byte. workbook.xml is kept unless the sheet set changed. */
import { Package, NS, formats, newPackage, type FormatInfo } from '@voffice/shared'
import { esc, escText, parseXml, serializeXml, resolveTarget } from '@voffice/shared'
import { type Workbook, type Sheet, type Cell, type CfRule, type CfValue, type DvRule, type DefinedName, type Hyperlink, type AutoFilter, addr, colName, parseAddr } from './model'
import { sqrefOf } from './condfmt'
import { writeCharts } from './charts'
import { writeSlicers } from './slicers'

const S = NS.s
const R = NS.r
const ROOT = `xmlns="${S}" xmlns:r="${R}"`

function colWidthChars(px: number): number { return Math.max(0, Math.round(((px - 5) / 7) * 100) / 100) }

interface WriteCtx { wb: Workbook; strings: Map<string, number>; strList: string[] }

function strIndex(ctx: WriteCtx, s: string): number {
  let i = ctx.strings.get(s)
  if (i == null) { i = ctx.strList.length; ctx.strList.push(s); ctx.strings.set(s, i) }
  return i
}

function cellXml(ctx: WriteCtx, r: number, c: number, cell: Cell): string {
  const ref = addr(r, c)
  const sAttr = cell.s ? ` s="${cell.s}"` : ''
  if (cell.f != null) {
    const type = cell.t === 's' ? 'str' : cell.t
    const attr = type && type !== 'n' ? ` t="${type}"` : ''
    const value = typeof cell.v === 'boolean' ? Number(cell.v) : cell.v
    const cache = value == null || (typeof value === 'number' && !Number.isFinite(value)) ? '' : `<v>${escText(String(value), true)}</v>`
    const formula = cell.f.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\p{L}\p{N}_.])(XLOOKUP|XMATCH)(?=\()/giu,
      (token,fn) => fn ? '_xlfn.'+fn.toUpperCase() : token)
    return `<c r="${ref}"${sAttr}${attr}><f>${escText(formula)}</f>${cache}</c>`
  }
  if (cell.t === 'e') return `<c r="${ref}"${sAttr} t="e"><v>${escText(String(cell.v))}</v></c>`
  if (cell.t === 'b') return `<c r="${ref}"${sAttr} t="b"><v>${cell.v ? 1 : 0}</v></c>`
  if (typeof cell.v === 'string') return `<c r="${ref}"${sAttr} t="s"><v>${strIndex(ctx, cell.v)}</v></c>`
  if (typeof cell.v === 'number') return `<c r="${ref}"${sAttr}><v>${cell.v}</v></c>`
  return sAttr ? `<c r="${ref}"${sAttr}/>` : ''
}

function hyperlinkRef(link: Hyperlink): string {
  const a = addr(link.ref.r1, link.ref.c1)
  const b = addr(link.ref.r2, link.ref.c2)
  return a === b ? a : `${a}:${b}`
}

function hyperlinksXml(sheet: Sheet): string {
  if (!sheet.links.length) return ''
  return `<hyperlinks>${sheet.links.map((link) => {
    let a = `ref="${esc(hyperlinkRef(link))}"`
    if (link.relId && link.target) a += ` r:id="${esc(link.relId)}"`
    if (link.location) a += ` location="${esc(link.location)}"`
    if (link.display) a += ` display="${esc(link.display)}"`
    if (link.tooltip) a += ` tooltip="${esc(link.tooltip)}"`
    return `<hyperlink ${a}/>`
  }).join('')}</hyperlinks>`
}

function autoFilterXml(filter?: AutoFilter): string {
  if (!filter) return ''
  if (filter.source?.criteria === JSON.stringify({ ref: filter.ref, cols: filter.cols })) return embedRaw(filter.source.xml)
  let out = `<autoFilter ref="${esc(addr(filter.ref.r1, filter.ref.c1))}:${esc(addr(filter.ref.r2, filter.ref.c2))}"`
  if (!filter.cols.length && !filter.sortRaw) return out + '/>'
  out += '>'
  for (const col of filter.cols) {
    out += `<filterColumn colId="${col.col}"${col.hiddenButton ? ' hiddenButton="1"' : ''}>`
    if (col.values || col.blank) out += `<filters${col.blank ? ' blank="1"' : ''}>${(col.values || []).map((v) => `<filter val="${esc(v)}"/>`).join('')}</filters>`
    if (col.custom) out += `<customFilters${col.custom.and ? ' and="1"' : ''}>${col.custom.list.map((x) => `<customFilter${x.op ? ` operator="${esc(x.op)}"` : ''} val="${esc(x.val)}"/>`).join('')}</customFilters>`
    out += '</filterColumn>'
  }
  return out + embedRaw(filter.sortRaw) + '</autoFilter>'
}

function sheetViewXml(sheet: Sheet): string {
  const views = parseXml(sheet.sheetViewRaw || `<sheetViews xmlns="${S}"><sheetView workbookViewId="0"/></sheetViews>`)
  const view = views.children.find(c => c.localName === 'sheetView')!
  if (sheet.zoom != null) view.setAttribute('zoomScale', sheet.zoom)
  for (const [key, value] of [['showGridLines', sheet.showGrid], ['showRowColHeaders', sheet.showHeaders]] as const) {
    if (value != null && (value === false || view.getAttribute(key) != null)) view.setAttribute(key, value ? 1 : 0)
  }
  const old = view.children.find(c => c.localName === 'pane')
  const frozen = old && ['frozen', 'frozenSplit'].includes(old.getAttribute('state') || '')
  const { rows, cols } = sheet.frozen ?? { rows: 0, cols: 0 }
  if (!rows && !cols) {
    if (frozen) old.remove()
  } else if (!frozen || Number(old.getAttribute('xSplit')) !== cols || Number(old.getAttribute('ySplit')) !== rows) {
    const active = rows ? (cols ? 'bottomRight' : 'bottomLeft') : 'topRight'
    const pane = parseXml(`<pane xmlns="${S}" xSplit="${cols}" ySplit="${rows}" topLeftCell="${addr(rows, cols)}" activePane="${active}" state="frozen"/>`)
    if (old) old.replaceWith(pane)
    else if (view.firstElementChild) view.firstElementChild.replaceWith(pane, view.firstElementChild.cloneNode(true))
    else view.appendChild(pane)
  }
  return embedRaw(serializeXml(views))
}

function sheetXml(ctx: WriteCtx, sheet: Sheet, drawingRid?: string): string {
  const rows = new Map<number, { r: number; c: number; cell: Cell }[]>()
  let minR = Infinity, minC = Infinity, maxR = 0, maxC = 0
  for (const [key, cell] of sheet.cells) {
    const rc = parseAddr(key)!
    minR = Math.min(minR, rc.r); minC = Math.min(minC, rc.c)
    maxR = Math.max(maxR, rc.r); maxC = Math.max(maxC, rc.c)
    const list = rows.get(rc.r) || []
    list.push({ r: rc.r, c: rc.c, cell })
    rows.set(rc.r, list)
  }
  for (const m of sheet.merges) {
    minR = Math.min(minR, m.r1); minC = Math.min(minC, m.c1)
    maxR = Math.max(maxR, m.r2); maxC = Math.max(maxC, m.c2)
  }
  const first = minR === Infinity ? 'A1' : addr(minR, minC), last = addr(maxR, maxC)
  const dim = first === last ? first : `${first}:${last}`
  for (const r of sheet.rowHeights.keys()) if (!rows.has(r)) rows.set(r, [])
  for (const r of sheet.hiddenRows) if (!rows.has(r)) rows.set(r, [])
  let cols = ''
  if (sheet.colWidths.size || sheet.hiddenCols.size) {
    const entries = [...new Set([...sheet.colWidths.keys(), ...sheet.hiddenCols])].sort((a, b) => a - b).map((c) => [c, sheet.colWidths.get(c) ?? sheet.defaultColWidth] as [number, number])
    cols = '<cols>' + entries.map(([c, w]) => `<col min="${c + 1}" max="${c + 1}" width="${colWidthChars(w)}" customWidth="1"${sheet.hiddenCols.has(c) ? ' hidden="1"' : ''}/>`).join('') + '</cols>'
  }
  const rowXml: string[] = []
  for (const [r, list] of [...rows.entries()].sort((a, b) => a[0] - b[0])) {
    list.sort((a, b) => a.c - b.c)
    const ht = sheet.rowHeights.get(r)
    const htAttr = `${ht != null ? ` ht="${ht}" customHeight="1"` : ''}${sheet.hiddenRows.has(r) ? ' hidden="1"' : ''}`
    rowXml.push(`<row r="${r + 1}"${htAttr}>` + list.map((x) => cellXml(ctx, x.r, x.c, x.cell)).join('') + '</row>')
  }
  let merges = ''
  if (sheet.merges.length) merges = `<mergeCells count="${sheet.merges.length}">` + sheet.merges.map((m) => `<mergeCell ref="${addr(m.r1, m.c1)}:${addr(m.r2, m.c2)}"/>`).join('') + '</mergeCells>'
  const cf = cfXml(sheet)
  const { classic, extensions } = dvXml(sheet)
  const print = printXml(sheet)
  const drawing = drawingRid ? `<drawing r:id="${esc(drawingRid)}"/>` : ''
  const hyperlinks = hyperlinksXml(sheet)
  const autoFilter = autoFilterXml(sheet.autoFilter)
  const format = embedRaw(sheet.sheetFormatRaw) || `<sheetFormatPr defaultRowHeight="${sheet.defaultRowHeight}" defaultColWidth="${colWidthChars(sheet.defaultColWidth)}"/>`
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<worksheet ${ROOT}>` +
    `${embedRaw(sheet.sheetPrRaw)}<dimension ref="${dim}"/>${sheetViewXml(sheet)}${format}${cols}<sheetData>${rowXml.join('')}</sheetData>` +
    `${embedRaw(sheet.sheetProtectionRaw)}${autoFilter}${merges}${cf}${classic}${hyperlinks}${print}${embedRaw(sheet.headerFooterRaw)}` +
    `${embedRaw(sheet.rowBreaksRaw)}${embedRaw(sheet.colBreaksRaw)}${drawing}${embedRaw(sheet.legacyDrawingRaw)}${embedRaw(sheet.tablePartsRaw)}${extensions}</worksheet>`
}

function printXml(sheet: Sheet): string {
  const p = sheet.print
  const m = p.margins
  let out = ''
  if (p.gridLines || p.headings || p.horizontalCentered || p.verticalCentered) {
    out += `<printOptions${p.horizontalCentered ? ' horizontalCentered="1"' : ''}${p.verticalCentered ? ' verticalCentered="1"' : ''}${p.headings ? ' headings="1"' : ''}${p.gridLines ? ' gridLines="1"' : ''}/>`
  }
  out += `<pageMargins left="${m.left}" right="${m.right}" top="${m.top}" bottom="${m.bottom}" header="${m.header}" footer="${m.footer}"/>`
  const a: string[] = []
  if (p.orientation) a.push(`orientation="${p.orientation}"`)
  if (p.paperSize != null) a.push(`paperSize="${p.paperSize}"`)
  if (p.scale != null) a.push(`scale="${p.scale}"`)
  if (p.fitToWidth != null) a.push(`fitToWidth="${p.fitToWidth}"`)
  if (p.fitToHeight != null) a.push(`fitToHeight="${p.fitToHeight}"`)
  if (a.length) out += `<pageSetup ${a.join(' ')}/>`
  return out
}

function cfRuleXml(rule: CfRule): string {
  if (rule.raw) return embedRaw(rule.raw)
  let a = `type="${rule.type}"`
  if (rule.dxfId != null) a += ` dxfId="${rule.dxfId}"`
  a += ` priority="${rule.priority}"`
  if (rule.operator) a += ` operator="${rule.operator}"`
  if (rule.text != null) a += ` text="${esc(rule.text)}"`
  if (rule.rank != null) a += ` rank="${rule.rank}"`
  if (rule.percent) a += ' percent="1"'
  if (rule.bottom) a += ' bottom="1"'
  if (rule.aboveAverage === false) a += ' aboveAverage="0"'
  if (rule.equalAverage) a += ' equalAverage="1"'
  if (rule.stdDev != null) a += ` stdDev="${rule.stdDev}"`
  if (rule.stopIfTrue) a += ' stopIfTrue="1"'
  const formulas = (rule.formulas || []).map((f) => `<formula>${escText(f)}</formula>`).join('')
  let body = formulas
  if (rule.colorScale) body += `<colorScale>${rule.colorScale.cfvo.map(cfValueXml).join('')}${rule.colorScale.colors.map((c) => `<color rgb="FF${c.replace('#', '').replace(/^FF/, '')}"/>`).join('')}</colorScale>`
  if (rule.dataBar) body += `<dataBar${rule.dataBar.showValue === false ? ' showValue="0"' : ''}${rule.dataBar.minLength != null ? ` minLength="${rule.dataBar.minLength}"` : ''}${rule.dataBar.maxLength != null ? ` maxLength="${rule.dataBar.maxLength}"` : ''}${rule.dataBar.gradient === false ? ' gradient="0"' : ''}>${rule.dataBar.cfvo.map(cfValueXml).join('')}<color rgb="FF${rule.dataBar.color.replace('#', '').replace(/^FF/, '')}"/></dataBar>`
  if (rule.iconSet) body += `<iconSet iconSet="${esc(rule.iconSet.set)}"${rule.iconSet.reverse ? ' reverse="1"' : ''}${rule.iconSet.showValue === false ? ' showValue="0"' : ''}${rule.iconSet.percent === false ? ' percent="0"' : ''}>${rule.iconSet.cfvo.map(cfValueXml).join('')}</iconSet>`
  return `<cfRule ${a}>${body}</cfRule>`
}

function cfValueXml(v: CfValue): string {
  return `<cfvo type="${esc(v.type)}"${v.value != null ? ` val="${esc(v.value)}"` : ''}${v.gte != null ? ` gte="${v.gte ? '1' : '0'}"` : ''}/>`
}

function cfXml(sheet: Sheet): string {
  if (!sheet.cf.length) return ''
  const groups = new Map<string, CfRule[]>()
  for (const rule of [...sheet.cf].sort((a, b) => a.priority - b.priority)) {
    const key = sqrefOf(rule.ranges)
    const list = groups.get(key) || []
    list.push(rule)
    groups.set(key, list)
  }
  let out = ''
  for (const [sqref, rules] of groups) out += `<conditionalFormatting sqref="${sqref}">${rules.map(cfRuleXml).join('')}</conditionalFormatting>`
  return out
}

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'

function dvAttrs(d: DvRule, withSqref: boolean): string {
  let a = ''
  if (d.type && d.type !== 'none') a += ` type="${d.type}"`
  if (d.errorStyle && d.errorStyle !== 'stop') a += ` errorStyle="${d.errorStyle}"`
  if (d.operator && d.operator !== 'between') a += ` operator="${d.operator}"`
  if (d.allowBlank) a += ' allowBlank="1"'
  if (d.showDrop === false) a += ' showDropDown="1"'
  if (d.showInput) a += ' showInputMessage="1"'
  if (d.showError) a += ' showErrorMessage="1"'
  if (d.errorTitle) a += ` errorTitle="${esc(d.errorTitle)}"`
  if (d.error) a += ` error="${esc(d.error)}"`
  if (d.promptTitle) a += ` promptTitle="${esc(d.promptTitle)}"`
  if (d.prompt) a += ` prompt="${esc(d.prompt)}"`
  if (withSqref) a += ` sqref="${sqrefOf(d.ranges)}"`
  return a
}

function dvXml(sheet: Sheet) {
  let ext = sheet.extensionsRaw || ''
  const classic = sheet.dv.filter((d) => !d.x14 && d.ranges.length)
  const x14 = sheet.dv.filter((d) => d.x14 && d.ranges.length)
  let out = ''
  if (classic.length) {
    out += `<dataValidations count="${classic.length}">` + classic.map((d) =>
      `<dataValidation${dvAttrs(d, true)}>` +
      (d.f1 != null ? `<formula1>${escText(d.f1)}</formula1>` : '') +
      (d.f2 != null ? `<formula2>${escText(d.f2)}</formula2>` : '') +
      '</dataValidation>').join('') + '</dataValidations>'
  }
  if (x14.length) {
    const body = x14.map((d) =>
      `<x14:dataValidation${dvAttrs(d, false)}>` +
      (d.f1 != null ? `<x14:formula1><xm:f>${escText(d.f1)}</xm:f></x14:formula1>` : '') +
      (d.f2 != null ? `<x14:formula2><xm:f>${escText(d.f2)}</xm:f></x14:formula2>` : '') +
      `<xm:sqref>${sqrefOf(d.ranges)}</xm:sqref></x14:dataValidation>`).join('')
    ext += `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}"><x14:dataValidations xmlns:xm="${XM}" count="${x14.length}">${body}</x14:dataValidations></ext>`
  }
  return { classic: out, extensions: ext ? `<extLst>${ext}</extLst>` : '' }
}

function sharedStringsXml(ctx: WriteCtx): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<sst ${ROOT} count="${ctx.strList.length}" uniqueCount="${ctx.strList.length}">` +
    ctx.strList.map((s) => `<si><t xml:space="preserve">${escText(s)}</t></si>`).join('') + '</sst>'
}

/** Keep source indices stable, including theme colours, protection, named styles and border weights.
 * The editor adds new styles at the end; only their dependent records need new indices. */
function writeStyles(pkg: Package, wb: Workbook): void {
  const part = 'xl/styles.xml'
  const baseline = wb.sourceStyles
  if (!baseline || !pkg.has(part)) { pkg.addPart(part, stylesXml(wb), ST_CT); return }
  const source = pkg.xml(part)
  const group = (key: string) => source.children.find(c => c.localName === key)
  const xfs = group('cellXfs')
  if (!xfs || xfs.children.length !== baseline.length) { pkg.addPart(part, stylesXml(wb), ST_CT); return }
  const edited = wb.styles.map((s, i) => ({ s, i })).filter(({ s, i }) => JSON.stringify(s) !== baseline[i])
  const dxfCount = group('dxfs')?.children.length ?? 0
  if (!edited.length && wb.dxfs.length === dxfCount) return
  const generated = parseXml(stylesXml({ ...wb, styles: edited.map(x => x.s), dxfs: wb.dxfs.slice(dxfCount) }))
  const order = ['numFmts','fonts','fills','borders','cellStyleXfs','cellXfs','cellStyles','dxfs','tableStyles','colors','extLst']
  const append = (key: string, item: typeof source) => {
    let list = group(key)
    if (!list) {
      list = parseXml(`<${key} xmlns="${S}"/>`)
      const after = source.children.find(c => order.indexOf(c.localName) > order.indexOf(key))
      if (after) after.replaceWith(list, after.cloneNode(true))
      else source.appendChild(list)
    }
    const index = list.children.length
    list.appendChild(item); list.setAttribute('count', index + 1)
    return index
  }
  const records = (key: string) => generated.children.find(c => c.localName === key)?.children ?? []
  const remap = new Map<string, number>()
  let nextFormat = Math.max(163, ...(group('numFmts')?.children.map(c => Number(c.getAttribute('numFmtId'))) ?? [])) + 1
  for (const fmt of [...records('numFmts')]) {
    remap.set('numFmtId:' + fmt.getAttribute('numFmtId'), nextFormat)
    fmt.setAttribute('numFmtId', nextFormat++); append('numFmts', fmt)
  }
  edited.forEach(({ i }, j) => {
    const xf = records('cellXfs')[j].cloneNode(true)
    for (const [attr, key] of [['fontId','fonts'],['fillId','fills'],['borderId','borders'],['numFmtId','numFmts']]) {
      const id = Number(xf.getAttribute(attr))
      if (!id) continue
      const token = attr + ':' + id
      if (!remap.has(token)) remap.set(token, append(key, records(key)[id].cloneNode(true)))
      xf.setAttribute(attr, remap.get(token)!)
    }
    const old = group('cellXfs')?.children[i]
    if (old) old.replaceWith(xf)
    else append('cellXfs', xf)
  })
  for (const dxf of [...records('dxfs')]) append('dxfs', dxf)
  pkg.setPart(part, serializeXml(source))
}

function stylesXml(wb: Workbook): string {
  const fonts: string[] = ['<font><sz val="11"/><name val="Calibri"/></font>']
  const fills: string[] = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>']
  const borders: string[] = ['<border><left/><right/><top/><bottom/><diagonal/></border>']
  const numFmts: string[] = []
  const numFmtIds = new Map<string, number>()
  const xfs: string[] = []
  const fontIds = new Map<string, number>()
  const fillIds = new Map<string, number>()
  const borderIds = new Map<string, number>()
  let nextNumFmt = 164
  for (const style of wb.styles) {
    let fontId = 0
    if (style.font) {
      const k = JSON.stringify(style.font)
      if (!fontIds.has(k)) {
        const f = style.font
        let inner = ''
        if (f.bold) inner += '<b/>'
        if (f.italic) inner += '<i/>'
        if (f.underline) inner += '<u/>'
        inner += `<sz val="${f.size || 11}"/>`
        if (f.color) inner += `<color rgb="FF${f.color.replace('#', '').toUpperCase()}"/>`
        inner += `<name val="${esc(f.name || 'Calibri')}"/>`
        fontIds.set(k, fonts.length); fonts.push(`<font>${inner}</font>`)
      }
      fontId = fontIds.get(k)!
    }
    let fillId = 0
    if (style.fill) {
      const k = style.fill
      if (!fillIds.has(k)) { fillIds.set(k, fills.length); fills.push(`<fill><patternFill patternType="solid"><fgColor rgb="FF${k.replace('#', '').toUpperCase()}"/><bgColor indexed="64"/></patternFill></fill>`) }
      fillId = fillIds.get(k)!
    }
    let borderId = 0
    if (style.border) {
      const k = JSON.stringify(style.border)
      if (!borderIds.has(k)) {
        const b = style.border
        let inner = ''
        for (const s of ['left', 'right', 'top', 'bottom'] as const) inner += b[s] ? `<${s} style="thin"><color rgb="FF${b[s]!.replace('#', '').toUpperCase()}"/></${s}>` : `<${s}/>`
        borderIds.set(k, borders.length); borders.push(`<border>${inner}<diagonal/></border>`)
      }
      borderId = borderIds.get(k)!
    }
    let numFmtId = 0
    if (style.numFmt && style.numFmt !== 'General') {
      if (!numFmtIds.has(style.numFmt)) { numFmtIds.set(style.numFmt, nextNumFmt); numFmts.push(`<numFmt numFmtId="${nextNumFmt}" formatCode="${esc(style.numFmt)}"/>`); nextNumFmt++ }
      numFmtId = numFmtIds.get(style.numFmt)!
    }
    let align = ''
    if (style.align) {
      const a = style.align
      const h = a.h ? ` horizontal="${a.h}"` : ''
      const v = a.v ? ` vertical="${a.v === 'middle' ? 'center' : a.v}"` : ''
      const w = a.wrap ? ' wrapText="1"' : ''
      align = `<alignment${h}${v}${w}/>`
    }
    xfs.push(`<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"${numFmtId ? ' applyNumberFormat="1"' : ''}${fontId ? ' applyFont="1"' : ''}${fillId ? ' applyFill="1"' : ''}${borderId ? ' applyBorder="1"' : ''}${align ? ' applyAlignment="1"' : ''}>${align}</xf>`)
  }
  const dxfs = wb.dxfs.map((d) => d.raw ? embedRaw(d.raw) : dxfXml(d.style || {})).join('')
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<styleSheet ${ROOT}>` +
    (numFmts.length ? `<numFmts count="${numFmts.length}">${numFmts.join('')}</numFmts>` : '') +
    `<fonts count="${fonts.length || 1}">${fonts.join('') || '<font><sz val="11"/><name val="Calibri"/></font>'}</fonts>` +
    `<fills count="${fills.length}">${fills.join('')}</fills>` +
    `<borders count="${borders.length}">${borders.join('')}</borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>` +
    `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
    (dxfs ? `<dxfs count="${wb.dxfs.length}">${dxfs}</dxfs>` : '') + '</styleSheet>'
}

/** a new differential style, written the way Excel writes one (solid fill colours bgColor) */
function dxfXml(s: import('./model').CellStyle): string {
  let out = '<dxf>'
  if (s.font) {
    const f = s.font
    let inner = ''
    if (f.bold) inner += '<b/>'
    if (f.italic) inner += '<i/>'
    if (f.underline) inner += '<u/>'
    if (f.size) inner += `<sz val="${f.size}"/>`
    if (f.color) inner += `<color rgb="FF${f.color.replace('#', '').toUpperCase()}"/>`
    if (f.name) inner += `<name val="${esc(f.name)}"/>`
    if (inner) out += `<font>${inner}</font>`
  }
  if (s.fill) out += `<fill><patternFill><bgColor rgb="FF${s.fill.replace('#', '').toUpperCase()}"/></patternFill></fill>`
  if (s.border) {
    let inner = ''
    for (const side of ['left', 'right', 'top', 'bottom'] as const) inner += s.border[side] ? `<${side} style="thin"><color rgb="FF${s.border[side]!.replace('#', '').toUpperCase()}"/></${side}>` : ''
    if (inner) out += `<border>${inner}</border>`
  }
  return out + '</dxf>'
}

const SS_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml'
const ST_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'
const SH_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
const CM_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml'

/* serializeXml carries in-scope namespace bindings onto a fragment's first tag; the parts we
 * regenerate declare the same bindings on their root, so drop exactly those to keep raw bytes */
function embedRaw(raw = ''): string {
  return raw.replace(/^<[^>]*>/, tag => tag.replace(` xmlns="${S}"`, '').replace(` xmlns:r="${R}"`, ''))
}

function updateComments(pkg: Package, part: string, sheet: Sheet) {
  const root = pkg.xml(part)
  const authors = root.children.find(el => el.localName === 'authors')
  const list = root.children.find(el => el.localName === 'commentList')
  if (!authors || !list) return
  const pending = new Map(sheet.comments)
  let changed = false
  for (const el of [...list.children]) {
    if (el.localName !== 'comment') continue
    const key = el.getAttribute('ref') || '', note = pending.get(key)
    const original = sheet.sourceNotes?.get(key)
    if (note && original && original.text === note.text && original.author === note.author) pending.delete(key)
    else { el.remove(); changed = true }
  }
  for (const [ref, note] of pending) {
    const name = note.author || ''
    let id = authors.children.findIndex(el => el.textContent === name)
    if (id < 0) {
      id = authors.children.length
      authors.appendChild(parseXml(`<author xmlns="${S}">${escText(name)}</author>`))
    }
    list.appendChild(parseXml(`<comment xmlns="${S}" ref="${esc(ref)}" authorId="${id}"><text><t xml:space="preserve">${escText(note.text, true)}</t></text></comment>`))
    changed = true
  }
  if (changed) pkg.setPart(part, serializeXml(root))
}

function commentsXml(sheet: Sheet): string {
  const list = [...sheet.comments.values()].filter((c) => c.text != null).sort((a, b) => a.r - b.r || a.c - b.c)
  const authors: string[] = []
  const authorId = (author: string): number => {
    const value = author || ''
    let i = authors.indexOf(value)
    if (i < 0) { i = authors.length; authors.push(value) }
    return i
  }
  const items = list.map((c) => `<comment ref="${addr(c.r, c.c)}" authorId="${authorId(c.author || '')}"><text><t>${escText(c.text, true)}</t></text></comment>`).join('')
  if (!authors.length) authors.push('')
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<comments xmlns="${S}"><authors>${authors.map((a) => `<author>${escText(a, true)}</author>`).join('')}</authors><commentList>${items}</commentList></comments>`
}

function nextCommentsPart(pkg: Package): string {
  let i = 1
  while (pkg.has(`xl/comments${i}.xml`)) i++
  return `xl/comments${i}.xml`
}

export interface XlsxWriteOpts { pkg?: Package; sheetParts?: string[]; format?: string }

export async function writeXlsx(wb: Workbook, opts: XlsxWriteOpts = {}): Promise<Blob> {
  const fmt: FormatInfo = formats[opts.format || 'xlsx'] || formats.xlsx
  const ctx: WriteCtx = { wb, strings: new Map(), strList: [] }
  const pkg = opts.pkg?.fork() || newPackage('xl/workbook.xml', '', fmt)
  const identified = wb.sheets.some(s => s.sourcePart)
  let nextPart = 1
  const parts = wb.sheets.map((s, i) => {
    const original = s.sourcePart || (!identified && opts.sheetParts?.length === wb.sheets.length ? opts.sheetParts[i] : undefined)
    if (opts.pkg && original && pkg.has(original)) return original
    while (pkg.has(`xl/worksheets/sheet${nextPart}.xml`)) nextPart++
    return `xl/worksheets/sheet${nextPart++}.xml`
  })
  const sheetXmls = wb.sheets.map((s, i) => {
    const rid = writeCharts(pkg, parts[i], wb, s)
    const type = NS.rel + '/hyperlink'
    const links = s.links.map(link => {
      if (!link.target) return link
      const rel = pkg.relsOf(parts[i]).find(r => r.type === type && r.target === link.target && r.mode === 'External')
      return { ...link, relId: rel?.id ?? pkg.addRel(parts[i], type, link.target, 'External') }
    })
    return sheetXml(ctx, { ...s, links, tablePartsRaw: opts.pkg ? s.tablePartsRaw : undefined, legacyDrawingRaw: opts.pkg ? s.legacyDrawingRaw : undefined }, rid)
  })
  sheetXmls.forEach((xml, i) => pkg.addPart(parts[i], xml, SH_CT))
  // Establish sheet IDs before adding optional workbook relationships (people).
  if (!opts.pkg) {
    const book = 'xl/workbook.xml'
    for (const part of parts) pkg.addRel(book,NS.rel+'/worksheet',part.slice(3))
    for (const kind of ['styles','sharedStrings']) pkg.addRel(book,NS.rel+'/'+kind,kind+'.xml')
  }
  wb.sheets.forEach((sheet, i) => {
    const owner = parts[i]
    const changes = new Map([...sheet.threads.values()].flat().filter(m => m.changed && m.id).map(m => [m.id, m.resolved]))
    const replies = [...sheet.threads].flatMap(([ref,items]) => items.filter(m => m.newPersonId).map(message => ({ref,message})))
    if (changes.size || replies.length) {
      const threadRel = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment'
      const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'
      let part = pkg.related(owner,threadRel)[0]
      if (!part && replies.some(r => !r.message.parent)) {
        let n = 1
        while (pkg.has(`xl/threadedComments/threadedComment${n}.xml`)) n++
        part = `xl/threadedComments/threadedComment${n}.xml`
        pkg.addPart(part,`<ThreadedComments xmlns="${ns}"/>`,'application/vnd.ms-excel.threadedcomments+xml')
        pkg.addRel(owner,threadRel,'../'+part.slice(3))
      }
      if (part && pkg.has(part)) {
        const root = pkg.xml(part)
        for (const el of root.children) {
          const resolved = changes.get(el.getAttribute('id') || '')
          if (resolved != null) el.setAttribute('done', resolved ? 1 : 0)
        }
        if (replies.length) {
          const rel = 'http://schemas.microsoft.com/office/2017/10/relationships/person'
          const book = 'xl/workbook.xml'
          let partName = pkg.related(book,rel)[0]
          if (!partName) {
            let i = 1
            while (pkg.has(`xl/persons/person${i}.xml`)) i++
            partName = `xl/persons/person${i}.xml`
            pkg.addRel(book,rel,partName.slice(3))
            pkg.addPart(partName,`<personList xmlns="${ns}"/>`,'application/vnd.ms-excel.person+xml')
          }
          const people = pkg.xml(partName)
          const append = (parent:typeof root, xml:string) => {
            const ext = parent.children.find(c => c.localName === 'extLst')
            if (ext) ext.replaceWith(parseXml(xml),ext.cloneNode(true)); else parent.appendChild(parseXml(xml))
          }
          const ids = new Set(root.children.map(el => el.getAttribute('id')))
          for (const {ref,message:m} of replies) {
            if (ids.has(m.id)) continue
            const person = people.children.find(p => p.getAttribute('providerId') === 'None' && p.getAttribute('displayName') === m.author)
            const id = person?.getAttribute('id') || m.newPersonId!
            if (!person) append(people,`<person xmlns="${ns}" displayName="${esc(m.author)}" id="${esc(id)}" userId="${esc(m.author)}" providerId="None"/>`)
            const link = m.parent ? ` parentId="${esc(m.parent)}"` : m.resolved ? ' done="1"' : ''
            append(root,`<threadedComment xmlns="${ns}" ref="${esc(ref)}" dT="${esc(m.date)}" personId="${esc(id)}" id="${esc(m.id)}"${link}><text>${escText(m.text,true)}</text></threadedComment>`)
            ids.add(m.id)
          }
          pkg.setPart(partName,serializeXml(people))
        }
        pkg.setPart(part, serializeXml(root))
      }
    }
    const existing = pkg.related(owner, NS.rel + '/comments')[0]
    if (existing && pkg.has(existing)) { updateComments(pkg, existing, sheet); return }
    if (!sheet.comments.size && !existing) return
    const target = existing || nextCommentsPart(pkg)
    pkg.addPart(target, commentsXml(sheet), CM_CT)
    if (!existing) {
      const relative = '../' + target.slice('xl/'.length)
      pkg.addRel(owner, NS.rel + '/comments', relative)
    }
  })
  pkg.addPart('xl/sharedStrings.xml', sharedStringsXml(ctx), SS_CT)
  writeStyles(pkg, wb)
  if (!opts.pkg) {
    const sheets = wb.sheets.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')
    pkg.setPart('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<workbook ${ROOT}><bookViews><workbookView activeTab="${wb.active}"/></bookViews><sheets>${sheets}</sheets>${definedNamesXml(wb)}<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`)
  } else if (opts.pkg) {
    const owner = 'xl/workbook.xml'
    for (const kind of ['sharedStrings', 'styles']) {
      if (!pkg.related(owner, NS.rel + '/' + kind).length) pkg.addRel(owner, NS.rel + '/' + kind, kind + '.xml')
    }
    const root = pkg.xml(owner).cloneNode(true)
    const sheets = root.children.find(c => c.localName === 'sheets')!
    const originals = new Map(sheets.children.map(el => {
      const id = el.getAttributeNS(R, 'id') || el.getAttribute('r:id') || ''
      const rel = pkg.rel(owner, id)
      return [rel ? resolveTarget(owner, rel.target) : '', { el, id }]
    }))
    const changedSheets = sheets.children.length !== parts.length || parts.some((part, i) =>
      originals.get(part)?.el !== sheets.children[i] || sheets.children[i]?.getAttribute('name') !== wb.sheets[i].name)
    if (changedSheets) {
      let nextId = Math.max(0, ...sheets.children.map(el => Number(el.getAttribute('sheetId')))) + 1
      for (const [part, { el, id }] of originals) {
        el.remove()
        if (part && !parts.includes(part)) { pkg.removeRel(owner, id); pkg.removePart(part) }
      }
      parts.forEach((part, i) => {
        let el = originals.get(part)?.el
        if (!el) {
          const id = pkg.addRel(owner, NS.rel + '/worksheet', part.slice(3))
          el = parseXml(`<sheet ${ROOT} sheetId="${nextId++}" r:id="${id}"/>`)
        }
        el.setAttribute('name', wb.sheets[i].name)
        sheets.appendChild(el)
      })
    }
    const old = root.children.find(c => c.localName === 'definedNames')
    const xml = definedNamesXml(wb)
    if (xml) {
      const next = parseXml(`<workbook xmlns="${S}">${xml}</workbook>`).children[0]
      // Retain attributes such as function, shortcutKey and customMenu on existing names.
      for (const item of next.children) {
        const previous = old?.children.find(c => c.getAttribute('name') === item.getAttribute('name') && c.getAttribute('localSheetId') === item.getAttribute('localSheetId'))
        for (const [key, value] of Object.entries(previous?.attrs ?? {})) {
          if (!['name', 'localSheetId', 'comment', 'hidden'].includes(key)) item.setAttribute(key, value)
        }
      }
      next.setAttribute('xmlns', S)
      if (old) old.replaceWith(next)
      else {
        const after = root.children.find(c => ['calcPr', 'oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'].includes(c.localName))
        if (after) after.replaceWith(next, after.cloneNode(true))
        else root.appendChild(next)
      }
    } else old?.remove()
    const view = root.children.find(c => c.localName === 'bookViews')?.children[0]
    const changedTab = view && Number(view.getAttribute('activeTab')) !== wb.active
    if (changedTab) view.setAttribute('activeTab', wb.active)
    if (changedSheets || changedTab || old || xml) pkg.setPart(owner, serializeXml(root))
  }
  writeSlicers(pkg,wb)
  const refreshed = new Set<string>()
  for (const sheet of wb.sheets) for (const report of sheet.reports ?? []) {
    if (report.captionEdited && report.kind !== 'pivot' && report.part && report.viewIndex != null) {
      const root = pkg.xml(report.part)
      const view = root.children.filter(c => c.localName === report.kind)[report.viewIndex]
      if (!view || view.getAttribute('cache') !== report.source) throw new Error('Report identity changed')
      view.setAttribute('caption',report.name)
      pkg.setPart(report.part,serializeXml(root))
    }
    if (report.operationEdited && report.part && report.summary) {
      const root = pkg.xml(report.part), field = root.getElementsByTagNameNS(S,'dataField')[0]
      if (!field || Number(field.getAttribute('fld')) !== report.summary.value) throw new Error('Pivot field changed')
      const captions:Record<string,string> = {sum:'Sum',count:'Count',countNums:'Count Numbers',average:'Average',min:'Min',max:'Max'}
      const name = report.fields?.[report.summary.value], old = field.getAttribute('name')
      if (name && old && Object.values(captions).some(label => old === label+' of '+name)) {
        field.setAttribute('name',captions[report.summary.operation]+' of '+name)
      }
      field.setAttribute('subtotal',report.summary.operation)
      pkg.setPart(report.part,serializeXml(root))
    }
    if (!report.cachePart || !report.sourceSheet || !pkg.has(report.cachePart) || refreshed.has(report.cachePart)) continue
    refreshed.add(report.cachePart)
    const root = pkg.xml(report.cachePart), src = root.getElementsByTagNameNS(S,'worksheetSource')[0]
    if (src && !src.getAttributeNS(R,'id') && (src.getAttribute('sheet') !== report.sourceSheet || report.sourceEdited)) {
      src.setAttribute('sheet',report.sourceSheet)
      if (report.sourceEdited && report.source) {
        src.setAttribute('ref',report.source)
        root.setAttribute('refreshOnLoad',1)
        if (report.cacheSnapshot) {
          const {labels,records} = report.cacheSnapshot
          const type = NS.rel+'/pivotCacheRecords'
          let part = pkg.related(report.cachePart,type)[0]
          if (!part) {
            let n = 1
            while (pkg.has(`xl/pivotCache/pivotCacheRecords${n}.xml`)) n++
            part = `xl/pivotCache/pivotCacheRecords${n}.xml`
            root.setAttribute('xmlns:r',R)
            root.setAttribute('r:id',pkg.addRel(report.cachePart,type,'/'+part))
          }
          const [keys,values] = root.getElementsByTagNameNS(S,'sharedItems')
          keys.replaceWith(parseXml(`<sharedItems xmlns="${S}" count="${labels.length}">${labels.map(v=>`<s v="${esc(v)}"/>`).join('')}</sharedItems>`))
          let min = Infinity, max = -Infinity, integer = true
          const rows = records.map(([i,v]) => {
            min = Math.min(min,v); max = Math.max(max,v); integer &&= Number.isInteger(v)
            return `<r><x v="${i}"/><n v="${v}"/></r>`
          })
          values.replaceWith(parseXml(`<sharedItems xmlns="${S}" containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="${integer?1:0}" minValue="${min}" maxValue="${max}"/>`))
          root.setAttribute('saveData',1); root.setAttribute('recordCount',records.length)
          pkg.addPart(part,`<pivotCacheRecords xmlns="${S}" count="${records.length}">${rows.join('')}</pivotCacheRecords>`,'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml')
        }
      }
      pkg.setPart(report.cachePart,serializeXml(root))
    }
  }
  return pkg.save(fmt.mime)
}

function definedNamesXml(wb: Workbook): string {
  const ok = wb.names.filter((n) => n.name && n.ref != null && n.ref !== '' && (n.scope == null || (n.scope >= 0 && n.scope < wb.sheets.length)))
  if (!ok.length) return ''
  return '<definedNames>' + ok.map(definedNameXml).join('') + '</definedNames>'
}

function definedNameXml(n: DefinedName): string {
  let a = ` name="${esc(n.name)}"`
  if (n.comment) a += ` comment="${esc(n.comment)}"`
  if (n.scope != null) a += ` localSheetId="${n.scope}"`
  if (n.hidden) a += ' hidden="1"'
  return `<definedName${a}>${escText(n.ref.replace(/^=/, ''), true)}</definedName>`
}
