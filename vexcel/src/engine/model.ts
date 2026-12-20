/* VExcel workbook model. Cells keyed by A1 address; styles deduped into a table. */

export interface CellStyle {
  font?: { name?: string; size?: number; bold?: boolean; italic?: boolean; underline?: boolean; color?: string }
  fill?: string
  border?: { top?: string; right?: string; bottom?: string; left?: string }
  align?: { h?: 'left' | 'center' | 'right'; v?: 'top' | 'middle' | 'bottom'; wrap?: boolean }
  numFmt?: string
}

export interface Cell {
  /** computed value */
  v?: string | number | boolean | null
  /** formula text without '=' */
  f?: string
  /** cached type: n number, s string, b bool, e error */
  t?: 'n' | 's' | 'b' | 'e'
  s?: number
}

export interface Merge { r1: number; c1: number; r2: number; c2: number }

/** one range of a conditional-formatting sqref */
export interface CfRange { r1: number; c1: number; r2: number; c2: number }

export interface CfRule {
  /** cellIs, containsText, duplicateValues, top10, aboveAverage, expression, … */
  type: string
  operator?: string
  /** operand / expression formula texts, without '=' */
  formulas?: string[]
  /** the text of a containsText/beginsWith/endsWith/notContains rule */
  text?: string
  rank?: number
  percent?: boolean
  bottom?: boolean
  aboveAverage?: boolean
  equalAverage?: boolean
  stdDev?: number
  dxfId?: number
  priority: number
  stopIfTrue?: boolean
  ranges: CfRange[]
  /** verbatim cfRule XML for rule types we do not evaluate (colorScale, dataBar, iconSet, …) */
  raw?: string
  colorScale?: { cfvo: CfValue[]; colors: string[] }
  dataBar?: { cfvo: CfValue[]; color: string; showValue?: boolean; minLength?: number; maxLength?: number; gradient?: boolean }
  iconSet?: { set: string; cfvo: CfValue[]; reverse?: boolean; showValue?: boolean; percent?: boolean }
}

export interface CfValue { type: string; value?: string; gte?: boolean }

/** a differential style: parsed for rendering, raw kept for byte-faithful write-back */
export interface Dxf { style?: CellStyle; raw?: string }

/** one data-validation rule. showDrop is true when the list arrow is shown (the file stores the opposite). */
export interface DvRule {
  type: string
  operator?: string
  /** formula texts without '=', or a quoted list ("a,b,c") */
  f1?: string
  f2?: string
  allowBlank?: boolean
  showDrop?: boolean
  showInput?: boolean
  showError?: boolean
  errorStyle?: string
  promptTitle?: string
  prompt?: string
  errorTitle?: string
  error?: string
  ranges: CfRange[]
  /** an Excel 2010+ rule, written back into the x14 extension rather than dataValidations */
  x14?: boolean
}

export interface Report {
  selection?:import('./slicers').SlicerSelection
  part?:string
  viewIndex?:number
  captionEdited?:boolean
  operationEdited?:boolean
  kind:'pivot' | 'slicer' | 'timeline'
  name:string
  location?:string
  fields?:string[]
  source?:string
  sourceSheet?:string
  cachePart?:string
  cacheLabels?:string[]
  cacheSnapshot?:{labels:string[]; records:[number,number][]}
  external?:boolean
  refreshOnLoad?:boolean
  sourceEdited?:boolean
  summary?: { row:number; value:number; operation:string }
}

export interface Sheet {
  reports?:Report[]
  name: string
  sourcePart?: string
  cells: Map<string, Cell>
  merges: Merge[]
  colWidths: Map<number, number>
  rowHeights: Map<number, number>
  defaultColWidth: number
  defaultRowHeight: number
  frozen?: { rows: number; cols: number }
  cf: CfRule[]
  dv: DvRule[]
  comments: Map<string, Comment>
  sourceNotes?: ReadonlyMap<string, Comment>
  threads: Map<string, ThreadMessage[]>
  links: Hyperlink[]
  autoFilter?: AutoFilter
  /** Raw tableParts element; table definitions remain owned by the source package. */
  tablePartsRaw?: string
  /** Raw sheetProtection element retained for files whose protection is not edited here. */
  sheetProtectionRaw?: string
  headerFooterRaw?: string
  hiddenRows: Set<number>
  filteredRows: Set<number>
  hiddenCols: Set<number>
  sheetPrRaw?: string
  sheetViewRaw?: string
  zoom?: number
  showGrid?: boolean
  showHeaders?: boolean
  rowBreaksRaw?: string
  colBreaksRaw?: string
  sheetFormatRaw?: string
  extensionsRaw?: string
  legacyDrawingRaw?: string
  print: PrintSettings
  charts: Chart[]
}

export interface Chart {
  rangeEditable?: boolean
  rangeEdited?: boolean
  titleEdited?: boolean
  formulaEdits?: Record<string, string>
  part?: string
  type: 'bar' | 'line' | 'other'
  title?: string
  categories?: string
  series: ChartSeries[]
  anchor: { r: number; c: number; r2: number; c2: number }
}

export interface ChartSeries {
  nameRef?: string
  name?: string
  categories?: string
  values?: string
  color?: string
}

export interface PrintSettings {
  margins: { left: number; right: number; top: number; bottom: number; header: number; footer: number }
  orientation?: 'portrait' | 'landscape'
  paperSize?: number
  scale?: number
  fitToWidth?: number
  fitToHeight?: number
  horizontalCentered?: boolean
  verticalCentered?: boolean
  gridLines?: boolean
  headings?: boolean
}

export interface ThreadMessage {
  newPersonId?: string
  id: string
  parent?: string
  author: string
  text: string
  date: string
  resolved: boolean
  changed?: boolean
}

export function newThreadMessage(author:string, text:string):ThreadMessage | undefined {
  if (!author.trim() || author.trim().length > 255 || !text.trim() || text.length > 32767) return
  const guid = () => `{${crypto.randomUUID().toUpperCase()}}`
  return { id:guid(), newPersonId:guid(), author:author.trim(), text, date:new Date().toISOString(), resolved:false }
}

export function threadReply(thread: ThreadMessage[], author: string, text: string): ThreadMessage | undefined {
  const root = thread[0]
  if (!root?.id || root.parent || root.resolved) return
  const message = newThreadMessage(author,text)
  if (message) return {...message,parent:root.id}
}

export interface Comment {
  r: number
  c: number
  text: string
  author?: string
  visible?: boolean
}

export interface Hyperlink {
  ref: CfRange
  target?: string
  location?: string
  display?: string
  tooltip?: string
  relId?: string
}

export interface FilterColumn {
  col: number
  hiddenButton?: boolean
  values?: string[]
  blank?: boolean
  custom?: { and?: boolean; list: { op?: string; val: string }[] }
}

export interface AutoFilter {
  unsupported?: boolean
  sortRaw?: string
  source?: { xml: string; criteria: string }
  ref: CfRange
  cols: FilterColumn[]
}

/** a defined name. scope is the sheet index it belongs to; omitted means the whole workbook.
 *  ref is the formula text without '=', stored the way Excel stores it (relative refs are relative to A1). */
export interface DefinedName {
  name: string
  ref: string
  scope?: number
  hidden?: boolean
  comment?: string
}

export interface Workbook {
  externalSheets?: readonly { name: string; cells: ReadonlyMap<string, Cell> }[]
  sheets: Sheet[]
  sourceStyles?: readonly string[]
  styles: CellStyle[]
  dxfs: Dxf[]
  names: DefinedName[]
  active: number
}

export const colName = (c: number): string => {
  let s = ''
  c++
  while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26) }
  return s
}
export const colIndex = (s: string): number => {
  let n = 0
  for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n - 1
}
export const addr = (r: number, c: number): string => colName(c) + (r + 1)
export function parseAddr(a: string): { r: number; c: number } | null {
  const m = /^([A-Za-z]+)(\d+)$/.exec(a)
  if (!m) return null
  return { r: +m[2] - 1, c: colIndex(m[1]) }
}

export const newSheet = (name: string): Sheet => ({
  threads: new Map(),
  filteredRows: new Set(),
  name, cells: new Map(), merges: [], colWidths: new Map(), rowHeights: new Map(),
  defaultColWidth: 64, defaultRowHeight: 17, cf: [], dv: [], comments: new Map(),
  print: { margins: { left: 0.75, right: 0.75, top: 1, bottom: 1, header: 0.5, footer: 0.5 } }, charts: [], links: [], hiddenRows: new Set(), hiddenCols: new Set(),
})

export const newWorkbook = (): Workbook => ({ sheets: [newSheet('Sheet1')], styles: [{}], dxfs: [], names: [], active: 0 })

/** Change sheet qualifiers only, skipping text literals and external workbook qualifiers. */
function changeQualifiers(wb: Workbook, old: string, name?: string) {
  const replacement = name ? `'${name.replace(/'/g, "''")}'!` : '#REF!'
  const update = (formula: string) => formula.replace(/"(?:[^"]|"")*"|'(?:[^']|'')+'!|(?<![\p{L}\p{N}_.\]])[\p{L}\p{N}_.]+!/gu, token => {
    if (token.startsWith('"')) return token
    const qualifier = token.slice(0, -1).replace(/^'(.*)'$/, '$1').replace(/''/g, "'")
    return qualifier.toLowerCase() === old.toLowerCase() ? replacement : token
  })
  for (const def of wb.names) def.ref = update(def.ref)
  for (const sheet of wb.sheets) {
    for (const [key, cell] of sheet.cells) if (cell.f) sheet.cells.set(key, { ...cell, f: update(cell.f) })
    for (const rule of sheet.cf) if (rule.formulas) rule.formulas = rule.formulas.map(update)
    for (const rule of sheet.dv) {
      if (rule.f1) rule.f1 = update(rule.f1)
      if (rule.f2) rule.f2 = update(rule.f2)
    }
    for (const link of sheet.links) if (!link.target && link.location) link.location = update(link.location)
    for (const chart of sheet.charts) {
      const edits = { ...chart.formulaEdits }
      for (const series of chart.series) for (const key of ['nameRef', 'categories', 'values'] as const) {
        const original = series[key]
        if (!original) continue
        const next = update(original)
        if (next !== original) edits[original] = series[key] = next
      }
      if (chart.part && Object.keys(edits).length) {
        for (const key of Object.keys(chart.formulaEdits ?? {})) edits[key] = update(chart.formulaEdits![key])
        chart.formulaEdits = edits
      }
    }
  }
}

export function renameWorksheet(wb: Workbook, index: number, name: string): boolean {
  if (!wb.sheets[index] || !name.trim() || name.length > 31 || /[\\/?*\[\]:]|^'|'$/.test(name) ||
    wb.sheets.some((s, i) => i !== index && s.name.toLowerCase() === name.toLowerCase())) return false
  changeQualifiers(wb, wb.sheets[index].name, name)
  for (const sheet of wb.sheets) for (const report of sheet.reports ?? []) {
    if (!report.external && report.sourceSheet?.toLowerCase() === wb.sheets[index].name.toLowerCase()) report.sourceSheet = name
  }
  wb.sheets[index].name = name
  return true
}

export function removeWorksheet(wb: Workbook, index: number): void {
  if (!wb.sheets[index] || wb.sheets.length < 2) return
  const [removed] = wb.sheets.splice(index, 1)
  wb.names = wb.names.filter(n => n.scope !== index)
  for (const def of wb.names) if (def.scope != null && def.scope > index) def.scope--
  changeQualifiers(wb, removed.name)
  wb.active = Math.min(wb.active > index ? wb.active - 1 : wb.active, wb.sheets.length - 1)
}

export function styleIndex(wb: Workbook, s: CellStyle): number {
  const key = JSON.stringify(s)
  const i = wb.styles.findIndex((x) => JSON.stringify(x) === key)
  if (i >= 0) return i
  wb.styles.push(s)
  return wb.styles.length - 1
}

export function getCell(sheet: Sheet, r: number, c: number): Cell | undefined {
  return sheet.cells.get(addr(r, c))
}
export function setCell(sheet: Sheet, r: number, c: number, cell: Cell | undefined): void {
  const a = addr(r, c)
  if (!cell || (cell.v == null && !cell.f && cell.s == null)) sheet.cells.delete(a)
  else sheet.cells.set(a, cell)
}

/** display text of a cell (formula results already computed) */
export function cellText(cell: Cell | undefined, wb: Workbook, fmt: (v: Cell['v'], f?: string) => string): string {
  if (!cell) return ''
  if (cell.t === 'e') return String(cell.v)
  const style = cell.s != null ? wb.styles[cell.s] : undefined
  return fmt(cell.v, style?.numFmt)
}

export const cloneWorkbook = (wb: Workbook): Workbook => ({
  externalSheets: wb.externalSheets,
  sourceStyles: wb.sourceStyles,
  sheets: wb.sheets.map((s) => ({
    ...s,
    reports:s.reports?.map(report => ({ ...report })),
    cells: new Map([...s.cells].map(([key, cell]) => [key, cell.f ? { ...cell } : cell])),
    merges: s.merges.map((m) => ({ ...m })),
    colWidths: new Map(s.colWidths),
    rowHeights: new Map(s.rowHeights),
    cf: s.cf.map((r) => ({ ...r, formulas: r.formulas ? [...r.formulas] : undefined, ranges: r.ranges.map((g) => ({ ...g })) })),
    dv: s.dv.map((d) => ({ ...d, ranges: d.ranges.map((g) => ({ ...g })) })),
    comments: new Map([...s.comments].map(([k, c]) => [k, { ...c }])),
    threads: new Map([...s.threads].map(([k, items]) => [k, items.map(m => ({ ...m }))])),
    links: s.links.map((l) => ({ ...l, ref: { ...l.ref } })),
    autoFilter: s.autoFilter ? { ...s.autoFilter, ref: { ...s.autoFilter.ref }, cols: s.autoFilter.cols.map((c) => ({ ...c, values: c.values ? [...c.values] : undefined, custom: c.custom ? { ...c.custom, list: c.custom.list.map((x) => ({ ...x })) } : undefined })) } : undefined,
    hiddenRows: new Set(s.hiddenRows),
    filteredRows: new Set(s.filteredRows),
    hiddenCols: new Set(s.hiddenCols),
    frozen: s.frozen && { ...s.frozen },
    print: { ...s.print, margins: { ...s.print.margins } },
    charts: s.charts.map((c) => ({ ...c, anchor: { ...c.anchor }, series: c.series.map((x) => ({ ...x })) })),
  })),
  styles: wb.styles.map((s) => ({ ...s })),
  dxfs: wb.dxfs.map((d) => ({ ...d })),
  names: wb.names.map((n) => ({ ...n })),
  active: wb.active,
})
