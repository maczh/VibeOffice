import { resolveTarget, serializeXml, type Package, type El } from '@voffice/shared'
import type { Workbook, Report } from './model'

export interface SlicerSelection {
  part:string; pivot:string; cache:string; field:number; labels:string[]; selected:number[]; edited?:boolean
}
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const children = (e:El|undefined,name:string) => e?.children.filter(c => c.localName === name) ?? []
const items = (root:El,field:number) => children(children(children(root,'pivotFields')[0],'pivotField')[field],'items')[0]?.children.filter(i => i.hasAttribute('x')) ?? []
const yes = (v:string|null) => v === '1' || v === 'true'
function complete(nodes:El[],n:number) {
  const indexes = nodes.map(el => Number(el.getAttribute('x') ?? -1))
  return indexes.length === n && new Set(indexes).size === n && indexes.every(x => Number.isInteger(x) && x >= 0 && x < n)
}

/** Only bind one local row field to one tabular cache. Both stored selections
 * must agree by shared item index, independently of the display order. */
export function readSlicers(pkg:Package,wb:Workbook,entries:El[]) {
  const reports = wb.sheets.flatMap(s => s.reports ?? [])
  for (const rel of pkg.relsOf('xl/workbook.xml')) {
    if (rel.mode === 'External' || !rel.type.endsWith('/slicerCache')) continue
    const part = resolveTarget('xl/workbook.xml',rel.target)
    if (!pkg.has(part)) continue
    const root = pkg.xml(part), name = root.getAttribute('name')
    const views = reports.filter(r => r.kind === 'slicer' && r.source === name)
    if (!views.length || root.namespaceURI !== X14) continue
    const links = root.getElementsByTagNameNS(X14,'pivotTable'), tab = root.getElementsByTagNameNS(X14,'tabular')[0]
    if (links.length !== 1 || !tab) continue
    const sheet = wb.sheets[entries.findIndex(e => e.getAttribute('sheetId') === links[0].getAttribute('tabId'))]
    const pivot = sheet?.reports?.find(r => r.kind === 'pivot' && r.name === links[0].getAttribute('name'))
    if (!pivot?.cachePart || !pivot.part || pivot.refreshOnLoad == null) continue
    const cache = pkg.xml(pivot.cachePart), definition = pkg.xml(pivot.part)
    const field = pivot.fields?.indexOf(root.getAttribute('sourceName') ?? '') ?? -1
    const rows = children(definition,'rowFields')[0]?.children
    if (field < 0 || rows?.length !== 1 || rows[0].getAttribute('x') !== String(field) || children(definition,'filters').length) continue
    const cacheId = cache.getElementsByTagNameNS(X14,'pivotCacheDefinition')[0]?.getAttribute('pivotCacheId')
    if (!cacheId || cacheId !== tab.getAttribute('pivotCacheId')) continue
    const column = children(children(cache,'cacheFields')[0],'cacheField')[field]
    const shared = children(column,'sharedItems')[0]?.children ?? []
    if (!shared.length || shared.length > 500 || shared.some(c => c.localName !== 's' || !c.getAttribute('v')) || children(column,'fieldGroup').length) continue
    const list = children(tab,'items')[0]?.children ?? [], records = items(definition,field)
    if (!complete(list,shared.length) || !complete(records,shared.length) || list.some(i => i.localName !== 'i' || yes(i.getAttribute('nd')))) continue
    const selected = list.filter(i => yes(i.getAttribute('s'))).map(i => Number(i.getAttribute('x')))
    if (!selected.length || records.some(r => yes(r.getAttribute('h')) === selected.includes(Number(r.getAttribute('x'))))) continue
    for (const view of views) view.selection = {part,pivot:pivot.part,cache:pivot.cachePart,field,labels:shared.map(s => s.getAttribute('v')!),selected}
    // Adding shared labels requires matching new slicer items and pivot items.
    for (const r of reports) if (r.cachePart === pivot.cachePart) delete r.cacheLabels
  }
}

export function selectSlicer(wb:Workbook,view:Report,indexes:number[]) {
  const state = view.selection, reports = wb.sheets.flatMap(s => s.reports ?? [])
  if (!state || !reports.includes(view) || !indexes.length || indexes.some(i => !Number.isInteger(i) || i<0 || i>=state.labels.length)) return false
  const pivot = reports.find(r => r.part === state.pivot && r.cachePart === state.cache)
  if (!pivot) return false
  for (const r of reports) if (r.selection?.part === state.part) {
    r.selection = {...r.selection,selected:[...new Set(indexes)],edited:true}
  }
  pivot.refreshOnLoad = true
  return true
}

export function writeSlicers(pkg:Package,wb:Workbook) {
  const done = new Set<string>()
  for (const view of wb.sheets.flatMap(s => s.reports ?? [])) {
    const state = view.selection
    if (!state?.edited || done.has(state.part)) continue
    done.add(state.part)
    const root = pkg.xml(state.part), pivot = pkg.xml(state.pivot), cache = pkg.xml(state.cache)
    const list = root.getElementsByTagNameNS(X14,'tabular')[0]?.getElementsByTagNameNS(X14,'i') ?? []
    const records = items(pivot,state.field), selected = new Set(state.selected)
    if (root.getAttribute('name') !== view.source || !complete(list,state.labels.length) || !complete(records,state.labels.length) || !selected.size) throw new Error('Slicer source changed')
    for (const i of list) i.setAttribute('s',selected.has(Number(i.getAttribute('x'))) ? 1 : 0)
    for (const r of records) r.setAttribute('h',selected.has(Number(r.getAttribute('x'))) ? 0 : 1)
    cache.setAttribute('refreshOnLoad',1)
    pkg.setPart(state.part,serializeXml(root)); pkg.setPart(state.pivot,serializeXml(pivot)); pkg.setPart(state.cache,serializeXml(cache))
  }
}
