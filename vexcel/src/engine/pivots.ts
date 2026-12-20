import { addr, parseAddr, type Report, type Workbook } from './model'

function sourceRange(wb:Workbook, report:Report, ref:string) {
  if (report.external || !report.cachePart || report.refreshOnLoad == null || !report.fields?.length) return
  const sheet = wb.sheets.find(s => s.name.toLowerCase() === report.sourceSheet?.toLowerCase())
  const match = /^([a-z]{1,3}[1-9]\d{0,6}):([a-z]{1,3}[1-9]\d{0,6})$/i.exec(ref.replace(/\$/g,''))
  if (!sheet || !match) return
  const a = parseAddr(match[1])!, b = parseAddr(match[2])!
  if (b.c >= 16384 || b.r >= 1048576 || b.r <= a.r || b.c-a.c+1 !== report.fields.length) return
  if (report.fields.some((name,i) => !name || sheet.cells.get(addr(a.r,a.c+i))?.v !== name)) return
  return {sheet,a,b}
}

/** Pivot views can share a cache across worksheets. Always update them together. */
export function changePivotSource(wb:Workbook, report:Report, ref:string, operation?:string, rebuild=false) {
  if (operation && (!report.summary || !report.part || !['sum','count','countNums','average','min','max'].includes(operation))) return false
  const range = sourceRange(wb,report,ref.trim())
  if (!range) return false
  const {a,b,sheet} = range
  const views = wb.sheets.flatMap(s => s.reports ?? []).filter(r => r.cachePart === report.cachePart)
  if (!views.length || views.some(r => r.external || r.refreshOnLoad == null)) return false
  for (const view of sheet.reports ?? []) {
    if (!view.location) continue
    const [start,end] = view.location.replace(/\$/g,'').split(':')
    const x = parseAddr(start), y = parseAddr(end ?? start)
    if (x && y && x.r <= b.r && y.r >= a.r && x.c <= b.c && y.c >= a.c) return false
  }
  let snapshot:Report['cacheSnapshot']
  if (rebuild) {
    if (!report.cacheLabels || views.some(v => !v.cacheLabels) || b.r-a.r > 100000) return false
    const labels = report.cacheLabels.slice(), indices = new Map(labels.map((v,i) => [v,i]))
    const records:[number,number][] = []
    for (let r=a.r+1;r<=b.r;r++) {
      const key = sheet.cells.get(addr(r,a.c)), amount = sheet.cells.get(addr(r,a.c+1))
      if (!key || key.f || key.t === 'e' || typeof key.v !== 'string' || !key.v.trim() || /[\r\n\t]|_x[\da-f]{4}_/i.test(key.v) ||
          !amount || amount.f || typeof amount.v !== 'number' || !Number.isFinite(amount.v) || amount.t === 'e') return false
      if (!indices.has(key.v)) { indices.set(key.v,labels.length); labels.push(key.v) }
      records.push([indices.get(key.v)!,amount.v])
    }
    snapshot = {labels,records}
  }
  if (operation && report.summary && report.summary.operation !== operation) {
    report.summary = {...report.summary,operation}
    report.operationEdited = true
  }
  for (const view of views) {
    view.cacheSnapshot = snapshot
    view.source = `${addr(a.r,a.c)}:${addr(b.r,b.c)}`
    view.refreshOnLoad = view.sourceEdited = true
  }
  return true
}

/** A live, unfiltered source summary, independent of saved pivot records and slicers. */
export function pivotSummary(wb:Workbook, report:Report) {
  const range = sourceRange(wb,report,report.source || '')
  if (!range || !report.summary) return
  const {sheet,a,b} = range, {row,value,operation} = report.summary
  const groups = new Map<string,{label:string; total:number; n:number}>()
  for (let r=a.r+1;r<=b.r;r++) {
    const key = sheet.cells.get(addr(r,a.c+row)), cell = sheet.cells.get(addr(r,a.c+value))
    if (key?.t === 'e' || cell?.t === 'e') return
    const label = String(key?.v ?? ''), id = `${typeof key?.v}:${label.toUpperCase()}`
    let item = groups.get(id)
    if (!item) { item = {label,total:0,n:0}; groups.set(id,item) }
    const v = cell?.v
    if (operation === 'count') { if (v != null) item.total++; continue }
    if (typeof v !== 'number') continue
    if (operation === 'min') item.total = item.n ? Math.min(item.total,v) : v
    else if (operation === 'max') item.total = item.n ? Math.max(item.total,v) : v
    else item.total += operation === 'countNums' ? 1 : v
    item.n++
  }
  return Array.from(groups.values(),g => ({label:g.label,value:operation === 'average' ? (g.n ? g.total/g.n : null) : g.total}))
}
