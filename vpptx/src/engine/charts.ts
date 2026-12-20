import { NS, resolveTarget, escText, serializeXml, type El, Package } from '@voffice/shared'

const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
export interface ChartPreview {
  part:string
  edited?:boolean
  kind:'line' | 'column'
  title:string
  categories:string[]
  reorderable?:boolean
  series:{ name:string; values:(number|null)[]; source:number }[]
}

const child = (el:El | undefined, name:string) => el?.children.find(c => c.localName === name)
function points(el?:El) {
  const result:string[] = []
  for (const pt of el?.getElementsByTagNameNS(C,'pt') ?? []) {
    const i = Number(pt.getAttribute('idx'))
    if (!Number.isInteger(i) || i < 0 || i >= 200) return
    result[i] = child(pt,'v')?.textContent ?? ''
  }
  return result
}

/** Only preview complete, unstacked caches. Never open external or embedded workbooks. */
export function readChart(frame:El, pkg:Package, owner:string):ChartPreview | undefined {
  const id = frame.getElementsByTagNameNS(C,'chart')[0]?.getAttributeNS(NS.r,'id')
  const rel = id && pkg.rel(owner,id)
  if (!rel || rel.mode === 'External' || rel.type !== NS.rel + '/chart') return
  const part = resolveTarget(owner,rel.target)
  if (!pkg.has(part)) return
  const chart = child(pkg.xml(part),'chart'), plot = child(chart,'plotArea')
  const groups = plot?.children.filter(c => c.localName.endsWith('Chart'))
  if (groups?.length !== 1) return
  const group = groups[0], line = group.localName === 'lineChart'
  if (!line && (group.localName !== 'barChart' || child(group,'barDir')?.getAttribute('val') !== 'col')) return
  if (child(group,'grouping')?.getAttribute('val') !== (line ? 'standard' : 'clustered')) return
  const title = child(chart,'title')?.getElementsByTagNameNS(NS.a,'t').map(t => t.textContent).join('') ?? ''
  const series:ChartPreview['series'] = []
  let categories:string[] = []
  const nodes = group.children.filter(c => c.localName === 'ser')
  let reorderable = nodes.length > 1 && !chart?.getElementsByTagNameNS(C,'legendEntry').length
  const ids = new Set<string>()
  for (const [source,s] of nodes.entries()) {
    const raw = points(child(s,'val')), labels = points(child(s,'cat')), tx = child(s,'tx')
    if (!raw?.length || !labels || series.length >= 12) return
    if (!series.length) categories = labels
    const id = child(s,'idx')?.getAttribute('val')
    if (!id || ids.has(id) || child(s,'order')?.getAttribute('val') !== String(source) || JSON.stringify(labels) !== JSON.stringify(categories)) reorderable = false
    if (id) ids.add(id)
    const values = Array.from(raw,v => v?.trim() && Number.isFinite(Number(v)) ? Number(v) : null)
    series.push({source,name:child(tx,'v')?.textContent || points(tx)?.[0] || '',values})
  }
  if (series.length) return {part,kind:line ? 'line' : 'column',title,categories,series,reorderable}
}

/** Bind cached points to existing numeric worksheet cells only on explicit edit.
 * Refuse ambiguous ranges, formulas and stale caches instead of overwriting them. */
async function chartBindings(pkg:Package, preview:ChartPreview) {
  const part = preview.part, root = pkg.xml(part).cloneNode(true)
  const external = child(root,'externalData')?.getAttributeNS(NS.r,'id')
  const rel = external && pkg.rel(part,external)
  if (!rel || rel.mode === 'External' || rel.type !== NS.rel+'/package' || child(root,'pivotSource')) return
  const embedded = resolveTarget(part,rel.target), bytes = pkg.bytes(embedded)
  if (!bytes || !embedded.endsWith('.xlsx')) return
  // Independent chart caches cannot safely share a mutable data workbook.
  for (const other of pkg.parts.keys()) {
    if (other !== part && other.startsWith('ppt/charts/') && other.endsWith('.xml') && pkg.related(other,NS.rel+'/package').includes(embedded)) return
  }
  const book = await Package.open(bytes), owner = 'xl/workbook.xml'
  if (!book.has(owner)) return
  const sheets = child(book.xml(owner),'sheets')?.children
  if (sheets?.length !== 1) return
  const sheetRel = book.rel(owner,sheets[0].getAttributeNS(NS.r,'id') || '')
  if (!sheetRel || sheetRel.mode === 'External' || sheetRel.type !== NS.rel+'/worksheet') return
  const sheetPart = resolveTarget(owner,sheetRel.target), sheet = book.xml(sheetPart)
  if (child(sheet,'sheetProtection') || sheet.getElementsByTagNameNS(NS.s,'f').length) return
  const cells = new Map(sheet.getElementsByTagNameNS(NS.s,'c').map(c => [c.getAttribute('r'),c]))
  const series = root.getElementsByTagNameNS(C,'ser')
  if (series.length !== preview.series.length) return
  const seen = new Set<string>(), bindings:{cell:El; point:El; i:number; j:number}[] = []
  if (new Set(preview.series.map(s => s.source)).size !== series.length) return
  for (const [j,{source}] of preview.series.entries()) {
    const ser = series[source]
    if (!ser || (source !== j && !preview.reorderable)) return
    const ref = child(child(ser,'val'),'numRef'), cache = child(ref,'numCache')
    const m = /^('(?:[^']|'')+'|[^!']+)!\$?([A-Z]{1,3})\$?([1-9]\d{0,6})(?::\$?\2\$?([1-9]\d{0,6}))?$/.exec(child(ref,'f')?.textContent ?? '')
    if (!cache || !m || m[1].replace(/^'|'$/g,'').replace(/''/g,"'") !== sheets[0].getAttribute('name')) return
    const n = Number(m[4] ?? m[3])-Number(m[3])+1
    const points = cache.children.filter(c => c.localName === 'pt')
    if (n !== preview.series[j].values.length || points.length !== n || Number(child(cache,'ptCount')?.getAttribute('val')) !== n) return
    for (const pt of points) {
      const i = Number(pt.getAttribute('idx')), address = m[2]+(Number(m[3])+i)
      const c = cells.get(address), cell = child(c,'v'), point = child(pt,'v')
      if (seen.has(address) || !Number.isInteger(i) || i<0 || i>=n || !c || (c.getAttribute('t') ?? 'n') !== 'n' ||
          !cell?.textContent.trim() || !point?.textContent.trim() || !Number.isFinite(Number(cell.textContent)) || Number(cell.textContent) !== Number(point.textContent)) return
      seen.add(address); bindings.push({cell,point,i,j})
    }
  }
  return {bindings,book,sheet,sheetPart,embedded,root,series}
}

export async function canEditChart(pkg:Package, chart:ChartPreview) {
  try { return !!await chartBindings(pkg,chart) } catch { return false }
}

export async function writeChartData(pkg:Package, chart:ChartPreview) {
  const data = await chartBindings(pkg,chart)
  if (!data) throw new Error('Chart data source changed')
  const {bindings,book,sheet,sheetPart,embedded,root,series} = data
  let changed = false
  for (const {cell,point,i,j} of bindings) {
    const value = chart.series[j].values[i]
    if (value == null || !Number.isFinite(value)) throw new RangeError('Invalid chart value')
    if (Number(cell.textContent) !== value) { changed = true; cell.textContent = point.textContent = String(value) }
  }
  if (changed) {
    book.setPart(sheetPart,serializeXml(sheet))
    pkg.setPart(embedded,new Uint8Array(await (await book.save()).arrayBuffer()))
  }
  // Keep the series identity, formatting and source cells together; change only plot order.
  if (chart.series.some((s,j) => s.source !== j)) {
    const ordered = chart.series.map(({source},j) => {
      const node = series[source].cloneNode(true)
      child(node,'order')!.setAttribute('val',j)
      return node
    })
    series.forEach((s,j) => s.replaceWith(ordered[j]))
  }
  pkg.setPart(chart.part,serializeXml(root))
}

export function chartSvg(chart:ChartPreview) {
  const {series,categories} = chart
  const values = series.flatMap(s => s.values).filter((v):v is number => v !== null)
  const count = Math.max(categories.length,...series.map(s => s.values.length))
  const lo = Math.min(...values,0), hi = Math.max(...values,0)
  const y = (v:number) => 310 - (v-lo)/(hi-lo || 1)*250
  const step = 550/count, width = step*.75/series.length
  const colors = ['#4472c4','#ed7d31','#a5a5a5','#ffc000','#5b9bd5','#70ad47']
  const label = (x:number,y:number,text:string) => `<text x="${x}" y="${y}" text-anchor="middle">${escText(text)}</text>`
  let svg = `<svg xmlns="http://www.w3.org/2000/svg" width="100%" height="100%" viewBox="0 0 640 380" style="background:white;font:14px sans-serif;fill:#333">${label(320,25,chart.title)}`
  for (const v of new Set([lo,0,hi])) svg += `<path stroke="#ccc" d="M70 ${y(v)}h550"/>` + label(35,y(v)+4,String(+v.toPrecision(4)))
  for (let i=0;i<count;i+=Math.ceil(count/8)) svg += label(70+step*(i+.5),334,categories[i] || String(i+1))
  series.forEach((s,j) => {
    const color = colors[j%colors.length]
    let last = ''
    s.values.forEach((v,i) => {
      if (v === null) { last = ''; return }
      const x = 70+step*(i+.5)
      if (chart.kind === 'column') svg += `<rect fill="${color}" x="${x-step*.375+j*width}" y="${Math.min(y(0),y(v))}" width="${width}" height="${Math.abs(y(0)-y(v))}"/>`
      else {
        if (last) svg += `<path stroke="${color}" stroke-width="3" d="M${last}L${x} ${y(v)}"/>`
        svg += `<circle fill="${color}" cx="${x}" cy="${y(v)}" r="3"/>`
        last = `${x} ${y(v)}`
      }
    })
    svg += `<g fill="${color}">${label((j+.5)*640/series.length,365,s.name)}</g>`
  })
  return svg + '</svg>'
}
