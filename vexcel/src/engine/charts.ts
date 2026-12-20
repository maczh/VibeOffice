import { NS, escText, parseXml, serializeXml, type Package } from '@voffice/shared'
import { addr, colName, parseAddr, type Workbook, type Chart, type Sheet, type CfRange } from './model'

const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const namespaces = `xmlns:c="${C}" xmlns:a="${NS.a}"`
const drawingNs = `xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:r="${NS.rel}" ${namespaces}`

export function createChart(sheet: Sheet, range: CfRange, type: 'bar' | 'line', title: string): Chart {
  const { r1, r2, c1, c2 } = range
  if (r2 <= r1 || c2 <= c1 || c2 - c1 > 255 || (r2 - r1) * (c2 - c1) > 1048576) throw new RangeError('Invalid chart range')
  const prefix = `'${sheet.name.replace(/'/g, "''")}'!`
  const ref = (c: number, r: number) => `$${colName(c)}$${r + 1}`
  const data = (c: number) => prefix + ref(c, r1 + 1) + ':' + ref(c, r2)
  const series = []
  for (let c = c1 + 1; c <= c2; c++) series.push({
    name: String(sheet.cells.get(addr(r1, c))?.v ?? colName(c)), nameRef: prefix + ref(c, r1), categories: data(c1), values: data(c),
  })
  const c = Math.min(16376, c2 + 2), r = Math.min(1048560, r1)
  return { type, title, series, anchor: { r, c, r2: r + 14, c2: c + 6 } }
}

export function chartData(wb: Workbook, sheet: Sheet, formula?: string) {
  const raw = (formula || '').replace(/^=/, ''), bang = raw.lastIndexOf('!')
  const name = raw.slice(0, bang).replace(/^'(.*)'$/, '$1').replace(/''/g, "'")
  const source = bang < 0 ? sheet : wb.sheets.find(s => s.name.toLowerCase() === name.toLowerCase())
  const [a,b] = raw.slice(bang + 1).replace(/\$/g, '').split(':')
  const start = parseAddr(a), end = parseAddr(b || a)
  if (!source || !start || !end || (start.c !== end.c && start.r !== end.r)) return []
  const length = Math.max(Math.abs(end.r - start.r), Math.abs(end.c - start.c)) + 1
  if (length > 1048576) return []
  return Array.from({ length }, (_, i) => source.cells.get(addr(Math.min(start.r,end.r) + (start.r !== end.r ? i : 0), Math.min(start.c,end.c) + (start.c !== end.c ? i : 0)))?.v)
}

function titleXml(title?: string) {
  return title ? `<c:title ${namespaces}><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escText(title)}</a:t></a:r></a:p></c:rich></c:tx></c:title>` : ''
}

function chartXml(wb: Workbook, sheet: Sheet, chart: Chart) {
  function ref(f: string, kind: 'str' | 'num') {
    const data = chartData(wb, sheet, f)
    const points = data.map((v,i) => v == null || (kind === 'num' && typeof v !== 'number') ? '' : `<c:pt idx="${i}"><c:v>${escText(String(v))}</c:v></c:pt>`).join('')
    return `<c:${kind}Ref><c:f>${escText(f)}</c:f><c:${kind}Cache>${kind === 'num' ? '<c:formatCode>General</c:formatCode>' : ''}<c:ptCount val="${data.length}"/>${points}</c:${kind}Cache></c:${kind}Ref>`
  }
  const series = chart.series.map((s,i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${s.nameRef ? ref(s.nameRef,'str') : `<c:v>${escText(s.name || '')}</c:v>`}</c:tx>` +
    `<c:cat>${ref(s.categories!, 'str')}</c:cat><c:val>${ref(s.values!, 'num')}</c:val></c:ser>`).join('')
  const group = chart.type === 'bar' ? '<c:barDir val="col"/><c:grouping val="clustered"/>' : '<c:grouping val="standard"/>'
  const axis = (tag: string, id: number, cross: number, pos: string) => `<c:${tag}><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="${pos}"/><c:crossAx val="${cross}"/><c:crosses val="autoZero"/></c:${tag}>`
  return `<c:chartSpace ${namespaces}><c:chart>${titleXml(chart.title)}<c:autoTitleDeleted val="${chart.title ? 0 : 1}"/><c:plotArea><c:layout/>` +
    `<c:${chart.type}Chart>${group}${series}<c:axId val="10"/><c:axId val="100"/></c:${chart.type}Chart>` +
    axis('catAx',10,100,'b') + axis('valAx',100,10,'l') + '</c:plotArea><c:legend><c:legendPos val="r"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>'
}

export function chartRange(sheet:Sheet, chart:Chart, address:string):Chart {
  const match = /^\$?([a-z]{1,3})\$?([1-9]\d{0,6}):\$?([a-z]{1,3})\$?([1-9]\d{0,6})$/i.exec(address.trim())
  if (!match || chart.type === 'other' || chart.part && !chart.rangeEditable) throw new RangeError('Unsupported chart range')
  const start = parseAddr(match[1]+match[2])!, end = parseAddr(match[3]+match[4])!
  if (end.r >= 1048576 || end.c >= 16384 || chart.part && end.c-start.c !== chart.series.length) throw new RangeError('Invalid chart bounds')
  const data = createChart(sheet,{r1:start.r,c1:start.c,r2:end.r,c2:end.c},chart.type,chart.title ?? '')
  const series = data.series.map((s,i) => ({...s,color:chart.series[i]?.color}))
  return {...chart,series,rangeEdited:true}
}

function editOriginal(pkg: Package, chart: Chart, part: string, wb:Workbook, sheet:Sheet) {
  if (!chart.titleEdited && !chart.formulaEdits && !chart.rangeEdited) return
  const root = pkg.xml(part), body = root.children.find(el => el.localName === 'chart')
  if (!body) return
  if (chart.titleEdited) {
    const old = body.children.find(el => el.localName === 'title')
    const flag = body.children.find(el => el.localName === 'autoTitleDeleted')
    old?.remove(); flag?.remove()
    const first = body.children[0]
    if (first) {
      const nodes = parseXml(`<root ${namespaces}>${titleXml(chart.title)}<c:autoTitleDeleted xmlns:c="${C}" val="${chart.title ? 0 : 1}"/></root>`).children
      first.replaceWith(...nodes, first.cloneNode(true))
    }
  }
  for (const f of root.getElementsByTagNameNS(C, 'f')) {
    const edits = chart.formulaEdits
    if (edits && Object.hasOwn(edits, f.textContent)) f.textContent = edits[f.textContent]
  }
  if (chart.rangeEdited) {
    // Keep the existing series nodes (formatting, labels, axes and IDs). Only
    // replace the three verified references, including their matching caches.
    const replacement = parseXml(chartXml(wb,sheet,chart)).getElementsByTagNameNS(C,'ser')
    const existing = body.getElementsByTagNameNS(C,'ser')
    if (!chart.rangeEditable || existing.length !== replacement.length) throw new RangeError('Unsupported series layout')
    existing.forEach((ser,i) => {
      for (const tag of ['tx','cat','val']) {
        const field = ser.children.find(c => c.localName === tag)!
        const next = replacement[i].children.find(c => c.localName === tag)!.children[0].cloneNode(true)
        next.setAttribute('xmlns:c',C)
        field.children[0].replaceWith(next)
      }
    })
  }
  pkg.setPart(part, serializeXml(root))
}

export function writeCharts(pkg: Package, owner: string, wb: Workbook, sheet: Sheet) {
  const relType = NS.rel + '/drawing'
  let rid = pkg.relsOf(owner).find(r => r.type === relType)?.id
  const additions = sheet.charts.filter(chart => !chart.part)
  for (const chart of sheet.charts) if (chart.part && pkg.has(chart.part)) editOriginal(pkg, chart, chart.part,wb,sheet)
  if (!additions.length) return rid
  const fresh = (base: string) => {
    let i = 1
    while (pkg.has(`xl/${base}${i}.xml`)) i++
    return `xl/${base}${i}.xml`
  }
  const drawing = pkg.related(owner, relType)[0] || fresh('drawings/drawing')
  if (!rid) rid = pkg.addRel(owner, relType, '../' + drawing.slice(3))
  const root = pkg.has(drawing) ? pkg.xml(drawing) : parseXml(`<xdr:wsDr ${drawingNs}/>`)
  const ids = new Set(root.getElementsByTagNameNS('*','cNvPr').map(n => Number(n.getAttribute('id'))))
  let id = 1
  for (const chart of additions) {
    while (ids.has(id)) id++
    const part = fresh('charts/chart')
    pkg.addPart(part, chartXml(wb, sheet, chart), 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml')
    const rel = pkg.addRel(drawing, NS.rel + '/chart', '../' + part.slice(3))
    const { r,c,r2,c2 } = chart.anchor
    const marker = (tag: string, row: number, col: number) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`
    root.appendChild(parseXml(`<xdr:twoCellAnchor ${drawingNs}>${marker('from',r,c)}${marker('to',r2+1,c2+1)}` +
      `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Chart ${id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
      `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${C}"><c:chart r:id="${rel}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`))
    id++
  }
  pkg.addPart(drawing, serializeXml(root), 'application/vnd.openxmlformats-officedocument.drawing+xml')
  return rid
}
