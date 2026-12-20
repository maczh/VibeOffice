import { NS, parseXml, serializeXml, escText, type El } from '@voffice/shared'
import { uid, type Shape } from './model'

const ns = `xmlns:a="${NS.a}" xmlns:p="${NS.p}"`
const children = (el: El, tag: string) => el.children.filter(c => c.localName === tag)
const size = (el: El, attr: string) => Math.max(1, Number(el.getAttribute(attr)) || 1)
function cellText(cell: El) {
  const body = children(cell,'txBody')[0]
  return body ? children(body,'p').map(p => p.children.map(r => r.localName === 'br' ? '\n' : children(r,'t')[0]?.textContent || '').join('')).join('\n') : ''
}

export function readTable(frame: El): Shape['table'] {
  const tbl = frame.getElementsByTagNameNS(NS.a,'tbl')[0]
  const grid = tbl && children(tbl,'tblGrid')[0]
  if (!grid) return
  const widths = children(grid,'gridCol').map(c => size(c,'w'))
  const rows = children(tbl,'tr')
  let locked = false
  const texts = rows.map(row => {
    const cells = children(row,'tc')
    if (cells.length !== widths.length || cells.some(c => ['gridSpan','rowSpan','vMerge','hMerge'].some(a => c.getAttribute(a) != null) || c.getElementsByTagNameNS(NS.a,'fld').length)) locked = true
    return cells.map(cellText)
  })
  return { rows: texts, widths, heights: rows.map(r => size(r,'h')), locked }
}

export function newTable(rows: number, cols: number, slideWidth: number, slideHeight: number): Shape {
  if (![rows,cols].every(n => Number.isInteger(n) && n >= 1 && n <= 50)) throw new RangeError('Invalid table size')
  const width = Math.round(slideWidth * .8 / cols), height = Math.min(457200, Math.round(slideHeight * .8 / rows))
  return { id:uid('sh'), kind:'graphicFrame', name:'Table', x:Math.round(slideWidth / 10), y:Math.round(slideHeight / 10), w:width * cols, h:height * rows,
    table:{ rows:Array.from({length:rows}, () => Array(cols).fill('')), widths:Array(cols).fill(width), heights:Array(rows).fill(height), locked:false } }
}

function body(value: string) {
  const paras = value.split(/\r\n?|\n/).map(line => `<a:p><a:r><a:t>${escText(line)}</a:t></a:r></a:p>`).join('')
  return `<a:txBody ${ns}><a:bodyPr/><a:lstStyle/>${paras}</a:txBody>`
}

export function tableXml(shape: Shape, id: number) {
  const { rows, widths, heights, locked } = shape.table!
  const scaled = (list: number[], total: number) => {
    const sum = list.reduce((a,b) => a+b,0)
    return list.map(v => Math.round(total*v/sum))
  }
  const w = scaled(widths,shape.w), h = scaled(heights,shape.h)
  if (!shape.raw) {
    const grid = w.map(v => `<a:gridCol w="${v}"/>`).join('')
    const data = rows.map((row,i) => `<a:tr h="${h[i]}">${row.map(v => `<a:tc>${body(v)}<a:tcPr/></a:tc>`).join('')}</a:tr>`).join('')
    return `<p:graphicFrame ${ns}><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
      `<p:xfrm><a:off x="${shape.x}" y="${shape.y}"/><a:ext cx="${shape.w}" cy="${shape.h}"/></p:xfrm>` +
      `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>` +
      `<a:tblGrid>${grid}</a:tblGrid>${data}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  }
  const frame = parseXml(shape.raw), transform = children(frame,'xfrm')[0]
  if (transform) {
    const off = children(transform,'off')[0], ext = children(transform,'ext')[0]
    off?.setAttribute('x',shape.x); off?.setAttribute('y',shape.y)
    if (ext && Number(ext.getAttribute('cx')) !== shape.w) frame.getElementsByTagNameNS(NS.a,'gridCol').forEach((c,i) => c.setAttribute('w',w[i]))
    if (ext && Number(ext.getAttribute('cy')) !== shape.h) frame.getElementsByTagNameNS(NS.a,'tr').forEach((r,i) => r.setAttribute('h',h[i]))
    ext?.setAttribute('cx',shape.w); ext?.setAttribute('cy',shape.h)
  }
  if (!locked) frame.getElementsByTagNameNS(NS.a,'tr').forEach((row,i) => children(row,'tc').forEach((cell,j) => {
    const value = rows[i]?.[j]
    if (value == null || value === cellText(cell)) return
    const tx = children(cell,'txBody')[0], next = parseXml(body(value))
    if (tx) tx.replaceWith(next)
    else if (cell.children.length) cell.children[0].replaceWith(next,cell.children[0].cloneNode(true))
    else cell.appendChild(next)
  }))
  return serializeXml(frame)
}
