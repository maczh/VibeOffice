/* Canvas grid renderer: headers, gridlines, styled cells, selection, merges. */
import { type Sheet, type Workbook, type Cell, type Chart, addr, colName } from './model'
import { chartData } from './charts'
import { formatValue } from './numfmt'
import { prepareCf, cfOverlay } from './condfmt'

export const HDR_W = 46
export const HDR_H = 22

export interface Layout { xs: number[]; ys: number[]; nw: number; nh: number }
export interface Sel { r: number; c: number; r2: number; c2: number }

export function computeLayout(sheet: Sheet, maxC = 200, maxR = 2000): Layout {
  const xs: number[] = [sheet.showHeaders === false ? 0 : HDR_W]
  for (let c = 0; c < maxC; c++) xs.push(xs[c] + (sheet.hiddenCols.has(c) ? 0 : (sheet.colWidths.get(c) ?? sheet.defaultColWidth)))
  const ys: number[] = [sheet.showHeaders === false ? 0 : HDR_H]
  for (let r = 0; r < maxR; r++) ys.push(ys[r] + (sheet.hiddenRows.has(r) ? 0 : (sheet.rowHeights.get(r) ?? sheet.defaultRowHeight)))
  return { xs, ys, nw: maxC, nh: maxR }
}

export function cellRect(layout: Layout, sheet: Sheet, r: number, c: number): { x: number; y: number; w: number; h: number } {
  const m = sheet.merges.find((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2)
  if (m) {
    return { x: layout.xs[m.c1], y: layout.ys[m.r1], w: layout.xs[m.c2 + 1] - layout.xs[m.c1], h: layout.ys[m.r2 + 1] - layout.ys[m.r1] }
  }
  return { x: layout.xs[c], y: layout.ys[r], w: layout.xs[c + 1] - layout.xs[c], h: layout.ys[r + 1] - layout.ys[r] }
}

export function pointToCell(layout: Layout, x: number, y: number): { r: number; c: number } | null {
  if (x < layout.xs[0] || y < layout.ys[0] || x >= layout.xs[layout.nw] || y >= layout.ys[layout.nh]) return null
  let c = 0
  while (c < layout.nw && layout.xs[c + 1] <= x) c++
  let r = 0
  while (r < layout.nh && layout.ys[r + 1] <= y) r++
  return { r, c }
}

export function visibleStep(edges: number[], start: number, delta: number): number {
  if (!delta) return start
  for (let i = start + delta; i >= 0 && i + 1 < edges.length; i += Math.sign(delta)) {
    if (edges[i + 1] > edges[i]) return i
  }
  return start
}

export interface DrawState {
  sheet: Sheet
  wb: Workbook
  layout: Layout
  sel: Sel
  scrollX: number
  scrollY: number
  zoom: number
  showGrid: boolean
  copyRange?: Sel | null
}

const css = (name: string, fallback: string): string => {
  const v = getComputedStyle(document.documentElement).getPropertyValue(name).trim()
  return v || fallback
}

function linkAt(sheet: Sheet, r: number, c: number) {
  return sheet.links.find((l) => l.ref.r1 <= r && r <= l.ref.r2 && l.ref.c1 <= c && c <= l.ref.c2)
}

export function drawGrid(canvas: HTMLCanvasElement, st: DrawState): void {
  const dpr = window.devicePixelRatio || 1
  const W = canvas.clientWidth, H = canvas.clientHeight
  if (canvas.width !== W * dpr || canvas.height !== H * dpr) { canvas.width = W * dpr; canvas.height = H * dpr }
  const ctx = canvas.getContext('2d')!
  ctx.setTransform(dpr * st.zoom, 0, 0, dpr * st.zoom, 0, 0)
  ctx.clearRect(0, 0, W / st.zoom, H / st.zoom)
  const { layout, sheet, wb, sel } = st
  const ox = -st.scrollX, oy = -st.scrollY
  const headerW = layout.xs[0], headerH = layout.ys[0]
  const vw = W / st.zoom, vh = H / st.zoom

  const gridLine = css('--sheet-grid', '#c0c0c0')
  const hdrA = css('--hdr-a', '#fff'), hdrB = css('--hdr-b', '#E4ECF7'), hdrLine = css('--hdr-line', '#9EB6CE'), hdrInk = css('--hdr-ink', '#000')
  const selFill = css('--cell-sel', 'rgba(49,74,160,0.2)'), selBorder = css('--cell-sel-border', '#000')

  // visible cell range
  const c0 = Math.max(0, lowerBound(layout.xs, st.scrollX + headerW) - 1)
  const c1 = Math.min(layout.nw - 1, lowerBound(layout.xs, st.scrollX + vw) + 1)
  const r0 = Math.max(0, lowerBound(layout.ys, st.scrollY + headerH) - 1)
  const r1 = Math.min(layout.nh - 1, lowerBound(layout.ys, st.scrollY + vh) + 1)

  ctx.save()
  ctx.beginPath()
  ctx.rect(headerW, headerH, vw - headerW, vh - headerH)
  ctx.clip()
  ctx.translate(ox, oy)

  // cell fills + borders + text
  const cf = sheet.cf.length ? prepareCf(sheet, wb) : null
  ctx.textBaseline = 'middle'
  for (let r = r0; r <= r1; r++) {
    for (let c = c0; c <= c1; c++) {
      const rect = cellRect(layout, sheet, r, c)
      if (!rect.w || !rect.h || rect.x !== layout.xs[c] || rect.y !== layout.ys[r]) continue
      const cell = sheet.cells.get(addr(r, c))
      const style = cell?.s != null ? wb.styles[cell.s] : undefined
      const ov = cf ? cfOverlay(cf, r, c) : undefined
      const link = linkAt(sheet, r, c)
      const fill = ov?.fill || style?.fill
      if (fill) { ctx.fillStyle = fill; ctx.fillRect(rect.x, rect.y, rect.w, rect.h) }
      if (sheet.comments.has(addr(r, c)) || sheet.threads.has(addr(r, c))) {
        ctx.fillStyle = '#c00000'
        ctx.beginPath(); ctx.moveTo(rect.x + rect.w - 7, rect.y); ctx.lineTo(rect.x + rect.w, rect.y); ctx.lineTo(rect.x + rect.w, rect.y + 7); ctx.closePath(); ctx.fill()
      }
      if (ov?.bar) {
        ctx.save(); ctx.globalAlpha = 0.65; ctx.fillStyle = ov.bar.color
        ctx.fillRect(rect.x + 1, rect.y + 2, Math.max(1, (rect.w - 2) * ov.bar.fraction), Math.max(1, rect.h - 4)); ctx.restore()
      }
      if (st.showGrid) {
        ctx.strokeStyle = gridLine; ctx.lineWidth = 1 / st.zoom
        ctx.strokeRect(rect.x + 0.5, rect.y + 0.5, rect.w, rect.h)
      }
      if (style?.border) {
        ctx.strokeStyle = '#000'; ctx.lineWidth = 1 / st.zoom
        const b = style.border
        ctx.beginPath()
        if (b.top) { ctx.moveTo(rect.x, rect.y + 0.5); ctx.lineTo(rect.x + rect.w, rect.y + 0.5) }
        if (b.bottom) { ctx.moveTo(rect.x, rect.y + rect.h - 0.5); ctx.lineTo(rect.x + rect.w, rect.y + rect.h - 0.5) }
        if (b.left) { ctx.moveTo(rect.x + 0.5, rect.y); ctx.lineTo(rect.x + 0.5, rect.y + rect.h) }
        if (b.right) { ctx.moveTo(rect.x + rect.w - 0.5, rect.y); ctx.lineTo(rect.x + rect.w - 0.5, rect.y + rect.h) }
        ctx.stroke()
      }
      if (cell && cell.v != null && cell.v !== '') {
        const f = style?.font
        const size = (f?.size || 11)
        const bold = ov?.bold ?? f?.bold
        const italic = ov?.italic ?? f?.italic
        ctx.font = `${italic ? 'italic ' : ''}${bold ? 'bold ' : ''}${size}px ${f?.name || 'Calibri'}, Carlito, sans-serif`
        ctx.fillStyle = ov?.color || (link ? '#0563C1' : f?.color) || css('--ink', '#000')
        const text = cell.t === 'e' ? String(cell.v) : formatValue(cell.v, style?.numFmt)
        if (ov?.icon && ov.icon.showValue) {
          ctx.save(); ctx.font = `${Math.max(9, size - 1)}px sans-serif`; ctx.textAlign = 'left'; ctx.fillStyle = iconColor(ov.icon.index, ov.icon.count)
          ctx.fillText(iconGlyph(ov.icon.set, ov.icon.index), rect.x + 2, rect.y + rect.h / 2); ctx.restore()
        }
        const align = style?.align?.h || (typeof cell.v === 'number' ? 'right' : 'left')
        const pad = 3
        let tx = rect.x + pad + (ov?.icon?.showValue ? 13 : 0)
        ctx.textAlign = 'left'
        if (align === 'right') { tx = rect.x + rect.w - pad; ctx.textAlign = 'right' }
        else if (align === 'center') { tx = rect.x + rect.w / 2; ctx.textAlign = 'center' }
        ctx.save()
        ctx.beginPath(); ctx.rect(rect.x, rect.y, rect.w, rect.h); ctx.clip()
         ctx.fillText(text, tx, rect.y + rect.h / 2)
         if (link) {
           const measured = ctx.measureText(text).width
           const underlineX = align === 'right' ? tx - measured : align === 'center' ? tx - measured / 2 : tx
           ctx.strokeStyle = '#0563C1'; ctx.lineWidth = 1
           ctx.beginPath(); ctx.moveTo(underlineX, rect.y + rect.h / 2 + size / 2 + 1); ctx.lineTo(underlineX + measured, rect.y + rect.h / 2 + size / 2 + 1); ctx.stroke()
         }
         ctx.restore()
      }
    }
  }

  const af = sheet.autoFilter
  if (af && af.ref.r1 >= r0 && af.ref.r1 <= r1) {
    const y = layout.ys[af.ref.r1 + 1] - 14
    ctx.save(); ctx.font = '11px sans-serif'; ctx.textAlign = 'center'
    for (let c = Math.max(c0, af.ref.c1); c <= Math.min(c1, af.ref.c2); c++) {
      const criterion = af.cols.find(item => item.col === c - af.ref.c1)
      if (criterion?.hiddenButton || layout.xs[c + 1] - layout.xs[c] < 15) continue
      const x = layout.xs[c + 1] - 15
      ctx.fillStyle = hdrB; ctx.fillRect(x, y, 14, 13)
      ctx.fillStyle = hdrInk; ctx.fillText(criterion?.values || criterion?.custom || criterion?.blank ? '◆' : '▼', x + 7, y + 7)
    }
    ctx.restore()
  }
  // Embedded charts are drawn after the cells so their white plot area is legible,
  // while the source package remains untouched for Office's full-fidelity renderer.
  for (const chart of sheet.charts) drawChart(ctx, chart, sheet, wb, layout)

  // selection overlay
  const sr = normSel(sel)
  const sx = layout.xs[sr.c1], sy = layout.ys[sr.r1]
  const sw = layout.xs[sr.c2 + 1] - sx, sh = layout.ys[sr.r2 + 1] - sy
  ctx.fillStyle = selFill
  ctx.fillRect(sx, sy, sw, sh)
  ctx.strokeStyle = selBorder; ctx.lineWidth = 2 / st.zoom
  ctx.strokeRect(sx + 1, sy + 1, sw - 2, sh - 2)
  // active cell white (no fill) outline
  const ar = cellRect(layout, sheet, sel.r, sel.c)
  ctx.strokeStyle = selBorder; ctx.lineWidth = 2 / st.zoom
  ctx.strokeRect(ar.x + 1, ar.y + 1, ar.w - 2, ar.h - 2)

  ctx.restore()

  // headers
  if (sheet.showHeaders === false) return
  ctx.save()
  const grad = ctx.createLinearGradient(0, 0, 0, HDR_H)
  grad.addColorStop(0, hdrA); grad.addColorStop(1, hdrB)
  ctx.fillStyle = grad
  ctx.fillRect(0, 0, vw, HDR_H)
  ctx.fillRect(0, 0, HDR_W, vh)
  ctx.strokeStyle = hdrLine; ctx.lineWidth = 1 / st.zoom
  ctx.font = `${11}px ${css('--ui-font', 'Tahoma')}`
  ctx.fillStyle = hdrInk
  ctx.textAlign = 'center'; ctx.textBaseline = 'middle'
  // column letters
  for (let c = c0; c <= c1; c++) {
    const x = layout.xs[c] + ox
    const w = layout.xs[c + 1] - layout.xs[c]
    if (!w) continue
    const inSel = c >= sr.c1 && c <= sr.c2
    if (inSel) { ctx.fillStyle = css('--hdr-sel-b', '#F8C55E'); ctx.fillRect(x, 0, w, HDR_H); ctx.fillStyle = hdrInk }
    ctx.strokeRect(x + 0.5, 0.5, w, HDR_H)
    ctx.fillText(colName(c), x + w / 2, HDR_H / 2)
  }
  // row numbers
  ctx.textAlign = 'center'
  for (let r = r0; r <= r1; r++) {
    const y = layout.ys[r] + oy
    const h = layout.ys[r + 1] - layout.ys[r]
    if (!h) continue
    const inSel = r >= sr.r1 && r <= sr.r2
    if (inSel) { ctx.fillStyle = css('--hdr-sel-b', '#F8C55E'); ctx.fillRect(0, y, HDR_W, h); ctx.fillStyle = hdrInk }
    ctx.strokeRect(0.5, y + 0.5, HDR_W, h)
    ctx.fillText(String(r + 1), HDR_W / 2, y + h / 2)
  }
  // corner
  ctx.fillStyle = grad
  ctx.fillRect(0, 0, HDR_W, HDR_H)
  ctx.strokeRect(0.5, 0.5, HDR_W, HDR_H)
  ctx.restore()
}

function drawChart(ctx: CanvasRenderingContext2D, chart: Chart, sheet: Sheet, wb: Workbook, layout: Layout): void {
  if (chart.anchor.c >= layout.nw || chart.anchor.r >= layout.nh) return
  const x = layout.xs[chart.anchor.c] ?? HDR_W
  const y = layout.ys[chart.anchor.r] ?? HDR_H
  const right = layout.xs[Math.min(layout.nw, chart.anchor.c2 + 1)] ?? x + 400
  const bottom = layout.ys[Math.min(layout.nh, chart.anchor.r2 + 1)] ?? y + 260
  const w = Math.max(180, right - x), h = Math.max(120, bottom - y)
  ctx.save()
  ctx.fillStyle = '#ffffff'; ctx.strokeStyle = '#7f7f7f'; ctx.lineWidth = 1
  ctx.fillRect(x + 2, y + 2, w - 4, h - 4); ctx.strokeRect(x + 2.5, y + 2.5, w - 5, h - 5)
  ctx.fillStyle = '#222'; ctx.font = 'bold 12px Calibri, Carlito, sans-serif'; ctx.textAlign = 'center'; ctx.textBaseline = 'top'
  if (chart.title) ctx.fillText(chart.title, x + w / 2, y + 8)
  const left = x + 34, top = y + (chart.title ? 28 : 14), pw = w - 48, ph = h - (chart.title ? 48 : 34)
  ctx.strokeStyle = '#d9d9d9'; ctx.beginPath(); ctx.moveTo(left, top); ctx.lineTo(left, top + ph); ctx.lineTo(left + pw, top + ph); ctx.stroke()
  let min = 0, max = 1
  const series = chart.series.map(s => ({ s, values: chartData(wb, sheet, s.values).map(v => {
    if (typeof v !== 'number') return NaN
    min = Math.min(min, v); max = Math.max(max, v); return v
  }) }))
  const span = max - min || 1
  if (chart.type === 'line') {
    const count = Math.max(1, ...series.map((x) => x.values.length))
    series.forEach(({ s, values }, si) => {
      ctx.strokeStyle = s.color || ['#5B9BD5', '#ED7D31', '#70AD47', '#A5A5A5'][si % 4]; ctx.lineWidth = 2; ctx.beginPath()
      values.forEach((v, i) => {
        if (!Number.isFinite(v)) return
        const px = left + (count === 1 ? pw / 2 : i * pw / (count - 1)), py = top + ph - ((v - min) / span) * ph
        if (!Number.isFinite(values[i - 1])) ctx.moveTo(px, py); else ctx.lineTo(px, py)
      }); ctx.stroke()
    })
  } else {
    const count = Math.max(1, ...series.map((x) => x.values.length)), groupW = pw / count, barW = Math.max(2, groupW / Math.max(1, series.length) * 0.72)
    series.forEach(({ s, values }, si) => values.forEach((v, i) => {
      if (!Number.isFinite(v)) return
      const bh = (v / span) * ph, bx = left + i * groupW + si * barW + (groupW - barW * series.length) / 2
      ctx.fillStyle = s.color || ['#5B9BD5', '#ED7D31', '#70AD47', '#A5A5A5'][si % 4]; ctx.fillRect(bx, top + ph * max / span - bh, barW - 1, bh)
    }))
  }
  ctx.restore()
  void wb
}

function iconGlyph(set: string, index: number): string {
  if (/3TrafficLights|4TrafficLights|3Symbols|4Symbols/i.test(set)) return index === 0 ? '●' : index === 1 ? '●' : '●'
  if (/Arrows/i.test(set)) return ['↓', '↘', '→', '↗', '↑'][Math.min(index, 4)]
  if (/Stars/i.test(set)) return '★'
  if (/Flags/i.test(set)) return '⚑'
  if (/Ratings/i.test(set)) return index >= 2 ? '★' : '☆'
  return index === 0 ? '●' : index === 1 ? '◆' : '▲'
}

function iconColor(index: number, count: number): string {
  if (count >= 3) return ['#C00000', '#FFC000', '#70AD47', '#5B9BD5', '#4472C4'][Math.min(index, 4)]
  return index === 0 ? '#C00000' : '#70AD47'
}

function lowerBound(arr: number[], v: number): number {
  let lo = 0, hi = arr.length - 1
  while (lo < hi) { const mid = (lo + hi) >> 1; if (arr[mid] < v) lo = mid + 1; else hi = mid }
  return lo
}
export function normSel(s: Sel): { r1: number; c1: number; r2: number; c2: number } {
  return { r1: Math.min(s.r, s.r2), c1: Math.min(s.c, s.c2), r2: Math.max(s.r, s.r2), c2: Math.max(s.c, s.c2) }
}
