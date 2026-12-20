import { useEffect, useLayoutEffect, useMemo, useRef, useState, type KeyboardEvent, type PointerEvent } from 'react'
import { useI18n } from '@voffice/react-shared'
import { addr, cellRect, computeLayout, drawGrid, getCell, HDR_H, HDR_W, parseAddr, pointToCell, type Workbook } from './engine'

export interface Position { r: number; c: number; r2: number; c2: number }
export const origin: Position = { r: 0, c: 0, r2: 0, c2: 0 }
interface GridProps {
  wb: Workbook
  cursor: Position
  readonly: boolean
  showGrid: boolean
  zoom: number
  select: (pos: Position) => void
  edit: (value: string, continuing: boolean) => void
  clear: () => void
  copy: () => string
  undo: () => void
  switchSheet: (index: number) => void
  context: (point: { x: number; y: number }) => void
}

export function SheetGrid({ wb, cursor, readonly, showGrid, zoom, select, edit, undo, switchSheet, context, copy, clear }: GridProps) {
  const { t } = useI18n()
  const viewport = useRef<HTMLDivElement>(null)
  const canvas = useRef<HTMLCanvasElement>(null)
  const formula = useRef<HTMLInputElement>(null)
  const [draft, setDraft] = useState<string | null>(null)
  const [addressText, setAddressText] = useState('A1')
  const dragging = useRef(false)
  const sheet = wb.sheets[wb.active]
  const { r, c } = cursor
  const cell = getCell(sheet, r, c)
  const value = cell?.f ? '=' + cell.f : String(cell?.v ?? '')
  useEffect(() => { setAddressText(addr(r, c)) }, [r, c])
  const layout = useMemo(() => {
    let rows = 2000, cols = 200
    for (const key of sheet.cells.keys()) {
      const pos = parseAddr(key)!
      rows = Math.max(rows, pos.r + 1)
      cols = Math.max(cols, pos.c + 1)
    }
    for (const m of sheet.merges) {
      rows = Math.max(rows, m.r2 + 1)
      cols = Math.max(cols, m.c2 + 1)
    }
    return computeLayout(sheet, Math.min(16384, cols), Math.min(1048576, rows))
  }, [sheet])

  useLayoutEffect(() => {
    const box = viewport.current!, surface = canvas.current!
    const draw = () => {
      surface.style.width = `${box.clientWidth}px`
      surface.style.height = `${box.clientHeight}px`
      drawGrid(surface, { wb, sheet, layout, sel: cursor, zoom, showGrid,
        scrollX: box.scrollLeft / zoom, scrollY: box.scrollTop / zoom })
    }
    const observer = new ResizeObserver(draw)
    observer.observe(box)
    box.addEventListener('scroll', draw)
    draw()
    return () => { observer.disconnect(); box.removeEventListener('scroll', draw) }
  }, [wb, sheet, layout, cursor, zoom, showGrid])

  function move(row: number, col: number, extend = false) {
    const box = viewport.current!
    let r = Math.min(layout.nh - 1, Math.max(0, row))
    let c = Math.min(layout.nw - 1, Math.max(0, col))
    const merged = sheet.merges.find(m => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2)
    if (merged) { r = merged.r1; c = merged.c1 }
    const rect = cellRect(layout, sheet, r, c)
    if (rect.x * zoom < box.scrollLeft + HDR_W * zoom) box.scrollLeft = (rect.x - HDR_W) * zoom
    else if ((rect.x + rect.w) * zoom > box.scrollLeft + box.clientWidth) box.scrollLeft = (rect.x + rect.w) * zoom - box.clientWidth
    if (rect.y * zoom < box.scrollTop + HDR_H * zoom) box.scrollTop = (rect.y - HDR_H) * zoom
    else if ((rect.y + rect.h) * zoom > box.scrollTop + box.clientHeight) box.scrollTop = (rect.y + rect.h) * zoom - box.clientHeight
    if (!extend || r !== cursor.r2 || c !== cursor.c2) select({ r: extend ? cursor.r : r, c: extend ? cursor.c : c, r2: r, c2: c })
    canvas.current?.focus({ preventScroll: true })
  }

  function goToAddress() {
    const pos = parseAddr(addressText.trim())
    if (pos) move(pos.r, pos.c)
    else setAddressText(addr(r, c))
  }

  function pick(event: PointerEvent<HTMLCanvasElement>) {
    const moving = event.type === 'pointermove' || event.type === 'mousemove'
    if (moving && !dragging.current) return
    const rect = event.currentTarget.getBoundingClientRect(), box = viewport.current!
    const x = event.clientX - rect.left, y = event.clientY - rect.top
    if (x < HDR_W * zoom || y < HDR_H * zoom) return
    const pos = pointToCell(layout, (x + box.scrollLeft) / zoom, (y + box.scrollTop) / zoom)
    if (!pos) return
    if (event.button === 2 && pos.r >= Math.min(r, cursor.r2) && pos.r <= Math.max(r, cursor.r2) &&
      pos.c >= Math.min(c, cursor.c2) && pos.c <= Math.max(c, cursor.c2)) return
    if (event.type === 'pointerdown' || event.type === 'mousedown') dragging.current = true
    if (event.button === 0 && event.pointerId != null) event.currentTarget.setPointerCapture(event.pointerId)
    move(pos.r, pos.c, moving || event.shiftKey)
  }

  function change(text: string) {
    if (readonly) return
    edit(text, draft !== null)
    setDraft(text)
  }

  function usedBounds() {
    let maxR = 0, maxC = 0
    for (const key of sheet.cells.keys()) {
      const pos = parseAddr(key)!
      maxR = Math.max(maxR, pos.r); maxC = Math.max(maxC, pos.c)
    }
    for (const merge of sheet.merges) { maxR = Math.max(maxR, merge.r2); maxC = Math.max(maxC, merge.c2) }
    return { maxR: Math.min(layout.nh - 1, maxR), maxC: Math.min(layout.nw - 1, maxC) }
  }

  function keyDown(event: KeyboardEvent) {
    if (event.nativeEvent.isComposing || event.altKey) return
    const inBar = event.target === formula.current
    if ((event.ctrlKey || event.metaKey) && !inBar) {
      const bounds = usedBounds()
      if (event.key === 'Home') move(0, 0)
      else if (event.key === 'End') move(bounds.maxR, bounds.maxC)
      else if (event.key === 'ArrowUp') move(0, c)
      else if (event.key === 'ArrowDown') move(bounds.maxR, c)
      else if (event.key === 'ArrowLeft') move(r, 0)
      else if (event.key === 'ArrowRight') move(r, bounds.maxC)
      else return
      event.preventDefault()
      return
    }
    if (event.ctrlKey || event.metaKey) return
    const step = event.shiftKey ? -1 : 1
    const merged = sheet.merges.find(m => m.r1 === r && m.c1 === c)
    const down = (merged?.r2 ?? r) + 1, right = (merged?.c2 ?? c) + 1
    if (event.key === 'Enter') move(step > 0 ? down : r - 1, c)
    else if (event.key === 'Tab') move(r, step > 0 ? right : c - 1)
    else if (event.key === 'Escape') {
      if (draft !== null) undo()
      canvas.current?.focus({ preventScroll: true })
    } else if (inBar) return
    else if (event.shiftKey && event.key.startsWith('Arrow')) {
      const { r2, c2 } = cursor
      const end = sheet.merges.find(m => m.r1 === r2 && m.c1 === c2)
      if (event.key === 'ArrowUp') move(r2 - 1, c2, true)
      if (event.key === 'ArrowDown') move((end?.r2 ?? r2) + 1, c2, true)
      if (event.key === 'ArrowLeft') move(r2, c2 - 1, true)
      if (event.key === 'ArrowRight') move(r2, (end?.c2 ?? c2) + 1, true)
    } else if (event.key === 'ArrowUp') move(r - 1, c)
    else if (event.key === 'ArrowDown') move(down, c)
    else if (event.key === 'ArrowLeft') move(r, c - 1)
    else if (event.key === 'ArrowRight') move(r, right)
    else if (event.key === 'F2') formula.current?.select()
    else if (event.key === 'Delete' || event.key === 'Backspace') clear()
    else if (event.key.length === 1 && !readonly) { formula.current?.focus(); change(event.key) }
    else return
    event.preventDefault()
  }

  return <main style={{ display: 'flex', flexDirection: 'column', minHeight: 0, flex: 1 }}>
    <div style={{ display: 'flex', alignItems: 'center', gap: 8, padding: '3px 6px' }}>
      <input aria-label={t('Name box')} value={addressText} onChange={e => setAddressText(e.target.value)}
        onFocus={e => e.currentTarget.select()} onBlur={() => setAddressText(addr(r, c))}
        onKeyDown={e => { if (e.key === 'Enter') { goToAddress(); e.currentTarget.blur() } }} style={{ width: 60 }} />
      <output style={{ minWidth: 60 }}>{addr(r, c)}</output><i>fx</i>
      <input ref={formula} style={{ flex: 1 }} aria-label={t('Spreadsheet editor')} readOnly={readonly}
        value={draft ?? value} onChange={e => change(e.target.value)} onBlur={() => setDraft(null)} onKeyDown={keyDown} />
    </div>
    <div ref={viewport} style={{ flex: 1, overflow: 'auto', background: 'var(--surface, Canvas)' }}>
      <div style={{ width: layout.xs[layout.nw] * zoom, height: layout.ys[layout.nh] * zoom }}>
        <canvas ref={canvas} tabIndex={0} aria-label={`${sheet.name} ${addr(r, c)} ${cell?.v ?? ''}`}
          style={{ position: 'sticky', left: 0, top: 0, display: 'block' }} onKeyDown={keyDown}
          onPointerDown={pick} onPointerMove={pick} onPointerUp={e => { dragging.current = false; if (e.pointerId != null && e.currentTarget.hasPointerCapture(e.pointerId)) e.currentTarget.releasePointerCapture(e.pointerId) }} onMouseDown={e => pick(e as unknown as PointerEvent<HTMLCanvasElement>)} onMouseMove={e => pick(e as unknown as PointerEvent<HTMLCanvasElement>)} onMouseUp={() => { dragging.current = false }} onDoubleClick={() => formula.current?.select()}
          onContextMenu={event => { event.preventDefault(); context({ x: event.clientX, y: event.clientY }) }}
          onCopy={event => { event.preventDefault(); event.clipboardData.setData('text/plain', value) }}
          onPaste={event => { event.preventDefault(); edit(event.clipboardData.getData('text/plain'), false) }} />
      </div>
    </div>
    <div role="tablist" aria-label={t('Worksheets')} style={{ display: 'flex', overflowX: 'auto' }}>
      {wb.sheets.map((s, i) => <button key={s.name} role="tab" aria-selected={wb.active === i}
        style={{ fontWeight: wb.active === i ? 'bold' : 'normal' }} onClick={() => switchSheet(i)}>{s.name}</button>)}
    </div>
  </main>
}
