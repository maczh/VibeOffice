import { useId, useRef, useState, type PointerEvent } from 'react'
import { duotoneMatrix, stretchFrame, tilePattern, emu, fontFamily, gradientCss, presetSvg, px, pictureBounds, pictureFilter, displayParagraphs, paragraphStyle, runDecoration, tabFields, type Presentation, type Shape } from './engine'

interface SlideViewProps {
  pres: Presentation
  index: number
  selected?: Shape
  select?: (shape: Shape) => void
  move?: (shape: Shape, x: number, y: number) => void
  resize?: (shape: Shape, bounds: Pick<Shape, 'x' | 'y' | 'w' | 'h'>) => void
}

export function placeholderPrompt(shape: Shape) {
  if (shape.kind !== 'sp' || !shape.placeholder || shape.text?.some(p => p.runs.some(r => r.text))) return ''
  switch (shape.placeholder.type) {
    case 'title': case 'ctrTitle': return 'Enter title'
    case 'subTitle': return 'Enter subtitle'
    case 'body': case 'obj': return 'Enter text'
    default: return ''
  }
}

export function editable(shape: Shape) {
  return !shape.raw && ((shape.kind === 'sp' && (!!shape.text?.length || !!placeholderPrompt(shape))) || (shape.kind === 'pic' && !!shape.image))
}

function color(value?: string) {
  return value && /^#[a-f\d]{6}$/i.test(value) ? value : null
}

function DuoFilter({ id, colors }: { id: string; colors: Shape['duotone'] }) {
  return colors ? <defs><filter id={id} colorInterpolationFilters="sRGB"><feColorMatrix type="matrix" values={duotoneMatrix(colors)} /></filter></defs> : null
}

function ShapeContent({ shape }: { shape: Shape }) {
  const filterId = useId()
  const w = Math.max(1, px(shape.w)), h = Math.max(1, px(shape.h))
  if (shape.raw) return <rect width={w} height={h} fill="none" stroke="currentColor" strokeDasharray="5 4" />
  if (shape.image?.url) {
    const bounds = pictureBounds(shape)
    return <svg width={w} height={h} overflow="hidden">
      <DuoFilter id={filterId} colors={shape.duotone} />
      <image href={shape.image.url} style={{ filter: pictureFilter(shape, filterId) }} preserveAspectRatio="none"
        x={bounds.x * w} y={bounds.y * h} width={bounds.width * w} height={bounds.height * h}
        transform={`translate(${shape.flipH ? w : 0} ${shape.flipV ? h : 0}) scale(${shape.flipH ? -1 : 1} ${shape.flipV ? -1 : 1})`} />
    </svg>
  }
  const geometry = presetSvg(shape.preset || 'rect', w, h, color(shape.fill?.color), color(shape.line?.color), (shape.line?.width ?? 1) * 4 / 3)
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}">${geometry}</svg>`
  return <>
    <image width={w} height={h} href={`data:image/svg+xml,${encodeURIComponent(svg)}`}
      transform={`translate(${shape.flipH ? w : 0} ${shape.flipV ? h : 0}) scale(${shape.flipH ? -1 : 1} ${shape.flipV ? -1 : 1})`} />
    {shape.text && <foreignObject width={w} height={h}>
      <div style={{ padding: '4px 9px', color: '#000', font: '18pt/1.15 Calibri, Carlito, sans-serif', whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}>
        {displayParagraphs(shape.text).map((p, index) => <div key={index} style={paragraphStyle(p)}>
          {tabFields(p, w - 18).map((field, j) => {
            const runs = field.runs.map((run, i) => <span key={i} style={{
              color: color(run.rPr?.color) ?? 'inherit', fontFamily: fontFamily(run.rPr, run.text),
              fontSize: run.rPr?.size ? `${run.rPr.size}pt` : undefined,
              lineHeight: p.lnSpc?.unit === 'spcPts' ? 0 : undefined,
              fontWeight: run.rPr?.bold ? 'bold' : undefined, fontStyle: run.rPr?.italic ? 'italic' : undefined,
              textDecoration: runDecoration(run.rPr),
            }}>{run.text}</span>)
            return field.style ? <div key={j} style={field.style}>{!j && p.prefix}{runs}</div> : [p.prefix, ...runs]
          })}
        </div>)}
      </div>
    </foreignObject>}
  </>
}

export function SlideView({ pres, index, selected, select, move, resize }: SlideViewProps) {
  const slide = pres.slides[index]
  const image = !slide.background && slide.backgroundImage
  const backgroundBounds = image && pictureBounds(image)
  const frame = stretchFrame(image ? image.stretch : undefined)
  const frameWidth = px(pres.slideW) * frame.width, frameHeight = px(pres.slideH) * frame.height
  const tileId = useId()
  const pattern = image && image.tile && tilePattern(image.tile, pres)
  const [drag, setDrag] = useState<{ shape: Shape; startX: number; startY: number; x: number; y: number } | null>(null)
  const [resizeDrag, setResizeDrag] = useState<{ shape: Shape; startX: number; startY: number; bounds: Pick<Shape, 'x' | 'y' | 'w' | 'h'> } | null>(null)
  const resizeRef = useRef<typeof resizeDrag>(null)
  function position(e: PointerEvent<SVGGElement>) {
    const matrix = e.currentTarget.ownerSVGElement!.getScreenCTM()!
    const point = new DOMPoint(e.clientX, e.clientY).matrixTransform(matrix.inverse())
    return { x: emu(point.x), y: emu(point.y) }
  }
  return <svg viewBox={`0 0 ${px(pres.slideW)} ${px(pres.slideH)}`} data-slide={index + 1}
    style={{ display: 'block', width: '100%', height: '100%', userSelect: 'none' }}>
    <rect width={px(pres.slideW)} height={px(pres.slideH)} fill={color(slide.background) ?? '#fff'} />
    {!slide.background && slide.gradient && <foreignObject width="100%" height="100%">
      <div style={{ height: '100%', backgroundImage: gradientCss(slide.gradient, pres) }} />
    </foreignObject>}
    {image && <DuoFilter id={`${tileId}-duo`} colors={image.duotone} />}
    {image && backgroundBounds && <svg x={frame.x * px(pres.slideW)} y={frame.y * px(pres.slideH)} width={frameWidth} height={frameHeight} overflow="hidden" style={{ filter: pictureFilter(image, `${tileId}-duo`) }}>
      {pattern && image.tile ? <>
        <defs><pattern id={tileId} patternUnits="userSpaceOnUse" x={pattern.x} y={pattern.y} width={pattern.width} height={pattern.height}>
          {pattern.transforms.map(transform => <g key={transform} transform={transform}>
            <svg width={image.tile!.w} height={image.tile!.h} overflow="hidden">
              <image href={image.url} x={`${backgroundBounds.x * 100}%`} y={`${backgroundBounds.y * 100}%`}
                width={`${backgroundBounds.width * 100}%`} height={`${backgroundBounds.height * 100}%`} preserveAspectRatio="none" />
            </svg>
          </g>)}
        </pattern></defs>
        <rect width="100%" height="100%" fill={`url(#${tileId})`} />
      </> : <image x={backgroundBounds.x * frameWidth} y={backgroundBounds.y * frameHeight}
        width={backgroundBounds.width * frameWidth} height={backgroundBounds.height * frameHeight} href={image.url} preserveAspectRatio="none" />}
    </svg>}
    {slide.shapes.map(shape => {
      const bounds = resizeDrag?.shape === shape ? resizeDrag.bounds : shape
      const x = px(drag?.shape === shape ? drag.x : bounds.x), y = px(drag?.shape === shape ? drag.y : bounds.y)
      const w = px(bounds.w), h = px(bounds.h)
      const interactive = !!select && editable(shape)
      const prompt = interactive && move && placeholderPrompt(shape)
      return <g key={shape.id} transform={`translate(${x} ${y}) rotate(${shape.rot ?? 0} ${w / 2} ${h / 2})`}
        data-text-shape={interactive ? shape.id : undefined}
        style={{ pointerEvents: interactive ? 'all' : 'none', cursor: move ? 'move' : 'default', touchAction: 'none' }}
        onPointerDown={e => {
          if (!interactive || (e.button !== 0 && e.button !== 2)) return
          select(shape)
          if (e.button !== 0 || !move) return
          const point = position(e)
          e.currentTarget.setPointerCapture(e.pointerId)
          setDrag({ shape, startX: point.x, startY: point.y, x: shape.x, y: shape.y })
        }}
        onPointerMove={e => {
          if (drag?.shape !== shape) return
          const point = position(e)
          setDrag({ ...drag, x: shape.x + point.x - drag.startX, y: shape.y + point.y - drag.startY })
        }}
        onPointerUp={() => {
          if (drag?.shape === shape && (drag.x !== shape.x || drag.y !== shape.y)) move?.(shape, drag.x, drag.y)
          setDrag(null)
        }} onLostPointerCapture={() => setDrag(null)}>
        <ShapeContent shape={bounds === shape ? shape : { ...shape, ...bounds }} />
        {prompt && <text x={9} y={26} fontSize={22} fill="GrayText">{prompt}</text>}
        {interactive && <rect width={w} height={h} fill="transparent" stroke={shape === selected ? 'Highlight' : 'none'}
          strokeDasharray="6 3" vectorEffect="non-scaling-stroke" />}
        {interactive && shape === selected && resize && <rect data-resize-handle="se" x={Math.max(0, w - 8)} y={Math.max(0, h - 8)} width="12" height="12"
          fill="Highlight" stroke="white" vectorEffect="non-scaling-stroke" style={{ cursor: 'nwse-resize', pointerEvents: 'all' }}
          onPointerDown={e => {
            if (e.button !== 0) return
            e.stopPropagation(); e.preventDefault()
            const point = position(e); e.currentTarget.setPointerCapture(e.pointerId)
            const next = { shape, startX: point.x, startY: point.y, bounds: { x: shape.x, y: shape.y, w: shape.w, h: shape.h } }
            resizeRef.current = next
            setResizeDrag(next)
          }}
          onPointerMove={e => {
            const active = resizeRef.current
            if (active?.shape !== shape) return
            const point = position(e)
            const angle = (shape.rot ?? 0) * Math.PI / 180
            const cos = Math.cos(angle), sin = Math.sin(angle)
            const dx = point.x - active.startX, dy = point.y - active.startY
            const dw = Math.max(emu(24) - shape.w, Math.round(dx * cos + dy * sin))
            const dh = Math.max(emu(24) - shape.h, Math.round(dy * cos - dx * sin))
            // OOXML rotates about the center; compensate to keep the opposite corner fixed.
            const next = { ...active, bounds: {
              x: shape.x + Math.round(((cos - 1) * dw - sin * dh) / 2),
              y: shape.y + Math.round((sin * dw + (cos - 1) * dh) / 2),
              w: shape.w + dw, h: shape.h + dh,
            } }
            resizeRef.current = next
            setResizeDrag(next)
          }}
          onPointerUp={() => {
            const active = resizeRef.current
            if (active?.shape === shape && (active.bounds.w !== shape.w || active.bounds.h !== shape.h)) resize(shape, active.bounds)
            resizeRef.current = null
            setResizeDrag(null)
          }} onLostPointerCapture={() => { resizeRef.current = null; setResizeDrag(null) }} />}
      </g>
    })}
  </svg>
}
