/* VPptx presentation model. Shapes carry EMU geometry; text is paragraphs of runs.
 * Unmodelable shapes keep raw XML for lossless write-back. */

export interface RPr { bold?: boolean; italic?: boolean; underline?: boolean; size?: number; color?: string; font?: string }
export interface Run { text: string; rPr?: RPr }
export interface Para { align?: 'left' | 'center' | 'right'; runs: Run[]; bullet?: boolean; lvl?: number }
export interface Fill { color: string; alpha?: number }
export interface Line { color: string; width?: number; dash?: string }

export interface Shape {
  placeholder?: { index:number; type:string }
  chart?: import('./charts').ChartPreview
  table?: { rows: string[][]; widths: number[]; heights: number[]; locked: boolean }
  sourceId?: number
  id: string
  kind: 'sp' | 'pic' | 'cxnSp' | 'graphicFrame'
  /** EMU */
  x: number; y: number; w: number; h: number
  rot?: number
  preset?: string
  fill?: Fill | null
  line?: Line | null
  text?: Para[]
  image?: { part: string; rId: string; url: string }
  raw?: string
  name?: string
}

export interface Slide {
  /** On-click entrances in presentation order, keyed by the original nonvisual ID. */
  entrances?:number[]
  effects?:Record<number,import('./animations').Entrance>
  timingLocked?:boolean
  timingTargets?:number[]
  timingEdited?:boolean
  hasBackground?:boolean
  layoutPart?: string
  hidden?: boolean
  sourceHidden?: boolean
  transition?: 'fade' | 'push' | 'wipe' | 'other'
  transitionEdited?: boolean
  advanceMs?: number
  advanceClick?: boolean
  sourceNotes?: string
  sourceContent?: string
  duplicateOf?: string
  id: string
  shapes: Shape[]
  notes?: string
  background?: string
  part?: string
  raw?: string
}

export interface Presentation {
  masters?:Record<string,{background?:string; edited?:boolean}>
  layouts?: SlideLayout[]
  slideW: number
  slideH: number
  slides: Slide[]
  format: string
}

export type Bounds = Pick<Shape,'x'|'y'|'w'|'h'>
export interface PlaceholderBox extends Bounds {
  owner?:string
  shapeId?:number
  edited?:boolean
}

export function resizePlaceholder(pres:Presentation, box:PlaceholderBox, bounds:Bounds) {
  const {x,y,w,h} = bounds
  if (!box.owner || !box.shapeId || ![x,y,w,h].every(n => Number.isInteger(n) && Math.abs(n) <= 2147483647) || w <= 0 || h <= 0) return false
  let changed = false
  for (const layout of pres.layouts ?? []) for (const item of Object.values(layout.boxes)) {
    if (item.owner !== box.owner || item.shapeId !== box.shapeId) continue
    Object.assign(item,{x,y,w,h,edited:true}); changed = true
  }
  return changed
}

export interface SlideLayout {
  background?:string
  hasBackground?:boolean
  part:string
  name:string
  master:string
  boxes:Record<number,PlaceholderBox>
}

export function slideBackground(pres:Presentation,slide:Slide) {
  if (slide.background || slide.hasBackground) return slide.background || '#ffffff'
  const layout = pres.layouts?.find(l => l.part === slide.layoutPart)
  if (!layout || layout.hasBackground) return layout?.background || '#ffffff'
  return pres.masters?.[layout.master]?.background || '#ffffff'
}

/** Inherited transforms belong to the layout; materialize them only for display. */
export function displayShapes(pres:Presentation, slide:Slide) {
  const layout = pres.layouts?.find(l => l.part === slide.layoutPart)
  if (!layout) return slide.shapes
  return slide.shapes.map(s => {
    const box = s.placeholder && !s.w && !s.h && layout.boxes[s.placeholder.index]
    return box ? {...s,...box} : s
  })
}

/** Keep content visible when the destination has no corresponding placeholder. */
export function applySlideLayout(pres:Presentation, slide:Slide, part:string) {
  const target = pres.layouts?.find(l => l.part === part)
  if (!target || part === slide.layoutPart) return false
  const shown = displayShapes(pres,slide)
  slide.shapes.forEach((s,i) => {
    if (s.placeholder && !target.boxes[s.placeholder.index] && shown[i] !== s) {
      const {x,y,w,h} = shown[i]
      Object.assign(s,{x,y,w,h})
    }
  })
  slide.layoutPart = part
  return true
}

export function visibleSlide(slides:Slide[], start:number, step:1|-1) {
  for (let i=start; i>=0 && i<slides.length; i+=step) if (!slides[i].hidden) return i
  return -1
}

let seq = 0
export const uid = (p = 's'): string => `${p}${++seq}_${Math.random().toString(36).slice(2, 7)}`

export const EMU_PER_PX = 914400 / 96
export const px = (emu: number): number => emu / EMU_PER_PX
export const emu = (pxv: number): number => Math.round(pxv * EMU_PER_PX)

export const newSlide = (): Slide => ({ id: uid('sl'), shapes: [] })

export function slideContent(slide: Slide) {
  // Chart caches live in separate parts. Only the frame belongs to this slide.
  return JSON.stringify([slide.background, slide.shapes], (key,value) => key === 'chart' ? undefined : value)
}

export const newPresentation = (): Presentation => ({
  slideW: 12192000, slideH: 6858000,
  slides: [newSlide()],
  format: 'pptx',
})

export function newTextShape(x: number, y: number, w: number, h: number, text = ''): Shape {
  return {
    id: uid('sh'), kind: 'sp', x, y, w, h, preset: 'rect', fill: null, line: null,
    text: [{ align: 'left', runs: text ? [{ text }] : [] }],
  }
}

export const clonePresentation = (p: Presentation): Presentation => JSON.parse(JSON.stringify(p))
