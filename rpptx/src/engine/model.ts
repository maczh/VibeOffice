/* VPptx presentation model. Shapes carry EMU geometry; text is paragraphs of runs.
 * Unmodelable shapes keep raw XML for lossless write-back. */

export interface RPr {
  bold?: boolean; italic?: boolean; underline?: boolean; size?: number; color?: string; font?: string
  themeColor?: { resolved?: string; xml: string }
  themeFont?: { resolved: string; token: string }
  lang?: string
  altLang?: string
  ea?: { face: string; fallback?: string; scripts?: Record<string, string> }
}

export function eastAsianFont(props: RPr, text: string) {
  const ea = props.ea
  if (!ea?.scripts) return ea?.face
  const lang = [props.lang, props.altLang].find(value => /^(zh|ja|ko)(-|$)/i.test(value ?? '')) ?? ''
  const script = /^ja/i.test(lang) ? 'Jpan' : /^ko/i.test(lang) ? 'Hang' : /^zh/i.test(lang)
    ? /-(Hant|TW|HK|MO)(-|$)/i.test(lang) ? 'Hant' : 'Hans'
    : /[\p{Script=Hiragana}\p{Script=Katakana}]/u.test(text) ? 'Jpan' : /\p{Script=Hangul}/u.test(text) ? 'Hang' : 'Hans'
  return ea.fallback || ea.scripts[script]
}

export function fontFamily(props: RPr | undefined, text: string) {
  if (!props) return undefined
  const faces = [props.font, eastAsianFont(props, text)].filter(face => face && /^[\p{L}\p{N} ._-]+$/u.test(face))
  return faces.length ? faces.map(face => `'${face}'`).join(', ') + ', sans-serif' : undefined
}
export interface Run { text: string; rPr?: RPr }
export interface TextStyle { align?: 'left' | 'center' | 'right'; bullet?: boolean; defaults?: RPr }
export interface Para extends TextStyle { runs: Run[]; lvl?: number; inherited?: TextStyle }

export function styledParagraph(p: Para): Para {
  if (!p.inherited && !p.defaults) return p
  const defaults = { ...p.inherited?.defaults, ...p.defaults }
  return { ...p.inherited, ...p, defaults, runs: p.runs.map(r => ({ ...r, rPr: { ...defaults, ...r.rPr } })) }
}
export interface Fill { color: string; alpha?: number }
export interface Line { color: string; width?: number; dash?: string }

export interface Placeholder {
  type: string
  idx?: number
  inherited?: Pick<Shape, 'x' | 'y' | 'w' | 'h' | 'rot'>
}

export interface Shape {
  id: string
  kind: 'sp' | 'pic' | 'cxnSp' | 'graphicFrame'
  /** EMU */
  x: number; y: number; w: number; h: number
  rot?: number
  preset?: string
  fill?: Fill | null
  line?: Line | null
  text?: Para[]
  listStyleXml?: string
  flipH?: boolean
  flipV?: boolean
  brightness?: number
  contrast?: number
  grayscale?: boolean
  crop?: Record<'l' | 't' | 'r' | 'b', number>
  blipFillXml?: string
  image?: { part: string; rId: string; url: string }
  placeholder?: Placeholder
  raw?: string
  name?: string
}

export function pictureBounds({ crop }: Shape) {
  const { l, t, r, b } = crop ?? { l: 0, t: 0, r: 0, b: 0 }
  const w = 100000 - l - r, h = 100000 - t - b
  if (!(w > 0 && h > 0)) return { x: 0, y: 0, width: 1, height: 1 }
  return { x: -l / w, y: -t / h, width: 100000 / w, height: 100000 / h }
}

export function pictureFilter(shape: Shape): string {
  const filters = []
  if (shape.grayscale) filters.push('grayscale(1)')
  if (shape.brightness) filters.push(`brightness(${100 + shape.brightness}%)`)
  if (shape.contrast) filters.push(`contrast(${100 + shape.contrast}%)`)
  return filters.join(' ') || 'none'
}

export interface LinearGradient {
  angle: number
  scaled: boolean
  stops: { pos: number; color: string; alpha: number }[]
}

export function gradientCss(gradient: LinearGradient, pres: Presentation) {
  const radians = gradient.angle * Math.PI / 10800000
  const angle = gradient.scaled ? Math.atan2(Math.sin(radians) * pres.slideH, Math.cos(radians) * pres.slideW) : radians
  const stops = gradient.stops.map(({ color, alpha, pos }) => {
    const opacity = Math.round(255 * alpha / 100000).toString(16).padStart(2, '0')
    return `${color}${opacity} ${pos / 1000}%`
  })
  return `linear-gradient(${90 + angle * 180 / Math.PI}deg, ${stops.join(', ')})`
}

export interface Slide {
  id: string
  shapes: Shape[]
  notes?: string
  background?: string
  gradient?: LinearGradient
  backgroundImage?: { part: string; url: string; fillXml: string }
  sourceBackground?: { color?: string; xml: string }
  colorMapXml?: string
  part?: string
  raw?: string
}

export interface Presentation {
  slideW: number
  slideH: number
  slides: Slide[]
  format: string
}

let seq = 0
export const uid = (p = 's'): string => `${p}${++seq}_${Math.random().toString(36).slice(2, 7)}`

export const EMU_PER_PX = 914400 / 96
export const px = (emu: number): number => emu / EMU_PER_PX
export const emu = (pxv: number): number => Math.round(pxv * EMU_PER_PX)

export const newSlide = (): Slide => ({ id: uid('sl'), shapes: [] })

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
