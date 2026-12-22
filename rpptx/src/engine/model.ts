/* VPptx presentation model. Shapes carry EMU geometry; text is paragraphs of runs.
 * Unmodelable shapes keep raw XML for lossless write-back. */

export interface RPr {
  bold?: boolean; italic?: boolean; underline?: boolean; size?: number; color?: string; font?: string
  strike?: 'noStrike' | 'sngStrike' | 'dblStrike'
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
type Spacing = { unit: 'spcPts' | 'spcPct'; value: number }
export interface TextStyle {
  align?: 'left' | 'center' | 'right' | 'justify'
  marL?: number
  marR?: number
  indent?: number
  defTabSz?: number
  tabs?: { pos: number; align: 'l' | 'ctr' | 'r' | 'dec' }[]
  lnSpc?: Spacing
  spcBef?: Spacing
  spcAft?: Spacing
  bullet?: boolean
  marker?: { char: string } | { type: string; startAt?: number }
  defaults?: RPr
}
export interface Para extends TextStyle { runs: Run[]; lvl?: number; inherited?: TextStyle }

export function styledParagraph(p: Para): Para {
  if (!p.inherited && !p.defaults) return p
  const defaults = { ...p.inherited?.defaults, ...p.defaults }
  return { ...p.inherited, ...p, defaults, runs: p.runs.map(r => ({ ...r, rPr: { ...defaults, ...r.rPr } })) }
}
let canvas: CanvasRenderingContext2D | null | undefined
function metrics(run: Run, defaults?: RPr) {
  if (typeof document === 'undefined') return
  if (canvas === undefined) canvas = document.createElement('canvas').getContext('2d')
  if (!canvas) return
  const props = run.rPr ?? defaults
  const family = fontFamily(props, run.text) ?? 'Calibri, Carlito, sans-serif'
  canvas.font = `${props?.italic ? 'italic ' : ''}${props?.bold ? 'bold ' : ''}${props?.size ?? defaults?.size ?? 18}pt ${family}`
  return canvas.measureText(run.text || 'Mg')
}

function decimalSeparator(runs: Run[], defaults?: RPr) {
  const lang = runs.find(run => run.rPr?.lang)?.rPr?.lang ?? defaults?.lang
  if (lang) {
    try {
      return new Intl.NumberFormat(lang).formatToParts(1.5).find(part => part.type === 'decimal')?.value ?? '.'
    } catch {
      // Office may supply a language tag that Intl does not recognize.
    }
  }
  const text = runs.map(run => run.text).join('')
  return text.match(/[.,٫]/g)?.at(-1) ?? '.'
}

export function tabFields(p: Para & { prefix?: string }, innerWidth = Infinity) {
  if (!p.runs.some(run => run.text.includes('\t'))) return [{ runs: p.runs, style: undefined }]
  const fields: Run[][] = [[]]
  for (const run of p.runs) {
    run.text.split('\t').forEach((text, i) => {
      if (i) fields.push([])
      if (text) fields[fields.length - 1].push({ ...run, text })
    })
  }
  const margin = p.marL ?? (p.lvl ?? 0) * 18 * EMU_PER_PX
  let pos = margin + (p.indent ?? 0)
  const step = p.defTabSz && p.defTabSz > 0 ? p.defTabSz : 914400
  const stops = [...(p.tabs ?? [])].sort((a, b) => a.pos - b.pos)
  const width = (runs: Run[]) => emu(runs.reduce((sum, run) => sum + (run.text ? metrics(run, p.defaults)?.width ?? 0 : 0), 0))
  const limit = Math.max(margin + 1, emu(innerWidth) - (p.marR ?? 0))
  let next = 0, end = pos, row = 1
  return fields.flatMap((runs, i) => {
    const length = width(runs) + (!i && p.prefix ? width([{ text: p.prefix }]) : 0)
    const separator = decimalSeparator(runs, p.defaults)
    const index = runs.findIndex(run => run.text.includes(separator))
    const split = index < 0 ? 0 : runs[index].text.indexOf(separator)
    const integer = index < 0 ? runs : [...runs.slice(0, index), { ...runs[index], text: runs[index].text.slice(0, split) }]
    let stop: typeof stops[number] | undefined, offset = 0
    if (i) {
      while (next < stops.length) {
        const candidate = stops[next++]
        if (candidate.pos <= Math.max(pos, end)) continue
        const shift = candidate.align === 'ctr' ? length / 2 : candidate.align === 'r' ? length : candidate.align === 'dec' ? width(integer) : 0
        if (candidate.pos - shift < end) continue
        stop = candidate
        offset = shift
        break
      }
      pos = stop?.pos ?? (Math.floor(Math.max(pos, end) / step) + 1) * step
    }
    if (i && (pos >= limit || (offset && pos - offset + length > limit))) {
      row++
      next = 0
      pos = margin
      offset = 0
      stop = undefined
    }
    end = pos - offset + length
    const field = (parts: Run[], shift: number) => ({ runs: parts, style: {
      gridArea: `${row} / 1`, justifySelf: 'start', marginLeft: `${px(pos - margin)}px`, textIndent: '0px',
      transform: `translateX(-${shift}%)`, whiteSpace: shift ? 'pre' as const : 'pre-wrap' as const,
      minWidth: '0px', overflowWrap: 'anywhere' as const, width: shift ? 'max-content' : 'auto',
    } })
    if (stop?.align === 'dec' && index >= 0) {
      const run = runs[index]
      return [field(integer, 100), field([{ ...run, text: run.text.slice(split) }, ...runs.slice(index + 1)], 0)]
    }
    return [field(runs, stop?.align === 'ctr' ? 50 : stop && stop.align !== 'l' ? 100 : 0)]
  })
}

export function paragraphStyle(p: Para) {
  const line = p.lnSpc
  let lineHeight = 'normal'
  if (line?.unit === 'spcPts') lineHeight = `${line.value / 100}pt`
  else if (line) {
    let ascent = 0, descent = 0
    for (const run of p.runs.length ? p.runs : [{ text: '' }]) {
      const m = metrics(run, p.defaults)
      if (!m) continue
      ascent = Math.max(ascent, m.fontBoundingBoxAscent ?? m.actualBoundingBoxAscent)
      descent = Math.max(descent, m.fontBoundingBoxDescent ?? m.actualBoundingBoxDescent)
    }
    const ratio = line.value / 100000
    lineHeight = ascent + descent > 0 ? `${(ascent + descent) * ratio}px` : String(1.15 * ratio)
  }
  const gap = (spacing?: Spacing) => {
    if (!spacing) return '0px'
    if (spacing.unit === 'spcPts') return `${spacing.value / 100}pt`
    return `${spacing.value / 100000}lh`
  }
  return {
    ...(p.runs.some(run => run.text.includes('\t')) ? { display: 'grid', gridTemplateColumns: 'minmax(0, 1fr)', alignItems: 'baseline' } : {}),
    textAlign: p.align ?? 'left',
    fontSize: `${p.defaults?.size ?? 18}pt`,
    lineHeight,
    minHeight: '1lh',
    paddingLeft: `${p.marL === undefined ? (p.lvl ?? 0) * 18 : px(p.marL)}px`,
    paddingRight: `${px(p.marR ?? 0)}px`,
    textIndent: `${px(p.indent ?? 0)}px`,
    paddingTop: gap(p.spcBef),
    paddingBottom: gap(p.spcAft),
  }
}

function numberLabel(type: string, n: number) {
  if (!Number.isSafeInteger(n) || n < 1) return '•'
  let label = String(n)
  if (type === 'circleNumDbPlain' && n <= 50) {
    return String.fromCodePoint(n <= 20 ? 0x2460 + n - 1 : n <= 35 ? 0x3251 + n - 21 : 0x32b1 + n - 36)
  }
  if (type.startsWith('arabicDb') || type.startsWith('thaiNum') || type.startsWith('hindiNum')) {
    const zero = type.startsWith('arabicDb') ? 0xff10 : type.startsWith('thaiNum') ? 0x0e50 : 0x0966
    label = label.replace(/\d/g, digit => String.fromCodePoint(zero + Number(digit)))
    if (type === 'arabicDbPeriod') return label + '．'
  } else if (/^alpha(Lc|Uc)/.test(type)) {
    label = ''
    for (let i = n; i > 0; i = Math.floor((i - 1) / 26)) label = String.fromCharCode(65 + (i - 1) % 26) + label
  } else if (/^roman(Lc|Uc)/.test(type) && n < 4000) {
    label = ''
    for (const [value, glyph] of [[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']] as const) {
      while (n >= value) { label += glyph; n -= value }
    }
  }
  if (type.includes('Lc')) label = label.toLowerCase()
  if (type.endsWith('ParenBoth')) return `(${label})`
  if (type.endsWith('ParenR')) return `${label})`
  return type.endsWith('Plain') ? label : `${label}.`
}

export function runDecoration(props?: RPr) {
  const lines = []
  if (props?.underline) lines.push('underline')
  if (props?.strike && props.strike !== 'noStrike') lines.push('line-through')
  return lines.join(' ') || undefined
}

export function displayParagraphs(paragraphs: Para[]) {
  const levels: { type: string; start: number; value: number }[] = []
  return paragraphs.map(styledParagraph).map(p => {
    const lvl = p.lvl ?? 0
    const level = Number.isInteger(lvl) && lvl >= 0 && lvl <= 8 ? lvl : 0
    levels.length = level + 1
    if (!p.bullet || !p.marker || 'char' in p.marker) {
      levels.length = level
      return { ...p, prefix: p.bullet ? (p.marker && 'char' in p.marker ? p.marker.char : '•') + ' ' : '' }
    }
    const { type, startAt } = p.marker
    const previous = levels[level]
    const start = startAt ?? (previous?.type === type ? previous.start : 1)
    const value = previous?.type === type && previous.start === start ? previous.value + 1 : start
    levels[level] = { type, start, value }
    return { ...p, prefix: numberLabel(type, value) + ' ' }
  })
}

export interface Fill { color: string; alpha?: number; themeColor?: RPr['themeColor'] }
export interface Line extends Fill { width?: number; dash?: string }

export interface Placeholder {
  type: string
  idx?: number
  inherited?: Partial<Pick<Shape, 'x' | 'y' | 'w' | 'h' | 'rot' | 'flipH' | 'flipV'>>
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
  opacity?: number
  threshold?: number
  duotone?: [string, string] | null
  sourceDuotone?: [string, string]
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

export function pictureBounds({ crop }: Pick<Shape, 'crop'>) {
  const { l, t, r, b } = crop ?? { l: 0, t: 0, r: 0, b: 0 }
  const w = 100000 - l - r, h = 100000 - t - b
  if (!(w > 0 && h > 0)) return { x: 0, y: 0, width: 1, height: 1 }
  return { x: -l / w, y: -t / h, width: 100000 / w, height: 100000 / h }
}

export function stretchFrame(rect?: Shape['crop']) {
  const { l, t, r, b } = rect ?? { l: 0, t: 0, r: 0, b: 0 }
  return { x: l / 100000, y: t / 100000, width: Math.max(0, 100000 - l - r) / 100000, height: Math.max(0, 100000 - t - b) / 100000 }
}

export type PictureEffects = Pick<Shape, 'brightness' | 'contrast' | 'grayscale' | 'opacity' | 'threshold' | 'duotone' | 'sourceDuotone'>

export function duotoneMatrix([dark, light]: [string, string]) {
  const rows = [1, 3, 5].map(i => {
    const start = parseInt(dark.slice(i, i + 2), 16) / 255
    const delta = parseInt(light.slice(i, i + 2), 16) / 255 - start
    return [0.2126 * delta, 0.7152 * delta, 0.0722 * delta, 0, start].join(' ')
  })
  return rows.join(' ') + ' 0 0 0 1 0'
}

export function pictureFilter(shape: PictureEffects, filterId?: string): string {
  const filters = []
  if (shape.duotone && filterId) filters.push(`url(#${filterId})`)
  if (shape.opacity !== undefined && shape.opacity !== 1) filters.push(`opacity(${shape.opacity})`)
  if (shape.grayscale) filters.push('grayscale(1)')
  if (shape.brightness) filters.push(`brightness(${100 + shape.brightness}%)`)
  if (shape.contrast) filters.push(`contrast(${100 + shape.contrast}%)`)
  if (shape.threshold !== undefined) {
    filters.push('grayscale(1)', `brightness(${0.5 / Math.max(0.00001, shape.threshold)})`, 'contrast(1000)')
  }
  return filters.join(' ') || 'none'
}

export interface LinearGradient {
  path?: { kind: 'circle' | 'rect' | 'shape'; focus?: NonNullable<Shape['crop']> }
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
  if (!gradient.path) return `linear-gradient(${90 + angle * 180 / Math.PI}deg, ${stops.join(', ')})`
  const { kind, focus } = gradient.path
  const x = focus ? 50 + (focus.l - focus.r) / 2000 : 50
  const y = focus ? 50 + (focus.t - focus.b) / 2000 : 50
  if (kind === 'circle') return `radial-gradient(circle farthest-corner at ${x}% ${y}%, ${stops.join(', ')})`
  const colors = gradient.stops.map(s => `<stop offset="${s.pos / 1000}%" stop-color="${s.color}" stop-opacity="${s.alpha / 100000}"/>`).join('')
  const edges = [[0, 0, 100, 0], [100, 0, 100, 100], [100, 100, 0, 100], [0, 100, 0, 0]]
  const sides = edges.map(([a, b, c, d], i) => {
    const endX = a === c ? a : x, endY = b === d ? b : y
    return `<linearGradient id="g${i}" gradientUnits="userSpaceOnUse" x1="${x}" y1="${y}" x2="${endX}" y2="${endY}">${colors}</linearGradient><path d="M${a} ${b}L${c} ${d}L${x} ${y}Z" fill="url(#g${i})"/>`
  })
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" preserveAspectRatio="none" shape-rendering="crispEdges">${sides.join('')}</svg>`
  return `url(data:image/svg+xml,${encodeURIComponent(svg).replace(/\(/g, '%28').replace(/\)/g, '%29')})`
}

export interface Tile {
  w: number; h: number; tx: number; ty: number; align: string; flip: string
}

export function resizeTile(tile: Tile, previous: Shape['crop'], crop: Shape['crop']) {
  const before = pictureBounds({ crop: previous }), after = pictureBounds({ crop })
  return { ...tile, w: tile.w * before.width / after.width, h: tile.h * before.height / after.height }
}

export function tilePattern(tile: Tile, pres: Presentation) {
  const { w, h, tx, ty, align, flip } = tile
  const x = px(tx) + (px(pres.slideW) - w) * (align.endsWith('l') ? 0 : align === 'r' || align === 'tr' || align === 'br' ? 1 : 0.5)
  const y = px(ty) + (px(pres.slideH) - h) * (align.startsWith('t') ? 0 : align.startsWith('b') ? 1 : 0.5)
  const cols = flip.includes('x') ? 2 : 1, rows = flip.includes('y') ? 2 : 1
  const transforms = []
  for (let row = 0; row < rows; row++) for (let col = 0; col < cols; col++) {
    transforms.push(`translate(${2 * col * w} ${2 * row * h}) scale(${col ? -1 : 1} ${row ? -1 : 1})`)
  }
  return { x, y, width: cols * w, height: rows * h, transforms }
}

export interface Slide {
  id: string
  copiedFrom?: string
  shapes: Shape[]
  notes?: string
  background?: string
  gradient?: LinearGradient
  backgroundImage?: PictureEffects & { part: string; url: string; fillXml: string; crop?: Shape['crop']; stretch?: Shape['crop']; tiled?: boolean; tile?: Tile }
  sourceBackground?: { color?: string; xml: string; crop?: Shape['crop']; effects?: PictureEffects }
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
