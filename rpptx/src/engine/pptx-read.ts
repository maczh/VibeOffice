/* PPTX → model. Reads presentation + slides; images become blob URLs; unsupported shapes keep raw XML. */
import { Package, NS, serializeXml } from '@voffice/react-shared'
import { slideTheme, type SlideTheme } from './theme'
import type { TextStyle } from './model'
import type { El } from '@voffice/react-shared'
import { type Presentation, type Slide, type Shape, type Para, type Run, type RPr, newSlide, uid } from './model'

const P = NS.p, A = NS.a, R = NS.r
const kids = (el: El, l: string): El[] => el.children.filter((c) => c.localName === l)
const kid = (el: El, l: string): El | undefined => el.children.find((c) => c.localName === l)
const at = (el: El | undefined, n: string): string | null => (el ? el.getAttribute(n) : null)
const deep = (el: El, l: string): El | undefined => el.getElementsByTagNameNS('*', l)[0]

function serializeRaw(el: El): string {
  const attrs = el.attributes.map((a) => ` ${a.name}="${a.value.replace(/"/g, '&quot;')}"`).join('')
  const inner = el.childNodes.map((n) => n.nodeType === 3 ? (n as { data: string }).data.replace(/&/g, '&amp;').replace(/</g, '&lt;') : serializeRaw(n as El)).join('')
  return `<${el.nodeName}${attrs}>${inner}</${el.nodeName}>`
}

function readRPr(el: El | undefined, theme: SlideTheme, direct = true): RPr | undefined {
  if (!el) return undefined
  const r: RPr = {}
  const sz = at(el, 'sz'); if (sz) r.size = +sz / 100
  if (at(el, 'b') !== null) r.bold = ['1', 'true'].includes(at(el, 'b')!)
  if (at(el, 'i') !== null) r.italic = ['1', 'true'].includes(at(el, 'i')!)
  if (at(el, 'u')) r.underline = at(el, 'u') !== 'none'
  const strike = at(el, 'strike')
  if (strike === 'noStrike' || strike === 'sngStrike' || strike === 'dblStrike') r.strike = strike
  const fill = kid(el, 'solidFill')
  const color = theme.color(fill)
  if (color) r.color = color
  if (direct && fill && (kid(fill, 'schemeClr') || kid(fill, 'hslClr') || kid(fill, 'scrgbClr') || fill.children[0]?.children.length)) r.themeColor = { resolved: color, xml: serializeXml(fill) }
  const lang = at(el, 'lang'), altLang = at(el, 'altLang')
  if (lang) r.lang = lang
  if (altLang) r.altLang = altLang
  const ea = at(kid(el, 'ea'), 'typeface')
  if (ea) r.ea = theme.eastAsian(ea)
  const font = at(kid(el, 'latin'), 'typeface')
  if (font) {
    r.font = theme.font(font)
    if (direct && font !== r.font) r.themeFont = { resolved: r.font, token: font }
  }
  return Object.keys(r).length ? r : undefined
}

function applyStyle(style: TextStyle, props: El | undefined, theme: SlideTheme) {
  if (!props) return
  const algn = at(props, 'algn')
  if (algn) style.align = algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : algn === 'just' ? 'justify' : 'left'
  const tabs = kid(props, 'tabLst')
  if (tabs) style.tabs = kids(tabs, 'tab').map(tab => {
    const align = at(tab, 'algn')
    return { pos: Number(at(tab, 'pos')), align: align === 'ctr' || align === 'r' || align === 'dec' ? align : 'l' }
  })
  for (const key of ['marL', 'marR', 'indent', 'defTabSz'] as const) {
    const raw = at(props, key)
    if (raw !== null) style[key] = Number(raw)
  }
  for (const key of ['lnSpc', 'spcBef', 'spcAft'] as const) {
    const spacing = kid(props, key)?.children[0]
    const unit = spacing?.localName, raw = at(spacing, 'val')
    if (raw === null || (unit !== 'spcPts' && unit !== 'spcPct')) continue
    const value = raw.endsWith('%') ? Math.round(parseFloat(raw) * 1000) : Number(raw)
    if (Number.isFinite(value)) style[key] = { unit, value }
  }
  const number = kid(props, 'buAutoNum'), char = at(kid(props, 'buChar'), 'char')
  if (kid(props, 'buNone')) {
    style.bullet = false
    delete style.marker
  } else if (number) {
    const start = at(number, 'startAt')
    style.bullet = true
    style.marker = { type: at(number, 'type') ?? 'arabicPeriod', startAt: start === null ? undefined : Number(start) }
  } else if (char) {
    style.bullet = true
    style.marker = { char }
  }
  const defaults = readRPr(kid(props, 'defRPr'), theme, 'runs' in style)
  if (defaults) style.defaults = { ...style.defaults, ...defaults }
}

function readText(body: El | undefined, sources: (El | undefined)[], theme: SlideTheme): Para[] {
  const paragraphs = body ? kids(body, 'p') : []
  return (paragraphs.length ? paragraphs : [undefined]).flatMap(p => {
    const para: Para = { runs: [] }
    const props = p && kid(p, 'pPr')
    const level = at(props, 'lvl')
    if (level !== null) para.lvl = +level
    const inherited: TextStyle = {}
    for (const source of sources) {
      if (!source) continue
      applyStyle(inherited, kid(source, 'defPPr'), theme)
      applyStyle(inherited, kid(source, `lvl${(para.lvl ?? 0) + 1}pPr`), theme)
    }
    if (Object.keys(inherited).length) para.inherited = inherited
    if (!p) return para.inherited ? [para] : []
    applyStyle(para, props, theme)
    for (const r of kids(p, 'r')) {
      para.runs.push({ text: kid(r, 't')?.textContent || '', rPr: readRPr(kid(r, 'rPr'), theme) })
    }
    const endPr = kid(p, 'endParaRPr')
    if (!para.runs.length && endPr) para.runs.push({ text: '', rPr: readRPr(endPr, theme) })
    return [para]
  })
}

function readXfrm(spPr: El | undefined): Geometry {
  const xfrm = spPr && kid(spPr, 'xfrm')
  const off = xfrm && kid(xfrm, 'off'), ext = xfrm && kid(xfrm, 'ext')
  const geo: Geometry = {}
  if (off) { geo.x = Number(at(off, 'x')); geo.y = Number(at(off, 'y')) }
  if (ext) { geo.w = Number(at(ext, 'cx')); geo.h = Number(at(ext, 'cy')) }
  const rot = at(xfrm, 'rot')
  if (rot !== null) geo.rot = Number(rot) / 60000
  for (const key of ['flipH', 'flipV'] as const) {
    const value = at(xfrm, key)
    if (value !== null) geo[key] = value === '1' || value === 'true'
  }
  return geo
}

function readFillLine(spPr: El | undefined, theme: SlideTheme): { fill: Shape['fill']; line: Shape['line'] } {
  function solid(node: El) {
    const color = theme.color(node) ?? '#000000'
    const rgb = kid(node, 'srgbClr')
    return rgb && !rgb.children.length ? { color } : { color, themeColor: { resolved: color, xml: serializeXml(node) } }
  }
  let fill: Shape['fill'] = undefined
  let line: Shape['line'] = undefined
  if (!spPr) return { fill, line }
  if (kid(spPr, 'noFill')) fill = null
  const sf = kid(spPr, 'solidFill')
  if (sf) fill = solid(sf)
  const ln = kid(spPr, 'ln')
  if (ln) {
    if (kid(ln, 'noFill')) line = null
    else {
      const lsf = kid(ln, 'solidFill')
      line = { ...(lsf ? solid(lsf) : { color: '#000000' }), width: +(at(ln, 'w') || 12700) / 12700 }
      const dash = kid(ln, 'prstDash'); if (dash) line.dash = at(dash, 'val') || undefined
    }
  }
  return { fill, line }
}

function readPlaceholder(el: El | undefined): Shape['placeholder'] {
  const nvPr = el && kid(el, 'nvPr')
  const ph = nvPr && kid(nvPr, 'ph')
  if (!ph) return undefined
  const type = at(ph, 'type') || 'obj'
  const idx = at(ph, 'idx')
  return idx === null ? { type } : { type, idx: +idx }
}

type Geometry = NonNullable<NonNullable<Shape['placeholder']>['inherited']>

interface Layout {
  part: string
  masterPart?: string
  themePart?: string
  root: El
  master?: El
  theme?: El
  slots: Map<number, { geometry?: Geometry; styles: (El | undefined)[] }>
}

function readLayout(pkg: Package, slide: string, cache: Map<string, Layout>) {
  function related(part: string, kind: string) {
    const target = pkg.relsOf(part).find(r => r.type.endsWith('/' + kind))?.target
    if (!target) return
    const path = target.startsWith('/') ? target.slice(1) : resolve(part, target)
    if (pkg.has(path)) return path
  }
  function placeholders(part: string) {
    const content = kid(pkg.xml(part), 'cSld')
    const tree = content && kid(content, 'spTree')
    return (tree?.children ?? []).flatMap(el => {
      const ph = readPlaceholder(kid(el, 'nvSpPr') ?? kid(el, 'nvPicPr'))
      const props = kid(el, 'spPr')
      const body = kid(el, 'txBody')
      return ph ? [{ ph, style: body && kid(body, 'lstStyle'), geometry: props && kid(props, 'xfrm') ? readXfrm(props) : undefined }] : []
    })
  }
  const layout = related(slide, 'slideLayout')
  if (!layout) return
  const cached = cache.get(layout)
  if (cached) return cached
  const master = related(layout, 'slideMaster')
  const parents = master ? placeholders(master) : []
  const theme = master && related(master, 'theme')
  const result: Layout = { part: layout, masterPart: master, themePart: theme, root: pkg.xml(layout), master: master ? pkg.xml(master) : undefined, theme: theme ? pkg.xml(theme) : undefined, slots: new Map() }
  const styles = result.master && kid(result.master, 'txStyles')
  for (const { ph, geometry, style } of placeholders(layout)) {
    // Slides match layouts by index; layouts match masters by role.
    const role = ph.type === 'ctrTitle' ? 'title' : ['obj', 'subTitle'].includes(ph.type) ? 'body' : ph.type
    const parent = parents.find(p => p.ph.type === role)
    const group = role === 'title' ? 'titleStyle' : role === 'body' ? 'bodyStyle' : 'otherStyle'
    result.slots.set(ph.idx ?? 0, { geometry: { ...parent?.geometry, ...geometry }, styles: [styles && kid(styles, group), parent?.style, style] })
  }
  cache.set(layout, result)
  return result
}

function readShape(el: El, pkg: Package, part: string, theme: SlideTheme, layout?: Layout): Shape | null {
  const tag = el.localName
  const nv = kid(el, 'nvSpPr') || kid(el, 'nvPicPr') || kid(el, 'nvCxnSpPr') || kid(el, 'nvGraphicFramePr')
  const cNvPr = nv && kid(nv, 'cNvPr')
  const name = at(cNvPr, 'name') || ''
  const spPr = kid(el, 'spPr')
  const placeholder = readPlaceholder(nv)
  const slot = placeholder && layout?.slots.get(placeholder.idx ?? 0)
  const direct = readXfrm(spPr)
  const inherited: Geometry = { x: 0, y: 0, w: 0, h: 0, ...slot?.geometry }
  for (const key of Object.keys(direct) as (keyof Geometry)[]) delete inherited[key]
  if (placeholder && Object.keys(inherited).length) placeholder.inherited = inherited
  const geo = { x: 0, y: 0, w: 0, h: 0, ...inherited, ...direct }
  if (tag === 'pic') {
    const blip = deep(el, 'blip')
    const image = embeddedImage(pkg, part, blip)
    const fill = kid(el, 'blipFill')
    const effects = readEffects(blip, theme)
    return {
      id: uid('sh'), kind: 'pic', ...geo, image, name, placeholder,
      crop: readCrop(fill),
      ...effects, blipFillXml: fill && serializeXml(fill),
    }
  }
  if (tag === 'sp' || tag === 'cxnSp') {
    const prst = spPr && kid(spPr, 'prstGeom')
    const { fill, line } = readFillLine(spPr, theme)
    const body = kid(el, 'txBody')
    const list = body && kid(body, 'lstStyle')
    const masterStyles = layout?.master && kid(layout.master, 'txStyles')
    const group = placeholder?.type === 'title' || placeholder?.type === 'ctrTitle' ? 'titleStyle' : placeholder ? 'bodyStyle' : 'otherStyle'
    const sources = slot?.styles ?? [masterStyles && kid(masterStyles, group)]
    const shape: Shape = {
      id: uid('sh'), kind: tag === 'cxnSp' ? 'cxnSp' : 'sp', ...geo,
      preset: at(prst, 'prst') || (tag === 'cxnSp' ? 'line' : 'rect'),
      fill, line, name, placeholder,
      listStyleXml: list?.children.length ? serializeXml(list) : undefined,
      text: body || placeholder ? readText(body, [...sources, list], theme) : [],
    }
    return shape
  }
  // graphicFrame (table/chart) or unknown: keep raw
  return { id: uid('sh'), kind: 'graphicFrame', ...geo, raw: serializeRaw(el), name }
}

function fraction(value: string | null, fallback = 0) {
  if (value === null) return fallback
  const result = value.endsWith('%') ? parseFloat(value) / 100 : Number(value) / 100000
  return Number.isFinite(result) ? result : fallback
}

function readEffects(blip: El | undefined, theme: SlideTheme) {
  const duo = blip && kid(blip, 'duotone')
  const dark = theme.color(duo?.children[0]), light = theme.color(duo?.children[1])
  const duotone: [string, string] | undefined = dark && light ? [dark, light] : undefined
  const lum = blip && kid(blip, 'lum'), alpha = blip && kid(blip, 'alphaModFix')
  const binary = blip && kid(blip, 'biLevel')
  return {
    duotone, sourceDuotone: duotone?.slice() as typeof duotone,
    threshold: binary && fraction(at(binary, 'thresh'), 0.5),
    brightness: fraction(at(lum, 'bright')) * 100, contrast: fraction(at(lum, 'contrast')) * 100,
    grayscale: !!(blip && kid(blip, 'grayscl')), opacity: fraction(at(alpha, 'amt'), 1),
  }
}

function exifResolution(data: DataView) {
  if (data.byteLength < 10) return
  const order = data.getUint16(0), little = order === 0x4949
  if (!little && order !== 0x4d4d) return
  const u16 = (i: number) => data.getUint16(i, little)
  const u32 = (i: number) => data.getUint32(i, little)
  if (u16(2) !== 42) return
  const directory = u32(4)
  if (directory < 8 || directory + 2 > data.byteLength) return
  const count = u16(directory)
  if (directory + 2 + count * 12 > data.byteLength) return
  let x = 0, y = 0, units = 2
  for (let index = 0; index < count; index++) {
    const entry = directory + 2 + index * 12
    const tag = u16(entry), type = u16(entry + 2)
    if (u32(entry + 4) !== 1) continue
    if (tag === 0x128 && type === 3) units = u16(entry + 8)
    if ((tag !== 0x11a && tag !== 0x11b) || type !== 5) continue
    const offset = u32(entry + 8)
    if (offset + 8 > data.byteLength || !u32(offset + 4)) continue
    const value = u32(offset) / u32(offset + 4)
    if (tag === 0x11a) x = value
    else y = value
  }
  const factor = units === 2 ? 1 : units === 3 ? 2.54 : 0
  if (factor && x && y) return [x * factor, y * factor]
}

function imageSize(bytes: Uint8Array, dpi: number) {
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  let dpiX = 0, dpiY = 0
  const size = (w: number, h: number) => [w * 96 / (dpi || dpiX || 96), h * 96 / (dpi || dpiY || 96)]
  if (bytes.length >= 24 && data.getUint32(0) === 0x89504e47) {
    for (let i = 8; i + 12 <= bytes.length; ) {
      const length = data.getUint32(i), type = data.getUint32(i + 4)
      if (i + length + 12 > bytes.length || type === 0x49444154) break
      if (type === 0x70485973 && length === 9 && bytes[i + 16] === 1) {
        dpiX = data.getUint32(i + 8) * 0.0254
        dpiY = data.getUint32(i + 12) * 0.0254
        break
      }
      i += length + 12
    }
    return size(data.getUint32(16), data.getUint32(20))
  }
  if (bytes.length >= 10 && bytes[0] === 71 && bytes[1] === 73 && bytes[2] === 70) return size(data.getUint16(6, true), data.getUint16(8, true))
  if (bytes[0] === 255 && bytes[1] === 216) {
    let exif: number[] | undefined
    for (let i = 2; i + 8 < bytes.length && bytes[i] === 255; ) {
      const marker = bytes[i + 1], length = data.getUint16(i + 2)
      if (length < 2 || i + 2 + length > bytes.length || marker === 218 || marker === 217) break
      if (marker === 224 && length >= 16 && data.getUint32(i + 4) === 0x4a464946) {
        const units = bytes[i + 11] === 1 ? 1 : bytes[i + 11] === 2 ? 2.54 : 0
        dpiX = data.getUint16(i + 12) * units
        dpiY = data.getUint16(i + 14) * units
      }
      if (marker === 225 && length >= 18 && data.getUint32(i + 4) === 0x45786966 && data.getUint16(i + 8) === 0) {
        exif ??= exifResolution(new DataView(bytes.buffer, bytes.byteOffset + i + 10, length - 8))
      }
      if (marker >= 192 && marker <= 195 && length >= 7) {
        if (exif) [dpiX, dpiY] = exif
        return size(data.getUint16(i + 7), data.getUint16(i + 5))
      }
      i += 2 + length
    }
  }
}

function readTile(tile: El, bytes: Uint8Array, crop: Shape['crop'], dpi: number) {
  const size = imageSize(bytes, Number.isFinite(dpi) && dpi > 0 ? dpi : 0)
  if (!size) return
  const w = size[0] * fraction(at(tile, 'sx'), 1) * (crop ? 1 - (crop.l + crop.r) / 100000 : 1)
  const h = size[1] * fraction(at(tile, 'sy'), 1) * (crop ? 1 - (crop.t + crop.b) / 100000 : 1)
  if (w <= 0 || h <= 0) return
  return { w, h, tx: Number(at(tile, 'tx')), ty: Number(at(tile, 'ty')), align: at(tile, 'algn') ?? 'tl', flip: at(tile, 'flip') ?? 'none' }
}

function readCrop(fill?: El, name = 'srcRect'): Shape['crop'] {
  const rect = fill && kid(fill, name)
  if (!rect) return
  const edge = (key: string) => {
    const value = at(rect, key)
    return value?.endsWith('%') ? Math.round(parseFloat(value) * 1000) : Number(value)
  }
  return { l: edge('l'), t: edge('t'), r: edge('r'), b: edge('b') }
}

function embeddedImage(pkg: Package, part: string, blip?: El): Shape['image'] {
  const rId = blip?.getAttributeNS(R, 'embed') || at(blip, 'r:embed')
  if (!rId) return
  const rel = pkg.rel(part, rId)
  if (!rel || rel.mode === 'External' || !rel.type.endsWith('/image')) return
  const target = rel.target.startsWith('/') ? rel.target.slice(1) : resolve(part, rel.target)
  const bytes = pkg.bytes(target)
  if (!bytes) return
  const ext = target.split('.').pop()?.toLowerCase() || 'png'
  const type = pkg.type(target) || (ext === 'jpg' ? 'image/jpeg' : 'image/' + ext)
  return { part: target, rId, url: URL.createObjectURL(new Blob([bytes as BlobPart], { type })) }
}

function resolve(part: string, target: string): string {
  const base = part.includes('/') ? part.slice(0, part.lastIndexOf('/') + 1) : ''
  const out: string[] = []
  for (const s of (base + target).split('/')) { if (s === '.' || s === '') continue; if (s === '..') out.pop(); else out.push(s) }
  return out.join('/')
}

export interface PptxReadResult { pres: Presentation; pkg: Package; slideParts: string[] }

export async function readPptx(bytes: Uint8Array | ArrayBuffer): Promise<PptxReadResult> {
  const pkg = await Package.open(bytes)
  const presRoot = pkg.xml('ppt/presentation.xml')
  const sldSz = kid(presRoot, 'sldSz')
  const pres: Presentation = {
    slideW: +(at(sldSz, 'cx') || 12192000), slideH: +(at(sldSz, 'cy') || 6858000),
    slides: [], format: pkg.variant('pptx'),
  }
  const rels = pkg.relsOf('ppt/presentation.xml')
  const sldIdLst = kid(presRoot, 'sldIdLst')
  const slideParts: string[] = []
  const ids = sldIdLst ? kids(sldIdLst, 'sldId') : []
  const layouts = new Map<string, Layout>()
  const backgrounds = new Map<El, Slide['backgroundImage']>()
  for (const sid of ids) {
    const rid = sid.getAttributeNS(R, 'id') || at(sid, 'r:id') || ''
    const rel = rels.find((r) => r.id === rid)
    if (!rel) continue
    const part = rel.target.startsWith('/') ? rel.target.slice(1) : resolve('ppt/presentation.xml', rel.target)
    slideParts.push(part)
    const slide = newSlide()
    slide.part = part
    if (pkg.has(part)) {
      const root = pkg.xml(part)
      const cSld = kid(root, 'cSld')
      const layout = readLayout(pkg, part, layouts)
      const theme = slideTheme(root, layout?.root, layout?.master, layout?.theme)
      const bg = cSld && kid(cSld, 'bg')
      const inheritedBg = (parent?: El) => parent && kid(parent, 'cSld')?.children.find(c => c.localName === 'bg')
      const layoutBg = inheritedBg(layout?.root)
      const background = theme.background(bg ?? layoutBg ?? inheritedBg(layout?.master))
      const fill = background.picture
      if (fill) {
        const owner = background.fromTheme ? layout?.themePart : bg ? part : layoutBg ? layout?.part : layout?.masterPart
        if (owner && !backgrounds.has(fill)) {
          const image = embeddedImage(pkg, owner, kid(fill, 'blip'))
          const tile = kid(fill, 'tile'), crop = readCrop(fill)
          if (image) backgrounds.set(fill, {
            part: image.part, url: image.url, fillXml: serializeXml(fill), crop,
            stretch: readCrop(kid(fill, 'stretch'), 'fillRect'),
            tiled: !!tile, tile: tile && readTile(tile, pkg.bytes(image.part)!, crop, Number(at(fill, 'dpi'))),
          })
        }
        const image = backgrounds.get(fill)
        if (image) slide.backgroundImage = { ...image, ...readEffects(kid(fill, 'blip'), theme), crop: image.crop && { ...image.crop } }
      }
      slide.background = background.color
      slide.gradient = background.gradient
      slide.sourceBackground = { color: slide.background, xml: bg ? serializeXml(bg) : '', crop: fill && backgrounds.get(fill)?.crop, effects: fill && readEffects(kid(fill, 'blip'), theme) }
      const mapping = kid(root, 'clrMapOvr')
      slide.colorMapXml = mapping ? serializeXml(mapping) : ''
      const spTree = cSld && kid(cSld, 'spTree')
      if (spTree) for (const child of spTree.children) {
        if (['sp', 'pic', 'cxnSp', 'graphicFrame'].includes(child.localName)) {
          const sh = readShape(child, pkg, part, theme, layout)
          if (sh) slide.shapes.push(sh)
        }
      }
      // notes
      const notesRel = pkg.relsOf(part).find((r) => r.type.endsWith('/notesSlide'))
      if (notesRel) {
        const np = resolve(part, notesRel.target)
        if (pkg.has(np)) {
          const nroot = pkg.xml(np)
          const tx = deep(nroot, 'txBody')
          if (tx) slide.notes = kids(tx, 'p').map((p) => kids(p, 'r').map((r) => kid(r, 't')?.textContent || '').join('')).join('\n')
        }
      }
    }
    pres.slides.push(slide)
  }
  if (!pres.slides.length) { pres.slides.push(newSlide()); slideParts.push('ppt/slides/slide1.xml') }
  return { pres, pkg, slideParts }
}
