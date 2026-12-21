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
  const fill = kid(el, 'solidFill')
  const color = theme.color(fill)
  if (color) r.color = color
  if (direct && fill && kid(fill, 'schemeClr')) r.themeColor = { resolved: color, xml: serializeXml(fill) }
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
  if (algn) style.align = algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : 'left'
  if (kid(props, 'buNone')) style.bullet = false
  else if (kid(props, 'buChar') || kid(props, 'buAutoNum')) style.bullet = true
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

function readXfrm(spPr: El | undefined): { x: number; y: number; w: number; h: number; rot?: number } {
  const xfrm = spPr && kid(spPr, 'xfrm')
  const off = xfrm && kid(xfrm, 'off'); const ext = xfrm && kid(xfrm, 'ext')
  return {
    x: +(at(off, 'x') || 0), y: +(at(off, 'y') || 0),
    w: +(at(ext, 'cx') || 0), h: +(at(ext, 'cy') || 0),
    rot: xfrm && at(xfrm, 'rot') ? +at(xfrm, 'rot')! / 60000 : undefined,
  }
}

function readFillLine(spPr: El | undefined): { fill: Shape['fill']; line: Shape['line'] } {
  let fill: Shape['fill'] = undefined
  let line: Shape['line'] = undefined
  if (!spPr) return { fill, line }
  if (kid(spPr, 'noFill')) fill = null
  const sf = kid(spPr, 'solidFill')
  if (sf) { const c = kid(sf, 'srgbClr'); if (c) fill = { color: ('#' + at(c, 'val')).toLowerCase() } }
  const ln = kid(spPr, 'ln')
  if (ln) {
    if (kid(ln, 'noFill')) line = null
    else {
      const lsf = kid(ln, 'solidFill'); const lc = lsf && kid(lsf, 'srgbClr')
      line = { color: lc ? ('#' + at(lc, 'val')).toLowerCase() : '#000000', width: +(at(ln, 'w') || 12700) / 12700 }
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

type Geometry = ReturnType<typeof readXfrm>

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
    result.slots.set(ph.idx ?? 0, { geometry: geometry ?? parent?.geometry, styles: [styles && kid(styles, group), parent?.style, style] })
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
  const geo = readXfrm(spPr)
  const transform = spPr && kid(spPr, 'xfrm')
  if (placeholder && !transform) {
    placeholder.inherited = slot?.geometry ?? { ...geo }
    Object.assign(geo, placeholder.inherited)
  }
  if (tag === 'pic') {
    const blip = deep(el, 'blip')
    const image = embeddedImage(pkg, part, blip)
    const flipH = ['1', 'true'].includes(at(transform, 'flipH') ?? '')
    const flipV = ['1', 'true'].includes(at(transform, 'flipV') ?? '')
    const fill = kid(el, 'blipFill')
    const rect = fill && kid(fill, 'srcRect')
    const edge = (key: string) => {
      const value = at(rect, key)
      return value?.endsWith('%') ? Math.round(parseFloat(value) * 1000) : Number(value)
    }
    const lum = blip && kid(blip, 'lum')
    const percent = (value: string | null) => value?.endsWith('%') ? parseFloat(value) : Number(value) / 1000
    return {
      id: uid('sh'), kind: 'pic', ...geo, image, name, placeholder, flipH, flipV,
      crop: rect && { l: edge('l'), t: edge('t'), r: edge('r'), b: edge('b') },
      brightness: percent(at(lum, 'bright')), contrast: percent(at(lum, 'contrast')),
      grayscale: !!(blip && kid(blip, 'grayscl')), blipFillXml: fill && serializeXml(fill),
    }
  }
  if (tag === 'sp' || tag === 'cxnSp') {
    const prst = spPr && kid(spPr, 'prstGeom')
    const { fill, line } = readFillLine(spPr)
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
          if (image) backgrounds.set(fill, { part: image.part, url: image.url, fillXml: serializeXml(fill) })
        }
        slide.backgroundImage = backgrounds.get(fill)
      }
      slide.background = background.color
      slide.gradient = background.gradient
      slide.sourceBackground = { color: slide.background, xml: bg ? serializeXml(bg) : '' }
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
