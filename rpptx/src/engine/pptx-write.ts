/* model → PPTX. Regenerates slide parts; keeps other source parts. A brand-new deck gets a
 * minimal but Office-valid master / layout / theme / presentation part set. */
import { Package, NS, formats, newPackage, resolveTarget, type FormatInfo } from '@voffice/react-shared'
import { esc, escText, parseXml, serializeXml, mkEl, type El } from '@voffice/react-shared'
import { eastAsianFont, styledParagraph, type PictureEffects, type Presentation, type Slide, type Shape, type Para } from './model'

const P = NS.p, A = NS.a, R = NS.r
const SLIDE_NS = `xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}"`
const hex = (c: string): string => c.replace('#', '').toUpperCase()

function fillXml(f: Shape['fill'], keepLayout: boolean): string {
  if (f === null) return '<a:noFill/>'
  if (keepLayout && f?.themeColor && f.color === f.themeColor.resolved) return f.themeColor.xml
  if (f?.color) return `<a:solidFill><a:srgbClr val="${esc(hex(f.color))}"/></a:solidFill>`
  return ''
}
function lineXml(l: Shape['line'], keepLayout: boolean): string {
  if (l === null) return '<a:ln><a:noFill/></a:ln>'
  if (l?.color) return `<a:ln w="${Math.round((l.width ?? 1) * 12700)}">${fillXml(l, keepLayout)}${l.dash ? `<a:prstDash val="${esc(l.dash)}"/>` : ''}</a:ln>`
  return ''
}
function rPrXml(r: Para['runs'][number]['rPr'], keepLayout: boolean, tag = 'rPr', text = ''): string {
  if (!r) return ''
  const attrs: string[] = []
  if (r.lang) attrs.push(`lang="${esc(r.lang)}"`)
  if (r.altLang) attrs.push(`altLang="${esc(r.altLang)}"`)
  if (r.size) attrs.push(`sz="${Math.round(r.size * 100)}"`)
  if (r.bold !== undefined) attrs.push(`b="${+r.bold}"`)
  if (r.italic !== undefined) attrs.push(`i="${+r.italic}"`)
  if (r.underline !== undefined) attrs.push(`u="${r.underline ? 'sng' : 'none'}"`)
  if (r.strike) attrs.push(`strike="${esc(r.strike)}"`)
  let inner = ''
  if (keepLayout && r.themeColor && r.color === r.themeColor.resolved) inner += r.themeColor.xml
  else if (r.color) inner += `<a:solidFill><a:srgbClr val="${hex(r.color)}"/></a:solidFill>`
  const font = keepLayout && r.themeFont && r.font === r.themeFont.resolved ? r.themeFont.token : r.font
  if (font) inner += `<a:latin typeface="${esc(font)}"/>`
  const ea = keepLayout ? r.ea?.face : eastAsianFont(r, text) ?? r.ea?.face
  if (ea) inner += `<a:ea typeface="${esc(ea)}"/>`
  attrs.push('dirty="0"')
  return `<a:${tag} ${attrs.join(' ')}>${inner}</a:${tag}>`
}
function paraXml(p: Para, keepLayout: boolean): string {
  const align = p.align ? ` algn="${({ center: 'ctr', right: 'r', left: 'l', justify: 'just' })[p.align]}"` : ''
  const tabs = p.tabs ? `<a:tabLst>${p.tabs.map(tab => `<a:tab pos="${tab.pos}" algn="${esc(tab.align)}"/>`).join('')}</a:tabLst>` : ''
  const margins = (['marL', 'marR', 'indent', 'defTabSz'] as const).map(key => p[key] === undefined ? '' : ` ${key}="${p[key]}"`).join('')
  const spacing = (['lnSpc', 'spcBef', 'spcAft'] as const).map(key => {
    const spec = p[key]
    return spec ? `<a:${key}><a:${spec.unit} val="${spec.value}"/></a:${key}>` : ''
  }).join('')
  const level = p.lvl === undefined ? '' : ` lvl="${p.lvl}"`
  let bullet = ''
  if (p.bullet === false) bullet = '<a:buNone/>'
  else if (p.bullet && p.marker && 'type' in p.marker) {
    const start = p.marker.startAt === undefined ? '' : ` startAt="${p.marker.startAt}"`
    bullet = `<a:buAutoNum type="${esc(p.marker.type)}"${start}/>`
  } else if (p.bullet) bullet = `<a:buChar char="${esc(p.marker && 'char' in p.marker ? p.marker.char : '•')}"/>`
  const defaults = rPrXml(p.defaults, keepLayout, 'defRPr')
  const attrs = level + align + margins, children = spacing + bullet + tabs + defaults
  const pPr = attrs || children ? `<a:pPr${attrs}>${children}</a:pPr>` : ''
  const runs = p.runs.map((r) => `<a:r>${rPrXml(r.rPr, keepLayout, 'rPr', r.text)}<a:t>${escText(r.text)}</a:t></a:r>`).join('')
  return `<a:p>${pPr}${runs || '<a:endParaRPr lang="en-US"/>'}</a:p>`
}
function txBodyXml(s: Shape, keepLayout: boolean): string {
  const text = s.text?.length ? s.text : [{ runs: [] }]
  const paras = text.map(p => paraXml(keepLayout ? p : styledParagraph(p), keepLayout)).join('')
  return `<p:txBody><a:bodyPr wrap="square"><a:normAutofit/></a:bodyPr>${s.listStyleXml ?? '<a:lstStyle/>'}${paras}</p:txBody>`
}
function xfrmXml(s: Shape, keepLayout: boolean): string {
  const base = keepLayout ? s.placeholder?.inherited : undefined
  const off = s.x === base?.x && s.y === base?.y ? '' : `<a:off x="${Math.round(s.x)}" y="${Math.round(s.y)}"/>`
  const ext = s.w === base?.w && s.h === base?.h ? '' : `<a:ext cx="${Math.round(s.w)}" cy="${Math.round(s.h)}"/>`
  let attrs = ''
  for (const key of ['flipH', 'flipV'] as const) {
    if (s[key] !== base?.[key]) attrs += ` ${key}="${Number(!!s[key])}"`
  }
  if (s.rot !== base?.rot) attrs += ` rot="${Math.round((s.rot ?? 0) * 60000)}"`
  return attrs || off || ext ? `<a:xfrm${attrs}>${off}${ext}</a:xfrm>` : ''
}

function placeholderXml(s: Shape): string {
  const ph = s.placeholder
  if (!ph) return '<p:nvPr/>'
  return `<p:nvPr><p:ph type="${esc(ph.type)}"${ph.idx !== undefined ? ` idx="${ph.idx}"` : ''}/></p:nvPr>`
}

function pictureFill(s: Shape, rId: string, keepLayout: boolean): string {
  const fill = s.blipFillXml ? parseXml(s.blipFillXml) : parseXml(`<p:blipFill ${SLIDE_NS}><a:blip/><a:stretch><a:fillRect/></a:stretch></p:blipFill>`)
  const blip = fill.children.find(c => c.localName === 'blip')!
  const embed = blip.attributes.find(a => a.localName === 'embed')
  blip.setAttribute(embed?.name ?? 'r:embed', rId)
  writeCorrections(blip, s, keepLayout)
  return croppedFill(fill, blip, s.crop)
}

function effectsChanged(image?: PictureEffects, source?: PictureEffects) {
  return image?.duotone?.join() !== source?.duotone?.join() ||
    (['brightness', 'contrast', 'grayscale', 'opacity', 'threshold'] as const).some(key => image?.[key] !== source?.[key])
}

function writeCorrections(blip: El, s: PictureEffects, keepLayout: boolean) {
  function effect(name: string, next?: El) {
    const current = blip.children.find(c => c.localName === name)
    if (!next) return current?.remove()
    if (current) return current.replaceWith(next)
    const ext = blip.children.find(c => c.localName === 'extLst')
    if (ext) ext.replaceWith(next, ext.cloneNode(true))
    else blip.appendChild(next)
  }
  function percentage(name: string, attr: string, value: number | undefined, fallback?: number) {
    const current = blip.children.find(c => c.localName === name)
    const raw = current?.getAttribute(attr)
    const previous = raw ? (raw.endsWith('%') ? parseFloat(raw) / 100 : Number(raw) / 100000) : fallback
    if (previous === value) return
    if (value === undefined || value === fallback) return current?.remove()
    const amount = Math.round(value * 100000)
    if (current) current.setAttribute(attr, String(amount))
    else effect(name, mkEl(`a:${name}`, { [attr]: amount }))
  }
  percentage('alphaModFix', 'amt', s.opacity ?? 1, 1)
  effect('grayscl', s.grayscale ? mkEl('a:grayscl') : undefined)
  effect('lum', s.brightness || s.contrast ? mkEl('a:lum', {
    bright: Math.round((s.brightness ?? 0) * 1000), contrast: Math.round((s.contrast ?? 0) * 1000),
  }) : undefined)
  percentage('biLevel', 'thresh', s.threshold)
  if (s.duotone === null) effect('duotone')
  else if (s.duotone && (!keepLayout || s.duotone.join() !== s.sourceDuotone?.join())) {
    const duo = mkEl('a:duotone')
    for (const color of s.duotone) duo.appendChild(mkEl('a:srgbClr', { val: hex(color) }))
    effect('duotone', duo)
  }
}

function croppedFill(fill: El, blip: El, crop: Shape['crop']) {
  const rect = fill.children.find(c => c.localName === 'srcRect')
  if (!crop) rect?.remove()
  else if (!rect) blip.replaceWith(blip.cloneNode(true), mkEl('a:srcRect', crop))
  else for (const [key, value] of Object.entries(crop)) {
    const old = rect.getAttribute(key)
    const current = old?.endsWith('%') ? Math.round(parseFloat(old) * 1000) : Number(old)
    if (value !== current) rect.setAttribute(key, String(value))
  }
  return serializeXml(fill)
}

let shapeId = 1
function shapeXml(s: Shape, keepLayout: boolean): string {
  const id = ++shapeId
  if (s.raw != null) return s.raw
  if (s.kind === 'pic' && s.image) {
    const rId = s.image.rId
    return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${esc(s.name || 'Picture')}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>${placeholderXml(s)}</p:nvPicPr>` +
      pictureFill(s, rId, keepLayout) +
      `<p:spPr>${xfrmXml(s, keepLayout)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`
  }
  const tag = s.kind === 'cxnSp' ? 'p:cxnSp' : 'p:sp'
  const nvTag = s.kind === 'cxnSp' ? 'p:nvCxnSpPr' : 'p:nvSpPr'
  const cNvTag = s.kind === 'cxnSp' ? 'p:cNvCxnSpPr' : 'p:cNvSpPr'
  const geom = `<a:prstGeom prst="${esc(s.preset || 'rect')}"><a:avLst/></a:prstGeom>`
  const tx = s.kind === 'cxnSp' ? '' : txBodyXml(s, keepLayout)
  return `<${tag}><${nvTag}><p:cNvPr id="${id}" name="${esc(s.name || 'Shape')}"/><${cNvTag}/>${placeholderXml(s)}</${nvTag}>` +
    `<p:spPr>${xfrmXml(s, keepLayout)}${geom}${fillXml(s.fill, keepLayout)}${lineXml(s.line, keepLayout)}</p:spPr>${tx}</${tag}>`
}

function slideXml(slide: Slide, keepLayout: boolean, backgroundId?: string): string {
  shapeId = 1
  const source = slide.sourceBackground
  const mapping = keepLayout && slide.colorMapXml !== undefined ? slide.colorMapXml : '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
  let bg = ''
  if (!backgroundId && keepLayout && source && source.color === slide.background) bg = source.xml
  else if (slide.background) bg = `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${hex(slide.background)}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`
  else if (backgroundId && slide.backgroundImage) {
    const fill = parseXml(slide.backgroundImage.fillXml)
    const blip = fill.children.find(c => c.localName === 'blip')!
    const embed = blip.attributes.find(a => a.localName === 'embed')
    blip.setAttribute(embed?.name ?? 'r:embed', backgroundId)
    const image = slide.backgroundImage
    if (effectsChanged(image, source?.effects) || (!keepLayout && image.duotone)) {
      writeCorrections(blip, image, keepLayout)
    }
    const updated = croppedFill(fill, blip, image.crop)
    bg = keepLayout && source?.xml.includes(slide.backgroundImage.fillXml)
      ? source.xml.replace(slide.backgroundImage.fillXml, () => updated)
      : `<p:bg><p:bgPr>${updated}<a:effectLst/></p:bgPr></p:bg>`
  } else if (slide.gradient) {
    const { angle, scaled, stops } = slide.gradient
    const list = stops.map(stop => `<a:gs pos="${stop.pos}"><a:srgbClr val="${hex(stop.color)}"><a:alpha val="${stop.alpha}"/></a:srgbClr></a:gs>`).join('')
    const path = slide.gradient.path
    const direction = path ? `<a:path path="${esc(path.kind)}">${path.focus ? serializeXml(mkEl('a:fillToRect', path.focus)) : ''}</a:path>`
      : `<a:lin ang="${angle}" scaled="${+scaled}"/>`
    bg = `<p:bg><p:bgPr><a:gradFill><a:gsLst>${list}</a:gsLst>${direction}</a:gradFill><a:effectLst/></p:bgPr></p:bg>`
  }
  const shapes = slide.shapes.map((s) => shapeXml(s, keepLayout)).join('')
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:sld ${SLIDE_NS}><p:cSld>${bg}<p:spTree>` +
    `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
    shapes + `</p:spTree></p:cSld>${mapping}</p:sld>`
}

/* ---------- minimal new-deck parts ---------- */
const THEME = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<a:theme xmlns:a="${A}" name="Office Theme"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`

const MASTER = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:sldMaster ${SLIDE_NS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`

const LAYOUT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:sldLayout ${SLIDE_NS} type="blank" preserve="1"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`

const CT = {
  pres: 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
  master: 'application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml',
  layout: 'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml',
  slide: 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
  theme: 'application/vnd.openxmlformats-officedocument.theme+xml',
}

export interface PptxWriteOpts { pkg?: Package; slideParts?: string[]; format?: string; newImages?: { shapeId: string; part: string; rId: string; bytes: Uint8Array }[] }

const registeredMedia = new WeakMap<Package, WeakMap<NonNullable<Shape['image']>, string>>()

export async function writePptx(pres: Presentation, opts: PptxWriteOpts = {}): Promise<Blob> {
  const fmt: FormatInfo = formats[opts.format || pres.format || 'pptx'] || formats.pptx
  const pkg = opts.pkg || newPackage('ppt/presentation.xml', '', fmt)
  const parts = opts.pkg ? updateSlideList(pkg, pres.slides) : pres.slides.map((_, i) => `ppt/slides/slide${i + 1}.xml`)
  const media = registeredMedia.get(pkg) ?? new WeakMap<NonNullable<Shape['image']>, string>()
  registeredMedia.set(pkg, media)
  const backgrounds = new Map<string, string>()
  for (const [i, slide] of pres.slides.entries()) {
    const part = parts[i]
    const shapes = slide.shapes.slice()
    for (const [index, shape] of shapes.entries()) {
      const picture = shape.image
      if (shape.kind !== 'pic' || !picture?.url) continue
      let target = media.get(picture) ?? (picture.rId ? picture.part : '')
      if (!target || !pkg.has(target)) {
        const bytes = new Uint8Array(await (await fetch(picture.url)).arrayBuffer())
        const ext = picture.part.split('.').pop()?.toLowerCase() || 'png'
        target = 'ppt/media/' + pkg.nextMediaName(ext === 'jpg' ? 'jpeg' : ext)
        pkg.addPart(target, bytes)
        media.set(picture, target)
      }
      const links = pkg.relsOf(part).filter(rel => rel.type.endsWith('/image') && rel.mode !== 'External' && resolveTarget(part, rel.target) === target)
      if (links.some(rel => rel.id === picture.rId)) continue
      const rId = links[0]?.id ?? pkg.addRel(part, NS.rel + '/image', target.startsWith('ppt/media/') ? '../media/' + target.slice('ppt/media/'.length) : '/' + target)
      shapes[index] = { ...shape, image: { ...picture, rId, part: target } }
    }
    const keepLayout = !!opts.pkg && (slide.part === part || !!slide.copiedFrom)
    const image = slide.backgroundImage
    let backgroundId: string | undefined
    const source = slide.sourceBackground
    const cropChanged = (['l', 't', 'r', 'b'] as const).some(edge => image?.crop?.[edge] !== source?.crop?.[edge])
    const copiedBackground = slide.copiedFrom && source?.xml.includes('blipFill')
    if (image && !slide.background && keepLayout && (copiedBackground || cropChanged || effectsChanged(image, source?.effects))) {
      const existing = pkg.relsOf(part).find(rel => rel.type.endsWith('/image') && rel.mode !== 'External' && resolveTarget(part, rel.target) === image.part)
      backgroundId = existing?.id ?? pkg.addRel(part, NS.rel + '/image', '/' + image.part)
    } else if (image && !slide.background && !(keepLayout && source)) {
      let name = backgrounds.get(image.part)
      if (!name) {
        const ext = image.part.split('.').pop()?.toLowerCase() || 'png'
        name = pkg.nextMediaName(ext === 'jpg' ? 'jpeg' : ext)
        const bytes = new Uint8Array(await (await fetch(image.url)).arrayBuffer())
        pkg.addPart('ppt/media/' + name, bytes)
        backgrounds.set(image.part, name)
      }
      backgroundId = pkg.addRel(part, NS.rel + '/image', '../media/' + name)
    }
    pkg.addPart(part, slideXml({ ...slide, shapes }, keepLayout, backgroundId), CT.slide)
    if (!opts.pkg) pkg.addRel(part, NS.rel + '/slideLayout', '../slideLayouts/slideLayout1.xml')
  }
  if (!opts.pkg) {
    pkg.addPart('ppt/theme/theme1.xml', THEME, CT.theme)
    pkg.addPart('ppt/slideMasters/slideMaster1.xml', MASTER, CT.master)
    pkg.addPart('ppt/slideLayouts/slideLayout1.xml', LAYOUT, CT.layout)
    pkg.addRel('ppt/slideMasters/slideMaster1.xml', NS.rel + '/slideLayout', '../slideLayouts/slideLayout1.xml')
    pkg.addRel('ppt/slideMasters/slideMaster1.xml', NS.rel + '/theme', '../theme/theme1.xml')
    pkg.addRel('ppt/slideLayouts/slideLayout1.xml', NS.rel + '/slideMaster', '../slideMasters/slideMaster1.xml')
    const sldIds = pres.slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`).join('')
    pkg.setPart('ppt/presentation.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:presentation ${SLIDE_NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${sldIds}</p:sldIdLst><p:sldSz cx="${pres.slideW}" cy="${pres.slideH}"/><p:notesSz cx="${pres.slideH}" cy="${pres.slideW}"/></p:presentation>`)
    const rels: string[] = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    rels.push(`<Relationship Id="rId1" Type="${NS.rel}/slideMaster" Target="slideMasters/slideMaster1.xml"/>`)
    pres.slides.forEach((_, i) => rels.push(`<Relationship Id="rId${i + 2}" Type="${NS.rel}/slide" Target="slides/slide${i + 1}.xml"/>`))
    rels.push('</Relationships>')
    pkg.setPart('ppt/_rels/presentation.xml.rels', rels.join(''))
    pkg.addRel('', NS.rel + '/officeDocument', 'ppt/presentation.xml')
  }
  return pkg.save(fmt.mime)
}

const insertedParts = new WeakMap<Package, Map<string, string>>()

function updateSlideList(pkg: Package, slides: Slide[]) {
  const main = 'ppt/presentation.xml'
  const root = pkg.xml(main)
  let list = root.children.find(c => c.localName === 'sldIdLst')
  const entries = list?.children.filter(c => c.localName === 'sldId') ?? []
  const byPart = new Map<string, El>()
  const usedIds = new Set<number>()
  for (const entry of entries) {
    const link = pkg.rel(main, entry.getAttributeNS(R, 'id') || entry.getAttribute('r:id') || '')
    if (link?.type.endsWith('/slide') && link.mode !== 'External') byPart.set(resolveTarget(main, link.target), entry)
    usedIds.add(Number(entry.getAttribute('id')))
  }
  const added = insertedParts.get(pkg) ?? new Map<string, string>()
  insertedParts.set(pkg, added)
  const order: El[] = []
  const allocated = new Set<string>()
  let partIndex = 1, slideId = 256
  const parts = slides.map(slide => {
    let part = slide.part ?? added.get(slide.id)
    if (part && byPart.has(part) && !allocated.has(part)) {
      order.push(byPart.get(part)!)
      allocated.add(part)
      return part
    }
    while (pkg.has(`ppt/slides/slide${partIndex}.xml`)) partIndex++
    part = `ppt/slides/slide${partIndex++}.xml`
    added.set(slide.id, part)
    allocated.add(part)
    const rid = pkg.addRel(main, NS.rel + '/slide', part.slice(4))
    while (usedIds.has(slideId)) slideId++
    order.push(mkEl('p:sldId', { id: slideId++, 'r:id': rid }))
    return part
  })
  if (entries.length === order.length && order.every((entry, i) => entry === entries[i])) return parts
  if (!list) {
    list = mkEl('p:sldIdLst')
    const following = root.children.find(c => !['sldMasterIdLst', 'notesMasterIdLst', 'handoutMasterIdLst'].includes(c.localName))
    if (following) following.replaceWith(list, following.cloneNode(true))
    else root.appendChild(list)
  }
  for (const entry of entries) entry.remove()
  for (const entry of order) list.appendChild(entry)
  for (const [i, part] of parts.entries()) {
    if (byPart.has(part) || pkg.related(part, NS.rel + '/slideLayout').length) continue
    const neighbor = slides[i].copiedFrom ?? parts[i - 1] ?? byPart.keys().next().value
    const layout = neighbor && pkg.related(neighbor, NS.rel + '/slideLayout')[0]
    if (layout) pkg.addRel(part, NS.rel + '/slideLayout', '/' + layout)
  }
  pkg.setPart(main, serializeXml(root))
  return parts
}
