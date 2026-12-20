/* model → PPTX. Regenerates slide parts; keeps other source parts. A brand-new deck gets a
 * minimal but Office-valid master / layout / theme / presentation part set. */
import { Package, NS, formats, newPackage, type FormatInfo } from '@voffice/shared'
import { esc, escText, parseXml, serializeXml, resolveTarget } from '@voffice/shared'
import { type Presentation, type Slide, type Shape, type Para, slideContent, clonePresentation } from './model'
import { writeNotes } from './notes'
import { writeTiming } from './animations'
import { writeChartData } from './charts'
import { tableXml } from './tables'

const P = NS.p, A = NS.a, R = NS.r
const SLIDE_NS = `xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}"`
const hex = (c: string): string => c.replace('#', '').toUpperCase()

function fillXml(f: Shape['fill']): string {
  if (f === null) return '<a:noFill/>'
  if (f && f.color) return `<a:solidFill><a:srgbClr val="${hex(f.color)}"/></a:solidFill>`
  return ''
}
function lineXml(l: Shape['line']): string {
  if (l === null) return '<a:ln><a:noFill/></a:ln>'
  if (l && l.color) return `<a:ln w="${Math.round((l.width || 1) * 12700)}"><a:solidFill><a:srgbClr val="${hex(l.color)}"/></a:solidFill>${l.dash ? `<a:prstDash val="${l.dash}"/>` : ''}</a:ln>`
  return ''
}
function rPrXml(r: Para['runs'][number]['rPr']): string {
  if (!r) return ''
  const attrs: string[] = ['lang="en-US"']
  if (r.size) attrs.push(`sz="${Math.round(r.size * 100)}"`)
  if (r.bold) attrs.push('b="1"')
  if (r.italic) attrs.push('i="1"')
  if (r.underline) attrs.push('u="sng"')
  let inner = ''
  if (r.color) inner += `<a:solidFill><a:srgbClr val="${hex(r.color)}"/></a:solidFill>`
  if (r.font) inner += `<a:latin typeface="${esc(r.font)}"/>`
  return `<a:rPr ${attrs.join(' ')} dirty="0">${inner}</a:rPr>`
}
function paraXml(p: Para): string {
  const pPr = p.align || p.bullet ? `<a:pPr${p.align ? ` algn="${p.align === 'center' ? 'ctr' : p.align === 'right' ? 'r' : 'l'}"` : ''}>${p.bullet ? '<a:buChar char="•"/>' : '<a:buNone/>'}</a:pPr>` : ''
  const runs = p.runs.map((r) => `<a:r>${rPrXml(r.rPr)}<a:t>${escText(r.text)}</a:t></a:r>`).join('')
  return `<a:p>${pPr}${runs || '<a:endParaRPr lang="en-US"/>'}</a:p>`
}
function txBodyXml(text: Para[] | undefined): string {
  const paras = (text && text.length ? text : [{ runs: [] } as Para]).map(paraXml).join('')
  return `<p:txBody><a:bodyPr wrap="square"><a:normAutofit/></a:bodyPr><a:lstStyle/>${paras}</p:txBody>`
}
function xfrmXml(s: Shape): string {
  return `<a:xfrm${s.rot ? ` rot="${Math.round(s.rot * 60000)}"` : ''}><a:off x="${Math.round(s.x)}" y="${Math.round(s.y)}"/><a:ext cx="${Math.round(s.w)}" cy="${Math.round(s.h)}"/></a:xfrm>`
}

function shapeXml(s: Shape, id: number): string {
  if (s.table) return tableXml(s,id)
  if (s.raw && s.chart) {
    const frame = parseXml(s.raw), transform = frame.children.find(c => c.localName === 'xfrm')
    const off = transform?.children.find(c => c.localName === 'off'), ext = transform?.children.find(c => c.localName === 'ext')
    off?.setAttribute('x',Math.round(s.x)); off?.setAttribute('y',Math.round(s.y))
    ext?.setAttribute('cx',Math.round(s.w)); ext?.setAttribute('cy',Math.round(s.h))
    return serializeXml(frame)
  }
  if (s.raw != null) return s.raw
  if (s.kind === 'pic' && s.image) {
    const rId = s.image.rId
    return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${esc(s.name || 'Picture')}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
      `<p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
      `<p:spPr>${xfrmXml(s)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`
  }
  const tag = s.kind === 'cxnSp' ? 'p:cxnSp' : 'p:sp'
  const nvTag = s.kind === 'cxnSp' ? 'p:nvCxnSpPr' : 'p:nvSpPr'
  const cNvTag = s.kind === 'cxnSp' ? 'p:cNvCxnSpPr' : 'p:cNvSpPr'
  const geom = `<a:prstGeom prst="${esc(s.preset || 'rect')}"><a:avLst/></a:prstGeom>`
  const tx = s.kind === 'cxnSp' ? '' : txBodyXml(s.text)
  const nv = s.placeholder ? `<p:nvPr><p:ph type="${esc(s.placeholder.type)}" idx="${s.placeholder.index}"/></p:nvPr>` : '<p:nvPr/>'
  const transform = s.placeholder && !s.w && !s.h ? '' : xfrmXml(s)
  return `<${tag}><${nvTag}><p:cNvPr id="${id}" name="${esc(s.name || 'Shape')}"/><${cNvTag}/>${nv}</${nvTag}>` +
    `<p:spPr>${transform}${geom}${fillXml(s.fill)}${lineXml(s.line)}</p:spPr>${tx}</${tag}>`
}

function slideXml(slide: Slide, pkg: Package, part: string): string {
  const used = new Set(slide.shapes.map(s => s.sourceId))
  let next = 2
  const bg = slide.background ? `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${hex(slide.background)}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>` : ''
  const originals = new Map<string, string>()
  if (slide.sourceContent && pkg.has(part)) {
    const [, previous] = JSON.parse(slide.sourceContent) as [unknown, Shape[]]
    const tree = pkg.xml(part).getElementsByTagNameNS(P,'spTree')[0]
    const byId = new Map(previous.map(s => [s.sourceId,s]))
    for (const el of tree?.children || []) {
      const id = Number(el.getElementsByTagNameNS(P,'cNvPr')[0]?.getAttribute('id'))
      const old = byId.get(id)
      if (old) originals.set(JSON.stringify(old),serializeXml(el))
    }
  }
  const shapes = slide.shapes.map(s => {
    const original = originals.get(JSON.stringify(s.chart ? {...s,chart:undefined} : s))
    if (original) return original
    while (used.has(next)) next++
    return shapeXml(s, s.sourceId ?? next++)
  }).join('')
  const source = part
  if (source && pkg.has(source)) {
    const root = pkg.xml(source).cloneNode(true)
    const tree = root.getElementsByTagNameNS(P, 'spTree')[0]
    const common = tree?.parentElement
    if (tree && common) {
      for (const item of [...tree.children]) if (['sp','pic','cxnSp','graphicFrame','grpSp','AlternateContent'].includes(item.localName)) item.remove()
      const ext = tree.children.find(c => c.localName === 'extLst')
      ext?.remove()
      for (const item of [...parseXml(`<root ${SLIDE_NS}>${shapes}</root>`).children]) tree.appendChild(item)
      if (ext) tree.appendChild(ext)
      if (bg) {
        common.children.find(c => c.localName === 'bg')?.remove()
        tree.replaceWith(parseXml(`<root ${SLIDE_NS}>${bg}</root>`).children[0], tree.cloneNode(true))
      }
      root.setAttribute('xmlns:p', P); root.setAttribute('xmlns:a', A); root.setAttribute('xmlns:r', R)
      return serializeXml(root)
    }
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:sld ${SLIDE_NS}><p:cSld>${bg}<p:spTree>` +
    `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
    shapes + `</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`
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

export async function writePptx(pres: Presentation, opts: PptxWriteOpts = {}): Promise<Blob> {
  const fmt: FormatInfo = formats[opts.format || pres.format || 'pptx'] || formats.pptx
  const pkg = opts.pkg?.fork() || newPackage('ppt/presentation.xml', '', fmt)
  pres = clonePresentation(pres)
  const written = new Set<string>()
  for (const slide of pres.slides) for (const {chart} of slide.shapes) {
    if (!chart?.edited || written.has(chart.part)) continue
    await writeChartData(pkg,chart)
    written.add(chart.part)
  }
  for (const [part,master] of Object.entries(pres.masters ?? {})) {
    if (!master.edited || !master.background || !/^#[a-f\d]{6}$/i.test(master.background) || !pkg.has(part)) continue
    const root = pkg.xml(part), common = root.children.find(el => el.localName === 'cSld')
    const tree = common?.children.find(el => el.localName === 'spTree')
    if (!tree || !common || root.localName !== 'sldMaster') continue
    const bg = parseXml(`<p:bg ${SLIDE_NS}><p:bgPr><a:solidFill><a:srgbClr val="${hex(master.background)}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`)
    const old = common.children.find(el => el.localName === 'bg')
    if (old) old.replaceWith(bg)
    else tree.replaceWith(bg,tree.cloneNode(true))
    pkg.setPart(part,serializeXml(root))
  }
  const updated = new Set<string>()
  for (const layout of pres.layouts ?? []) for (const box of Object.values(layout.boxes)) {
    if (!box.edited || !box.owner || !box.shapeId) continue
    const key = box.owner+'#'+box.shapeId
    if (updated.has(key)) continue
    updated.add(key)
    if (box.owner !== layout.master && box.owner !== layout.part) throw new Error('Invalid placeholder owner')
    const root = pkg.xml(box.owner), tree = root.getElementsByTagNameNS(P,'spTree')[0]
    const shapes = tree?.children.filter(el => el.localName === 'sp' && Number(el.getElementsByTagNameNS(P,'cNvPr')[0]?.getAttribute('id')) === box.shapeId)
    const transform = shapes?.[0]?.children.find(el => el.localName === 'spPr')?.children.find(el => el.localName === 'xfrm')
    const off = transform?.children.find(el => el.localName === 'off'), ext = transform?.children.find(el => el.localName === 'ext')
    if (shapes?.length !== 1 || !off || !ext || !shapes[0].getElementsByTagNameNS(P,'ph').length) throw new Error('Placeholder changed')
    off.setAttribute('x',box.x); off.setAttribute('y',box.y)
    ext.setAttribute('cx',box.w); ext.setAttribute('cy',box.h)
    pkg.setPart(box.owner,serializeXml(root))
  }
  let next = 1
  const parts = pres.slides.map(s => {
    if (s.part && pkg.has(s.part)) return s.part
    while (pkg.has(`ppt/slides/slide${next}.xml`)) next++
    const dest = `ppt/slides/slide${next++}.xml`
    if (s.duplicateOf && pkg.has(s.duplicateOf)) {
      pkg.copySiblingRels(s.duplicateOf, dest, [NS.rel + '/notesSlide', NS.rel + '/comments'])
      pkg.addPart(dest, pkg.bytes(s.duplicateOf)!, CT.slide)
    }
    return dest
  })
  // register picture bytes for any image not already stored in the package
  for (let i = 0; i < pres.slides.length; i++) {
    const part = parts[i]
    for (const sh of pres.slides[i].shapes) {
      if (sh.kind === 'pic' && sh.image && sh.image.url && (!sh.image.part || !pkg.has(sh.image.part))) {
        const res = await fetch(sh.image.url)
        const bytes = new Uint8Array(await res.arrayBuffer())
        const ext = (sh.image.part.split('.').pop() || 'png').toLowerCase()
        const name = pkg.nextMediaName(ext === 'jpg' ? 'jpeg' : ext)
        const mediaPart = 'ppt/media/' + name
        pkg.addPart(mediaPart, bytes)
        sh.image.rId = pkg.addRel(part, NS.rel + '/image', '../media/' + name)
        sh.image.part = mediaPart
      }
    }
  }
  pres.slides.forEach((s, i) => {
    const part = parts[i]
    const fresh = !pkg.has(part)
    if (fresh || s.sourceContent !== slideContent(s)) pkg.addPart(part, slideXml(s, pkg, part), CT.slide)
    if (!!s.hidden !== (!fresh && !!s.sourceHidden)) {
      const root = pkg.xml(part)
      root.setAttribute('show',s.hidden ? '0' : '1')
      pkg.setPart(part,serializeXml(root))
    }
    if (s.transitionEdited || (fresh && (s.transition || s.advanceMs != null))) {
      const root = pkg.xml(part)
      root.children.find(el => el.localName === 'transition')?.remove()
      if (s.transition || s.advanceMs != null) {
        const ms = s.advanceMs == null ? '' : ` advTm="${Math.max(0,Math.round(s.advanceMs))}"`
        const effect = s.transition === 'fade' ? '<p:fade/>' : s.transition === 'push' || s.transition === 'wipe' ? `<p:${s.transition} dir="l"/>` : ''
        const transition = parseXml(`<p:transition ${SLIDE_NS} advClick="${s.advanceClick === false ? 0 : 1}"${ms}>${effect}</p:transition>`)
        const after = root.children.find(el => el.localName === 'timing' || el.localName === 'extLst')
        if (after) after.replaceWith(transition, after.cloneNode(true)); else root.appendChild(transition)
      }
      pkg.setPart(part, serializeXml(root))
    }
    if (s.timingEdited) {
      const root = pkg.xml(part)
      writeTiming(root,s)
      pkg.setPart(part,serializeXml(root))
    }
    const layoutType = NS.rel + '/slideLayout'
    if (s.layoutPart && pkg.has(s.layoutPart) && pres.layouts?.some(l => l.part === s.layoutPart) && pkg.related(part,layoutType)[0] !== s.layoutPart) {
      for (const rel of pkg.relsOf(part)) if (rel.type === layoutType) pkg.removeRel(part,rel.id)
      pkg.addRel(part,layoutType,'/' + s.layoutPart)
    } else if (!pkg.related(part, layoutType).length) {
      const layout = opts.slideParts?.flatMap(p => pkg.related(p, NS.rel + '/slideLayout'))[0] || 'ppt/slideLayouts/slideLayout1.xml'
      pkg.addRel(part, NS.rel + '/slideLayout', '../' + layout.slice(4))
    }
  })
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
  } else {
    reconcileSlides(pkg, parts)
  }
  pres.slides.forEach((s,i) => writeNotes(pkg, parts[i], s))
  return pkg.save(fmt.mime)
}

function reconcileSlides(pkg: Package, parts: string[]) {
  const owner = 'ppt/presentation.xml', root = pkg.xml(owner)
  let list = root.children.find(c => c.localName === 'sldIdLst')
  if (!list) {
    list = parseXml(`<p:sldIdLst ${SLIDE_NS}/>`)
    const size = root.children.find(c => c.localName === 'sldSz' || c.localName === 'notesSz')
    if (size) size.replaceWith(list, size.cloneNode(true)); else root.appendChild(list)
  }
  const existing = new Map<string, typeof root>(), ids = new Set<number>()
  for (const item of list.children) {
    const rel = pkg.rel(owner, item.getAttributeNS(R, 'id') || '')
    if (!rel) continue
    const part = resolveTarget(owner, rel.target)
    existing.set(part, item); ids.add(Number(item.getAttribute('id')))
    if (!parts.includes(part)) pkg.removeRel(owner, rel.id)
  }
  if (parts.length === existing.size && parts.every((part,i) => existing.get(part) === list!.children[i])) return
  for (const item of [...list.children]) item.remove()
  let id = 256
  for (const part of parts) {
    const old = existing.get(part)
    if (old) { list.appendChild(old); continue }
    while (ids.has(id)) id++
    const rid = pkg.addRel(owner, NS.rel + '/slide', part.slice(4))
    list.appendChild(parseXml(`<p:sldId ${SLIDE_NS} id="${id++}" r:id="${rid}"/>`))
  }
  pkg.setPart(owner, serializeXml(root))
}
