/* PPTX → model. Reads presentation + slides; images become blob URLs; unsupported shapes keep raw XML. */
import { Package, NS, serializeXml, resolveTarget } from '@voffice/shared'
import type { El } from '@voffice/shared'
import { readTable } from './tables'
import { readTimingPolicy } from './animations'
import { readChart } from './charts'
import { type Presentation, type Slide, type Shape, type Para, type Run, type RPr, newSlide, uid, slideContent } from './model'

const P = NS.p, A = NS.a, R = NS.r
const kids = (el: El, l: string): El[] => el.children.filter((c) => c.localName === l)
const kid = (el: El, l: string): El | undefined => el.children.find((c) => c.localName === l)
const at = (el: El | undefined, n: string): string | null => (el ? el.getAttribute(n) : null)
const deep = (el: El, l: string): El | undefined => el.getElementsByTagNameNS('*', l)[0]

/** Only play an unambiguous sequence of whole-object entrances. Mixing in
 * unsupported timing must not leave objects permanently hidden. */
function readEntrances(root:El,slide:Slide) {
  const timing = kid(root,'timing')
  if (!timing || deep(timing,'txEl') || deep(timing,'subSp')) return
  const nodes = timing.getElementsByTagNameNS(P,'cTn')
  if (nodes.some(n => at(n,'nodeType') === 'interactiveSeq')) return
  const ids = new Set<number>()
  for (const effect of nodes.filter(n => at(n,'presetClass'))) {
    if (at(effect,'nodeType') !== 'clickEffect' || at(effect,'presetClass') !== 'entr' ||
        !['1','10'].includes(at(effect,'presetID') ?? '')) return
    const targets = new Set(effect.getElementsByTagNameNS(P,'spTgt').map(t => Number(at(t,'spid'))))
    const [id] = targets
    if (targets.size !== 1 || !id || ids.has(id) || !slide.shapes.some(s => s.sourceId === id)) return
    ids.add(id)
  }
  if (ids.size) return [...ids]
}

function readBackground(root:El) {
  const common = kid(root,'cSld'), bg = common && kid(common,'bg')
  const props = bg && kid(bg,'bgPr'), fill = props && kid(props,'solidFill')
  const value = at(fill && kid(fill,'srgbClr'),'val')
  return {hasBackground:!!bg,background:value && /^[a-f\d]{6}$/i.test(value) ? '#'+value.toLowerCase() : undefined}
}


function readRPr(el: El | undefined): RPr | undefined {
  if (!el) return undefined
  const r: RPr = {}
  const sz = at(el, 'sz'); if (sz) r.size = +sz / 100
  if (at(el, 'b') === '1') r.bold = true
  if (at(el, 'i') === '1') r.italic = true
  if (at(el, 'u') && at(el, 'u') !== 'none') r.underline = true
  const fill = kid(el, 'solidFill')
  const clr = fill && (kid(fill, 'srgbClr') || kid(fill, 'schemeClr'))
  if (clr && kid(fill, 'srgbClr')) r.color = ('#' + at(clr, 'val')).toLowerCase()
  const latin = kid(el, 'latin'); if (latin) r.font = at(latin, 'typeface') || undefined
  return Object.keys(r).length ? r : undefined
}

function readText(txBody: El | undefined): Para[] {
  if (!txBody) return []
  const paras: Para[] = []
  for (const p of kids(txBody, 'p')) {
    const para: Para = { runs: [] }
    const pPr = kid(p, 'pPr')
    const algn = at(pPr, 'algn')
    if (algn) para.align = algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : 'left'
    if (pPr && (kid(pPr, 'buChar') || kid(pPr, 'buAutoNum'))) para.bullet = true
    for (const r of kids(p, 'r')) {
      const t = kid(r, 't')
      para.runs.push({ text: t?.textContent || '', rPr: readRPr(kid(r, 'rPr')) })
    }
    const endPr = kid(p, 'endParaRPr')
    if (!para.runs.length && endPr) para.runs.push({ text: '', rPr: readRPr(endPr) })
    paras.push(para)
  }
  return paras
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

function readShape(el: El, pkg: Package, part: string): Shape | null {
  const tag = el.localName
  const nv = kid(el, 'nvSpPr') || kid(el, 'nvPicPr') || kid(el, 'nvCxnSpPr') || kid(el, 'nvGraphicFramePr')
  const cNvPr = nv && kid(nv, 'cNvPr')
  const name = at(cNvPr, 'name') || ''
  const spPr = kid(el, 'spPr')
  const geo = readXfrm(tag === 'graphicFrame' ? el : spPr)
  if (tag === 'pic') {
    const blip = deep(el, 'blip')
    const rId = blip ? (blip.getAttributeNS(R, 'embed') || at(blip, 'r:embed') || '') : ''
    const rel = rId ? pkg.rel(part, rId) : undefined
    let image: Shape['image']
    if (rel) {
      const target = rel.target.startsWith('/') ? rel.target.slice(1) : resolve(part, rel.target)
      const bytes = pkg.bytes(target)
      if (bytes) {
        const ext = target.split('.').pop() || 'png'
        const mime = ext === 'jpg' || ext === 'jpeg' ? 'image/jpeg' : 'image/' + ext
        image = { part: target, rId, url: URL.createObjectURL(new Blob([bytes as BlobPart], { type: mime })) }
      }
    }
    return { id: uid('sh'), kind: 'pic', ...geo, image, name }
  }
  if (tag === 'sp' || tag === 'cxnSp') {
    const prst = spPr && kid(spPr, 'prstGeom')
    const { fill, line } = readFillLine(spPr)
    const shape: Shape = {
      id: uid('sh'), kind: tag === 'cxnSp' ? 'cxnSp' : 'sp', ...geo,
      preset: at(prst, 'prst') || (tag === 'cxnSp' ? 'line' : 'rect'),
      fill, line, name,
      text: readText(kid(el, 'txBody')),
    }
    return shape
  }
  // graphicFrame (table/chart) or unknown: keep raw
  return { id: uid('sh'), kind: 'graphicFrame', ...geo, raw: serializeXml(el), name,
    table: tag === 'graphicFrame' ? readTable(el) : undefined,
    chart: tag === 'graphicFrame' ? readChart(el,pkg,part) : undefined }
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
  pres.layouts = []
  pres.masters = {}
  for (const master of pkg.related('ppt/presentation.xml',R+'/slideMaster')) {
    if (!pkg.has(master)) continue
    const masterRoot = pkg.xml(master)
    pres.masters[master] = {background:readBackground(masterRoot).background}
    const boxFor = (shape:El,owner:string) => {
      const bounds = readXfrm(kid(shape,'spPr')), shapeId = Number(at(deep(shape,'cNvPr'),'id'))
      return shape.parentNode?.localName === 'spTree' && shapeId && bounds.w && bounds.h ? {...bounds,owner,shapeId} : bounds
    }
    const defaults = new Map<string,ReturnType<typeof boxFor>>()
    for (const shape of masterRoot.getElementsByTagNameNS(P,'sp')) {
      const ph = deep(shape,'ph')
      if (ph) defaults.set(at(ph,'type') || 'obj',boxFor(shape,master))
    }
    for (const part of pkg.related(master,R+'/slideLayout')) {
      if (!pkg.has(part)) continue
      const root = pkg.xml(part), name = at(kid(root,'cSld'),'name') || at(root,'type') || part
      const boxes:Record<number,ReturnType<typeof readXfrm>> = {}
      for (const shape of root.getElementsByTagNameNS(P,'sp')) {
        const ph = deep(shape,'ph')
        if (!ph) continue
        const type = at(ph,'type') || 'obj', index = Number(at(ph,'idx') || 0)
        const local = boxFor(shape,part)
        const box = local.w && local.h ? local : defaults.get(type === 'ctrTitle' ? 'title' : ['obj','subTitle'].includes(type) ? 'body' : type)
        if (box) boxes[index] = box
      }
      pres.layouts.push({part,master,name,boxes,...readBackground(root)})
    }
  }
  const sldIdLst = kid(presRoot, 'sldIdLst')
  const slideParts: string[] = []
  const ids = sldIdLst ? kids(sldIdLst, 'sldId') : []
  for (const sid of ids) {
    const rid = sid.getAttributeNS(R, 'id') || at(sid, 'r:id') || ''
    const rel = rels.find((r) => r.id === rid)
    if (!rel) continue
    const part = rel.target.startsWith('/') ? rel.target.slice(1) : resolve('ppt/presentation.xml', rel.target)
    slideParts.push(part)
    const slide = newSlide()
    slide.part = part
    slide.layoutPart = pkg.related(part,R+'/slideLayout')[0]
    if (pkg.has(part)) {
      const root = pkg.xml(part)
      slide.sourceHidden = slide.hidden = ['0','false','off'].includes(at(root,'show') || '')
      const transition = kid(root, 'transition')
      if (transition) {
        const effect = transition.children[0]?.localName
        if (effect) slide.transition = effect === 'fade' || effect === 'push' || effect === 'wipe' ? effect : 'other'
        const ms = at(transition, 'advTm')
        if (ms != null && Number.isFinite(+ms)) slide.advanceMs = +ms
        slide.advanceClick = !['0','false'].includes(at(transition, 'advClick') || '')
      }
      const cSld = kid(root, 'cSld')
      Object.assign(slide,readBackground(root))
      const spTree = cSld && kid(cSld, 'spTree')
      if (spTree) for (const child of spTree.children) {
        if (['sp', 'pic', 'cxnSp', 'graphicFrame', 'grpSp', 'AlternateContent'].includes(child.localName)) {
          const sh = readShape(child, pkg, part)
          if (sh) {
            sh.sourceId = Number(at(deep(child, 'cNvPr'), 'id')) || undefined
            const ph = child.localName === 'sp' && deep(child,'ph')
            if (ph) sh.placeholder = {index:Number(at(ph,'idx') || 0),type:at(ph,'type') || 'obj'}
            slide.shapes.push(sh)
          }
        }
      }
      slide.entrances = readEntrances(root,slide)
      readTimingPolicy(root,slide)
      slide.sourceContent = slideContent(slide)
      const notesRel = pkg.relsOf(part).find((r) => r.type.endsWith('/notesSlide'))
      if (notesRel) {
        const np = resolveTarget(part, notesRel.target)
        if (pkg.has(np)) {
          const nroot = pkg.xml(np)
          const body = nroot.getElementsByTagNameNS(P, 'sp').find(s => at(deep(s, 'ph'), 'type') === 'body')
          const tx = body && kid(body, 'txBody')
          if (tx) slide.sourceNotes = slide.notes = kids(tx, 'p').map(p => p.children.map(r => r.localName === 'br' ? '\n' : kid(r, 't')?.textContent || '').join('')).join('\n')
        }
      }
    }
    pres.slides.push(slide)
  }
  if (!pres.slides.length) { pres.slides.push(newSlide()); slideParts.push('ppt/slides/slide1.xml') }
  return { pres, pkg, slideParts }
}
