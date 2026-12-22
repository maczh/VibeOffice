/* Static HTML rendering of a slide (thumbnails, slideshow, print). */
import { duotoneMatrix, type PictureEffects, stretchFrame, tilePattern, uid, type Presentation, type Slide, type Shape, fontFamily, gradientCss, px, pictureBounds, pictureFilter, displayParagraphs, paragraphStyle, runDecoration, tabFields } from './model'
import { presetSvg } from './shapes'

const esc = (s: string): string => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

function effectHtml(image: PictureEffects) {
  if (!image.duotone) return { defs: '', filter: pictureFilter(image) }
  const id = uid('duo')
  const defs = `<svg width="0" height="0" style="position:absolute"><defs><filter id="${id}" color-interpolation-filters="sRGB"><feColorMatrix type="matrix" values="${duotoneMatrix(image.duotone)}"/></filter></defs></svg>`
  return { defs, filter: pictureFilter(image, id) }
}

export function shapeHtml(s: Shape): string {
  const x = px(s.x), y = px(s.y), w = px(s.w), h = px(s.h)
  const rot = s.rot ? `transform:rotate(${s.rot}deg);` : ''
  const base = `position:absolute;left:${x}px;top:${y}px;width:${w}px;height:${h}px;${rot}`
  if (s.raw != null) return `<div style="${base}border:1px dashed #999;background:#eee"></div>`
  if (s.kind === 'pic' && s.image) {
    const bounds = pictureBounds(s)
    const { defs, filter } = effectHtml(s)
    return `${defs}<div style="${base}overflow:hidden"><div style="position:absolute;inset:0;transform:scale(${s.flipH ? -1 : 1},${s.flipV ? -1 : 1})"><img src="${esc(s.image.url).replace(/"/g, '&quot;')}" style="position:absolute;left:${bounds.x * 100}%;top:${bounds.y * 100}%;width:${bounds.width * 100}%;height:${bounds.height * 100}%;object-fit:fill;filter:${filter}" draggable="false"></div></div>`
  }
  const svg = presetSvg(s.preset || 'rect', w, h, s.fill ? s.fill.color : null, s.line ? s.line.color : null, s.line?.width || 1)
  const text = displayParagraphs(s.text ?? []).map((p) => {
    const css = (style: Record<string, string>) => Object.entries(style).map(([key, value]) =>
      `${key.replace(/[A-Z]/g, letter => '-' + letter.toLowerCase())}:${value}`).join(';')
    const runHtml = (r: typeof p.runs[number]) => {
      const st: string[] = []
      if (p.lnSpc?.unit === 'spcPts') st.push('line-height:0')
      if (r.rPr?.bold) st.push('font-weight:bold')
      if (r.rPr?.italic) st.push('font-style:italic')
      const decoration = runDecoration(r.rPr)
      if (decoration) st.push(`text-decoration:${decoration}`)
      if (r.rPr?.size) st.push(`font-size:${r.rPr.size}pt`)
      if (r.rPr?.color && /^#[a-f\d]{6}$/i.test(r.rPr.color)) st.push(`color:${r.rPr.color}`)
      const family = fontFamily(r.rPr, r.text)
      if (family) st.push(`font-family:${family}`)
      return `<span style="${st.join(';')}">${esc(r.text)}</span>`
    }
    const fields = tabFields(p, w - 18).map((field, i) => {
      const content = (i ? '' : esc(p.prefix)) + field.runs.map(runHtml).join('')
      return field.style ? `<div style="${css(field.style)}">${content}</div>` : content
    })
    return `<div style="${css(paragraphStyle(p))}">${fields.join('')}</div>`
  }).join('')
  const hasText = (s.text || []).some((p) => p.runs.some((r) => r.text))
  return `<div style="${base}">` +
    `<svg width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" style="position:absolute;inset:0;overflow:visible;transform:scale(${s.flipH ? -1 : 1},${s.flipV ? -1 : 1})">${svg}</svg>` +
    (hasText || s.kind === 'sp' ? `<div style="position:absolute;inset:4px 9px;overflow:hidden;color:#000;font:18pt/1.15 Calibri,Carlito,sans-serif;white-space:pre-wrap;overflow-wrap:anywhere">${text}</div>` : '') +
    `</div>`
}

export function slideHtml(slide: Slide, pres: Presentation, widthPx: number): string {
  const scale = widthPx / px(pres.slideW)
  const image = !slide.background && slide.backgroundImage
  const bounds = image && pictureBounds(image)
  let backdrop = ''
  if (image && bounds) {
    const url = esc(image.url).replace(/"/g, '&quot;')
    const { defs, filter } = effectHtml(image)
    if (image.tile) {
      const id = uid('tile'), tile = image.tile
      const { x, y, width, height, transforms } = tilePattern(tile, pres)
      const copy = `<svg width="${tile.w}" height="${tile.h}" overflow="hidden"><image href="${url}" x="${bounds.x * 100}%" y="${bounds.y * 100}%" width="${bounds.width * 100}%" height="${bounds.height * 100}%" preserveAspectRatio="none"/></svg>`
      const copies = transforms.map(t => `<g transform="${t}">${copy}</g>`).join('')
      backdrop = `<svg style="position:absolute;inset:0;filter:${filter}" width="100%" height="100%"><defs><pattern id="${id}" patternUnits="userSpaceOnUse" x="${x}" y="${y}" width="${width}" height="${height}">${copies}</pattern></defs><rect width="100%" height="100%" fill="url(#${id})"/></svg>`
    } else {
      const frame = stretchFrame(image.stretch)
      backdrop = `<div style="position:absolute;overflow:hidden;left:${frame.x * 100}%;top:${frame.y * 100}%;width:${frame.width * 100}%;height:${frame.height * 100}%"><img src="${url}" style="position:absolute;left:${bounds.x * 100}%;top:${bounds.y * 100}%;width:${bounds.width * 100}%;height:${bounds.height * 100}%;filter:${filter}" alt=""></div>`
    }
    backdrop = defs + backdrop
  }
  const inner = backdrop + slide.shapes.map(shapeHtml).join('')
  return `<div style="position:relative;overflow:hidden;width:${px(pres.slideW)}px;height:${px(pres.slideH)}px;background:${slide.background || (slide.gradient ? gradientCss(slide.gradient, pres) + ' #fff' : '#fff')};transform:scale(${scale});transform-origin:top left">${inner}</div>`
}
