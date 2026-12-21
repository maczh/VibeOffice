/* Static HTML rendering of a slide (thumbnails, slideshow, print). */
import { type Presentation, type Slide, type Shape, fontFamily, gradientCss, px, pictureBounds, pictureFilter, styledParagraph } from './model'
import { presetSvg } from './shapes'

const esc = (s: string): string => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

export function shapeHtml(s: Shape): string {
  const x = px(s.x), y = px(s.y), w = px(s.w), h = px(s.h)
  const rot = s.rot ? `transform:rotate(${s.rot}deg);` : ''
  const base = `position:absolute;left:${x}px;top:${y}px;width:${w}px;height:${h}px;${rot}`
  if (s.raw != null) return `<div style="${base}border:1px dashed #999;background:#eee"></div>`
  if (s.kind === 'pic' && s.image) {
    const bounds = pictureBounds(s)
    return `<div style="${base}overflow:hidden"><div style="position:absolute;inset:0;transform:scale(${s.flipH ? -1 : 1},${s.flipV ? -1 : 1})"><img src="${esc(s.image.url).replace(/"/g, '&quot;')}" style="position:absolute;left:${bounds.x * 100}%;top:${bounds.y * 100}%;width:${bounds.width * 100}%;height:${bounds.height * 100}%;object-fit:fill;filter:${pictureFilter(s)}" draggable="false"></div></div>`
  }
  const svg = presetSvg(s.preset || 'rect', w, h, s.fill ? s.fill.color : null, s.line ? s.line.color : null, s.line?.width || 1)
  const text = (s.text || []).map(styledParagraph).map((p) => {
    const align = p.align || 'left'
    const runs = p.runs.map((r) => {
      const st: string[] = []
      if (r.rPr?.bold) st.push('font-weight:bold')
      if (r.rPr?.italic) st.push('font-style:italic')
      if (r.rPr?.underline) st.push('text-decoration:underline')
      if (r.rPr?.size) st.push(`font-size:${r.rPr.size}pt`)
      if (r.rPr?.color && /^#[a-f\d]{6}$/i.test(r.rPr.color)) st.push(`color:${r.rPr.color}`)
      const family = fontFamily(r.rPr, r.text)
      if (family) st.push(`font-family:${family}`)
      return `<span style="${st.join(';')}">${esc(r.text)}</span>`
    }).join('')
    return `<div style="text-align:${align};min-height:1em">${p.bullet ? '• ' : ''}${runs}</div>`
  }).join('')
  const hasText = (s.text || []).some((p) => p.runs.some((r) => r.text))
  return `<div style="${base}">` +
    `<svg width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" style="position:absolute;inset:0;overflow:visible">${svg}</svg>` +
    (hasText || s.kind === 'sp' ? `<div style="position:absolute;inset:4px;overflow:hidden;color:#000;font-size:18px">${text}</div>` : '') +
    `</div>`
}

export function slideHtml(slide: Slide, pres: Presentation, widthPx: number): string {
  const scale = widthPx / px(pres.slideW)
  const image = !slide.background && slide.backgroundImage
  const backdrop = image ? `<img src="${esc(image.url).replace(/"/g, '&quot;')}" style="position:absolute;inset:0;width:100%;height:100%" alt="">` : ''
  const inner = backdrop + slide.shapes.map(shapeHtml).join('')
  return `<div style="position:relative;width:${px(pres.slideW)}px;height:${px(pres.slideH)}px;background:${slide.background || (slide.gradient ? gradientCss(slide.gradient, pres) + ' #fff' : '#fff')};transform:scale(${scale});transform-origin:top left">${inner}</div>`
}
