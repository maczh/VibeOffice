import { NS, parseXml, serializeXml, type El } from '@voffice/shared'
import type { Slide, Shape } from './model'

export type Entrance = 'appear' | 'fade'

export function setEntrance(slide:Slide, shape:Shape, effect:Entrance | undefined, position:number) {
  if (slide.timingLocked || !slide.shapes.includes(shape)) return false
  const order = (slide.entrances ?? []).filter(id => id !== shape.sourceId)
  if (!effect && order.length === (slide.entrances?.length ?? 0)) return false
  if (effect && (!Number.isInteger(position) || position < 0 || position > order.length)) return false
  if (!shape.sourceId) {
    const used = new Set(slide.shapes.map(s => s.sourceId))
    let id = 2
    while (used.has(id)) id++
    shape.sourceId = id
  }
  const id = shape.sourceId
  const effects = slide.effects ??= {}
  if (effect) { order.splice(position,0,id); effects[id] = effect }
  else delete effects[id]
  slide.entrances = order
  slide.timingEdited = true
  return true
}

/** One click container per object. Fade sets visibility before the filter runs. */
function timing(slide:Slide) {
  let node = 2
  const start = (delay:string) => `<p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>`
  const steps = slide.entrances!.map(id => {
    if (!Number.isSafeInteger(id) || id < 1 || slide.shapes.filter(s => s.sourceId === id).length !== 1) throw new Error('Invalid animation target')
    const fade = slide.effects?.[id] === 'fade'
    const target = `<p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl>`
    const par = (delay:string,attrs='') => `<p:par><p:cTn id="${++node}" fill="hold"${attrs}>${start(delay)}<p:childTnLst>`
    const close = '</p:childTnLst></p:cTn></p:par>'
    return par('indefinite') + par('0') + par('0',` presetID="${fade ? 10 : 1}" presetClass="entr" presetSubtype="0" nodeType="clickEffect"`) +
      `<p:set><p:cBhvr><p:cTn id="${++node}" dur="1" fill="hold">${start('0')}</p:cTn>${target}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>` +
      (fade ? `<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="${++node}" dur="500"/>${target}</p:cBhvr></p:animEffect>` : '') + close.repeat(3)
  }).join('')
  const nav = (name:string,event:string) => `<p:${name}CondLst><p:cond evt="${event}" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:${name}CondLst>`
  return parseXml(`<p:timing xmlns:p="${NS.p}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${steps}</p:childTnLst></p:cTn>${nav('prev','onPrev')}${nav('next','onNext')}</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`)
}

export function readTimingPolicy(root:El, slide:Slide) {
  const original = root.children.find(c => c.localName === 'timing')
  if (!original) return
  slide.timingLocked = true
  slide.timingTargets = original.getElementsByTagNameNS('*','*').map(n => Number(n.getAttribute('spid'))).filter(Boolean)
  if (!slide.entrances?.length) return
  const effects = original.getElementsByTagNameNS(NS.p,'cTn').filter(c => c.getAttribute('presetClass'))
  slide.effects = Object.fromEntries(slide.entrances.map((id,i) => [id,effects[i].getAttribute('presetID') === '10' ? 'fade' : 'appear']))
  // Do not discard imported extensions, triggers or additional behaviors.
  if (slide.entrances.every(id => slide.shapes.filter(s => s.sourceId === id).length === 1)) {
    slide.timingLocked = serializeXml(original.cloneNode(true)) !== serializeXml(timing(slide))
  }
}

export function writeTiming(root:El,slide:Slide) {
  if (slide.timingLocked) throw new Error('Unsupported animation sequence')
  root.children.find(c => c.localName === 'timing')?.remove()
  if (!slide.entrances?.length) return
  const ext = root.children.find(c => c.localName === 'extLst'), next = timing(slide)
  if (ext) ext.replaceWith(next,ext.cloneNode(true)); else root.appendChild(next)
}
