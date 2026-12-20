import { emptyPara, isPara, paraText, type Doc, type Para, type Run } from './model'

/** Word stores the revision on the paragraph mark before the boundary. */
export function trackBreak(doc:Doc,p:Para,offset:number,kind:'ins'|'del',author:string) {
  const i = doc.blocks.indexOf(p), text = paraText(p)
  if (i < 0 || !trackable(p) || !author.trim() || p.pPr?.sectionRaw || p.pPr?.pageBreakBefore || p.pPr?.markRaw ||
      !Number.isInteger(offset) || offset < 0 || offset > text.length || /[\uDC00-\uDFFF]/.test(text.charAt(offset))) return
  let next = doc.blocks[i+1]
  if (kind === 'ins') {
    if (p.pPr?.mark) return
    next = emptyPara({...p.pPr})
    const left:Run[] = []
    let pos = 0
    for (const run of p.runs) {
      if (run.review?.kind === 'del') { (pos <= offset ? left : next.runs).push(run); continue }
      const value = run.review?.text ?? run.text ?? '', split = Math.max(0,offset-pos)
      if (split >= value.length) left.push(run)
      else if (!split) next.runs.push(run)
      else if (run.review) {
        const fragment = (text:string,localId:number):Run => ({rPr:run.rPr,review:{...run.review!,localId,text,replacement:[{text,rPr:run.rPr}]}})
        left.push(fragment(value.slice(0,split),run.review.localId!))
        next.runs.push(fragment(value.slice(split),doc.nextRevision!++))
      } else {
        left.push({...run,text:value.slice(0,split)})
        next.runs.push({...run,text:value.slice(split)})
      }
      pos += value.length
    }
    p.runs = left; doc.blocks.splice(i+1,0,next)
  } else {
    if (offset !== text.length || !next || !isPara(next) || !trackable(next) || next.pPr?.sectionRaw || next.pPr?.pageBreakBefore || next.pPr?.markRaw) return
    if (p.pPr?.mark?.kind === 'ins') {
      p.runs.push(...next.runs); p.pPr = next.pPr; doc.blocks.splice(i+1,1)
      return {id:p.id,offset}
    }
    if (p.pPr?.mark || JSON.stringify(p.pPr ?? {}) !== JSON.stringify(next.pPr ?? {})) return
  }
  const localId = doc.nextRevision ?? 0
  doc.nextRevision = localId + 1
  p.pPr = {...p.pPr,mark:{kind,localId,author,date:new Date().toISOString(),text:'¶',replacement:[]}}
  return {id:next.id,offset:0}
}

export function trackable(p:Para) {
  return !p.raw && p.pPr?.numId == null && p.runs.every(r => !r.raw && !r.image && !r.hyperlink && !r.br && !r.tab && (!r.review || r.review.localId != null))
}

/** Visible offsets exclude deletions. Deleting a local insertion cancels it rather
 * than nesting revision markup. Never split a Unicode code point at a diff edge. */
export function trackText(doc:Doc, p:Para, text:string, author:string, end?:number) {
  if (!trackable(p) || !author.trim() || /[\r\n]/.test(text)) return false
  const before = paraText(p)
  if (text === before) return true
  let left = 0, suffix = 0
  const limit = end ?? text.length
  while (left < limit && left < before.length && before[left] === text[left]) left++
  while (suffix < Math.min(before.length,text.length)-left && before[before.length-1-suffix] === text[text.length-1-suffix]) suffix++
  if (left && /[\uD800-\uDBFF]/.test(before[left-1])) left--
  if (suffix && /[\uDC00-\uDFFF]/.test(before[before.length-suffix])) suffix--
  const right = before.length-suffix, inserted = text.slice(left,text.length-suffix)
  const out:Run[] = [], date = new Date().toISOString()
  let offset = 0, style:Run['rPr']
  const reused = new Set<number>()
  function append(value:string, run:Run, kind?:'ins'|'del') {
    if (!value) return
    const rPr = run.rPr
    if (!kind) { out.push({text:value,rPr}); return }
    const last = out.at(-1)
    if (last?.review?.kind === kind && last.review.author === author && JSON.stringify(last.rPr) === JSON.stringify(rPr)) {
      last.review.text += value
      last.review.replacement = [{text:last.review.text,rPr}]
      return
    }
    const prior = run.review?.localId
    const keep = prior != null && !reused.has(prior)
    const localId = keep ? prior : doc.nextRevision ?? 0
    if (!keep) doc.nextRevision = localId + 1
    reused.add(localId)
    out.push({rPr,review:{kind,text:value,author:run.review?.author ?? author,date:run.review?.date ?? date,localId,replacement:[{text:value,rPr}]}})
  }
  let pending = true
  function insert() {
    if (pending) append(inserted,{rPr:style},'ins')
    pending = false
  }
  for (const run of p.runs) {
    if (run.review?.kind === 'del') { out.push({...run,review:{...run.review}}); continue }
    const value = run.review?.text ?? run.text ?? ''
    const a = Math.max(0,left-offset), b = Math.max(0,right-offset)
    if (offset <= left) style = run.rPr
    if (offset+value.length <= left || offset >= right) {
      if (offset >= right) insert()
      append(value,run,run.review?.kind)
    } else {
      append(value.slice(0,a),run,run.review?.kind)
      if (!run.review) append(value.slice(a,b),run,'del')
      if (offset+value.length >= right) insert()
      append(value.slice(b),run,run.review?.kind)
    }
    offset += value.length
  }
  insert()
  p.runs = out
  return true
}
