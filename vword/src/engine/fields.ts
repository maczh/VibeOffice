import { NS, parseXml, serializeXml, type El } from '@voffice/shared'
import type { Block } from './model'

function parts(wrapper:El) {
  const runs = wrapper.children, first = runs[0]
  if (!first || first.namespaceURI !== NS.w) return
  if (runs.length === 1 && first.localName === 'fldSimple' && first.children.length === 1) {
    return {field:first,instruction:first.getAttributeNS(NS.w,'instr'),result:first.children[0]}
  }
  if (runs.length < 5 || runs.some(r => r.localName !== 'r' || r.namespaceURI !== NS.w)) return
  const payload = runs.map(r => r.children.filter(c => c.localName !== 'rPr'))
  if (payload.some(row => row.length !== 1 || row[0].namespaceURI !== NS.w)) return
  const nodes = payload.map(row => row[0])
  const marker = (i:number,type:string) => nodes[i].localName === 'fldChar' && nodes[i].getAttributeNS(NS.w,'fldCharType') === type
  if (!marker(0,'begin') || !marker(nodes.length-3,'separate') || !marker(nodes.length-1,'end')) return
  const code = nodes.slice(1,-3)
  if (code.some(c => c.localName !== 'instrText')) return
  return {field:nodes[0],instruction:code.map(c=>c.textContent).join(''),result:runs[runs.length-2]}
}

/** Refresh only a single plain result run. The fragment may inherit xmlns:w
 * from document.xml, so parse it in a WordprocessingML context. */
export function updateSimpleFields(pages:Block[][], filename:string) {
  let changed = 0
  pages.forEach((blocks,index) => {
    for (const block of blocks) {
      if (block.kind !== 'p' || block.raw) continue
      for (const run of block.runs) {
        if (!run.raw || !/fldSimple|fldChar/.test(run.raw) || run.review) continue
        const wrapper = parseXml(`<root xmlns:w="${NS.w}">${run.raw}</root>`)
        const parsed = parts(wrapper)
        if (!parsed) continue
        const {field,instruction,result} = parsed
        const lock = field.getAttributeNS(NS.w,'fldLock')
        if (lock != null && !['0','false','off'].includes(lock)) continue
        const code = instruction?.trim().match(/^(PAGE|NUMPAGES|FILENAME)(?:\s+\\\*\s+MERGEFORMAT)?$/i)
        if (!code) continue
        if (result.localName !== 'r' || result.namespaceURI !== NS.w ||
            result.children.some(c => c.namespaceURI !== NS.w || !['t','rPr'].includes(c.localName))) continue
        const texts = result.children.filter(c => c.localName === 't')
        if (texts.length !== 1) continue
        const kind = code[1].toUpperCase()
        const value = kind === 'FILENAME' ? filename : String(kind === 'PAGE' ? index+1 : pages.length)
        if (texts[0].textContent === value) continue
        texts[0].textContent = value
        field.removeAttribute('w:dirty')
        run.raw = wrapper.children.map(r => serializeXml(r)).join('')
        run.display = run.text = value
        changed++
      }
    }
  })
  return changed
}
