import { emptyPara, type Doc, type Para, type Run } from './engine/model'

export interface FindOptions { text: string; replace?: string; matchCase?: boolean; wholeWord?: boolean; wildcards?: boolean; allForms?: boolean; soundsLike?: boolean }
export interface FindHit { index: number; end: number; value: string; groups: string[] }
const esc = (value: string) => value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
const soundex = (word: string) => { const value = word.toUpperCase().replace(/[^A-Z]/g, ''); if (!value) return ''; const map: Record<string, number> = { B: 1, F: 1, P: 1, V: 1, C: 2, G: 2, J: 2, K: 2, Q: 2, S: 2, X: 2, Z: 2, D: 3, T: 3, L: 4, M: 5, N: 5, R: 6 }; let result = value[0], last = map[value[0]] || 0; for (const char of value.slice(1)) { const code = map[char] || 0; if (code && code !== last) result += code; if (char !== 'H' && char !== 'W') last = code } return (result + '000').slice(0, 4) }
function source(options: FindOptions) { let pattern = options.wildcards ? options.text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\\\*/g, '[^\\r]*?').replace(/\\\?/g, '[^\\r]') : esc(options.text); if (options.allForms) pattern = `${esc(options.text.replace(/(ing|ed|es|s)$/i, ''))}(?:s|es|ed|d|ing|er|ers|ly|'s)?`; if (options.wholeWord) pattern = `(?<![\\p{L}\\p{N}_])${pattern}(?![\\p{L}\\p{N}_])`; return pattern }
export function findAll(value: string, options: FindOptions): FindHit[] { if (!options.text) return []; let re: RegExp; try { re = new RegExp(source(options), `gu${options.matchCase || options.wildcards ? '' : 'i'}`) } catch { throw new Error('The Find What text contains an invalid pattern.') } const expected = options.soundsLike ? soundex(options.text) : ''; const hits: FindHit[] = []; let match: RegExpExecArray | null; while ((match = re.exec(value))) { if (!expected || soundex(match[0]) === expected) hits.push({ index: match.index, end: match.index + match[0].length, value: match[0], groups: match.slice(1) }); if (match[0] === '') re.lastIndex++ } return hits }
function replacement(hit: FindHit, options: FindOptions) {
  return (options.replace ?? '').replace(/\\(\d+)|\^([&pt])/g, (_, group, code) => {
    if (group) return hit.groups[Number(group) - 1] ?? ''
    return code === '&' ? hit.value : code === 'p' ? '\n' : '\t'
  })
}

export function replaceAll(value: string, options: FindOptions) {
  const hits = findAll(value, options)
  let result = value
  for (const hit of hits.reverse()) result = result.slice(0, hit.index) + replacement(hit, options) + result.slice(hit.end)
  return { value: result, count: hits.length }
}

export function replaceInDoc(doc: Doc, options: FindOptions, all: boolean): number {
  let count = 0
  function visit(para: Para): Para[] {
    if (!all && count) return [para]
    const lines: Run[][] = [[]]
    const before = count
    let start = 0
    while (start < para.runs.length) {
      const run = para.runs[start]
      if (run.text == null || run.image || run.raw != null || run.tab || run.br || (!all && count)) {
        lines.at(-1)!.push(run)
        start++
        continue
      }
      let end = start, text = ''
      while (end < para.runs.length) {
        const next = para.runs[end]
        if (next.text == null || next.image || next.raw != null || next.tab || next.br) break
        text += next.text
        end++
      }
      const hits = findAll(text, options)
      if (!all) hits.splice(1)
      let offset = 0, match = 0
      for (const current of para.runs.slice(start, end)) {
        const value = current.text!
        const limit = offset + value.length
        let pos = offset
        while (match < hits.length && hits[match].index < limit) {
          const hit = hits[match]
          if (hit.index > pos) lines.at(-1)!.push({ ...current, text: value.slice(pos - offset, hit.index - offset) })
          if (hit.index >= offset) {
            for (const token of replacement(hit, options).split(/([\n\t])/)) {
              if (token === '\n') lines.push([])
              else if (token === '\t') lines.at(-1)!.push({ tab: true, rPr: current.rPr })
              else if (token) lines.at(-1)!.push({ ...current, text: token })
            }
            count++
          }
          pos = hit.end
          if (pos > limit) break
          match++
        }
        if (pos < limit) lines.at(-1)!.push(pos === offset ? current : { ...current, text: value.slice(pos - offset) })
        offset = limit
      }
      start = end
    }
    if (before === count) return [para]
    return lines.map((runs, i) => ({ ...(i ? emptyPara(para.pPr) : para), runs, raw: undefined }))
  }
  doc.blocks = doc.blocks.flatMap<Doc['blocks'][number]>(block => {
    if (block.kind === 'p') return visit(block)
    for (const row of block.rows) for (const cell of row) cell.paras = cell.paras.flatMap(visit)
    return [block]
  })
  return count
}
