/* Dependency-ordered recalculation of all formula cells in a workbook. */
import { type Workbook, type DefinedName, addr, parseAddr, colName } from './model'
import { parseFormula, evalNode, collectRefs, Err, type Node, type Val, type EvalCtx, type RangeVal, type RefNode, type RangeNode } from './formula'

interface FCell { key: string; sheet: number; r: number; c: number; ast: ReturnType<typeof parseFormula>; deps: string[] }

const MAX_R = 1048576
const MAX_C = 16384
// rows and columns are stored zero-based, so the last row (1,048,576) is MAX_R - 1 and wraps there
const wrapAt = (v: number, max: number) => ((v % max) + max) % max

/** a defined name's relative references are stored relative to A1 and wrap at the sheet edges */
function shiftName(n: Node, dr: number, dc: number): Node {
  switch (n.k) {
    case 'ref': { const f = n.ref; return { k: 'ref', ref: { ...f, r: f.absR ? f.r : wrapAt(f.r + dr, MAX_R), c: f.absC ? f.c : wrapAt(f.c + dc, MAX_C) } } }
    case 'range': {
      const g = n.range
      return { k: 'range', range: { ...g, r1: g.absR1 ? g.r1 : wrapAt(g.r1 + dr, MAX_R), c1: g.absC1 ? g.c1 : wrapAt(g.c1 + dc, MAX_C), r2: g.absR2 ? g.r2 : wrapAt(g.r2 + dr, MAX_R), c2: g.absC2 ? g.c2 : wrapAt(g.c2 + dc, MAX_C) } }
    }
    case 'un': return { k: 'un', op: n.op, a: shiftName(n.a, dr, dc) }
    case 'pct': return { k: 'pct', a: shiftName(n.a, dr, dc) }
    case 'bin': return { k: 'bin', op: n.op, a: shiftName(n.a, dr, dc), b: shiftName(n.b, dr, dc) }
    case 'call': return { k: 'call', name: n.name, args: n.args.map((a) => shiftName(a, dr, dc)) }
    default: return n
  }
}

function hasRelative(n: Node): boolean {
  switch (n.k) {
    case 'ref': return !n.ref.absR || !n.ref.absC
    case 'range': return !n.range.absR1 || !n.range.absC1 || !n.range.absR2 || !n.range.absC2
    case 'un': case 'pct': return hasRelative(n.a)
    case 'bin': return hasRelative(n.a) || hasRelative(n.b)
    case 'call': return n.args.some(hasRelative)
    default: return false
  }
}

/** a sheet-scoped name hides a workbook name of the same spelling; hidden names still resolve */
function findName(wb: Workbook, name: string, sheet: number, qual?: string): DefinedName | undefined {
  let scope = sheet
  if (qual != null) {
    const i = wb.sheets.findIndex((s) => s.name.toLowerCase() === qual.toLowerCase())
    if (i < 0) return undefined
    scope = i
  }
  const key = name.toLowerCase()
  const local = wb.names.find((n) => n.scope === scope && n.name.toLowerCase() === key)
  if (local) return local
  if (qual != null) return undefined
  return wb.names.find((n) => n.scope == null && n.name.toLowerCase() === key)
}

export function validName(name: string): boolean {
  if (!/^[\p{L}_][\p{L}\p{N}_.]{0,254}$/u.test(name) || /^(?:[rc]|r\d+c\d+|_xl(?:nm|fn)\..*)$/i.test(name)) return false
  try { return parseFormula(name).k === 'name' } catch { return false }
}

/** Resolve tokens before changing the definition. Reject a new spelling already in use
 * even across scopes: otherwise an existing reference can silently change its binding. */
export function renameDefinedName(wb: Workbook, index: number, name: string): boolean {
  const def = wb.names[index]
  if (!def || def.hidden || !validName(name) || /^_xl(?:nm|fn)\./i.test(def.name)) return false
  const key = def.name.toLowerCase()
  if (key !== name.toLowerCase() && wb.names.some(n => n.name.toLowerCase() === name.toLowerCase())) return false
  const tokens = /"(?:[^"]|"")*"|\[[^\]]*\]|((?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)!)?([\p{L}\p{N}_.$]+)/gu
  function update(text: string, sheet: number) {
    return text.replace(tokens, (token, prefix, word, offset) => {
      if (!word || word.toLowerCase() !== key || text[offset - 1] === ']' || /^[!(\[]/.test(text[offset + token.length])) return token
      const qualifier = prefix?.slice(0,-1).replace(/^'(.*)'$/, '$1').replace(/''/g, "'")
      return findName(wb, word, sheet, qualifier) === def ? (prefix || '') + name : token
    })
  }
  for (const n of wb.names) n.ref = update(n.ref, n.scope ?? -1)
  wb.sheets.forEach((s, i) => {
    for (const cell of s.cells.values()) if (cell.f) cell.f = update(cell.f, i)
    for (const rule of s.cf) if (rule.formulas) rule.formulas = rule.formulas.map(f => update(f, i))
    for (const rule of s.dv) {
      if (rule.f1) rule.f1 = update(rule.f1, i)
      if (rule.f2) rule.f2 = update(rule.f2, i)
    }
    for (const link of s.links) if (!link.target && link.location) link.location = update(link.location, i)
  })
  def.name = name
  return true
}

function nameNode(def: DefinedName, r: number, c: number): Node | null {
  let ast: Node
  try { ast = parseFormula(def.ref.replace(/^=/, '')) } catch { return null }
  // stored as if written in A1; rows are zero-based, so a use one row down (r = 1) shifts by 1
  if (hasRelative(ast) && (r || c)) ast = shiftName(ast, r, c)
  return ast
}

function sheetIndex(wb: Workbook, name?: string, fallback = 0): number {
  if (!name) return fallback
  if (name.startsWith('[')) {
    const i = wb.externalSheets?.findIndex(s => s.name.toLowerCase() === name.toLowerCase()) ?? -1
    return i < 0 ? -1 : wb.sheets.length + i
  }
  return wb.sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase())
}

export function recalc(wb: Workbook): void {
  const fcells: FCell[] = []
  const byKey = new Map<string, FCell>()
  wb.sheets.forEach((sheet, si) => {
    for (const [key, cell] of sheet.cells) {
      if (!cell.f) continue
      const rc = parseAddr(key)!
      try {
        const ast = expandNames(wb, parseFormula(cell.f), si, rc.r, rc.c)
        const refs: { refs: RefNode[]; ranges: RangeNode[] } = { refs: [], ranges: [] }
        collectRefs(ast, refs)
        // A missing external sheet cache cannot be refreshed offline. Keep the stored result.
        if (cell.v != null && [...refs.refs, ...refs.ranges].some(r => r.sheet?.startsWith('[') && sheetIndex(wb, r.sheet) < 0)) continue
        const deps: string[] = []
        for (const r of refs.refs) deps.push(sheetIndex(wb, r.sheet, si) + '!' + addr(r.r, r.c))
        for (const rg of refs.ranges) {
          const s = sheetIndex(wb, rg.sheet, si)
          // Large sparse ranges use on-demand evaluation, not a dependency per blank cell.
          if ((rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1) > 10000) continue
          for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) deps.push(s + '!' + addr(r, c))
        }
        const fc: FCell = { key: si + '!' + key, sheet: si, r: rc.r, c: rc.c, ast, deps }
        fcells.push(fc); byKey.set(fc.key, fc)
      } catch {
        cell.v = '#VALUE!'; cell.t = 'e'
      }
    }
  })

  // Kahn topological order over formula cells
  const indeg = new Map<string, number>()
  const dependents = new Map<string, string[]>()
  for (const fc of fcells) {
    let d = 0
    for (const dep of fc.deps) {
      if (byKey.has(dep)) { d++; dependents.set(dep, [...(dependents.get(dep) || []), fc.key]) }
    }
    indeg.set(fc.key, d)
  }
  const queue = fcells.filter((f) => (indeg.get(f.key) || 0) === 0).map((f) => f.key)
  const order: string[] = []
  while (queue.length) {
    const k = queue.shift()!
    order.push(k)
    for (const d of dependents.get(k) || []) {
      const n = (indeg.get(d) || 0) - 1
      indeg.set(d, n)
      if (n === 0) queue.push(d)
    }
  }
  const cyclic = new Set(fcells.filter((f) => indeg.get(f.key)).map((f) => f.key))

  const done = new Set<string>(), evaluating = new Set<string>()
  const valueOf = (si: number, r: number, c: number): Val => {
    if (si < 0) return new Err('#REF!')
    const source = wb.sheets[si] ?? wb.externalSheets?.[si - wb.sheets.length]
    const cell = source?.cells.get(addr(r, c))
    if (!cell) return ''
    if (cell.f) {
      const key = si + '!' + addr(r, c)
      if (cyclic.has(key) || evaluating.has(key)) return new Err('#REF!')
      if (!done.has(key) && byKey.has(key)) calculate(key)
    }
    if (cell.t === 'e') return new Err(String(cell.v))
    return (cell.v ?? '') as Val
  }

  // A computed address may point ahead of the static dependency order.
  function calculate(key: string) {
    if (done.has(key)) return
    evaluating.add(key)
    const fc = byKey.get(key)!
    const sheet = wb.sheets[fc.sheet]
    const cell = sheet.cells.get(addr(fc.r, fc.c))!
    const ctx: EvalCtx = {
      current: { r: fc.r, c: fc.c },
      get: (ref) => valueOf(sheetIndex(wb, ref.sheet, fc.sheet), ref.r, ref.c),
      range: (rg) => {
        const s = sheetIndex(wb, rg.sheet, fc.sheet)
        if (s < 0) return [new Err('#REF!')]
        if ((rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1) > 1048576) return [new Err('#NUM!')]
        const out: Val[] = []
        for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) out.push(valueOf(s, r, c))
        ;(out as RangeVal).__dims = [rg.r2 - rg.r1 + 1, rg.c2 - rg.c1 + 1]
        return out
      },
    }
    let v: Val
    try { v = evalNode(fc.ast, ctx) } catch (e) { v = e instanceof Err ? e : new Err('#VALUE!') }
    if (Array.isArray(v)) v = v.length ? v[0] : ''
    if (v instanceof Err) { cell.v = v.code; cell.t = 'e' }
    else if (typeof v === 'number') { cell.v = v; cell.t = 'n' }
    else if (typeof v === 'boolean') { cell.v = v; cell.t = 'b' }
    else { cell.v = typeof v === 'string' ? v : String(v); cell.t = 's' }
    evaluating.delete(key); done.add(key)
  }
  for (const key of order) calculate(key)
  for (const key of cyclic) {
    const fc = byKey.get(key)!
    const cell = wb.sheets[fc.sheet].cells.get(addr(fc.r, fc.c))!
    cell.v = '#REF!'; cell.t = 'e'
  }
}

/** names expanded once, so a formula's dependencies include the cells its names point at */
function expandNames(wb: Workbook, n: Node, sheet: number, r: number, c: number, seen = new Set<string>()): Node {
  if (n.k === 'name') {
    const def = findName(wb, n.name, sheet, n.sheet)
    if (!def) return n
    const key = (def.scope ?? -1) + '!' + def.name.toLowerCase()
    if (seen.has(key)) return { k: 'err', v: '#REF!' }
    const ast = nameNode(def, r, c)
    if (!ast) return n
    return expandNames(wb, ast, sheet, r, c, new Set(seen).add(key))
  }
  if (n.k === 'un' || n.k === 'pct') return { ...n, a: expandNames(wb, n.a, sheet, r, c, seen) }
  if (n.k === 'bin') return { ...n, a: expandNames(wb, n.a, sheet, r, c, seen), b: expandNames(wb, n.b, sheet, r, c, seen) }
  if (n.k === 'call') return { ...n, args: n.args.map((a) => expandNames(wb, a, sheet, r, c, seen)) }
  return n
}
