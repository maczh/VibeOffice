/* Conditional formatting: sqref parsing and rule evaluation. Supported types: cellIs,
 * containsText/notContains/beginsWith/endsWith, duplicateValues/uniqueValues, top10,
 * aboveAverage, expression, containsBlanks/notContainsBlanks/containsErrors/noErrors.
 * Color scales, data bars and icon sets are also evaluated for the canvas grid. */
import { type Sheet, type Workbook, type CfRule, type CfRange, type CfValue, addr, parseAddr, colIndex } from './model'
import { parseFormula, evalNode, toNum, toStr, toBool, Err, type Node, type Val, type EvalCtx } from './formula'

export interface CfOverlay {
  fill?: string; color?: string; bold?: boolean; italic?: boolean; underline?: boolean
  bar?: { fraction: number; color: string; showValue: boolean }
  icon?: { set: string; index: number; count: number; showValue: boolean }
}

const MAX_R = 1048575
const MAX_C = 16383

export function parseSqref(s: string): CfRange[] {
  const out: CfRange[] = []
  for (const part of s.split(/\s+/)) {
    if (!part) continue
    const [a, b] = part.split(':')
    const ra = parseAddr(a)
    const rb = b ? parseAddr(b) : ra
    if (ra && rb) { out.push({ r1: Math.min(ra.r, rb.r), c1: Math.min(ra.c, rb.c), r2: Math.max(ra.r, rb.r), c2: Math.max(ra.c, rb.c) }); continue }
    // whole columns (A:C) or rows (1:3)
    const cm = /^([A-Za-z]+)(?::([A-Za-z]+))?$/.exec(part)
    if (cm) { out.push({ r1: 0, c1: colIndex(cm[1]), r2: MAX_R, c2: colIndex(cm[2] || cm[1]) }); continue }
    const rm = /^(\d+)(?::(\d+))?$/.exec(part)
    if (rm) out.push({ r1: +rm[1] - 1, c1: 0, r2: +(rm[2] || rm[1]) - 1, c2: MAX_C })
  }
  return out
}

export const sqrefOf = (ranges: CfRange[]): string =>
  ranges.map((g) => g.r1 === g.r2 && g.c1 === g.c2 ? addr(g.r1, g.c1) : `${addr(g.r1, g.c1)}:${addr(g.r2, g.c2)}`).join(' ')

const inRange = (g: CfRange, r: number, c: number): boolean => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2

/* ---------- formula translation (relative refs move with the cell, $ refs stay) ---------- */
export function shiftNode(n: Node, dr: number, dc: number): Node {
  switch (n.k) {
    case 'ref': { const f = n.ref; return { k: 'ref', ref: { ...f, r: f.absR ? f.r : f.r + dr, c: f.absC ? f.c : f.c + dc } } }
    case 'range': {
      const g = n.range
      return { k: 'range', range: { ...g, r1: g.absR1 ? g.r1 : g.r1 + dr, c1: g.absC1 ? g.c1 : g.c1 + dc, r2: g.absR2 ? g.r2 : g.r2 + dr, c2: g.absC2 ? g.c2 : g.c2 + dc } }
    }
    case 'un': return { k: 'un', op: n.op, a: shiftNode(n.a, dr, dc) }
    case 'pct': return { k: 'pct', a: shiftNode(n.a, dr, dc) }
    case 'bin': return { k: 'bin', op: n.op, a: shiftNode(n.a, dr, dc), b: shiftNode(n.b, dr, dc) }
    case 'call': return { k: 'call', name: n.name, args: n.args.map((a) => shiftNode(a, dr, dc)) }
    case 'name': return n
    default: return n
  }
}

/* ---------- per-draw preparation: aggregates computed once over each rule's ranges ---------- */
interface PreparedRule {
  rule: CfRule
  asts: (Node | null)[]
  anchor: { r: number; c: number }
  counts?: Map<string, number>
  threshold?: number
  mean?: number
  sd?: number
  text?: string
  nums?: number[]
}

export interface CfCtx { sheet: Sheet; wb: Workbook; rules: PreparedRule[] }

const valKey = (v: Val): string | null => {
  if (v == null || v === '') return null
  if (typeof v === 'number') return 'n' + v
  if (typeof v === 'boolean') return 'b' + v
  return 's' + String(v).toLowerCase()
}

function extentOf(sheet: Sheet): { maxR: number; maxC: number } {
  let maxR = 0, maxC = 0
  for (const key of sheet.cells.keys()) {
    const rc = parseAddr(key)!
    if (rc.r > maxR) maxR = rc.r
    if (rc.c > maxC) maxC = rc.c
  }
  return { maxR, maxC }
}

function eachInRange(sheet: Sheet, ranges: CfRange[], maxR: number, maxC: number, fn: (v: Val, r: number, c: number) => void): void {
  for (const g of ranges) {
    const r2 = Math.min(g.r2, maxR), c2 = Math.min(g.c2, maxC)
    for (let r = g.r1; r <= r2; r++) for (let c = g.c1; c <= c2; c++) {
      const cell = sheet.cells.get(addr(r, c))
      fn(cell?.t === 'e' ? new Err(String(cell.v)) : (cell?.v ?? '') as Val, r, c)
    }
  }
}

export function prepareCf(sheet: Sheet, wb: Workbook): CfCtx {
  const { maxR, maxC } = extentOf(sheet)
  const rules: PreparedRule[] = []
  for (const rule of [...sheet.cf].sort((a, b) => a.priority - b.priority)) {
    if (rule.raw) continue
    const anchor = rule.ranges.length ? { r: rule.ranges[0].r1, c: rule.ranges[0].c1 } : { r: 0, c: 0 }
    const p: PreparedRule = { rule, anchor, asts: (rule.formulas || []).map((f) => { try { return parseFormula(f) } catch { return null } }) }
    if (rule.type === 'duplicateValues' || rule.type === 'uniqueValues') {
      p.counts = new Map()
      eachInRange(sheet, rule.ranges, maxR, maxC, (v) => {
        const k = valKey(v)
        if (k != null) p.counts!.set(k, (p.counts!.get(k) || 0) + 1)
      })
    } else if (rule.type === 'top10') {
      const nums: number[] = []
      eachInRange(sheet, rule.ranges, maxR, maxC, (v) => { if (typeof v === 'number') nums.push(v) })
      nums.sort((a, b) => rule.bottom ? a - b : b - a)
      const rank = rule.rank || 10
      const n = rule.percent ? Math.max(1, Math.round(nums.length * rank / 100)) : Math.min(rank, nums.length)
      if (n > 0) p.threshold = nums[n - 1]
    } else if (rule.type === 'aboveAverage') {
      const nums: number[] = []
      eachInRange(sheet, rule.ranges, maxR, maxC, (v) => { if (typeof v === 'number') nums.push(v) })
      if (nums.length) {
        p.mean = nums.reduce((a, b) => a + b, 0) / nums.length
        p.sd = Math.sqrt(nums.reduce((a, b) => a + (b - p.mean!) ** 2, 0) / nums.length)
      }
    } else if (rule.type === 'colorScale' || rule.colorScale || rule.type === 'dataBar' || rule.dataBar || rule.type === 'iconSet' || rule.iconSet) {
      const nums: number[] = []
      eachInRange(sheet, rule.ranges, maxR, maxC, (v) => { if (typeof v === 'number' && isFinite(v)) nums.push(v) })
      p.nums = nums
    } else if (rule.type === 'containsText' || rule.type === 'notContains' || rule.type === 'beginsWith' || rule.type === 'endsWith') {
      p.text = (rule.text ?? quotedText(rule.formulas?.[0]) ?? '').toLowerCase()
    }
    rules.push(p)
  }
  return { sheet, wb, rules }
}

function quotedText(f?: string): string | null {
  if (!f) return null
  const m = /"((?:[^"]|"")*)"/.exec(f)
  return m ? m[1].replace(/""/g, '"') : null
}

/* ---------- evaluation ---------- */
function valueAt(wb: Workbook, sheet: Sheet, sheetName: string | undefined, r: number, c: number): Val {
  const s = sheetName ? wb.sheets.find((x) => x.name === sheetName) : sheet
  const cell = s?.cells.get(addr(r, c))
  if (!cell) return ''
  if (cell.t === 'e') return new Err(String(cell.v))
  return (cell.v ?? '') as Val
}

function evalAst(ast: Node, ctx: CfCtx, r: number, c: number, anchor: { r: number; c: number }): Val {
  const dr = r - anchor.r, dc = c - anchor.c
  const n = dr || dc ? shiftNode(ast, dr, dc) : ast
  const ec: EvalCtx = {
    current: { r, c },
    get: (ref) => valueAt(ctx.wb, ctx.sheet, ref.sheet, ref.r, ref.c),
    range: (rg) => {
      const out: Val[] = []
      for (let rr = rg.r1; rr <= rg.r2; rr++) for (let cc = rg.c1; cc <= rg.c2; cc++) out.push(valueAt(ctx.wb, ctx.sheet, rg.sheet, rr, cc))
      return out
    },
  }
  try { return evalNode(n, ec) } catch (e) { return e instanceof Err ? e : new Err('#VALUE!') }
}

const numeric = (v: Val): boolean => typeof v === 'number' || (typeof v === 'string' && v.trim() !== '' && !isNaN(Number(v)))
const str = (v: Val): string => { const s = toStr(v); return s instanceof Err ? '' : s }

function compare(v: Val, op: string, a: Val, b?: Val): boolean {
  let cmp: number
  if (numeric(v) && numeric(a) && (b == null || numeric(b))) {
    const nv = toNum(v) as number, na = toNum(a) as number
    cmp = nv < na ? -1 : nv > na ? 1 : 0
    if (op === 'between' || op === 'notBetween') {
      const nb = toNum(b!) as number
      const inside = nv >= Math.min(na, nb) && nv <= Math.max(na, nb)
      return op === 'between' ? inside : !inside
    }
  } else {
    const sv = str(v).toLowerCase(), sa = str(a).toLowerCase()
    cmp = sv < sa ? -1 : sv > sa ? 1 : 0
    if (op === 'between' || op === 'notBetween') {
      const sb = str(b!).toLowerCase()
      const inside = sv >= (sa < sb ? sa : sb) && sv <= (sa > sb ? sa : sb)
      return op === 'between' ? inside : !inside
    }
  }
  switch (op) {
    case 'greaterThan': return cmp > 0
    case 'lessThan': return cmp < 0
    case 'greaterThanOrEqual': return cmp >= 0
    case 'lessThanOrEqual': return cmp <= 0
    case 'equal': return cmp === 0
    case 'notEqual': return cmp !== 0
    default: return false
  }
}

function matches(p: PreparedRule, ctx: CfCtx, r: number, c: number): boolean {
  const rule = p.rule
  const cell = ctx.sheet.cells.get(addr(r, c))
  const v: Val = cell?.t === 'e' ? new Err(String(cell.v)) : (cell?.v ?? '') as Val
  switch (rule.type) {
    case 'cellIs': {
      if (!rule.operator || !p.asts.length || !p.asts[0]) return false
      const a = evalAst(p.asts[0], ctx, r, c, p.anchor)
      if (a instanceof Err) return false
      const b = p.asts[1] ? evalAst(p.asts[1], ctx, r, c, p.anchor) : undefined
      if (b instanceof Err) return false
      return compare(v, rule.operator, a, b)
    }
    case 'expression': {
      if (!p.asts[0]) return false
      const res = evalAst(p.asts[0], ctx, r, c, p.anchor)
      return !(res instanceof Err) && toBool(res) === true
    }
    case 'containsText': return str(v).toLowerCase().includes(p.text || '')
    case 'notContains': return !str(v).toLowerCase().includes(p.text || '')
    case 'beginsWith': return str(v).toLowerCase().startsWith(p.text || '')
    case 'endsWith': return str(v).toLowerCase().endsWith(p.text || '')
    case 'duplicateValues': return (p.counts?.get(valKey(v) ?? '') || 0) > 1
    case 'uniqueValues': return (p.counts?.get(valKey(v) ?? '') || 0) === 1
    case 'top10':
      return typeof v === 'number' && p.threshold != null && (rule.bottom ? v <= p.threshold : v >= p.threshold)
    case 'aboveAverage': {
      if (typeof v !== 'number' || p.mean == null) return false
      const off = (rule.stdDev || 0) * (p.sd || 0)
      const below = rule.aboveAverage === false
      const t = below ? p.mean - off : p.mean + off
      if (below) return rule.equalAverage ? v <= t : v < t
      return rule.equalAverage ? v >= t : v > t
    }
    case 'containsBlanks': return v === ''
    case 'notContainsBlanks': return v !== ''
    case 'containsErrors': return v instanceof Err
    case 'noErrors': return !(v instanceof Err)
    default: return false
  }
}

/** the differential style a cell picks up from the sheet's rules, highest priority first */
export function cfOverlay(ctx: CfCtx, r: number, c: number): CfOverlay | undefined {
  let out: CfOverlay | undefined
  for (const p of ctx.rules) {
    if (!p.rule.ranges.some((g) => inRange(g, r, c))) continue
    const numericValue = ctx.sheet.cells.get(addr(r, c))?.v
    if (typeof numericValue === 'number' && p.nums?.length) {
      const rule = p.rule
      if (rule.colorScale) {
        const values = rule.colorScale.cfvo.map((v) => cfValue(v, p.nums!))
        const colors = rule.colorScale.colors.map(normalColor)
        const t = values.length < 2 ? 0.5 : values[values.length - 1] === values[0] ? 0.5 : Math.max(0, Math.min(1, (numericValue - values[0]) / (values[values.length - 1] - values[0])))
        const fill = colors.length >= 3 && t > 0.5 ? mix(colors[1], colors[2], (t - 0.5) * 2) : mix(colors[0] || '#FFFFFF', colors[1] || colors[0] || '#FFFFFF', Math.min(1, t * 2))
        out = out || {}; if (!out.fill) out.fill = fill
        if (rule.stopIfTrue) break
        continue
      }
      if (rule.dataBar) {
        const values = rule.dataBar.cfvo.map((v) => cfValue(v, p.nums!))
        const lo = values[0] ?? Math.min(...p.nums!), hi = values[1] ?? Math.max(...p.nums!)
        const fraction = hi === lo ? 1 : Math.max(0, Math.min(1, (numericValue - lo) / (hi - lo)))
        out = out || {}; if (!out.bar) out.bar = { fraction, color: normalColor(rule.dataBar.color), showValue: rule.dataBar.showValue !== false }
        if (rule.stopIfTrue) break
        continue
      }
      if (rule.iconSet) {
        const thresholds = rule.iconSet.cfvo.map((v) => cfValue(v, p.nums!))
        let index = 0
        for (let i = thresholds.length - 1; i >= 1; i--) if (numericValue >= thresholds[i]) { index = i; break }
        if (rule.iconSet.reverse) index = thresholds.length - 1 - index
        out = out || {}; if (!out.icon) out.icon = { set: rule.iconSet.set, index, count: thresholds.length, showValue: rule.iconSet.showValue !== false }
        if (rule.stopIfTrue) break
        continue
      }
    }
    if (!matches(p, ctx, r, c)) continue
    const dxf = p.rule.dxfId != null ? ctx.wb.dxfs[p.rule.dxfId] : undefined
    const s = dxf?.style
    if (s) {
      out = out || {}
      if (out.fill == null && s.fill) out.fill = s.fill
      if (out.color == null && s.font?.color) out.color = s.font.color
      if (out.bold == null && s.font?.bold != null) out.bold = s.font.bold
      if (out.italic == null && s.font?.italic != null) out.italic = s.font.italic
      if (out.underline == null && s.font?.underline != null) out.underline = s.font.underline
    }
    if (p.rule.stopIfTrue) break
  }
  return out
}

function normalColor(s: string): string {
  const x = String(s || '').replace(/^#/, '')
  return '#' + (x.length === 8 ? x.slice(2) : x).padStart(6, '0').slice(-6)
}

function mix(a: string, b: string, t: number): string {
  const aa = normalColor(a), bb = normalColor(b)
  const n = (x: string) => parseInt(x, 16)
  const f = (x: number, y: number) => Math.round(x + (y - x) * t).toString(16).padStart(2, '0')
  return '#' + f(n(aa.slice(1, 3)), n(bb.slice(1, 3))) + f(n(aa.slice(3, 5)), n(bb.slice(3, 5))) + f(n(aa.slice(5, 7)), n(bb.slice(5, 7)))
}

function cfValue(v: CfValue, nums: number[]): number {
  const lo = Math.min(...nums), hi = Math.max(...nums)
  if (v.type === 'min') return lo
  if (v.type === 'max') return hi
  const n = Number(v.value)
  if (!isFinite(n)) return lo
  if (v.type === 'percent' || v.type === 'percentile') return lo + (hi - lo) * n / 100
  return n
}
