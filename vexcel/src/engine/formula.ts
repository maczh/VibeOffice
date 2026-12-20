/* Formula engine: tokenizer → Pratt parser → evaluator, with a function library and
 * dependency-ordered recalculation. Values: number | string | boolean | Err | array (range). */
import { parseAddr, colIndex, colName } from './model'
import { wildcard } from './wildcard'
import { formatValue, excelDate, fromExcel } from './numfmt'
export { excelDate, fromExcel } from './numfmt'

/** Translate A1 references in copied cells and shared formula followers without reformatting the formula. */
export function translateRefs(formula: string, dr: number, dc: number): string {
  return formula.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|(?<![\p{L}\p{N}_.])([$]?)([a-zA-Z]{1,3})([$]?)([1-9]\d*)(?![\p{L}\p{N}_.!(])/gu,
    (token, fixedCol, letters, fixedRow, digits) => {
      if (!letters) return token
      const col = colIndex(letters), row = Number(digits) - 1
      if (col >= 16384 || row >= 1048576) return token
      const c = fixedCol ? col : col + dc, r = fixedRow ? row : row + dr
      if (c < 0 || c >= 16384 || r < 0 || r >= 1048576) return '#REF!'
      return `${fixedCol}${colName(c)}${fixedRow}${r + 1}`
    })
}

export class Err {
  constructor(public code: string) {}
  toString(): string { return this.code }
}
export const DIV0 = () => new Err('#DIV/0!')
export const VALUE = () => new Err('#VALUE!')
export const REF = () => new Err('#REF!')
export const NAME = () => new Err('#NAME?')
export const NA = () => new Err('#N/A')
export const NUM = () => new Err('#NUM!')

export type Val = number | string | boolean | Err | Val[]
export interface RefNode { r: number; c: number; sheet?: string; absR?: boolean; absC?: boolean }
export interface RangeNode { r1: number; c1: number; r2: number; c2: number; sheet?: string; absR1?: boolean; absC1?: boolean; absR2?: boolean; absC2?: boolean }

export type Node =
  | { k: 'num'; v: number }
  | { k: 'str'; v: string }
  | { k: 'bool'; v: boolean }
  | { k: 'err'; v: string }
  | { k: 'ref'; ref: RefNode }
  | { k: 'range'; range: RangeNode }
  | { k: 'un'; op: string; a: Node }
  | { k: 'bin'; op: string; a: Node; b: Node }
  | { k: 'pct'; a: Node }
  | { k: 'call'; name: string; args: Node[] }
  | { k: 'name'; name: string; sheet?: string }

/* ---------- tokenizer ---------- */
interface Tok { t: string; v: string }
function tokenize(src: string): Tok[] {
  const out: Tok[] = []
  let i = 0
  const n = src.length
  while (i < n) {
    const ch = src[i]
    if (ch === ' ' || ch === '\t' || ch === '\n') { i++; continue }
    if (ch === '#') {
      const error = /^#(?:REF!(?:\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)?|VALUE!|DIV\/0!|NAME\?|N\/A|NUM!|NULL!)/i.exec(src.slice(i))
      if (!error) throw VALUE()
      out.push({ t: 'ident', v: error[0].toUpperCase().startsWith('#REF!') ? '#REF!' : error[0] }); i += error[0].length; continue
    }
    if (ch === '"') {
      let s = ''; i++
      while (i < n) { if (src[i] === '"') { if (src[i + 1] === '"') { s += '"'; i += 2 } else { i++; break } } else s += src[i++] }
      out.push({ t: 'str', v: s }); continue
    }
    if (/[0-9.]/.test(ch)) {
      let s = ''
      while (i < n && /[0-9.]/.test(src[i])) s += src[i++]
      if (src[i] === 'e' || src[i] === 'E') { s += src[i++]; if (src[i] === '+' || src[i] === '-') s += src[i++]; while (i < n && /[0-9]/.test(src[i])) s += src[i++] }
      out.push({ t: 'num', v: s }); continue
    }
    if (ch === '[') {
      const match = /^\[\d+\][\p{L}\p{N}_.]+![\p{L}\p{N}_.$]+/u.exec(src.slice(i))
      if (!match) throw VALUE()
      out.push({ t: 'ident', v: match[0] }); i += match[0].length; continue
    }
    if (ch === "'") {
      const match = /^'(?:[^']|'')+'![\p{L}\p{N}_.$]+/u.exec(src.slice(i))
      if (!match) throw VALUE()
      out.push({ t: 'ident', v: match[0] }); i += match[0].length; continue
    }
    if (/[\p{L}_$]/u.test(ch)) {
      let s = ''
      while (i < n && /[\p{L}\p{N}_.$!]/u.test(src[i])) s += src[i++]
      // sheet-qualified or range
      out.push({ t: 'ident', v: s }); continue
    }
    if (ch === '<' && src[i + 1] === '>') { out.push({ t: 'op', v: '<>' }); i += 2; continue }
    if (ch === '<' && src[i + 1] === '=') { out.push({ t: 'op', v: '<=' }); i += 2; continue }
    if (ch === '>' && src[i + 1] === '=') { out.push({ t: 'op', v: '>=' }); i += 2; continue }
    if ('+-*/^&=<>%,():'.includes(ch)) { out.push({ t: ch === '(' ? 'lp' : ch === ')' ? 'rp' : ch === ',' ? 'comma' : ch === ':' ? 'colon' : 'op', v: ch }); i++; continue }
    throw VALUE()
  }
  return out
}

function parseIdent(v: string): Node | null {
  const up = v.toUpperCase()
  if (up === 'TRUE') return { k: 'bool', v: true }
  if (up === 'FALSE') return { k: 'bool', v: false }
  if (/^#(DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|NULL!)$/.test(up)) return { k: 'err', v: up }
  // sheet prefix
  let sheet: string | undefined
  let body = v
  const bang = v.lastIndexOf('!')
  if (bang >= 0) { sheet = v.slice(0, bang).replace(/^'(.*)'$/, '$1').replace(/''/g, "'"); body = v.slice(bang + 1) }
  const clean = body.replace(/\$/g, '')
  const m = /^([A-Za-z]+)(\d+)$/.exec(clean)
  if (m && colIndex(m[1]) < 16384 && +m[2] >= 1 && +m[2] <= 1048576) {
    const am = /^(\$?)([A-Za-z]+)(\$?)(\d+)$/.exec(body)
    return { k: 'ref', ref: { r: +m[2] - 1, c: colIndex(m[1]), sheet, absR: am?.[3] === '$', absC: am?.[1] === '$' } }
  }
  return null
}

/* ---------- Pratt parser ---------- */
const PREC: Record<string, number> = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 }

export function parseFormula(src: string): Node {
  const toks = tokenize(src)
  let p = 0
  const peek = () => toks[p]
  const next = () => toks[p++]
  function parseExpr(minPrec: number): Node {
    let left = parseUnary()
    for (;;) {
      const t = peek()
      if (!t || t.t !== 'op' || !(t.v in PREC) || PREC[t.v] < minPrec) break
      const op = next().v
      const right = parseExpr(PREC[op] + (op === '^' ? 0 : 1))
      left = { k: 'bin', op, a: left, b: right }
    }
    return left
  }
  function parseUnary(): Node {
    const t = peek()
    if (t && t.t === 'op' && (t.v === '-' || t.v === '+')) { next(); return { k: 'un', op: t.v, a: parseUnary() } }
    return parsePostfix()
  }
  function parsePostfix(): Node {
    let a = parseAtom()
    while (peek() && peek().t === 'op' && peek().v === '%') { next(); a = { k: 'pct', a } }
    return a
  }
  function parseAtom(): Node {
    const t = next()
    if (!t) throw VALUE()
    if (t.t === 'num') return { k: 'num', v: parseFloat(t.v) }
    if (t.t === 'str') return { k: 'str', v: t.v }
    if (t.t === 'lp') { const e = parseExpr(1); if (next()?.t !== 'rp') throw VALUE(); return e }
    if (t.t === 'ident') {
      // function call?
      if (peek() && peek().t === 'lp') {
        next()
        const args: Node[] = []
        if (peek() && peek().t !== 'rp') {
          for (;;) {
            if (peek()?.t === 'comma' || peek()?.t === 'rp') {
              const fn = t.v.toUpperCase().replace(/^_XLFN\./,'')
              if (fn !== 'XLOOKUP' && fn !== 'XMATCH') throw VALUE()
              const mode = fn === 'XLOOKUP' ? 4 : 2
              if (args.length < mode-1 || args.length < 2) throw VALUE()
              args.push(args.length === mode-1 ? {k:'err',v:'#N/A'} : {k:'num',v:args.length === mode ? 0 : 1})
            } else args.push(parseExpr(1))
            if (peek()?.t !== 'comma') break
            next()
          }
        }
        if (next()?.t !== 'rp') throw VALUE()
        return { k: 'call', name: t.v.toUpperCase(), args }
      }
      // range A1:B2 ?
      if (peek() && peek().t === 'colon') {
        next()
        const b = next()
        const a = parseIdent(t.v); const bn = b && b.t === 'ident' ? parseIdent(b.v) : null
        if (a && a.k === 'ref' && bn && bn.k === 'ref') {
          const ar = a.ref, br = bn.ref
          return { k: 'range', range: {
            r1: Math.min(ar.r, br.r), c1: Math.min(ar.c, br.c), r2: Math.max(ar.r, br.r), c2: Math.max(ar.c, br.c), sheet: ar.sheet,
            absR1: ar.r <= br.r ? ar.absR : br.absR, absC1: ar.c <= br.c ? ar.absC : br.absC,
            absR2: ar.r >= br.r ? ar.absR : br.absR, absC2: ar.c >= br.c ? ar.absC : br.absC,
          } }
        }
        throw REF()
      }
      const id = parseIdent(t.v)
      if (id) return id
      // not a cell: a defined name, optionally qualified by its sheet (Sheet1!Total)
      const bang = t.v.lastIndexOf('!')
      const sheet = bang >= 0 ? t.v.slice(0, bang).replace(/^'(.*)'$/, '$1').replace(/''/g, "'") : undefined
      const name = bang >= 0 ? t.v.slice(bang + 1) : t.v
      if (name && !/^[0-9]/.test(name)) return { k: 'name', name, sheet }
      throw NAME()
    }
    throw VALUE()
  }
  const e = parseExpr(1)
  if (p < toks.length) throw VALUE()
  return e
}

/* ---------- coercion ---------- */
export function toNum(v: Val): number | Err {
  if (v instanceof Err) return v
  if (Array.isArray(v)) return v.length ? toNum(v[0]) : VALUE()
  if (typeof v === 'number') return v
  if (typeof v === 'boolean') return v ? 1 : 0
  if (v === '' ) return 0
  const n = Number(v)
  return isNaN(n) ? VALUE() : n
}
export function toStr(v: Val): string | Err {
  if (v instanceof Err) return v
  if (Array.isArray(v)) return v.length ? toStr(v[0]) : VALUE()
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  return String(v)
}
export function toBool(v: Val): boolean | Err {
  if (v instanceof Err) return v
  if (Array.isArray(v)) return v.length ? toBool(v[0]) : VALUE()
  if (typeof v === 'boolean') return v
  if (typeof v === 'number') return v !== 0
  if (v === 'TRUE') return true
  if (v === 'FALSE') return false
  const n = Number(v)
  return isNaN(n) ? VALUE() : n !== 0
}
const isErr = (v: unknown): v is Err => v instanceof Err
function flat(v: Val): Val[] { return Array.isArray(v) ? v.flatMap(flat) : [v] }
function nums(v: Val): number[] {
  const out: number[] = []
  for (const x of flat(v)) {
    if (typeof x === 'number') out.push(x)
    else if (typeof x === 'string' && x !== '' && !isNaN(Number(x))) out.push(Number(x))
    else if (typeof x === 'boolean') out.push(x ? 1 : 0)
  }
  return out
}

/* ---------- evaluator ---------- */
export interface EvalCtx {
  get(ref: RefNode): Val
  range(range: RangeNode): Val[]
  /** a defined name, already shifted to the cell that uses it; absent when the workbook has none */
  name?(name: string, sheet?: string): Node | null
  current?: { r: number; c: number }
}
export type RangeVal = Val[] & { __dims?: [number, number] }

// Keep addresses until a consumer needs values: ROW(A1) and OFFSET(A1,1,0)
// do not depend on the value in A1, even if that is the formula cell itself.
function reference(n: Node, ctx: EvalCtx): RangeNode | Err {
  if (n.k === 'range') return n.range
  if (n.k === 'ref') {
    const { r, c, sheet } = n.ref
    return { r1: r, r2: r, c1: c, c2: c, sheet }
  }
  if (n.k !== 'call') return VALUE()
  const args = n.args
  if (n.name === 'INDIRECT' && args.length && args.length <= 2) {
    const text = toStr(evalNode(args[0], ctx))
    if (isErr(text)) return text
    const a1 = args[1] ? toBool(evalNode(args[1], ctx)) : true
    if (isErr(a1)) return a1
    let address = text
    if (!a1) {
      // Translate both endpoints with the same origin, preserving the sheet qualifier.
      const start = text.lastIndexOf('!') + 1, ends = text.slice(start).split(':')
      if (ends.length > 2) return REF()
      const coord = (s: string, current: number) => !s ? current : s.startsWith('[') ? current + Number(s.slice(1, -1)) : Number(s) - 1
      const cells = []
      for (const end of ends) {
        const m = /^R(\[[+-]?\d+\]|\d+)?C(\[[+-]?\d+\]|\d+)?$/i.exec(end)
        if (!m) return REF()
        const r = coord(m[1], ctx.current?.r ?? 0), c = coord(m[2], ctx.current?.c ?? 0)
        if (r < 0 || r >= 1048576 || c < 0 || c >= 16384) return REF()
        cells.push(colName(c) + (r + 1))
      }
      address = text.slice(0,start) + cells.join(':')
    }
    try {
      const target = parseFormula(address)
      return target.k === 'ref' || target.k === 'range' ? reference(target, ctx) : REF()
    } catch { return REF() }
  }
  if (n.name !== 'OFFSET' || args.length < 3 || args.length > 5) return VALUE()
  const base = reference(args[0], ctx)
  if (isErr(base)) return base
  const values: number[] = []
  for (const arg of args.slice(1)) {
    const value = toNum(evalNode(arg, ctx))
    if (isErr(value)) return value
    if (!Number.isFinite(value)) return VALUE()
    values.push(Math.trunc(value))
  }
  const [dr, dc, height = base.r2 - base.r1 + 1, width = base.c2 - base.c1 + 1] = values
  const r1 = base.r1 + dr, c1 = base.c1 + dc, r2 = r1 + height - 1, c2 = c1 + width - 1
  return height <= 0 || width <= 0 || r1 < 0 || c1 < 0 || r2 >= 1048576 || c2 >= 16384
    ? REF() : { r1, c1, r2, c2, sheet: base.sheet }
}

export function evalNode(n: Node, ctx: EvalCtx): Val {
  switch (n.k) {
    case 'num': return n.v
    case 'str': return n.v
    case 'bool': return n.v
    case 'err': return new Err(n.v)
    case 'ref': return ctx.get(n.ref)
    case 'range': return ctx.range(n.range)
    case 'pct': { const a = toNum(evalNode(n.a, ctx)); return isErr(a) ? a : a / 100 }
    case 'un': {
      const a = toNum(evalNode(n.a, ctx)); if (isErr(a)) return a
      return n.op === '-' ? -a : a
    }
    case 'bin': {
      const a = evalNode(n.a, ctx); const b = evalNode(n.b, ctx)
      if (isErr(a)) return a
      if (isErr(b)) return b
      if (n.op === '&') { const x = toStr(a); const y = toStr(b); return isErr(x) ? x : isErr(y) ? y : x + y }
      if (['=', '<>', '<', '>', '<=', '>='].includes(n.op)) return compare(a, b, n.op)
      const x = toNum(a); const y = toNum(b)
      if (isErr(x)) return x
      if (isErr(y)) return y
      switch (n.op) {
        case '+': return x + y
        case '-': return x - y
        case '*': return x * y
        case '/': return y === 0 ? DIV0() : x / y
        case '^': { const r = Math.pow(x, y); return isNaN(r) ? NUM() : r }
      }
      return VALUE()
    }
    case 'call': {
      if (n.name === 'ROW' || n.name === 'COLUMN') {
        if (n.args.length > 1) return VALUE()
        if (!n.args.length) return 1 + (n.name === 'ROW' ? ctx.current?.r ?? 0 : ctx.current?.c ?? 0)
        const area = reference(n.args[0], ctx)
        return isErr(area) ? area : 1 + (n.name === 'ROW' ? area.r1 : area.c1)
      }
      if (n.name === 'OFFSET' || n.name === 'INDIRECT') {
        const area = reference(n, ctx)
        if (isErr(area)) return area
        return area.r1 === area.r2 && area.c1 === area.c2 ? ctx.get({ r: area.r1, c: area.c1, sheet: area.sheet }) : ctx.range(area)
      }
      return callFn(n.name, n.args.map((a) => evalNode(a, ctx)), ctx)
    }
    case 'name': {
      const ast = ctx.name?.(n.name, n.sheet)
      if (!ast) return NAME()
      return evalNode(ast, ctx)
    }
  }
}

function compare(a: Val, b: Val, op: string): boolean | Err {
  // type order: number < string < boolean (Excel); a blank takes the other side's type, so an empty
  // cell compared with a number is 0, not the empty string
  if (a === '' || a == null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0
  if (b === '' || b == null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0
  const an = typeof a === 'number', bn = typeof b === 'number'
  const as = typeof a === 'string', bs = typeof b === 'string'
  const ab = typeof a === 'boolean', bb = typeof b === 'boolean'
  let cmp: number
  if (an && bn) cmp = (a as number) - (b as number)
  else if (as && bs) cmp = (a as string).toLowerCase() === (b as string).toLowerCase() ? 0 : (a as string).localeCompare(b as string)
  else if (ab && bb) cmp = (a === b ? 0 : a ? 1 : -1)
  else {
    const rank = (v: Val) => typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2
    cmp = rank(a) - rank(b)
  }
  switch (op) {
    case '=': return cmp === 0
    case '<>': return cmp !== 0
    case '<': return cmp < 0
    case '>': return cmp > 0
    case '<=': return cmp <= 0
    case '>=': return cmp >= 0
  }
  return VALUE()
}

/* ---------- function library ---------- */
type Fn = (args: Val[], ctx: EvalCtx) => Val
const errFirst = (args: Val[]): Err | null => { for (const a of flat(args)) if (isErr(a)) return a; return null }

const FNS: Record<string, Fn> = {
  SUM: (a) => { const e = errFirst(a); if (e) return e; return nums(a).reduce((x, y) => x + y, 0) },
  AVERAGE: (a) => { const e = errFirst(a); if (e) return e; const n = nums(a); return n.length ? n.reduce((x, y) => x + y, 0) / n.length : DIV0() },
  MIN: (a) => { const n = nums(a); return n.length ? Math.min(...n) : 0 },
  MAX: (a) => { const n = nums(a); return n.length ? Math.max(...n) : 0 },
  COUNT: (a) => nums(a).length,
  COUNTA: (a) => flat(a).filter((x) => x !== '' && x != null).length,
  COUNTBLANK: (a) => flat(a).filter((x) => x === '' || x == null).length,
  PRODUCT: (a) => { const n = nums(a); return n.length ? n.reduce((x, y) => x * y, 1) : 0 },
  SUMPRODUCT: (a) => {
    const arrays = a.map((x) => flat(x))
    const len = Math.max(...arrays.map((x) => x.length), 0)
    let sum = 0
    for (let i = 0; i < len; i++) {
      let prod = 1
      for (const arr of arrays) { const v = toNum(arr[i] ?? 0); if (isErr(v)) return v; prod *= v }
      sum += prod
    }
    return sum
  },
  ROUND: (a) => { const x = toNum(a[0]); const d = toNum(a[1] ?? 0); if (isErr(x) || isErr(d)) return VALUE(); const p = Math.pow(10, d); return Math.round(x * p) / p },
  ROUNDUP: (a) => { const x = toNum(a[0]); const d = toNum(a[1] ?? 0); if (isErr(x) || isErr(d)) return VALUE(); const p = Math.pow(10, d); return (x < 0 ? -1 : 1) * Math.ceil(Math.abs(x) * p) / p },
  ROUNDDOWN: (a) => { const x = toNum(a[0]); const d = toNum(a[1] ?? 0); if (isErr(x) || isErr(d)) return VALUE(); const p = Math.pow(10, d); return (x < 0 ? -1 : 1) * Math.floor(Math.abs(x) * p) / p },
  INT: (a) => { const x = toNum(a[0]); return isErr(x) ? x : Math.floor(x) },
  MOD: (a) => { const x = toNum(a[0]); const y = toNum(a[1]); if (isErr(x) || isErr(y)) return VALUE(); return y === 0 ? DIV0() : x - y * Math.floor(x / y) },
  ABS: (a) => { const x = toNum(a[0]); return isErr(x) ? x : Math.abs(x) },
  SIGN: (a) => { const x = toNum(a[0]); return isErr(x) ? x : Math.sign(x) },
  POWER: (a) => { const x = toNum(a[0]); const y = toNum(a[1]); if (isErr(x) || isErr(y)) return VALUE(); const r = Math.pow(x, y); return isNaN(r) ? NUM() : r },
  SQRT: (a) => { const x = toNum(a[0]); if (isErr(x)) return x; return x < 0 ? NUM() : Math.sqrt(x) },
  EXP: (a) => { const x = toNum(a[0]); return isErr(x) ? x : Math.exp(x) },
  LN: (a) => { const x = toNum(a[0]); if (isErr(x)) return x; return x <= 0 ? NUM() : Math.log(x) },
  LOG: (a) => { const x = toNum(a[0]); const b = toNum(a[1] ?? 10); if (isErr(x) || isErr(b)) return VALUE(); return x <= 0 ? NUM() : Math.log(x) / Math.log(b) },
  LOG10: (a) => { const x = toNum(a[0]); if (isErr(x)) return x; return x <= 0 ? NUM() : Math.log10(x) },
  SIN: (a) => { const x = toNum(a[0]); return isErr(x) ? x : Math.sin(x) },
  COS: (a) => { const x = toNum(a[0]); return isErr(x) ? x : Math.cos(x) },
  TAN: (a) => { const x = toNum(a[0]); return isErr(x) ? x : Math.tan(x) },
  PI: () => Math.PI,
  RAND: () => Math.random(),
  RANDBETWEEN: (a) => { const lo = toNum(a[0]); const hi = toNum(a[1]); if (isErr(lo) || isErr(hi)) return VALUE(); return Math.floor(lo + Math.random() * (hi - lo + 1)) },
  TODAY: () => excelDate(new Date()),
  NOW: () => excelDate(new Date()) + timeFraction(new Date()),
  DATE: (a) => {
    const y = toNum(a[0]), m = toNum(a[1]), d = toNum(a[2])
    if (isErr(y) || isErr(m) || isErr(d)) return VALUE()
    if (y < 0 || y >= 10000) return NUM()
    const year = Math.trunc(y) + (y < 1900 ? 1900 : 0)
    const serial = excelDate(new Date(year,Math.trunc(m)-1,1)) + Math.trunc(d)-1
    return serial >= 0 && serial <= 2958465 ? serial : NUM()
  },
  YEAR: (a) => { const x = toNum(a[0]); return isErr(x) ? x : fromExcel(x).getUTCFullYear() },
  MONTH: (a) => { const x = toNum(a[0]); return isErr(x) ? x : fromExcel(x).getUTCMonth() + 1 },
  DAY: (a) => { const x = toNum(a[0]); return isErr(x) ? x : Math.floor(x) === 60 ? 29 : fromExcel(x).getUTCDate() },
  HOUR: (a) => { const x = toNum(a[0]); return isErr(x) ? x : Math.floor((x % 1) * 24) },
  MINUTE: (a) => { const x = toNum(a[0]); return isErr(x) ? x : Math.floor(((x % 1) * 24 % 1) * 60) },
  SECOND: (a) => { const x = toNum(a[0]); return isErr(x) ? x : Math.round((((x % 1) * 24 % 1) * 60 % 1) * 60) },
  WEEKDAY: (a) => { const x = toNum(a[0]); return isErr(x) ? x : (Math.floor(x)+6)%7+1 },
  LEFT: (a) => { const s = toStr(a[0]); const n = toNum(a[1] ?? 1); if (isErr(s) || isErr(n)) return VALUE(); return s.slice(0, n) },
  RIGHT: (a) => { const s = toStr(a[0]); const n = toNum(a[1] ?? 1); if (isErr(s) || isErr(n)) return VALUE(); return n === 0 ? '' : s.slice(-n) },
  MID: (a) => { const s = toStr(a[0]); const st = toNum(a[1]); const n = toNum(a[2]); if (isErr(s) || isErr(st) || isErr(n)) return VALUE(); return s.substr(st - 1, n) },
  LEN: (a) => { const s = toStr(a[0]); return isErr(s) ? s : s.length },
  TRIM: (a) => { const s = toStr(a[0]); return isErr(s) ? s : s.replace(/\s+/g, ' ').trim() },
  UPPER: (a) => { const s = toStr(a[0]); return isErr(s) ? s : s.toUpperCase() },
  LOWER: (a) => { const s = toStr(a[0]); return isErr(s) ? s : s.toLowerCase() },
  PROPER: (a) => { const s = toStr(a[0]); return isErr(s) ? s : s.replace(/\w\S*/g, (t) => t[0].toUpperCase() + t.slice(1).toLowerCase()) },
  SUBSTITUTE: (a) => { const s = toStr(a[0]); const o = toStr(a[1]); const nw = toStr(a[2]); if (isErr(s) || isErr(o) || isErr(nw)) return VALUE(); return s.split(o).join(nw) },
  REPLACE: (a) => { const s = toStr(a[0]); const st = toNum(a[1]); const n = toNum(a[2]); const nw = toStr(a[3]); if (isErr(s) || isErr(st) || isErr(n) || isErr(nw)) return VALUE(); return s.slice(0, st - 1) + nw + s.slice(st - 1 + n) },
  FIND: (a) => { const f = toStr(a[0]); const s = toStr(a[1]); const st = toNum(a[2] ?? 1); if (isErr(f) || isErr(s) || isErr(st)) return VALUE(); const i = s.indexOf(f, st - 1); return i < 0 ? VALUE() : i + 1 },
  SEARCH: (a) => { const f = toStr(a[0]); const s = toStr(a[1]); const st = toNum(a[2] ?? 1); if (isErr(f) || isErr(s) || isErr(st)) return VALUE(); const i = s.toLowerCase().indexOf(f.toLowerCase(), st - 1); return i < 0 ? VALUE() : i + 1 },
  VALUE: (a) => { const s = toStr(a[0]); if (isErr(s)) return s; const n = Number(s); return isNaN(n) ? VALUE() : n },
  CONCATENATE: (a) => { const e = errFirst(a); if (e) return e; return flat(a).map((x) => toStr(x)).filter((x) => !isErr(x)).join('') },
  CONCAT: (a) => FNS.CONCATENATE(a, null as unknown as EvalCtx),
  EXACT: (a) => { const x = toStr(a[0]); const y = toStr(a[1]); if (isErr(x) || isErr(y)) return VALUE(); return x === y },
  REPT: (a) => { const s = toStr(a[0]); const n = toNum(a[1]); if (isErr(s) || isErr(n)) return VALUE(); return s.repeat(Math.max(0, Math.floor(n))) },
  AND: (a) => { const e = errFirst(a); if (e) return e; return flat(a).every((x) => toBool(x) === true) },
  OR: (a) => { const e = errFirst(a); if (e) return e; return flat(a).some((x) => toBool(x) === true) },
  NOT: (a) => { const b = toBool(a[0]); return isErr(b) ? b : !b },
  XOR: (a) => { const e = errFirst(a); if (e) return e; return flat(a).filter((x) => toBool(x) === true).length % 2 === 1 },
  IF: (a) => { const c = toBool(a[0]); if (isErr(c)) return c; return c ? (a[1] ?? true) : (a[2] ?? false) },
  IFERROR: (a) => isErr(a[0]) ? (a[1] ?? '') : a[0],
  ISBLANK: (a) => a[0] === '' || a[0] == null,
  ISNUMBER: (a) => typeof a[0] === 'number',
  ISTEXT: (a) => typeof a[0] === 'string',
  ISERROR: (a) => isErr(a[0]),
  ISNA: (a) => isErr(a[0]) && a[0].code === '#N/A',
  ISLOGICAL: (a) => typeof a[0] === 'boolean',
  CHOOSE: (a) => { const i = toNum(a[0]); if (isErr(i)) return i; return a[i] ?? VALUE() },
  VLOOKUP: (a, ctx) => lookup(a, ctx, true),
  HLOOKUP: (a, ctx) => lookup(a, ctx, false),
  XMATCH: a => vectorLookup(a,false),
  XLOOKUP: a => vectorLookup(a,true),
  INDEX: (a) => {
    const arr = flat(a[0]); const r = toNum(a[1] ?? 1); const c = toNum(a[2] ?? 1)
    if (isErr(r) || isErr(c)) return VALUE()
    const dims = (a[0] as RangeVal).__dims
    const cols = dims ? dims[1] : 1
    if (r < 1 || c < 1 || c > cols || r > (dims?.[0] ?? arr.length)) return REF()
    return arr[(r - 1) * cols + (c - 1)] ?? REF()
  },
  MATCH: (a) => {
    const target = a[0]; const arr = flat(a[1]); const type = toNum(a[2] ?? 1)
    for (let i = 0; i < arr.length; i++) {
      const cmp = compare(arr[i], target, '=')
      if (cmp === true) return i + 1
    }
    return NA()
  },
  SUMIF: (a) => conditional([a[2] ?? a[0],a[0],a[1]], 'sum'),
  COUNTIF: (a) => conditional(a, 'count'),
  AVERAGEIF: (a) => conditional([a[2] ?? a[0],a[0],a[1]], 'average'),
  SUMIFS: (a) => conditional(a, 'sum'),
  COUNTIFS: (a) => conditional(a, 'count'),
  AVERAGEIFS: (a) => conditional(a, 'average'),
  MINIFS: (a) => conditional(a, 'min'),
  MAXIFS: (a) => conditional(a, 'max'),
  ROW: (a, ctx) => a.length ? VALUE() : (ctx.current?.r ?? 0) + 1,
  COLUMN: (a, ctx) => a.length ? VALUE() : (ctx.current?.c ?? 0) + 1,
  ROWS: (a) => { const d = (a[0] as RangeVal).__dims; return d ? d[0] : (Array.isArray(a[0]) ? a[0].length : 1) },
  COLUMNS: (a) => { const d = (a[0] as RangeVal).__dims; return d ? d[1] : 1 },
  OFFSET: (a) => REF(),
  INDIRECT: (a) => REF(),
  TRANSPOSE: (a) => flat(a[0]),
  TEXT: (a) => {
    const v = flat(a[0])[0], f = toStr(a[1])
    if (isErr(f)) return f
    return isErr(v) || Array.isArray(v) ? v : formatValue(v,f)
  },
}

function criterion(crit: Val) {
  if (typeof crit !== 'string') return (v: Val) => compare(v, crit, '=') === true
  const op = /^(<=|>=|<>|<|>|=)/.exec(crit)?.[0] || ''
  const text = crit.slice(op.length)
  if (!op || op === '=' || op === '<>') {
    if (!text) return (v: Val) => (v === '' || v == null) !== (op === '<>')
    if (/[?*~]/.test(text)) {
      const matches = wildcard(text)
      return (v: Val) => (typeof v === 'string' && v !== '' && matches(v)) !== (op === '<>')
    }
  }
  const rhs = text && Number.isFinite(+text) ? +text : text
  return (v: Val) => {
    if (typeof rhs === 'number' && typeof v !== 'number') return op === '<>'
    return compare(v, rhs, op || '=') === true
  }
}

function conditional(args: Val[], mode: 'sum' | 'count' | 'average' | 'min' | 'max'): Val {
  const offset = mode === 'count' ? 0 : 1
  if (args.length < offset + 2 || (args.length - offset) % 2) return VALUE()
  const values = flat(args[0]), dims = (args[0] as RangeVal).__dims
  const tests: ((i: number) => boolean)[] = []
  for (let i = offset; i < args.length; i += 2) {
    const range = flat(args[i]), shape = (args[i] as RangeVal).__dims, crit = args[i + 1]
    if (isErr(crit)) return crit
    if (range.length !== values.length || (dims && shape && dims[0] !== shape[0])) return VALUE()
    const matches = criterion(crit)
    tests.push(index => matches(range[index]))
  }
  let result = 0, count = 0
  for (let i = 0; i < values.length; i++) {
    if (!tests.every(matches => matches(i))) continue
    if (mode === 'count') { count++; continue }
    const value = values[i]
    if (isErr(value)) return value
    if (typeof value !== 'number') continue
    if (mode === 'min') result = count ? Math.min(result,value) : value
    else if (mode === 'max') result = count ? Math.max(result,value) : value
    else result += value
    count++
  }
  if (mode === 'average') return count ? result / count : DIV0()
  return mode === 'count' ? count : result
}
function vectorLookup(a:Val[],returnValue:boolean):Val {
  const offset = returnValue ? 4 : 2, target = a[0]
  if (a.length < (returnValue ? 3 : 2) || a.length > offset+2 || Array.isArray(target)) return VALUE()
  if (isErr(target)) return target
  const mode = toNum(a[offset] ?? 0), direction = toNum(a[offset+1] ?? 1)
  if (isErr(mode) || isErr(direction) || ![-1,0,1,2].includes(mode) || ![-1,1].includes(direction)) return VALUE()
  const keys = flat(a[1]), dims = (a[1] as RangeVal).__dims ?? [keys.length,1]
  if (dims[0] > 1 && dims[1] > 1) return VALUE()
  const values = returnValue ? flat(a[2]) : [], shape = returnValue && (a[2] as RangeVal).__dims
  if (returnValue && (values.length !== keys.length || shape && (shape[0] !== dims[0] || shape[1] !== dims[1]))) return VALUE()
  const matches = mode === 2 && typeof target === 'string' ? wildcard(target) : undefined
  let best = -1
  for (let i = direction === 1 ? 0 : keys.length-1; i >= 0 && i < keys.length; i+=direction) {
    const key = keys[i]
    if (isErr(key)) return key
    if (matches ? typeof key === 'string' && matches(key) : compare(key,target,'=') === true) { best = i; break }
    if (mode !== -1 && mode !== 1) continue
    if (compare(key,target,mode === -1 ? '<' : '>') === true &&
        (best < 0 || compare(key,keys[best],mode === -1 ? '>' : '<') === true)) best = i
  }
  if (best < 0) return returnValue ? a[3] ?? NA() : NA()
  return returnValue ? values[best] : best+1
}
function lookup(a: Val[], ctx: EvalCtx, vertical: boolean): Val {
  const target = a[0]; const table = a[1]; const idx = toNum(a[2]); const approx = a[3] != null ? toBool(a[3]) : true
  if (isErr(idx)) return VALUE()
  // table is a flat row-major array; we need dimensions — reconstruct via range not available; assume caller passes 2D via range flat with known width from ctx
  const arr = flat(table)
  // Without width info, treat VLOOKUP table as columns=idx max; approximate using square? Use ctx range dims stored.
  const dims = (table as unknown as { __dims?: [number, number] }).__dims
  const rows = dims ? dims[0] : arr.length
  const cols = dims ? dims[1] : 1
  if (idx < 1) return VALUE()
  if (idx > (vertical ? cols : rows)) return REF()
  if (vertical) {
    let best = -1
    for (let r = 0; r < rows; r++) {
      const v = arr[r * cols]
      if (compare(v, target, '=') === true) { best = r; break }
      if (approx === true && compare(v, target, '<') === true) best = r
    }
    if (best < 0) return NA()
    return arr[best * cols + (idx - 1)] ?? REF()
  } else {
    let best = -1
    for (let c = 0; c < cols; c++) {
      const v = arr[c]
      if (compare(v, target, '=') === true) { best = c; break }
      if (approx === true && compare(v, target, '<') === true) best = c
    }
    if (best < 0) return NA()
    return arr[(idx - 1) * cols + best] ?? REF()
  }
}

function timeFraction(d: Date): number {
  return (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400
}

export function callFn(name: string, args: Val[], ctx: EvalCtx): Val {
  const fn = FNS[name.replace(/^_XLFN\./, '')]
  if (!fn) return NAME()
  try { return fn(args, ctx) } catch (e) { return e instanceof Err ? e : VALUE() }
}

/* ---------- dependency-ordered recalc ---------- */
export function collectRefs(n: Node, out: { refs: RefNode[]; ranges: RangeNode[] }): void {
  switch (n.k) {
    case 'ref': out.refs.push(n.ref); break
    case 'range': out.ranges.push(n.range); break
    case 'un': case 'pct': collectRefs(n.a, out); break
    case 'bin': collectRefs(n.a, out); collectRefs(n.b, out); break
    case 'call': {
      if (n.name !== 'ROW' && n.name !== 'COLUMN' && n.name !== 'OFFSET') n.args.forEach(a => collectRefs(a, out))
      else n.args.slice(1).forEach(a => collectRefs(a, out))
      break
    }
    case 'name': break
  }
}
