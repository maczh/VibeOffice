/* Data validation: sqref is shared with conditional formatting (parseSqref). Supported types:
 * whole, decimal, list, date, time, textLength, custom. A value is checked the way Excel checks it:
 * a blank is always allowed (an empty cell is not an entry), a list matches case-insensitively,
 * textLength counts characters, and a custom formula is true when it is not 0. */
import { type Sheet, type Workbook, type DvRule, type CfRange, addr } from './model'
import { parseFormula, evalNode, toNum, Err, type Node, type Val, type EvalCtx } from './formula'
import { shiftNode } from './condfmt'

export interface DvItem { v: string | number }

function valueAt(wb: Workbook, sheet: Sheet, sheetName: string | undefined, r: number, c: number): Val {
  const s = sheetName ? wb.sheets.find((x) => x.name === sheetName) : sheet
  const cell = s?.cells.get(addr(r, c))
  if (!cell) return ''
  if (cell.t === 'e') return new Err(String(cell.v))
  return (cell.v ?? '') as Val
}

function evalAt(wb: Workbook, sheet: Sheet, ast: Node, r: number, c: number, anchor: { r: number; c: number }, shift: boolean): Val {
  const dr = r - anchor.r, dc = c - anchor.c
  const n = shift && (dr || dc) ? shiftNode(ast, dr, dc) : ast
  const ctx: EvalCtx = {
    current: { r, c },
    get: (ref) => valueAt(wb, sheet, ref.sheet, ref.r, ref.c),
    range: (rg) => {
      const out: Val[] = []
      for (let rr = rg.r1; rr <= rg.r2; rr++) for (let cc = rg.c1; cc <= rg.c2; cc++) out.push(valueAt(wb, sheet, rg.sheet, rr, cc))
      return out
    },
  }
  try { return evalNode(n, ctx) } catch (e) { return e instanceof Err ? e : new Err('#VALUE!') }
}

/** the rule covering a cell, the last one written winning, as Excel does */
export function dvAt(sheet: Sheet, r: number, c: number): DvRule | undefined {
  for (let i = sheet.dv.length - 1; i >= 0; i--) {
    const d = sheet.dv[i]
    if (d.ranges.some((g: CfRange) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2)) return d
  }
  return undefined
}

function parseAst(f: string | undefined): Node | null {
  if (f == null || f === '') return null
  try { return parseFormula(String(f).replace(/^=/, '')) } catch { return null }
}

function anchorOf(dv: DvRule): { r: number; c: number } {
  return dv.ranges.length ? { r: dv.ranges[0].r1, c: dv.ranges[0].c1 } : { r: 0, c: 0 }
}

/** the entries a list validation offers: a quoted "a,b,c", or the cells a formula names */
export function dvList(wb: Workbook, sheet: Sheet, dv: DvRule, r: number, c: number): DvItem[] {
  const f = (dv.f1 || '').trim()
  if (/^".*"$/.test(f)) return f.slice(1, -1).split(',').map((s) => s.trim()).filter((s) => s !== '').map((v) => ({ v }))
  const ast = parseAst(f)
  if (!ast) return []
  // a list's range is written relative to the rule's first cell, the same way a custom formula is
  const res = evalAt(wb, sheet, ast, r, c, anchorOf(dv), true)
  if (res instanceof Err) return []
  if (Array.isArray(res)) {
    const out: DvItem[] = []
    for (const x of res) {
      if (x == null || x === '' || x instanceof Err || Array.isArray(x)) continue
      out.push({ v: typeof x === 'number' ? x : typeof x === 'boolean' ? (x ? 'TRUE' : 'FALSE') : String(x) })
    }
    return out
  }
  if (typeof res === 'boolean') return [{ v: res ? 'TRUE' : 'FALSE' }]
  if (typeof res === 'number') return [{ v: res }]
  return String(res).split(',').map((s) => s.trim()).filter((s) => s !== '').map((v) => ({ v }))
}

function asNumber(v: Val): number | null {
  if (typeof v === 'number') return v
  if (v instanceof Err || v == null || v === '' || Array.isArray(v)) return null
  const n = typeof v === 'boolean' ? (v ? 1 : 0) : Number(v)
  return isNaN(n) ? null : n
}

function compare(x: number, op: string, a: number, b: number): boolean {
  switch (op) {
    case 'between': return x >= Math.min(a, b) && x <= Math.max(a, b)
    case 'notBetween': return !(x >= Math.min(a, b) && x <= Math.max(a, b))
    case 'equal': return x === a
    case 'notEqual': return x !== a
    case 'greaterThan': return x > a
    case 'lessThan': return x < a
    case 'greaterThanOrEqual': return x >= a
    case 'lessThanOrEqual': return x <= a
    default: return true
  }
}

/** null when the value is allowed, otherwise the rule it breaks */
export function dvCheck(wb: Workbook, sheet: Sheet, r: number, c: number, v: string | number | boolean | null | undefined): DvRule | null {
  const dv = dvAt(sheet, r, c)
  if (!dv || dv.type === 'none' || dv.type === 'any') return null
  if (v == null || v === '') return null
  const anchor = anchorOf(dv)
  const ev = (f: string | undefined, shift: boolean): Val => {
    const ast = parseAst(f)
    return ast ? evalAt(wb, sheet, ast, r, c, anchor, shift) : new Err('#VALUE!')
  }
  if (dv.type === 'list') {
    const items = dvList(wb, sheet, dv, r, c)
    const ok = items.some((x) => typeof x.v === 'number' && typeof v === 'number' ? x.v === v : String(x.v).toLowerCase() === String(v).toLowerCase())
    return ok ? null : dv
  }
  if (dv.type === 'custom') {
    const res = ev(dv.f1, true)
    if (res instanceof Err) return dv
    // Excel treats the formula as true when it is TRUE or any number other than 0
    return res === true || (typeof res === 'number' && res !== 0) ? null : dv
  }
  let x: number
  if (dv.type === 'textLength') x = String(v).length
  else if (typeof v === 'number') x = v
  else if (typeof v === 'boolean') x = v ? 1 : 0
  else { const n = Number(v); if (v.trim() === '' || isNaN(n)) return dv; x = n }
  if (dv.type === 'whole' && Math.floor(x) !== x) return dv
  if (dv.type === 'date' || dv.type === 'time') {
    if (typeof v === 'string' && isNaN(Number(v))) return dv
  }
  const a = asNumber(toNum(ev(dv.f1, false)))
  const b = dv.f2 != null ? asNumber(toNum(ev(dv.f2, false))) : null
  if (a == null) return null
  const op = dv.operator || 'between'
  if ((op === 'between' || op === 'notBetween') && b == null) return null
  return compare(x, op, a, b ?? a) ? null : dv
}

/** the message Excel shows for a rejected entry */
export function dvMessage(dv: DvRule): string {
  if (dv.error) return dv.errorTitle ? dv.errorTitle + ': ' + dv.error : dv.error
  switch (dv.type) {
    case 'list': return 'The value does not match the items in the list.'
    case 'whole': return 'The value is not a whole number in the allowed range.'
    case 'decimal': return 'The value is not a number in the allowed range.'
    case 'date': return 'The value is not a date in the allowed range.'
    case 'time': return 'The value is not a time in the allowed range.'
    case 'textLength': return 'The text is not the allowed length.'
    case 'custom': return 'The value does not meet the validation rule.'
    default: return 'The value is not allowed.'
  }
}
