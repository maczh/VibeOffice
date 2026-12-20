import { addr, type Sheet, type AutoFilter, type FilterColumn, type CfRange } from './model'
import { parseXml, serializeXml } from '@voffice/shared'
import { wildcard } from './wildcard'

export function filterValue(sheet: Sheet, row: number, col: number): string {
  const value = sheet.cells.get(addr(row, col))?.v
  return typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value ?? '')
}

function predicate(col: FilterColumn) {
  const allowed = new Set(col.values?.map(v => v.toUpperCase()))
  const tests = col.custom?.list.map(({ op, val }) => {
    const matches = wildcard(val)
    return (s: string) => {
      const numeric = s !== '' && val !== '' && Number.isFinite(+s) && Number.isFinite(+val)
      const cmp = numeric ? +s - +val : s.toUpperCase().localeCompare(val.toUpperCase())
      switch (op) {
        case 'greaterThan': return s !== '' && cmp > 0
        case 'greaterThanOrEqual': return s !== '' && cmp >= 0
        case 'lessThan': return s !== '' && cmp < 0
        case 'lessThanOrEqual': return s !== '' && cmp <= 0
        case 'notEqual': return numeric ? cmp !== 0 : !matches(s)
        default: return numeric ? cmp === 0 : matches(s)
      }
    }
  })
  return (s: string) => {
    if (tests?.length) return col.custom?.and ? tests.every(test => test(s)) : tests.some(test => test(s))
    if (!col.values && !col.blank) return true
    return s === '' ? !!col.blank : allowed.has(s.toUpperCase())
  }
}

function passes(sheet: Sheet, filter: AutoFilter) {
  const tests = filter.cols.map(col => ({ c: filter.ref.c1 + col.col, test: predicate(col) }))
  return (r: number) => tests.every(({ c, test }) => test(filterValue(sheet, r, c)))
}

// XLSX has a single hidden flag. On import only classify rows that fail a known criterion.
export function classifyFilteredRows(sheet: Sheet) {
  const filter = sheet.autoFilter
  if (!filter || filter.unsupported || !filter.cols.length) return
  const matches = passes(sheet, filter)
  for (const r of sheet.hiddenRows) {
    if (r > filter.ref.r1 && r <= filter.ref.r2 && !matches(r)) sheet.filteredRows.add(r)
  }
}

export function applyFilter(sheet: Sheet, filter?: AutoFilter) {
  if (filter?.unsupported || sheet.autoFilter?.unsupported) return
  const active = filter?.cols.some(c => c.values || c.blank || c.custom)
  if (active || sheet.sheetPrRaw) {
    const props = parseXml(sheet.sheetPrRaw || '<sheetPr/>')
    if (active) props.setAttribute('filterMode', 1)
    else props.removeAttribute('filterMode')
    sheet.sheetPrRaw = serializeXml(props)
  }
  for (const r of sheet.filteredRows) sheet.hiddenRows.delete(r)
  sheet.filteredRows.clear()
  sheet.autoFilter = filter
  if (!filter || !active) return
  const matches = passes(sheet, filter)
  for (let r = filter.ref.r1 + 1; r <= filter.ref.r2; r++) {
    if (!sheet.hiddenRows.has(r) && !matches(r)) {
      sheet.filteredRows.add(r); sheet.hiddenRows.add(r)
    }
  }
}

export function setFilterColumn(sheet: Sheet, ref: CfRange, col: number, criterion?: FilterColumn) {
  const cols = (sheet.autoFilter?.cols ?? []).filter(c => c.col !== col)
  if (criterion) cols.push(criterion)
  applyFilter(sheet, { ref, cols: cols.sort((a, b) => a.col - b.col), sortRaw: sheet.autoFilter?.sortRaw })
}
