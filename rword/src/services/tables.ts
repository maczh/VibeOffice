import { emptyPara, uid, tableGrid, type Cell, type Doc, type Table } from '../engine/model'

const MIN_TABLE_SIZE = 8

export function resizeTableColumn(table: Table, boundary: number, delta: number, shift: boolean): boolean {
  if (!Number.isFinite(delta) || !Number.isInteger(boundary) || boundary < 0 || boundary >= table.widths.length) return false
  const width = table.widths[boundary]
  if (!(width > 0)) return false
  const right = table.widths[boundary + 1]
  const linked = !shift && right !== undefined
  const limit = linked ? right - MIN_TABLE_SIZE : Infinity
  const change = Math.max(MIN_TABLE_SIZE - width, Math.min(limit, delta))
  if (!change) return false
  table.widths[boundary] = width + change
  if (linked) table.widths[boundary + 1] = right - change
  updateCellWidths(table)
  return true
}

export function updateCellWidths(table: Table) {
  for (const row of tableGrid(table)) for (const { cell, start, span } of row) {
    cell.width = table.widths.slice(start, start + span).reduce((sum, width) => sum + width, 0)
  }
}

export function resizeTableRow(table: Table, row: number, delta: number, current: number): boolean {
  if (!Number.isInteger(row) || row < 0 || row >= table.rows.length || !Number.isFinite(delta) || !(current > 0)) return false
  const height = Math.max(MIN_TABLE_SIZE, current + delta)
  if (Math.abs(height - current) < 0.01) return false
  const heights = table.rowHeights ?? Array.from({ length: table.rows.length }, () => null)
  while (heights.length < table.rows.length) heights.push(null)
  heights[row] = { px: height, rule: heights[row]?.rule === 'exact' ? 'exact' : 'atLeast' }
  table.rowHeights = heights
  return true
}

export function createTable(rows: number, columns: number): Table { const r = Math.max(1, Math.floor(rows)), c = Math.max(1, Math.floor(columns)); return { kind: 'tbl', id: uid('tbl'), widths: Array(c).fill(96), rows: Array.from({ length: r }, () => Array.from({ length: c }, () => ({ paras: [emptyPara()] }))) } }
export function mergeRowCells(table: Table, rowIndex: number, start: number, count: number): boolean {
  if (count < 2 || !Number.isInteger(count)) return false
  return mergeTableRange(table, rowIndex, start, rowIndex, start + count - 1)
}

function mergedParagraphs(cells: Cell[]) {
  const paras = cells.flatMap(cell => cell.paras).filter(p => p.raw || p.runs.some(r => r.text || r.raw || r.image || r.br || r.tab))
  return paras.length ? paras : [cells[0].paras[0] ?? emptyPara()]
}

export function mergeTableRange(table: Table, first: number, col: number, last: number, endCol?: number) {
  return !!mergeRange(table, first, col, last, endCol)
}

function mergeRange(table: Table, first: number, col: number, last: number, endCol?: number) {
  const grid = tableGrid(table)
  const from = grid[first]?.[col]
  if (!from?.rowSpan) return false
  const to = typeof endCol === 'number' ? grid[last]?.[endCol]
    : grid[last]?.find(e => e.start === from.start && e.span === from.span)
  if (!to?.rowSpan || from === to) return false
  let left = Math.min(from.start, to.start)
  let right = Math.max(from.start + from.span, to.start + to.span)
  let top = Math.min(first, last)
  let bottom = Math.max(first + from.rowSpan, last + to.rowSpan)
  // Each expansion can expose another merged cell along a different edge.
  let expanded: boolean
  do {
    expanded = false
    for (let r = 0; r < bottom; r++) {
      for (const e of grid[r]) {
        if (!e.rowSpan || r + e.rowSpan <= top || e.start >= right || e.start + e.span <= left) continue
        if (e.start < left) { left = e.start; expanded = true }
        if (e.start + e.span > right) { right = e.start + e.span; expanded = true }
        if (r < top) { top = r; expanded = true }
        if (r + e.rowSpan > bottom) { bottom = r + e.rowSpan; expanded = true }
      }
    }
  } while (expanded)
  const ranges = grid.slice(top, bottom).map(row => {
    const index = row.findIndex(e => e.start === left)
    const end = row.findIndex(e => e.start + e.span === right)
    if (index < 0 || end < index) return null
    return { index, entries: row.slice(index, end + 1) }
  })
  const cells: Cell[] = []
  for (const [i, range] of ranges.entries()) {
    if (!range) return false
    for (const entry of range.entries) {
      if (entry.cell.raw || (!i && !entry.rowSpan) || top + i + entry.rowSpan > bottom) return false
      cells.push(entry.cell)
    }
  }
  const paras = mergedParagraphs(cells)
  const width = table.widths.slice(left, right).reduce((a, b) => a + b, 0)
  ranges.forEach((range, i) => {
    if (!range) return
    const cell = range.entries[0].cell
    cell.paras = i ? [emptyPara()] : paras
    cell.vMerge = ranges.length === 1 ? undefined : i ? 'continue' : 'restart'
    if (right - left > 1) cell.gridSpan = right - left
    cell.width = right <= table.widths.length ? width : range.entries.reduce((n, e) => n + (e.cell.width || 96 * e.span), 0)
    table.rows[top + i].splice(range.index + 1, range.entries.length - 1)
  })
  return cells[0]
}

export function splitCellAcross(table: Table, row: number, col: number, count = 2) {
  const grid = tableGrid(table)
  const entries = grid[row]
  const target = entries?.[col]
  if (!target?.rowSpan || entries.some(e => e.cell.raw) || !Number.isInteger(count) || count < 2 || count > 100) return false
  const covered = grid.slice(row, row + target.rowSpan).map(line => line.find(e => e.start === target.start)!.cell)
  if (covered.some(cell => cell.raw)) return false
  const extra = count - covered.length
  if (extra > 0) {
    const height = table.rowHeights?.[row]
    if (height) height.px /= extra + 1
    for (let i = 1; i <= extra; i++) {
      const added = entries.map(({ cell }) => {
        if (cell !== target.cell) cell.vMerge ??= 'restart'
        return { ...cell, paras: [emptyPara()], vMerge: cell === target.cell ? undefined : 'continue' as const }
      })
      table.rows.splice(row + i, 0, added)
      insertRowProperties(table, row + i, 1, row)
      covered.splice(i, 0, added[col])
    }
  }
  const per = Math.floor(covered.length / count)
  for (let i = 0; i < count; i++) {
    const end = i === count - 1 ? covered.length : (i + 1) * per
    covered[i * per].vMerge = end - i * per > 1 ? 'restart' : undefined
  }
  return true
}

export function splitCellDown(table: Table, row: number, col: number, fraction: number) {
  const grid = tableGrid(table)
  const target = grid[row]?.[col]
  if (!target?.rowSpan) return false
  const { widths } = table
  const { start, span } = target
  const indices = grid.slice(row, row + target.rowSpan).map(entries =>
    entries.findIndex(e => e.start === start && e.span === span && !e.cell.raw))
  if (indices.includes(-1)) return false
  const columns = widths.slice(start, start + span)
  if (columns.length !== span || columns.some(w => !(w > 0))) return false
  const width = columns.reduce((sum, w) => sum + w, 0)
  const totalTwips = Math.round(width * 15)
  const desiredTwips = Math.round(totalTwips * fraction)
  if (!(desiredTwips > 0 && desiredTwips < totalTwips)) return false

  let cut = start
  let leftTwips = desiredTwips
  let consumedTwips = 0
  for (let i = 0; i < columns.length - 1; i++) {
    consumedTwips += Math.round(columns[i] * 15)
    if (Math.abs(consumedTwips - desiredTwips) <= 1) {
      leftTwips = consumedTwips
      cut = start + i + 1
      break
    }
    if (consumedTwips > desiredTwips) {
      cut = start + i
      leftTwips = desiredTwips
      break
    }
    cut = start + i + 1
  }

  const boundaryTwips = widths.slice(start, cut).reduce(
    (sum, w) => sum + Math.round(w * 15), 0,
  )
  const remainingTwips = leftTwips - boundaryTwips
  if (remainingTwips > 0) {
    const crossing = grid.map(entries => entries.find(e => e.start <= cut && cut < e.start + e.span))
    if (crossing.some((e, r) => e ? e.cell.raw : cut >= (table.rowGridBefore?.[r] ?? 0) && cut < widths.length - (table.rowGridAfter?.[r] ?? 0))) return false
    crossing.forEach((entry, r) => {
      if (entry) entry.cell.gridSpan = entry.span + 1
      else if (table.rowGridBefore && cut < table.rowGridBefore[r]) table.rowGridBefore[r]++
      else if (table.rowGridAfter) table.rowGridAfter[r]++
    })
    const columnTwips = Math.round(widths[cut] * 15)
    widths.splice(cut, 1, remainingTwips / 15, (columnTwips - remainingTwips) / 15)
    cut++
  }
  const left = leftTwips / 15
  const leftSpan = cut - start, rightSpan = (target.cell.gridSpan || 1) - leftSpan
  indices.forEach((index, offset) => {
    const cells = table.rows[row + offset]
    const cell = cells[index]
    const right = { ...cell, width: width - left, paras: [emptyPara()] }
    cell.width = left
    cell.gridSpan = leftSpan > 1 ? leftSpan : undefined
    right.gridSpan = rightSpan > 1 ? rightSpan : undefined
    cells.splice(index + 1, 0, right)
  })
  return true
}

export interface SplitOptions {
  rows: number
  columns: number
  mergeFirst: boolean
  endRow: number
  endCol: number
}

export function splitTableCells(source: Table, row: number, col: number, options: SplitOptions) {
  const { rows, columns, mergeFirst, endRow, endCol } = options
  if (!Number.isInteger(rows) || rows < 1 || rows > 100 || !Number.isInteger(columns) || columns < 1 || columns > 63) return
  const table = structuredClone(source)
  const grid = tableGrid(table)
  const first = grid[row]?.[col], last = grid[endRow]?.[endCol]
  if (!first?.rowSpan || !last?.rowSpan) return
  let merged: Table | undefined
  let targets: Cell[]
  if (mergeFirst && first !== last) {
    const anchor = mergeRange(table, row, col, endRow, endCol)
    if (!anchor) return
    updateCellWidths(table)
    merged = structuredClone(table)
    targets = [anchor]
  } else {
    const left = Math.min(first.start, last.start)
    const right = Math.max(first.start + first.span, last.start + last.span)
    targets = grid.slice(Math.min(row, endRow), Math.max(row, endRow) + 1)
      .flatMap(line => line.filter(e => e.rowSpan && e.start < right && e.start + e.span > left).map(e => e.cell))
  }
  if (rows === 1 && columns === 1 && !merged) return
  // Earlier splits can move both the row and the cell index of later targets.
  for (const cell of targets) {
    const r = table.rows.findIndex(line => line.includes(cell))
    const line = table.rows[r]
    const c = line.indexOf(cell)
    if (columns > 1) {
      for (let i = 0; i < columns - 1; i++) {
        if (!splitCellDown(table, r, c + i, 1 / (columns - i))) return
      }
      const paras = cell.paras.filter(p => p.raw || p.runs.some(run => run.text || run.image || run.raw || run.tab || run.br))
      const used = Math.min(columns, paras.length)
      if (used > 1) for (let i = 0; i < used; i++) line[c + i].paras = i === used - 1 ? paras.slice(i) : [paras[i]]
    }
    if (rows > 1 && !splitCellAcross(table, r, c, rows)) return
  }
  updateCellWidths(table)
  return { table, merged, paragraph: targets[0].paras[0]?.id }
}

export function tableCell(table: Table, row: number, column: number) { return table.rows[row]?.[column] }
export function insertRowProperties(table: Table, index: number, count: number, ref?: number) {
  const height = ref == null ? null : table.rowHeights?.[ref]
  table.rowHeights?.splice(index, 0, ...Array.from({ length: count }, () => height ? { ...height } : null))
  for (const gaps of [table.rowGridBefore, table.rowGridAfter]) {
    if (gaps) gaps.splice(index, 0, ...Array(count).fill(ref == null ? 0 : gaps[ref] ?? 0))
  }
  if (table.headerRows && index < table.headerRows) table.headerRows += count
}

function dropTableRow(table: Table, row: number) {
  table.rows.splice(row, 1)
  table.rowHeights?.splice(row, 1)
  table.rowGridBefore?.splice(row, 1)
  table.rowGridAfter?.splice(row, 1)
  if (table.headerRows && row < table.headerRows) table.headerRows--
}

export function addTableRow(table: Table): Table {
  const columns = table.widths.length || table.rows[0]?.length || 1
  insertRowProperties(table, table.rows.length, 1)
  table.rows.push(Array.from({ length: columns }, () => ({ paras: [emptyPara()] })))
  return table
}
export function addTableColumn(table: Table): Table {
  table.widths.push(96)
  table.rows.forEach((row, ri) => {
    if (table.rowGridAfter?.[ri]) table.rowGridAfter[ri]++
    else row.push({ paras: [emptyPara()] })
  })
  return table
}
export function removeTableRow(table: Table, row: number): Table {
  if (table.rows.length <= 1 || !table.rows[row]) return table
  const grid = tableGrid(table)
  const below = new Map(grid[row + 1]?.map(entry => [entry.start, entry.cell]))
  for (const entry of grid[row]) {
    if (entry.rowSpan <= 1) continue
    const next = below.get(entry.start)!
    next.vMerge = entry.rowSpan > 2 ? 'restart' : undefined
    next.paras = mergedParagraphs([entry.cell, next])
  }
  for (const entry of grid[row - 1] ?? []) {
    if (entry.rowSpan === 2) delete entry.cell.vMerge
  }
  dropTableRow(table, row)
  return table
}
export function cleanMerges(table: Table) {
  let grid = tableGrid(table)
  for (let row = 0; row < grid.length; row++) {
    for (const entry of grid[row]) {
      if (entry.cell.vMerge !== 'continue') continue
      const above = row > 0 && grid[row - 1].find(
        candidate => candidate.start === entry.start && candidate.span === entry.span,
      )
      if (!above || above.cell.vMerge === undefined)
        entry.cell.vMerge = 'restart'
    }
  }
  grid = tableGrid(table)
  for (let row = 0; row < grid.length; row++) {
    for (const entry of grid[row]) {
      if (entry.cell.vMerge !== 'restart') continue
      const below = grid[row + 1]?.find(
        candidate => candidate.start === entry.start && candidate.span === entry.span,
      )
      if (!below || below.cell.vMerge !== 'continue')
        delete entry.cell.vMerge
    }
  }
}

export function removeGridColumns(table: Table, first: number, last: number, grid = tableGrid(table)) {
  const end = last + 1
  grid.forEach((entries, ri) => {
    if (table.rowGridBefore) {
      const before = table.rowGridBefore[ri]
      table.rowGridBefore[ri] -= Math.max(0, Math.min(before, end) - first)
    }
    if (table.rowGridAfter) {
      const start = table.widths.length - table.rowGridAfter[ri]
      table.rowGridAfter[ri] -= Math.max(0, end - Math.max(first, start))
    }
    table.rows[ri] = entries.flatMap(({ cell, start, span }) => {
      const overlap = Math.min(start + span, end) - Math.max(start, first)
      if (overlap <= 0) return [cell]
      if (overlap === span) return []
      cell.gridSpan = span - overlap > 1 ? span - overlap : undefined
      return [cell]
    })
  })
  for (let r = table.rows.length - 1; r >= 0; r--) {
    if (table.rows[r].length) continue
    dropTableRow(table, r)
  }
  table.widths.splice(first, last - first + 1)
  cleanMerges(table)
  updateCellWidths(table)
}

export function removeTableColumn(table: Table, column: number): Table {
  if (table.widths.length > 1 && column >= 0 && column < table.widths.length) {
    removeGridColumns(table, column, column)
  }
  return table
}
export function insertTable(doc: Doc, rows: number, columns: number): Table { const table = createTable(rows, columns); const index = doc.blocks.length && doc.blocks[doc.blocks.length - 1].kind === 'p' ? doc.blocks.length - 1 : doc.blocks.length; doc.blocks.splice(index, 0, table); return table }
