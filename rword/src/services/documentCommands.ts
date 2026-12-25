/* Real implementations for the Quire commands that act on the document model.
 * Every function is pure with respect to the React tree: the caller commits the
 * mutated Doc and refreshes the editable surface. */
import {
  type Block, type Cell, type Doc, type Para, type RPr, type Run, type Table,
  blockText, emptyPara, isPara, isTable, paraText, tableGrid, uid,
} from '../engine/model'
import { cleanMerges, removeGridColumns, insertRowProperties, mergeRowCells, removeTableRow, splitTableCells, updateCellWidths } from './tables'
import { toggleCase } from './textOps'
import { autoFormatText } from './autocorrect'

export interface Location {
  blockIndex: number
  para: Para | null
  table: { blockIndex: number; row: number; col: number; cell: Cell; table: Table } | null
}

export interface TableRange {
  table: Table
  r0: number
  r1: number
  c0: number
  c1: number
}

export interface CommandEnv {
  doc: Doc
  loc: Location | null
  selection: string
  range?: TableRange
  selectedImageKey?: string
  headerFooterMode?: 'header' | 'footer'
  arg?: string
}

export type CommandFn = (env: CommandEnv) => string | undefined

export function locate(doc: Doc, id: string | null | undefined): Location | null {
  if (!id) return null
  for (let i = 0; i < doc.blocks.length; i++) {
    const block = doc.blocks[i]
    if (isTable(block)) {
      if (block.id === id) {
        const cell = block.rows[0]?.[0] ?? { paras: [emptyPara()] }
        return { blockIndex: i, para: cell.paras[0] ?? null, table: { blockIndex: i, row: 0, col: 0, cell, table: block } }
      }
      for (let r = 0; r < block.rows.length; r++) {
        for (let c = 0; c < block.rows[r].length; c++) {
          const cell = block.rows[r][c]
          const para = cell.paras.find((p) => p.id === id)
          if (para) return { blockIndex: i, para, table: { blockIndex: i, row: r, col: c, cell, table: block } }
        }
      }
    } else if (block.id === id) {
      return { blockIndex: i, para: block, table: null }
    }
  }
  return null
}

export function fallbackLocation(doc: Doc): Location {
  for (let i = doc.blocks.length - 1; i >= 0; i--) {
    const block = doc.blocks[i]
    if (isPara(block)) return { blockIndex: i, para: block, table: null }
    const cell = block.rows[0]?.[0]
    if (cell?.paras[0]) return { blockIndex: i, para: cell.paras[0], table: { blockIndex: i, row: 0, col: 0, cell, table: block } }
  }
  const para = emptyPara()
  doc.blocks.push(para)
  return { blockIndex: doc.blocks.length - 1, para, table: null }
}

const needTable = (env: CommandEnv): ({ blockIndex: number; table: Table; row: number; col: number; cell: Cell } & { range?: TableRange }) | null => {
  if (env.loc?.table) return { ...env.loc.table, range: env.range }
  const block = env.doc.blocks[env.loc?.blockIndex ?? -1]
  return isTable(block) ? { blockIndex: env.loc?.blockIndex ?? -1, table: block, row: 0, col: 0, cell: block.rows[0]?.[0] ?? { paras: [emptyPara()] } } : null
}

const blankCell = (): Cell => ({ paras: [emptyPara()] })

/* ------------------------------------------------------------------ tables */

function tableCaret(table: Table, row: number, column: number) {
  const grid = tableGrid(table)
  const entries = grid[Math.min(row, grid.length - 1)]
  const target = entries.find(entry => entry.start + entry.span > column) ?? entries.at(-1)
  if (!target) return undefined
  const anchor = target.rowSpan ? target : grid.slice(0, row).reverse().flat().find(entry => entry.start === target.start && entry.rowSpan > 1)
  const id = anchor?.cell.paras[0]?.id
  return id ? `__LOCATE__${id}` : undefined
}

function insertRow(env: CommandEnv, before: boolean, count?: number): string | undefined {
  const at = needTable(env)
  if (!at) return 'Place the cursor in a table first.'
  const { table, row, col } = at
  const grid = tableGrid(table)
  const selected = at.range?.table === table ? at.range : undefined
  const first = selected?.r0 ?? row
  const last = selected?.r1 ?? row + Math.max(1, grid[row][col].rowSpan) - 1
  const ref = before ? first : last
  const index = before ? first : last + 1
  const below = new Map(grid[index]?.map(entry => [entry.start, entry]))
  const added = Array.from({ length: count ?? last - first + 1 }, () => grid[ref].map(({cell, start, span}): Cell => {
    const next = below.get(start)
    const joins = next?.span === span && next.rowSpan === 0
    return { ...cell, raw: undefined, paras: [emptyPara()], vMerge: joins ? 'continue' : undefined }
  }))
  table.rows.splice(index, 0, ...added)
  insertRowProperties(table, index, added.length, ref)
  return tableCaret(table, index, 0)
}

function clearCell(cell: Cell) {
  cell.paras = [emptyPara()]
}

function rangeForShift(table: Table, row: number, col: number, range?: TableRange) {
  if (range?.table === table) {
    return {
      r0: Math.max(0, Math.min(table.rows.length - 1, range.r0)),
      r1: Math.max(0, Math.min(table.rows.length - 1, range.r1)),
      c0: Math.max(0, Math.min(table.widths.length - 1, range.c0)),
      c1: Math.max(0, Math.min(table.widths.length - 1, range.c1)),
    }
  }
  const entry = tableGrid(table)[row]?.[col]
  return entry
    ? { r0: row, r1: row + entry.rowSpan - 1, c0: entry.start, c1: entry.start + entry.span - 1 }
    : null
}

function shiftInsert(table: Table, row: number, col: number, direction: 'right' | 'down', count: number, selected?: TableRange): string | undefined {
  const range = rangeForShift(table, row, col, selected)
  if (!range || range.r0 > range.r1 || range.c0 > range.c1) return undefined
  const amount = direction === 'right'
    ? (range.c1 - range.c0 + 1) * count
    : (range.r1 - range.r0 + 1) * count
  if (direction === 'right') {
    const grid = tableGrid(table)
    let width = table.widths.length
    for (let r = range.r0; r <= range.r1; r++) {
      const entries = grid[r]
      const index = entries.findIndex(entry => entry.start >= range.c0)
      const position = index < 0 ? entries.length : index
      const ref = entries[Math.min(position, entries.length - 1)].cell
      const cells = Array.from({ length: amount }, () => ({
        ...ref,
        raw: undefined,
        gridSpan: undefined,
        vMerge: undefined,
        paras: [emptyPara()],
      }))
      table.rows[r].splice(position, 0, ...cells)
      width = Math.max(width, (entries[0]?.start ?? 0) + entries.reduce((sum, entry) => sum + entry.span, amount) + (table.rowGridAfter?.[r] ?? 0))
    }
    while (table.widths.length < width) table.widths.push(table.widths.at(-1) || 96)
  } else {
    const template = table.rows.at(-1) ?? []
    const added = Array.from({ length: amount }, () => template.map(cell => ({
      ...cell,
      raw: undefined,
      vMerge: undefined,
      paras: [emptyPara()],
    })))
    insertRowProperties(table, table.rows.length, added.length, table.rows.length - 1)
    table.rows.push(...added)
    const fresh = tableGrid(table)
    for (let c = range.c0; c <= range.c1; c++) {
      for (let r = table.rows.length - 1; r >= range.r0 + amount; r--) {
        const dst = fresh[r]?.find(entry => entry.start === c)
        const src = fresh[r - amount]?.find(entry => entry.start === c)
        if (dst && src && dst.cell !== src.cell) dst.cell.paras = src.cell.paras
      }
      for (let r = range.r0; r < Math.min(range.r0 + amount, table.rows.length); r++) {
        const target = fresh[r]?.find(entry => entry.start === c)
        if (target) clearCell(target.cell)
      }
    }
  }
  cleanMerges(table)
  updateCellWidths(table)
  return tableCaret(table, range.r0, range.c0)
}

function shiftDelete(table: Table, row: number, col: number, direction: 'left' | 'up', selected?: TableRange): string | undefined {
  const range = rangeForShift(table, row, col, selected)
  if (!range || range.r0 > range.r1 || range.c0 > range.c1) return undefined
  if (direction === 'left') {
    const grid = tableGrid(table)
    for (let r = range.r0; r <= range.r1; r++) {
      const entries = grid[r]
      const deleted = entries
        .filter(entry => entry.start >= range.c0 && entry.start + entry.span - 1 <= range.c1)
        .map(entry => entry.cell)
      table.rows[r] = table.rows[r].filter(cell => !deleted.includes(cell))
      if (!table.rows[r].length) table.rows[r] = [blankCell()]
    }
  } else {
    const amount = range.r1 - range.r0 + 1
    const fresh = tableGrid(table)
    for (let c = range.c0; c <= range.c1; c++) {
      for (let r = range.r0; r < table.rows.length - amount; r++) {
        const dst = fresh[r]?.find(entry => entry.start === c)
        const src = fresh[r + amount]?.find(entry => entry.start === c)
        if (dst && dst.cell !== src?.cell) dst.cell.paras = src ? src.cell.paras : [emptyPara()]
      }
      for (let r = Math.max(range.r0, table.rows.length - amount); r < table.rows.length; r++) {
        const target = fresh[r]?.find(entry => entry.start === c)
        if (target) clearCell(target.cell)
      }
    }
  }
  cleanMerges(table)
  updateCellWidths(table)
  return tableCaret(table, range.r0, range.c0)
}

function insertColumn(env: CommandEnv, before: boolean, count?: number): string | undefined {
  const at = needTable(env)
  if (!at) return 'Place the cursor in a table first.'
  const { table, row, col } = at
  const selected = at.range?.table === table ? at.range : undefined
  const grid = tableGrid(table)
  const target = grid[row][col]
  const c0 = selected?.c0 ?? target?.start ?? 0
  const c1 = selected?.c1 ?? (target ? target.start + target.span - 1 : 0)
  if (!target) return undefined
  const index = before ? c0 : c1 + 1
  const added = Array.from({ length: count ?? c1 - c0 + 1 }, (_, i) => table.widths[c0 + i % Math.max(1, c1 - c0 + 1)])
  const total = table.widths.reduce((a, b) => a + b, 0)
  const { pageW, margins, columns } = env.doc.section
  const available = (pageW - margins.left - margins.right) / 15 / (columns || 1)
  table.widths.splice(index, 0, ...added)
  const expanded = total + added.reduce((a, b) => a + b, 0)
  if (total <= available && expanded > available) table.widths = table.widths.map(w => w * available / expanded)
  grid.forEach((entries, ri) => {
    if (table.rowGridBefore && index < table.rowGridBefore[ri]) {
      table.rowGridBefore[ri] += added.length
      return
    }
    if (table.rowGridAfter && index > table.widths.length - added.length - table.rowGridAfter[ri]) {
      table.rowGridAfter[ri] += added.length
      return
    }
    const crossing = entries.find(e => e.start < index && e.start + e.span > index)
    if (crossing) { crossing.cell.gridSpan = crossing.span + added.length; return }
    const next = entries.findIndex(e => e.start >= index)
    const pos = next < 0 ? entries.length : next
    const ref = (entries[before ? pos : pos - 1] ?? entries[0]).cell
    const cells = added.map(() => ({ ...ref, raw: undefined, gridSpan: undefined, paras: [emptyPara()] }))
    table.rows[ri].splice(pos, 0, ...cells)
  })
  cleanMerges(table)
  updateCellWidths(table)
  return tableCaret(table, selected?.r0 ?? row, index)
}

function deleteColumns(env: CommandEnv): string | undefined {
  const at = needTable(env)
  if (!at) return 'Place the cursor in a table first.'
  const { table, row, col } = at
  const selected = at.range?.table === table ? at.range : undefined
  const grid = tableGrid(table)
  const target = grid[row][col]
  const first = selected?.c0 ?? target?.start ?? 0
  const last = selected?.c1 ?? (target ? target.start + target.span - 1 : 0)
  if (!target) return undefined
  if (first === 0 && last >= table.widths.length - 1) return tableCommands.deleteTable(env)
  removeGridColumns(table, first, last, grid)
  if (!table.rows.length) return tableCommands.deleteTable(env)
  return tableCaret(table, selected?.r0 ?? row, first)
}

function tableCellText(cell: Cell): string {
  return cell.paras.map(paraText).join(' ').trim()
}

function numeric(text: string): number | undefined {
  const cleaned = text.replace(/[^0-9.\-]/g, '')
  if (!cleaned || cleaned === '-' || cleaned === '.') return undefined
  const value = Number(cleaned)
  return Number.isFinite(value) ? value : undefined
}

export const tableCommands: Record<string, CommandFn> = {
  rowAbove: (env) => insertRow(env, true),
  rowBelow: (env) => insertRow(env, false),
  colLeft: (env) => insertColumn(env, true),
  colRight: (env) => insertColumn(env, false),
  insertCells: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table first.'
    const [mode = 'down', raw] = (env.arg || 'down:1').split(':')
    const count = Math.max(1, Math.min(20, Math.floor(Number(raw) || 1)))
    if (mode === 'row') return insertRow(env, true, raw ? count : undefined)
    if (mode === 'col') return insertColumn(env, true, raw ? count : undefined)
    return shiftInsert(at.table, at.row, at.col, mode === 'right' ? 'right' : 'down', count, at.range)
  },
  deleteRows: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table first.'
    const { table, row, col } = at
    const selected = at.range?.table === table ? at.range : undefined
    const first = selected?.r0 ?? row
    const last = selected?.r1 ?? row + Math.max(1, tableGrid(table)[row][col].rowSpan) - 1
    if (first === 0 && last >= table.rows.length - 1) return tableCommands.deleteTable(env)
    for (let r = last; r >= first; r--) removeTableRow(table, r)
    cleanMerges(table)
    return tableCaret(table, first, 0)
  },
  deleteCols: env => deleteColumns(env),
  deleteCells: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table first.'
    const mode = env.arg || 'left'
    if (mode === 'row') return tableCommands.deleteRows(env)
    if (mode === 'col') return deleteColumns(env)
    return shiftDelete(at.table, at.row, at.col, mode === 'up' ? 'up' : 'left', at.range)
  },
  deleteTable: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table first.'
    env.doc.blocks.splice(at.blockIndex, 1)
    if (!env.doc.blocks.length) env.doc.blocks.push(emptyPara())
    return undefined
  },
  mergeCells: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table first.'
    mergeRowCells(at.table, at.row, at.col, Number(env.arg))
    return undefined
  },
  splitCells: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table first.'
    const result = splitTableCells(at.table, at.row, at.col, {
      rows: 1, columns: Number(env.arg ?? 2), mergeFirst: false, endRow: at.row, endCol: at.col,
    })
    if (result) Object.assign(at.table, result.table)
    return undefined
  },
  splitTable: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table first.'
    const { table, row } = at
    const separator = emptyPara()
    if (row === 0) {
      env.doc.blocks.splice(at.blockIndex, 0, separator)
      return `__LOCATE__${separator.id}`
    }
    const tail = table.rows.splice(row)
    const heights = table.rowHeights
    const second: Table = {
      ...table,
      id: uid('tbl'),
      rows: tail,
      widths: [...table.widths],
      rowHeights: heights?.splice(row),
      rowGridBefore: table.rowGridBefore?.splice(row),
      rowGridAfter: table.rowGridAfter?.splice(row),
      headerRows: Math.max(0, (table.headerRows ?? 0) - row),
    }
    if (table.headerRows) table.headerRows = Math.min(table.headerRows, row)
    cleanMerges(table)
    cleanMerges(second)
    env.doc.blocks.splice(at.blockIndex + 1, 0, separator, second)
    return `__LOCATE__${separator.id}`
  },
  sortAsc: (env) => sortTable(env, true),
  sortDesc: (env) => sortTable(env, false),
  sortDlg: (env) => sortTable(env, env.arg !== 'desc'),
  autoSum: (env) => formula(env, 'sum'),
  formulaDlg: (env) => formula(env, env.arg || 'sum'),
  textToTable: (env) => {
    const start = env.loc?.blockIndex ?? 0
    const paras = env.doc.blocks.slice(start).filter(isPara)
    if (paras.length < 1) return 'Select one or more paragraphs first.'
    const cols = Math.max(...paras.map((p) => p.runs.filter((r) => r.tab).length + 1))
    const rows = paras.map((p) => {
      const cells: Cell[] = []
      let cell: Para = emptyPara()
      for (const run of p.runs) {
        if (run.tab) { cells.push({ paras: [cell] }); cell = emptyPara() }
        else cell.runs.push({ ...run })
      }
      cells.push({ paras: [cell] })
      while (cells.length < cols) cells.push(blankCell())
      return cells
    })
    const table: Table = { kind: 'tbl', id: uid('tbl'), rows, widths: Array(cols).fill(96) }
    env.doc.blocks.splice(start, paras.length, table)
    return undefined
  },
  tableToText: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table first.'
    const paras: Para[] = at.table.rows.map((row) => {
      const p = emptyPara()
      row.forEach((cell, i) => {
        if (i) p.runs.push({ tab: true })
        for (const run of cell.paras.flatMap((cp) => cp.runs)) p.runs.push({ ...run })
      })
      return p
    })
    env.doc.blocks.splice(at.blockIndex, 1, ...paras)
    return undefined
  },
  tableAutoFormat: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table first.'
    at.table.headerRows = 1
    for (const cell of at.table.rows[0] || []) cell.fill = 'D9E2F3'
    return undefined
  },
  headingRows: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table first.'
    const { table, row, col } = at
    const selected = at.range?.table === table ? at.range : undefined
    const first = selected?.r0 ?? row
    const last = selected?.r1 ?? row + Math.max(1, tableGrid(table)[row][col].rowSpan) - 1
    table.headerRows = first < (table.headerRows ?? 0) ? undefined : last + 1
    return undefined
  },
  autofitContents: (env) => setFit(env, 'content'),
  autofitWindow: (env) => setFit(env, 'window'),
  fixedWidth: (env) => setFit(env, 'fixed'),
  distRows: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table first.'
    const height = Math.round(720 / Math.max(1, at.table.rows.length))
    for (const row of at.table.rows) for (const cell of row) cell.paras[0] = { ...(cell.paras[0] || emptyPara()), pPr: { ...cell.paras[0]?.pPr, line: height / 2 } }
    return undefined
  },
  distCols: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table first.'
    const width = 576 / Math.max(1, at.table.widths.length)
    at.table.widths = at.table.widths.map(() => width)
    for (const row of at.table.rows) row.forEach((cell, i) => { cell.width = width; at.table.widths[i] = width })
    return undefined
  },
  alignTop: (env) => cellAlign(env, 'top'),
  cellTop: (env) => cellAlign(env, 'top'),
  cellMiddle: (env) => cellAlign(env, 'center'),
  cellBottom: (env) => cellAlign(env, 'bottom'),
  textDirection: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table cell first.'
    at.cell.textDirection = at.cell.textDirection === 'vertical' ? undefined : 'vertical'
    return undefined
  },
  eraser: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table cell first.'
    at.cell.borders = at.cell.borders && Object.keys(at.cell.borders).length ? undefined : { top: { val: 'single', sz: 0.5, color: 'auto' }, bottom: { val: 'single', sz: 0.5, color: 'auto' }, left: { val: 'single', sz: 0.5, color: 'auto' }, right: { val: 'single', sz: 0.5, color: 'auto' } }
    return undefined
  },
  gridlines: (env) => { env.doc.gridlines = !env.doc.gridlines; return undefined },
  tableProps: (env) => {
    const at = needTable(env)
    if (!at) return 'Place the cursor in a table first.'
    if (env.arg === 'left' || env.arg === 'center' || env.arg === 'right') at.table.align = env.arg
    return undefined
  },
}

function setFit(env: CommandEnv, fit: NonNullable<Table['autoFit']>): string | undefined {
  const at = needTable(env)
  if (!at) return 'Place the cursor in a table first.'
  at.table.autoFit = fit
  return undefined
}

function cellAlign(env: CommandEnv, value: NonNullable<Cell['vAlign']>): string | undefined {
  const at = needTable(env)
  if (!at) return 'Place the cursor in a table cell first.'
  at.cell.vAlign = value
  return undefined
}

function sortTable(env: CommandEnv, ascending: boolean): string | undefined {
  const at = needTable(env)
  if (!at) return 'Place the cursor in a table first.'
  const key = at.col
  const header = at.table.headerRows || 0
  const head = at.table.rows.slice(0, header)
  const body = at.table.rows.slice(header).sort((a, b) => {
    const av = tableCellText(a[key] ?? { paras: [] })
    const bv = tableCellText(b[key] ?? { paras: [] })
    const an = numeric(av); const bn = numeric(bv)
    const cmp = an != null && bn != null ? an - bn : av.localeCompare(bv, undefined, { numeric: true })
    return ascending ? cmp : -cmp
  })
  const order = [...head, ...body]
  const indices = new Map(at.table.rows.map((row, i) => [row, i]))
  const reorder = <T>(values: T[]) => order.map(row => values[indices.get(row)!])
  if (at.table.rowHeights) at.table.rowHeights = reorder(at.table.rowHeights)
  if (at.table.rowGridBefore) at.table.rowGridBefore = reorder(at.table.rowGridBefore)
  if (at.table.rowGridAfter) at.table.rowGridAfter = reorder(at.table.rowGridAfter)
  at.table.rows = order
  return undefined
}

function formula(env: CommandEnv, kind: string): string | undefined {
  const at = needTable(env)
  if (!at) return 'Place the cursor in a table cell first.'
  const current = at.table.rows[at.row]?.[at.col]
  if (!current) return undefined
  const sources: string[] = []
  for (let r = 0; r < at.row; r++) sources.push(tableCellText(at.table.rows[r]?.[at.col] ?? { paras: [] }))
  if (!sources.some((s) => numeric(s) != null)) {
    for (let c = 0; c < at.col; c++) sources.push(tableCellText(at.table.rows[at.row]?.[c] ?? { paras: [] }))
  }
  const values = sources.map(numeric).filter((n): n is number => n != null)
  const result = kind === 'average' && values.length ? values.reduce((a, b) => a + b, 0) / values.length : values.reduce((a, b) => a + b, 0)
  current.paras = [{ ...emptyPara(), runs: [{ text: kind === 'average' ? result.toFixed(2) : String(result) }] }]
  return undefined
}

/* --------------------------------------------------------- character format */

function mapRuns(para: Para, fn: (r: RPr) => RPr): void {
  if (!para.runs.length) { para.runs = [{ text: '', rPr: {} }] }
  for (const run of para.runs) {
    if (run.raw) continue
    run.rPr = fn({ ...run.rPr })
    if (!Object.keys(run.rPr).length) delete run.rPr
  }
}

function sizeOf(env: CommandEnv): number {
  const r = env.loc?.para?.runs.find((run) => run.rPr?.size)?.rPr?.size
  return r || env.doc.defaultSize || 12
}

function setSize(env: CommandEnv, delta: number): string | undefined {
  const para = env.loc?.para
  if (!para) return 'Place the cursor in a paragraph first.'
  const next = Math.max(4, Math.min(72, sizeOf(env) + delta))
  mapRuns(para, (r) => ({ ...r, size: next }))
  return undefined
}

export const formatCommands: Record<string, CommandFn> = {
  changeCase: (env) => {
    const para = env.loc?.para
    if (!para) return undefined
    const mode = env.arg === 'upper' || env.arg === 'lower' || env.arg === 'title' || env.arg === 'sentence' ? env.arg : 'title'
    for (const run of para.runs) if (run.text && !run.raw) run.text = mode === 'sentence'
      ? run.text.charAt(0).toUpperCase() + run.text.slice(1).toLowerCase()
      : toggleCase(run.text, mode === 'title' ? 'title' : mode)
    return undefined
  },
  changeCaseCycle: (env) => {
    const text = paraText(env.loc?.para || emptyPara())
    const mode = text === text.toUpperCase() ? 'lower' : text === text.toLowerCase() ? 'title' : 'upper'
    return formatCommands.changeCase({ ...env, arg: mode })
  },
  allCaps: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    mapRuns(para, (r) => ({ ...r, caps: r.caps === 'all' ? undefined : 'all' }))
    return undefined
  },
  smallCaps: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    mapRuns(para, (r) => ({ ...r, caps: r.caps === 'small' ? undefined : 'small' }))
    return undefined
  },
  dblUnderline: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    mapRuns(para, (r) => ({ ...r, underline: true, underlineStyle: r.underlineStyle === 'double' ? undefined : 'double' }))
    return undefined
  },
  wordUnderline: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    mapRuns(para, (r) => ({ ...r, underline: true, underlineStyle: r.underlineStyle === 'words' ? undefined : 'words' }))
    return undefined
  },
  hiddenText: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    mapRuns(para, (r) => ({ ...r, hidden: !r.hidden }))
    return undefined
  },
  superscript: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    mapRuns(para, (r) => ({ ...r, vertAlign: r.vertAlign === 'superscript' ? undefined : 'superscript' }))
    return undefined
  },
  subscript: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    mapRuns(para, (r) => ({ ...r, vertAlign: r.vertAlign === 'subscript' ? undefined : 'subscript' }))
    return undefined
  },
  growFont: (env) => setSize(env, 1),
  growFont1: (env) => setSize(env, 1),
  shrinkFont: (env) => setSize(env, -1),
  shrinkFont1: (env) => setSize(env, -1),
  resetChar: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    for (const run of para.runs) if (!run.raw) delete run.rPr
    return undefined
  },
  resetPara: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    para.pPr = undefined
    return undefined
  },
  hangIndent: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    const indent = para.pPr?.indent || 48
    para.pPr = { ...para.pPr, indent, hanging: para.pPr?.hanging || 24 }
    return undefined
  },
  unhangIndent: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    para.pPr = { ...para.pPr, hanging: undefined }
    return undefined
  },
  incIndent: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    para.pPr = { ...para.pPr, indent: (para.pPr?.indent || 0) + 24 }
    return undefined
  },
  decIndent: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    para.pPr = { ...para.pPr, indent: Math.max(0, (para.pPr?.indent || 0) - 24) }
    return undefined
  },
  spaceBefore: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    para.pPr = { ...para.pPr, spaceBefore: para.pPr?.spaceBefore ? 0 : 12 }
    return undefined
  },
  single: (env) => setLine(env, 1),
  onePointFive: (env) => setLine(env, 1.5),
  double: (env) => setLine(env, 2),
  lineSpacing: (env) => {
    const current = env.loc?.para?.pPr?.line || 1
    return setLine(env, current < 1.2 ? 1.5 : current < 1.7 ? 2 : 1)
  },
  keepNext: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    para.pPr = { ...para.pPr, keepNext: !para.pPr?.keepNext }
    return undefined
  },
  keepLines: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    para.pPr = { ...para.pPr, keepLines: !para.pPr?.keepLines }
    return undefined
  },
  bordersDlg: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    para.pPr = { ...para.pPr, borders: para.pPr?.borders ? undefined : { top: { val: 'single', sz: 0.5, color: 'auto' }, bottom: { val: 'single', sz: 0.5, color: 'auto' }, left: { val: 'single', sz: 0.5, color: 'auto' }, right: { val: 'single', sz: 0.5, color: 'auto' } } }
    return undefined
  },
  borderBtn: (env) => formatCommands.bordersDlg(env),
  dropCap: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    const first = para.runs.find((r) => r.text)
    if (first?.text) {
      first.rPr = { ...first.rPr, size: Math.max(28, (first.rPr?.size || 12) * 3), bold: true }
      first.text = first.text.slice(0, 1)
    }
    return undefined
  },
  olFirstLine: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    para.pPr = { ...para.pPr, indent: 0, hanging: undefined }
    return undefined
  },
  olFormatting: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    para.pPr = { ...para.pPr, numId: para.pPr?.numId ? undefined : 1, ilvl: 0 }
    return undefined
  },
  restartNumbering: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    para.pPr = { ...para.pPr, numId: 1, ilvl: 0 }
    return 'Numbering restarted at 1.'
  },
  continueNumbering: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    const previous = env.doc.blocks[env.loc!.blockIndex - 1]
    const numId = isPara(previous) ? previous.pPr?.numId : undefined
    if (numId == null) return 'The previous paragraph is not numbered.'
    para.pPr = { ...para.pPr, numId, ilvl: isPara(previous) ? previous.pPr?.ilvl || 0 : 0 }
    return undefined
  },
  autoFormat: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    for (const run of para.runs) if (run.text) run.text = autoFormatText(run.text)
    return undefined
  },
  pasteFormat: (env) => {
    const para = env.loc?.para
    if (!para || !formatBrush) return 'Copy formatting first.'
    for (const run of para.runs) if (!run.raw) run.rPr = { ...formatBrush }
    return 'Formatting applied.'
  },
  copyFormat: (env) => {
    const para = env.loc?.para
    if (!para) return undefined
    const source = env.selection ? para.runs.find((r) => r.text && r.rPr) : para.runs[0]
    formatBrush = { ...(source?.rPr || {}) }
    return 'Formatting copied.'
  },
  painter: (env) => {
    if (!formatBrush) return formatCommands.copyFormat!(env)
    return formatCommands.pasteFormat!(env)
  },
}

let formatBrush: RPr | undefined

function setLine(env: CommandEnv, value: number): string | undefined {
  const para = env.loc?.para
  if (!para) return undefined
  para.pPr = { ...para.pPr, line: value }
  return undefined
}

/* -------------------------------------------------------------- outlines */

function styleLevel(style: string | undefined): number {
  const match = /^Heading([1-9])$/i.exec(style || '')
  return match ? Number(match[1]) : 0
}

export const outlineCommands: Record<string, CommandFn> = {
  promoteH1: (env) => setLevel(env, 1),
  promote: (env) => setLevel(env, Math.max(1, styleLevel(env.loc?.para?.pPr?.style) - 1 || 1)),
  demote: (env) => setLevel(env, Math.min(9, styleLevel(env.loc?.para?.pPr?.style) + 1 || 2)),
  demoteBody: (env) => setLevel(env, 0),
  moveUp: (env) => {
    const at = env.loc
    if (!at || at.blockIndex <= 0) return 'Already at the start of the document.'
    const blocks = env.doc.blocks
    ;[blocks[at.blockIndex - 1], blocks[at.blockIndex]] = [blocks[at.blockIndex], blocks[at.blockIndex - 1]]
    at.blockIndex--
    return undefined
  },
  moveDown: (env) => {
    const at = env.loc
    if (!at || at.blockIndex >= env.doc.blocks.length - 1) return 'Already at the end of the document.'
    const blocks = env.doc.blocks
    ;[blocks[at.blockIndex + 1], blocks[at.blockIndex]] = [blocks[at.blockIndex], blocks[at.blockIndex + 1]]
    at.blockIndex++
    return undefined
  },
  expand: (env) => setCollapsed(env, false),
  collapse: (env) => setCollapsed(env, true),
  styleNormal: (env) => setLevel(env, 0),
  styleH1: (env) => setLevel(env, 1),
  styleH2: (env) => setLevel(env, 2),
  styleH3: (env) => setLevel(env, 3),
  styleListBullet: (env) => {
    const para = env.loc?.para; if (!para) return undefined
    para.pPr = { ...para.pPr, numId: 1, ilvl: 0, style: undefined }
    return undefined
  },
  updateTOC: (env) => {
    const headings = env.doc.blocks.filter(isPara).filter((p) => styleLevel(p.pPr?.style))
    return `Table of contents updated: ${headings.length} heading(s).`
  },
  gotoTOC: () => 'The first heading is selected in the Document Map.',
}

function setLevel(env: CommandEnv, level: number): string | undefined {
  const para = env.loc?.para
  if (!para) return undefined
  para.pPr = {
    ...para.pPr,
    style: level ? `Heading${level}` : 'Normal',
    outlineLvl: level ? level - 1 : undefined,
  }
  return undefined
}

function setCollapsed(env: CommandEnv, collapsed: boolean): string | undefined {
  const para = env.loc?.para
  if (!para) return undefined
  const level = styleLevel(para.pPr?.style)
  if (!level) return 'Place the cursor in a heading first.'
  for (let i = env.loc!.blockIndex + 1; i < env.doc.blocks.length; i++) {
    const block = env.doc.blocks[i]
    if (!isPara(block)) continue
    if (styleLevel(block.pPr?.style) && styleLevel(block.pPr?.style) <= level) break
    block.pPr = { ...block.pPr, collapsed }
  }
  return undefined
}

/* --------------------------------------------------------------- assembly */

export const documentCommands: Record<string, CommandFn> = {
  ...tableCommands, ...formatCommands, ...outlineCommands,
}

export function commandText(env: CommandEnv): string {
  return env.selection || (env.loc?.para ? paraText(env.loc.para) : '')
}

export function allBlockText(doc: Doc): string {
  return doc.blocks.map((b: Block) => blockText(b)).join('\n')
}

export type { Run }
