/* Engine regression tests for the Vue rewrite (headless, against the built ./engine bundles).
 * Run: node --test tests/vue/engines.test.mjs   (after npm run build) */
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import * as W from '@voffice/vword/engine'
import * as X from '@voffice/vexcel/engine'
import * as P from '@voffice/vpptx/engine'
import { Package, NS } from '@voffice/shared'

/* ---------- VExcel formula engine + recalc ---------- */
test('formula: arithmetic, precedence, concat, errors', () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  const set = (a, cell) => s.cells.set(a, cell)
  set('A1', { v: 5, t: 'n' }); set('A2', { v: 10, t: 'n' })
  set('A3', { f: 'SUM(A1:A2)' })
  set('B1', { f: 'A3*2+1' })
  set('C1', { f: 'IF(A1>3,"big","small")' })
  set('D1', { f: '"a"&"b"' })
  set('E1', { f: '1/0' })
  set('F1', { f: '2^3^2' }) // right-assoc: 2^(3^2)=512
  X.recalc(wb)
  assert.equal(s.cells.get('A3').v, 15)
  assert.equal(s.cells.get('B1').v, 31)
  assert.equal(s.cells.get('C1').v, 'big')
  assert.equal(s.cells.get('D1').v, 'ab')
  assert.equal(s.cells.get('E1').v, '#DIV/0!')
  assert.equal(s.cells.get('F1').v, 512)
})

test('lookup vectors: forward, reverse, nearest, wildcard, fallback and shape validation', async () => {
  const wb = X.newWorkbook(), s = wb.sheets[0]
  for (const [i,key] of [10,30,20,30].entries()) {
    s.cells.set('A'+(i+1),{v:key,t:'n'})
    s.cells.set('B'+(i+1),{v:['A*','Big','Cat','bat'][i],t:'s'})
  }
  const cases = [
    ['XLOOKUP(30,A1:A4,B1:B4)','Big'],['_xlfn.XLOOKUP(30,A1:A4,B1:B4,"missing",0,-1)','bat'],
    ['XLOOKUP(21,A1:A4,B1:B4,,-1)','Cat'],['XMATCH(21,A1:A4,1)',2],['XMATCH("b*",B1:B4,2,-1)',4],
    ['XMATCH("a~*",B1:B4,2)',1],['XMATCH(9,A1:A4)','#N/A'],['XLOOKUP(8,A1:A4,B1:B4,"missing")','missing'],
    ['XLOOKUP(30,A1:A4,B1:B3)','#VALUE!'],['XMATCH(30,A1:B4)','#VALUE!'],['XMATCH(10,A1:A4,3)','#VALUE!'],
    ['INDEX(A1:B4,1,3)','#REF!'],['VLOOKUP(10,A1:B4,3,0)','#REF!'],['TEXT(0.125,"0.0%")','12.5%'],
  ]
  cases.forEach(([f],i)=>s.cells.set('D'+(i+1),{f}))
  X.recalc(wb)
  cases.forEach(([f,v],i)=>assert.equal(s.cells.get('D'+(i+1)).v,v,f))
  const saved = await X.readXlsx(new Uint8Array(await (await X.writeXlsx(wb)).arrayBuffer()))
  assert.equal(saved.wb.sheets[0].cells.get('D1').f,'_xlfn.XLOOKUP(30,A1:A4,B1:B4)')
  assert.equal(saved.wb.sheets[0].cells.get('D2').f,cases[1][0])
})

test('conditional aggregates: escaped wildcards, blank tests, range dimensions and future prefixes', () => {
  const wb = X.newWorkbook(), cells = wb.sheets[0].cells
  for (const [key,v] of Object.entries({A1:'A*',A2:'Ada',A3:'a?',B1:10,B2:20,B3:30,B4:0})) cells.set(key,{v})
  const formulas = ['COUNTIF(A1:A4,"A~*")','COUNTIF(A1:A4,"<>a*")','COUNTIF(B1:B5,"=")',
    'AVERAGEIFS(B1:B4,A1:A4,"A*",B1:B4,">10")','_xlfn.MAXIFS(B1:B4,A1:A4,"a?")',
    'MINIFS(B1:B4,A1:A4,"a~?")','SUMIFS(B1:B4,A1:A2,"*")','AVERAGEIF(A1:A4,"Z*",B1:B4)']
  formulas.forEach((f,i) => cells.set('C'+(i+1),{f}))
  X.recalc(wb)
  assert.deepEqual(formulas.map((_,i) => cells.get('C'+(i+1)).v),[1,1,1,25,30,30,'#VALUE!','#DIV/0!'])
})

test('formula: VLOOKUP exact + circular reference', () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.cells.set('A10', { v: 1, t: 'n' }); s.cells.set('B10', { v: 'one', t: 's' })
  s.cells.set('A11', { v: 2, t: 'n' }); s.cells.set('B11', { v: 'two', t: 's' })
  s.cells.set('F1', { f: 'VLOOKUP(2,A10:B11,2,FALSE)' })
  s.cells.set('G1', { f: 'H1' }); s.cells.set('H1', { f: 'G1' })
  X.recalc(wb)
  assert.equal(s.cells.get('F1').v, 'two')
  assert.equal(s.cells.get('G1').v, '#REF!')
  assert.equal(s.cells.get('H1').v, '#REF!')
})

test('formula: cross-sheet reference', () => {
  const wb = X.newWorkbook()
  wb.sheets.push(X.newSheet('Data'))
  wb.sheets[1].cells.set('A1', { v: 42, t: 'n' })
  wb.sheets[0].cells.set('A1', { f: 'Data!A1+1' })
  X.recalc(wb)
  assert.equal(wb.sheets[0].cells.get('A1').v, 43)
})

test('numfmt: general, grouped, percent, date', () => {
  assert.equal(X.formatValue(1234.5, 'General'), '1234.5')
  assert.equal(X.formatValue(1234.5, '#,##0.00'), '1,234.50')
  assert.equal(X.formatValue(0.25, '0%'), '25%')
  assert.equal(X.formatValue(1234.5, '$#,##0.00'), '$1,234.50')
  const serial = X.excelDate(new Date(2020, 0, 1))
  assert.equal(serial,43831)
  assert.equal(X.formatValue(60,'yyyy-mm-dd'),'1900-02-29')
  assert.equal(X.formatValue(43831.5,'yyyy-mm-dd hh:mm:ss'),'2020-01-01 12:00:00')
  assert.equal(X.formatValue(serial, 'm/d/yy'), '1/1/20')
  assert.equal(X.formatValue(serial, 'yyyy-mm-dd'), '2020-01-01')
})

/* ---------- VExcel XLSX / CSV round trip ---------- */
test('xlsx round trip preserves values, formula, style, merge', async () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.cells.set('A1', { v: 5, t: 'n' })
  s.cells.set('A2', { v: 10, t: 'n' })
  s.cells.set('A3', { f: 'SUM(A1:A2)' })
  s.cells.set('B1', { v: 'hello', t: 's', s: X.styleIndex(wb, { font: { bold: true, size: 14 }, fill: '#ff0000' }) })
  s.merges.push({ r1: 0, c1: 2, r2: 0, c2: 3 })
  s.colWidths.set(0, 120)
  const blob = await X.writeXlsx(wb)
  const res = await X.readXlsx(new Uint8Array(await blob.arrayBuffer()))
  X.recalc(res.wb)
  const rs = res.wb.sheets[0]
  assert.equal(rs.cells.get('A1').v, 5)
  assert.equal(rs.cells.get('A3').v, 15)
  assert.equal(rs.cells.get('B1').v, 'hello')
  assert.equal(res.wb.styles[rs.cells.get('B1').s].font.bold, true)
  assert.equal(res.wb.styles[rs.cells.get('B1').s].fill, '#ff0000')
  assert.equal(rs.merges.length, 1)
  assert.equal(rs.colWidths.get(0), 120)
})

test('csv parse and write', () => {
  const wb = X.parseCsv('name,qty\napple,3\n"pear, x",4')
  const s = wb.sheets[0]
  assert.equal(s.cells.get('A1').v, 'name')
  assert.equal(s.cells.get('B2').v, 3)
  assert.equal(s.cells.get('A3').v, 'pear, x')
  const out = X.writeCsv(wb, s)
  assert.ok(out.includes('"pear, x"'))
})

/* ---------- VExcel conditional formatting ---------- */
test('cf: cellIs rules + dxf round trip, priority order', async () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.cells.set('A1', { v: 5, t: 'n' }); s.cells.set('A2', { v: 15, t: 'n' }); s.cells.set('A3', { v: 25, t: 'n' })
  wb.dxfs.push({ style: { fill: '#ffc7ce', font: { color: '#9c0006' } } }, { style: { fill: '#c6efce', font: { color: '#006100' } } })
  s.cf.push(
    { type: 'cellIs', operator: 'greaterThan', formulas: ['10'], dxfId: 0, priority: 1, ranges: [{ r1: 0, c1: 0, r2: 2, c2: 0 }] },
    { type: 'cellIs', operator: 'between', formulas: ['20', '30'], dxfId: 1, priority: 2, ranges: [{ r1: 2, c1: 0, r2: 2, c2: 0 }] },
  )
  const ctx = X.prepareCf(s, wb)
  assert.equal(X.cfOverlay(ctx, 0, 0), undefined)
  assert.equal(X.cfOverlay(ctx, 1, 0).fill, '#ffc7ce')
  assert.equal(X.cfOverlay(ctx, 2, 0).fill, '#ffc7ce') // higher priority (1) wins over between (2)
  const blob = await X.writeXlsx(wb)
  const res = await X.readXlsx(new Uint8Array(await blob.arrayBuffer()))
  const rs = res.wb.sheets[0]
  assert.equal(rs.cf.length, 2)
  assert.equal(rs.cf[0].operator, 'greaterThan')
  assert.deepEqual(rs.cf[1].formulas, ['20', '30'])
  assert.equal(res.wb.dxfs.length, 2)
  assert.equal(res.wb.dxfs[0].style.fill, '#ffc7ce')
  assert.equal(res.wb.dxfs[0].style.font.color, '#9c0006')
  const ctx2 = X.prepareCf(rs, res.wb)
  assert.equal(X.cfOverlay(ctx2, 1, 0).fill, '#ffc7ce')
  assert.equal(X.cfOverlay(ctx2, 1, 0).color, '#9c0006')
  assert.equal(X.cfOverlay(ctx2, 2, 0).fill, '#ffc7ce')
})

test('cf: duplicateValues (case-insensitive) and containsText', () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.cells.set('B1', { v: 'apple', t: 's' }); s.cells.set('B2', { v: 'Apple', t: 's' })
  s.cells.set('B3', { v: 'pear', t: 's' }); s.cells.set('B4', { v: 'apple pie', t: 's' })
  wb.dxfs.push({ style: { fill: '#ffeb9c' } })
  s.cf.push(
    { type: 'duplicateValues', dxfId: 0, priority: 2, ranges: [{ r1: 0, c1: 1, r2: 3, c2: 1 }] },
    { type: 'containsText', operator: 'containsText', text: 'app', dxfId: 0, priority: 1, ranges: [{ r1: 0, c1: 1, r2: 3, c2: 1 }] },
  )
  const ctx = X.prepareCf(s, wb)
  assert.equal(X.cfOverlay(ctx, 0, 1).fill, '#ffeb9c') // apple: contains + duplicate
  assert.equal(X.cfOverlay(ctx, 1, 1).fill, '#ffeb9c') // Apple: duplicate of apple
  assert.equal(X.cfOverlay(ctx, 2, 1), undefined)      // pear: neither
  assert.equal(X.cfOverlay(ctx, 3, 1).fill, '#ffeb9c') // apple pie: contains, not duplicate
  const uniq = { type: 'uniqueValues', dxfId: 0, priority: 1, ranges: [{ r1: 0, c1: 1, r2: 3, c2: 1 }] }
  s.cf = [uniq]
  const ctx2 = X.prepareCf(s, wb)
  assert.equal(X.cfOverlay(ctx2, 0, 1), undefined)
  assert.equal(X.cfOverlay(ctx2, 2, 1).fill, '#ffeb9c')
  assert.equal(X.cfOverlay(ctx2, 3, 1).fill, '#ffeb9c')
})

test('cf: expression translates relative refs, keeps $ refs fixed', () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.cells.set('C1', { v: 1, t: 'n' }); s.cells.set('C2', { v: 2, t: 'n' }); s.cells.set('C3', { v: 3, t: 'n' })
  wb.dxfs.push({ style: { font: { bold: true } } })
  s.cf.push({ type: 'expression', formulas: ['C1>2'], dxfId: 0, priority: 1, ranges: [{ r1: 0, c1: 2, r2: 2, c2: 2 }] })
  const ctx = X.prepareCf(s, wb)
  assert.equal(X.cfOverlay(ctx, 0, 2), undefined)
  assert.equal(X.cfOverlay(ctx, 1, 2), undefined)
  assert.equal(X.cfOverlay(ctx, 2, 2).bold, true)
  s.cf[0].formulas = ['$C$1>0']
  const ctx2 = X.prepareCf(s, wb)
  assert.equal(X.cfOverlay(ctx2, 0, 2).bold, true)
  assert.equal(X.cfOverlay(ctx2, 2, 2).bold, true)
})

test('cf: top10 and aboveAverage', () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  for (let i = 1; i <= 10; i++) s.cells.set('D' + i, { v: i, t: 'n' })
  wb.dxfs.push({ style: { fill: '#c6efce' } })
  s.cf.push({ type: 'top10', rank: 3, dxfId: 0, priority: 1, ranges: [{ r1: 0, c1: 3, r2: 9, c2: 3 }] })
  const ctx = X.prepareCf(s, wb)
  assert.equal(X.cfOverlay(ctx, 6, 3), undefined) // 7
  assert.equal(X.cfOverlay(ctx, 7, 3).fill, '#c6efce') // 8
  assert.equal(X.cfOverlay(ctx, 9, 3).fill, '#c6efce') // 10
  s.cf = [{ type: 'aboveAverage', dxfId: 0, priority: 1, ranges: [{ r1: 0, c1: 3, r2: 9, c2: 3 }] }]
  const ctx2 = X.prepareCf(s, wb)
  assert.equal(X.cfOverlay(ctx2, 4, 3), undefined) // 5 < mean 5.5
  assert.equal(X.cfOverlay(ctx2, 5, 3).fill, '#c6efce') // 6
})

test('cf: color scales survive a round trip and render a gradient', async () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.cells.set('E1', { v: 1, t: 'n' }); s.cells.set('E2', { v: 2, t: 'n' })
  const raw = '<cfRule type="colorScale" priority="5"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FF63BE7B"/></colorScale></cfRule>'
  s.cf.push({ type: 'colorScale', priority: 5, ranges: [{ r1: 0, c1: 4, r2: 1, c2: 4 }], raw })
  const blob = await X.writeXlsx(wb)
  const res = await X.readXlsx(new Uint8Array(await blob.arrayBuffer()))
  const rs = res.wb.sheets[0]
  assert.equal(rs.cf.length, 1)
  assert.equal(rs.cf[0].type, 'colorScale')
  // the saved sheet part carries a structured colorScale rule
  const sheetText = new TextDecoder().decode(res.pkg.bytes('xl/worksheets/sheet1.xml'))
  assert.ok(sheetText.includes('type="colorScale"'))
  assert.ok(sheetText.includes('<colorScale>'))
  const ctx = X.prepareCf(rs, res.wb)
  assert.equal(X.cfOverlay(ctx, 0, 4).fill, '#f8696b')
})

test('cf: data bars and icon sets render overlays', () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  for (let i = 1; i <= 3; i++) s.cells.set('A' + i, { v: i, t: 'n' })
  s.cf.push(
    { type: 'dataBar', priority: 1, ranges: [{ r1: 0, c1: 0, r2: 2, c2: 0 }], dataBar: { cfvo: [{ type: 'min' }, { type: 'max' }], color: '#638EC6' } },
    { type: 'iconSet', priority: 2, ranges: [{ r1: 0, c1: 0, r2: 2, c2: 0 }], iconSet: { set: '3TrafficLights1', cfvo: [{ type: 'min' }, { type: 'percent', value: '50' }, { type: 'max' }] } },
  )
  const ctx = X.prepareCf(s, wb)
  const first = X.cfOverlay(ctx, 0, 0)
  const last = X.cfOverlay(ctx, 2, 0)
  assert.equal(first.bar.fraction, 0)
  assert.equal(last.bar.fraction, 1)
  assert.equal(first.icon.index, 0)
  assert.equal(last.icon.index, 2)
})

/* ---------- VExcel data validation ---------- */
test('dv: list, whole number and custom formula', () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.cells.set('B1', { v: 'red', t: 's' }); s.cells.set('B2', { v: 'green', t: 's' })
  s.dv.push(
    { type: 'list', f1: '"Yes,No"', ranges: [{ r1: 0, c1: 0, r2: 0, c2: 0 }] },
    { type: 'whole', operator: 'between', f1: '1', f2: '10', ranges: [{ r1: 1, c1: 0, r2: 1, c2: 0 }] },
    { type: 'list', f1: '$B$1:$B$2', ranges: [{ r1: 2, c1: 0, r2: 2, c2: 0 }] },
    { type: 'custom', f1: 'A4>0', ranges: [{ r1: 3, c1: 0, r2: 4, c2: 0 }] },
  )
  assert.equal(X.dvCheck(wb, s, 0, 0, 'yes'), null)
  assert.ok(X.dvCheck(wb, s, 0, 0, 'maybe'))
  assert.equal(X.dvCheck(wb, s, 0, 0, ''), null)
  assert.equal(X.dvList(wb, s, s.dv[0], 0, 0).map((x) => x.v).join(','), 'Yes,No')
  assert.equal(X.dvCheck(wb, s, 1, 0, 10), null)
  assert.ok(X.dvCheck(wb, s, 1, 0, 11))
  assert.ok(X.dvCheck(wb, s, 1, 0, 1.5))
  assert.equal(X.dvCheck(wb, s, 2, 0, 'Green'), null)
  assert.ok(X.dvCheck(wb, s, 2, 0, 'blue'))
  s.dv.push({ type: 'list', f1: 'B1', ranges: [{ r1: 0, c1: 2, r2: 1, c2: 2 }] })
  assert.equal(X.dvList(wb, s, s.dv[s.dv.length - 1], 1, 2).map((x) => x.v).join(','), 'green')
  s.cells.set('A4', { v: 4, t: 'n' }); s.cells.set('A5', { v: 0, t: 'n' })
  assert.equal(X.dvCheck(wb, s, 3, 0, 4), null)
  assert.ok(X.dvCheck(wb, s, 4, 0, 0))
  s.dv.push({ type: 'custom', f1: 'LEN(A6)', ranges: [{ r1: 5, c1: 0, r2: 5, c2: 0 }] })
  s.cells.set('A6', { v: 'ok', t: 's' })
  assert.equal(X.dvCheck(wb, s, 5, 0, 'ok'), null)
  assert.equal(X.dvCheck(wb, s, 9, 9, 'anything'), null)
})

test('dv: rules round-trip, including an x14 rule', async () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.dv.push(
    { type: 'decimal', operator: 'greaterThan', f1: '0', allowBlank: true, showError: true, error: 'Must be positive', ranges: [{ r1: 0, c1: 0, r2: 2, c2: 0 }] },
    { type: 'list', f1: 'Sheet2!$A$1:$A$3', x14: true, showDrop: false, ranges: [{ r1: 0, c1: 1, r2: 0, c2: 1 }] },
  )
  const blob = await X.writeXlsx(wb)
  const res = await X.readXlsx(new Uint8Array(await blob.arrayBuffer()))
  const rs = res.wb.sheets[0]
  assert.equal(rs.dv.length, 2)
  assert.equal(rs.dv[0].type, 'decimal')
  assert.equal(rs.dv[0].operator, 'greaterThan')
  assert.equal(rs.dv[0].f1, '0')
  assert.equal(rs.dv[0].allowBlank, true)
  assert.equal(rs.dv[0].error, 'Must be positive')
  assert.equal(rs.dv[0].ranges[0].r2, 2)
  assert.equal(rs.dv[1].type, 'list')
  assert.equal(rs.dv[1].x14, true)
  assert.equal(rs.dv[1].showDrop, false)
  assert.equal(rs.dv[1].f1, 'Sheet2!$A$1:$A$3')
  const sheetText = new TextDecoder().decode(res.pkg.bytes('xl/worksheets/sheet1.xml'))
  assert.ok(sheetText.includes('<dataValidations count="1">'))
  assert.ok(sheetText.includes('x14:dataValidations'))
  assert.ok(sheetText.includes('<xm:f>Sheet2!$A$1:$A$3</xm:f>'))
  assert.equal(X.dvCheck(res.wb, rs, 0, 0, -1).error, 'Must be positive')
  assert.equal(X.dvCheck(res.wb, rs, 1, 0, 2), null)
})

/* ---------- VExcel defined names ---------- */
test('names: rename respects scope, function calls, literals, table columns and external links', async () => {
  const wb = X.newWorkbook(), s = wb.sheets[0], other = X.newSheet("O'Brien")
  wb.sheets.push(other)
  wb.names.push({name:'Rate',ref:'2'}, {name:'Rate',scope:1,ref:'3'}, {name:'Total',ref:'rate+1'})
  s.cells.set('A1',{f:"Rate+'O''Brien'!Rate+Total"})
  other.cells.set('A1',{f:'rate'})
  s.cells.set('A2',{f:'Rate(1)+Data[Rate]+[1]Sheet1!Rate+"Rate"+Rate'})
  const copy = X.cloneWorkbook(wb)
  assert.equal(X.renameDefinedName(copy,0,'Total'),false)
  assert.equal(X.renameDefinedName(copy,0,'Tax'),true)
  assert.equal(copy.sheets[0].cells.get('A2').f,'Rate(1)+Data[Rate]+[1]Sheet1!Rate+"Rate"+Tax')
  assert.equal(copy.sheets[1].cells.get('A1').f,'rate')
  assert.equal(X.renameDefinedName(copy,1,'LocalRate'),true)
  X.recalc(copy)
  const out = (await X.readXlsx(new Uint8Array(await (await X.writeXlsx(copy)).arrayBuffer()))).wb
  assert.equal(out.sheets[0].cells.get('A1').f,"Tax+'O''Brien'!LocalRate+Total")
  assert.equal(out.sheets[0].cells.get('A1').v,8)
  assert.equal(out.sheets[1].cells.get('A1').f,'LocalRate')
  assert.equal(wb.names[2].ref,'rate+1')
})

test('names: workbook and sheet scope, relative refs, round trip', async () => {
  const wb = X.newWorkbook()
  wb.sheets.push(X.newSheet('Sheet2'))
  const s = wb.sheets[0]
  s.cells.set('A1', { v: 2, t: 'n' }); s.cells.set('B1', { v: 5, t: 'n' }); s.cells.set('A2', { v: 9, t: 'n' })
  wb.names.push(
    { name: 'Total', ref: 'Sheet1!$A$1:$B$1' },
    { name: 'Rate', ref: '3' },
    { name: 'Above', ref: 'A1048576', scope: 0 },
    { name: 'Total', ref: '99', scope: 1 },
  )
  s.cells.set('C1', { f: 'SUM(Total)*Rate' })
  // written in column A, so the relative column of Above stays on A and its row wraps to the row above
  s.cells.set('A3', { f: 'Above' })
  wb.sheets[1].cells.set('A1', { f: 'Total' })
  s.cells.set('D1', { f: 'Missing' })
  X.recalc(wb)
  assert.equal(s.cells.get('C1').v, 21)
  // A1048576 is one row above A1, so from A3 it lands on A2
  assert.equal(s.cells.get('A3').v, 9)
  assert.equal(wb.sheets[1].cells.get('A1').v, 99)
  assert.equal(s.cells.get('D1').v, '#NAME?')
  const blob = await X.writeXlsx(wb)
  const res = await X.readXlsx(new Uint8Array(await blob.arrayBuffer()))
  assert.equal(res.wb.names.length, 4)
  assert.equal(res.wb.names.find((n) => n.name === 'Rate').ref, '3')
  assert.equal(res.wb.names.find((n) => n.scope === 0).ref, 'A1048576')
  X.recalc(res.wb)
  assert.equal(res.wb.sheets[0].cells.get('C1').v, 21)
  const again = await X.writeXlsx(res.wb, { pkg: res.pkg, sheetParts: res.sheetParts })
  const kept = await X.readXlsx(new Uint8Array(await again.arrayBuffer()))
  assert.equal(kept.wb.names.length, 4)
  assert.equal(kept.wb.names.find((n) => n.name === 'Above').scope, 0)
})

test('names: quoted sheets, Unicode names, cycles, and insertion without calcPr', async () => {
  const wb = X.newWorkbook()
  wb.sheets[0].name = "O'Brien Data"
  const pkg = await Package.open(await (await X.writeXlsx(wb)).arrayBuffer())
  const part = 'xl/workbook.xml'
  pkg.setPart(part, pkg.text(part).replace(/<calcPr[^>]*\/>/, ''))
  const source = await X.readXlsx(await (await pkg.save()).arrayBuffer())
  source.wb.names.push({ name: '收入', ref: "'O''Brien Data'!$A$1:$A$2" }, { name: 'LoopA', ref: 'LoopB' }, { name: 'LoopB', ref: 'LoopA' })
  const cells = source.wb.sheets[0].cells
  cells.set('A1', { v: 3 }); cells.set('A2', { v: 4 })
  cells.set('B1', { f: 'SUM(收入)' }); cells.set('B2', { f: 'LoopA' })
  const saved = await X.readXlsx(await (await X.writeXlsx(source.wb, source)).arrayBuffer())
  X.recalc(saved.wb)
  assert.equal(saved.wb.sheets[0].cells.get('B1').v, 7)
  assert.equal(saved.wb.sheets[0].cells.get('B2').v, '#REF!')
  saved.wb.names = []
  const deleted = await X.readXlsx(await (await X.writeXlsx(saved.wb, saved)).arrayBuffer())
  assert.equal(deleted.wb.names.length, 0)
})

test('reference functions: address-only self references, computed dependencies and cycles', () => {
  const wb = X.newWorkbook(), cells = wb.sheets[0].cells
  const formulas = {
    A1: 'ROW(A1)+COLUMN($D$3)', A2: 'ROW()+COLUMN()', B1: 'OFFSET(B1,0,2)',
    B2: 'SUM(OFFSET(C1,0,1,2,1))', B3: 'INDIRECT("D"&A1)', B4: 'INDIRECT("R[-3]C[2]",FALSE)',
    C1: 'OFFSET(A1,-1,0)', C2: 'INDIRECT("Missing!A1")', C3: 'INDIRECT("C4")', C4: 'C3+1',
    D1: 'D2*2', D2: '6*2', D5: 'D1+1', E1: 'SUM(INDIRECT("D1:D2"))', E2: 'COLUMN(OFFSET(A1,0,4))',
  }
  for (const [key, f] of Object.entries(formulas)) cells.set(key, { f })
  X.recalc(wb)
  for (const [key, v] of Object.entries({ A1: 5, A2: 3, B1: 24, B2: 36, B3: 25, B4: 24, C1: '#REF!', C2: '#REF!', C3: '#REF!', C4: '#REF!', E1: 36, E2: 5 })) assert.equal(cells.get(key).v, v, key)
  cells.set('D2', { v: 5 }); X.recalc(wb)
  assert.equal(cells.get('B3').v, 11)
})

test('INDIRECT: sheet-qualified and mixed R1C1 ranges use the formula cell as origin', () => {
  const wb = X.newWorkbook(), data = X.newSheet("O'Brien!"), cells = wb.sheets[0].cells
  wb.sheets.push(data)
  data.cells.set('A1',{v:3}); data.cells.set('B2',{f:'A1*2'})
  cells.set('C3',{f:`SUM(INDIRECT("'O''Brien!'!R1C[-2]:R[-1]C2",FALSE))`})
  cells.set('D4',{f:'SUM(INDIRECT("R[-1]C[-1]:R3C",FALSE))'})
  cells.set('D3',{v:5})
  cells.set('E1',{f:'SUM(INDIRECT("R1C1:R1C16385",FALSE))'})
  X.recalc(wb)
  assert.deepEqual(['C3','D4','E1'].map(k => cells.get(k).v),[9,14,'#REF!'])
})

test('sheet identity: delete, rename, append and undo preserve relationships and scoped names', async () => {
  const wb = X.newWorkbook()
  wb.sheets.push(X.newSheet('Data'), X.newSheet('Summary'))
  wb.sheets[0].comments.set('A1', { r: 0, c: 0, text: 'Removed' })
  wb.sheets[1].comments.set('A1', { r: 0, c: 0, text: 'Kept' })
  wb.sheets[1].cells.set('A1', { v: 12 })
  wb.sheets[2].cells.set('C1', { f: 'Data!A1&"Data!"' })
  wb.names.push({ name: 'Local', scope: 0, ref: '1' }, { name: 'Local', scope: 1, ref: 'Data!$A$1' })
  const src = await X.readXlsx(await (await X.writeXlsx(wb)).arrayBuffer())
  src.pkg.addRel('xl/workbook.xml', NS.rel + '/theme', 'theme/theme1.xml')
  src.pkg.addPart('xl/theme/theme1.xml', `<a:theme xmlns:a="${NS.a}"/>`)
  const edited = X.cloneWorkbook(src.wb)
  edited.active = 2
  X.removeWorksheet(edited, 0)
  assert.equal(edited.active, 1)
  assert.equal(X.renameWorksheet(edited, 0, 'summary'), false)
  assert.ok(X.renameWorksheet(edited, 0, "Q1's Data"))
  edited.sheets.push(X.newSheet('Notes'))
  for (let i = 0; i < 2; i++) {
    const out = await X.readXlsx(await (await X.writeXlsx(edited, src)).arrayBuffer())
    assert.deepEqual(out.sheetParts, ['xl/worksheets/sheet2.xml','xl/worksheets/sheet3.xml','xl/worksheets/sheet4.xml'])
    assert.equal(out.wb.sheets[0].comments.get('A1').text, 'Kept')
    assert.equal(out.wb.sheets[2].comments.size, 0)
    assert.equal(out.wb.names.length, 1); assert.equal(out.wb.names[0].scope, 0)
    assert.equal(out.wb.names[0].ref, "'Q1''s Data'!$A$1")
    assert.deepEqual(out.pkg.related('xl/workbook.xml', NS.rel + '/theme'), ['xl/theme/theme1.xml'])
    X.recalc(out.wb); assert.equal(out.wb.sheets[1].cells.get('C1').v, '12Data!')
  }
  const original = await X.readXlsx(await (await X.writeXlsx(src.wb, src)).arrayBuffer())
  assert.equal(original.wb.sheets[0].comments.get('A1').text, 'Removed')
  assert.equal(original.wb.sheets[2].cells.get('C1').f, 'Data!A1&"Data!"')
})

test('shared formulas: expand relative references, leave strings, sheet names and functions intact', async () => {
  assert.equal(X.translateRefs(`LOG10(A1)+'Q2'!$B1+SUM(C$2:D3)&"A1"`, 2, 1), `LOG10(B3)+'Q2'!$B3+SUM(D$2:E5)&"A1"`)
  assert.equal(X.translateRefs('A1', -1, 0), '#REF!')
  const wb = X.newWorkbook(), s = wb.sheets[0]
  wb.styles.push({ fill: '#FF0000' }); s.cells.set('D2', { s: 1 })
  for (const r of [1, 2]) { s.cells.set('A' + r, { v: r }); s.cells.set('B' + r, { f: 'A1+$A$1' }) }
  const pkg = await Package.open(await (await X.writeXlsx(wb)).arrayBuffer())
  const part = 'xl/worksheets/sheet1.xml'
  pkg.setPart(part, pkg.text(part).replace('<f>', '<f t="shared" ref="B1:B2" si="0">').replace('<f>A1+$A$1</f>', '<f t="shared" si="0"/>'))
  const src = await X.readXlsx(await (await pkg.save()).arrayBuffer())
  const out = await X.readXlsx(await (await X.writeXlsx(src.wb, src)).arrayBuffer())
  X.recalc(out.wb)
  assert.equal(out.wb.sheets[0].cells.get('B2').f, 'A2+$A$1')
  assert.equal(out.wb.sheets[0].cells.get('B2').v, 3)
  assert.ok(out.wb.sheets[0].cells.get('D2').s)
})

test('external references: calculate from package caches and keep unavailable results offline', async () => {
  const wb = X.newWorkbook(), cells = wb.sheets[0].cells
  cells.set('A1', { f: 'SUM([1]Data!A1:A2)', t:'n', v:0 })
  cells.set('A2', { f: "'[1]Other Sheet'!B1&A1", t:'s', v:'' })
  cells.set('A3', { f: '[1]Missing!A1', t:'b', v:true })
  const pkg = await Package.open(new Uint8Array(await (await X.writeXlsx(wb)).arrayBuffer()))
  const part = 'xl/externalLinks/externalLink1.xml', owner = 'xl/workbook.xml'
  const id = pkg.addRel(owner, NS.rel + '/externalLink', 'externalLinks/externalLink1.xml')
  const path = pkg.addRel(part, NS.rel + '/externalLinkPath', 'file:///offline.xlsx', 'External')
  pkg.setPart(owner, pkg.text(owner).replace('</sheets>', `</sheets><externalReferences><externalReference r:id="${id}"/></externalReferences>`))
  pkg.addPart(part, `<externalLink xmlns="${NS.s}" xmlns:r="${NS.rel}"><externalBook r:id="${path}"><sheetNames><sheetName val="Data"/><sheetName val="Other Sheet"/><sheetName val="Missing"/></sheetNames><sheetDataSet>
    <sheetData sheetId="0"><row r="1"><cell r="A1"><v>12</v></cell></row><row r="2"><cell r="A2"><v>30</v></cell></row></sheetData>
    <sheetData sheetId="1"><row r="1"><cell r="B1" t="str"><v>A&amp;B</v></cell></row></sheetData>
    </sheetDataSet></externalBook></externalLink>`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml')
  const src = await X.readXlsx(new Uint8Array(await (await pkg.save()).arrayBuffer()))
  const copy = X.cloneWorkbook(src.wb)
  X.recalc(copy)
  const out = await X.readXlsx(new Uint8Array(await (await X.writeXlsx(copy, {pkg:src.pkg})).arrayBuffer()))
  assert.deepEqual([...out.wb.sheets[0].cells.values()].map(c => c.v), [42,'A&B42',true])
  assert.equal(src.wb.sheets[0].cells.get('A1').v,0)
  assert.equal(out.pkg.text(part),pkg.text(part))
  assert.equal(out.pkg.rel(part,path).mode,'External')
})

test('threaded comments: new roots, shared people and resolution before first save', async () => {
  const wb = X.newWorkbook()
  wb.sheets.push(X.newSheet('Other'))
  for (const sheet of wb.sheets) {
    const root = X.newThreadMessage('Ada & Co',sheet.name+'\n<question>')
    const reply = X.threadReply([root],'Ada & Co','Answer')
    root.resolved = true
    sheet.threads.set('B3',[root,reply])
  }
  const round = async (book,src) => X.readXlsx(new Uint8Array(await (await X.writeXlsx(book,src)).arrayBuffer()))
  const first = await round(wb)
  const copy = X.cloneWorkbook(first.wb)
  copy.sheets[0].threads.set('A2',[X.newThreadMessage('Ada & Co','Another')])
  for (const out of [first,await round(copy,first),await round(copy,first)]) {
    assert.equal(out.pkg.xml('xl/persons/person1.xml').children.length,1)
    assert.equal(out.wb.sheets[0].threads.size,out===first ? 1 : 2)
    for (const sheet of out.wb.sheets) {
      const messages = sheet.threads.get('B3')
      assert.equal(messages.length,2)
      assert.equal(messages[0].text,sheet.name+'\n<question>')
      assert.equal(messages[0].author,'Ada & Co')
      assert.equal(messages[0].resolved,true)
      assert.equal(messages[1].parent,messages[0].id)
    }
  }
})

test('threaded comments: resolve a conversation without flattening mentions or rich notes', async () => {
  const wb = X.newWorkbook()
  wb.sheets[0].comments.set('A1', { r: 0, c: 0, text: 'Fallback', author: 'Legacy' })
  const pkg = await Package.open(new Uint8Array(await (await X.writeXlsx(wb)).arrayBuffer()))
  const rt = 'http://schemas.microsoft.com/office/2017/10/relationships/'
  const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'
  const part = 'xl/threadedComments/threadedComment1.xml'
  pkg.addPart('xl/persons/person.xml', `<personList xmlns="${ns}"><person displayName="Grace" id="p"/></personList>`, 'application/vnd.ms-excel.person+xml')
  pkg.addRel('xl/workbook.xml', rt + 'person', 'persons/person.xml')
  pkg.addPart(part, `<ThreadedComments xmlns="${ns}"><threadedComment ref="A1" personId="p" id="a"><text>Question</text><mentions><mention startIndex="0" length="1"/></mentions></threadedComment><threadedComment id="b" parentId="a" personId="p"><text>Reply</text></threadedComment></ThreadedComments>`, 'application/vnd.ms-excel.threadedcomments+xml')
  pkg.addRel('xl/worksheets/sheet1.xml', rt + 'threadedComment', '../threadedComments/threadedComment1.xml')
  const notes = 'xl/comments1.xml'
  pkg.setPart(notes, pkg.text(notes).replace('<t>Fallback</t>', '<r><rPr><b/></rPr><t>Fallback</t></r>'))
  const src = await X.readXlsx(new Uint8Array(await (await pkg.save()).arrayBuffer()))
  const copy = X.cloneWorkbook(src.wb), s = copy.sheets[0], thread = s.threads.get('A1')
  assert.deepEqual(thread.map(m => [m.author,m.text]), [['Grace','Question'],['Grace','Reply']])
  thread.push(X.threadReply(thread,'Lee & Co','First <reply>'))
  thread.push(X.threadReply(thread,'Lee & Co','Second\nline'))
  Object.assign(thread[0], { resolved: true, changed: true })
  assert.equal(X.threadReply(thread,'Lee','Already closed'),undefined)
  s.comments.set('B1', { r: 0, c: 1, text: 'Other', author: 'Ada' })
  const out = await X.readXlsx(new Uint8Array(await (await X.writeXlsx(copy, {pkg:src.pkg})).arrayBuffer()))
  assert.equal(out.wb.sheets[0].threads.get('A1')[0].resolved,true)
  const again = await X.readXlsx(new Uint8Array(await (await X.writeXlsx(copy,{pkg:src.pkg})).arrayBuffer()))
  for (const saved of [out,again]) {
    const messages = saved.wb.sheets[0].threads.get('A1')
    assert.deepEqual(messages.slice(2).map(m => [m.parent,m.author,m.text]),[['a','Lee & Co','First <reply>'],['a','Lee & Co','Second\nline']])
    assert.equal(saved.pkg.xml('xl/persons/person.xml').children.length,2)
    assert.equal(new Set(messages.map(m => m.id)).size,4)
  }
  assert.equal(src.pkg.xml('xl/persons/person.xml').children.length,1)
  assert.equal(src.wb.sheets[0].threads.get('A1')[0].resolved,false)
  assert.equal(out.wb.sheets[0].comments.get('B1').author,'Ada')
  assert.match(out.pkg.text(notes), /<b\/>/)
  assert.match(out.pkg.text(part), /<mention startIndex="0"/)
})

test('comments: notes round-trip with authors and sheet relationship', async () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.cells.set('B2', { v: 'Needs review', t: 's' })
  s.comments.set('B2', { r: 1, c: 1, text: 'Please verify this value.', author: 'Ada' })
  const blob = await X.writeXlsx(wb)
  const res = await X.readXlsx(new Uint8Array(await blob.arrayBuffer()))
  const comment = res.wb.sheets[0].comments.get('B2')
  assert.deepEqual(comment, { r: 1, c: 1, text: 'Please verify this value.', author: 'Ada' })
  const names = [...res.pkg['parts'].keys()].filter((name) => /comments\d+\.xml$/.test(name))
  assert.equal(names.length, 1)
  assert.ok(res.pkg.related(res.sheetParts[0], 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments').length)
  res.wb.sheets[0].comments.delete('B2')
  const saved = await X.writeXlsx(res.wb, { pkg: res.pkg, sheetParts: res.sheetParts })
  const cleared = await X.readXlsx(new Uint8Array(await saved.arrayBuffer()))
  assert.equal(cleared.wb.sheets[0].comments.size, 0)
})

test('print setup: margins, page setup and print options round-trip', async () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.print = {
    margins: { left: 0.4, right: 0.5, top: 0.6, bottom: 0.7, header: 0.2, footer: 0.3 },
    orientation: 'landscape', paperSize: 9, scale: 85, gridLines: true, headings: true,
    horizontalCentered: true, verticalCentered: false,
  }
  wb.names.push({ name: '_xlnm.Print_Area', ref: 'Sheet1!$A$1:$D$20', scope: 0 })
  const blob = await X.writeXlsx(wb)
  const res = await X.readXlsx(new Uint8Array(await blob.arrayBuffer()))
  assert.deepEqual(res.wb.sheets[0].print, s.print)
  assert.equal(res.wb.names.find((n) => n.name === '_xlnm.Print_Area').ref, 'Sheet1!$A$1:$D$20')
  const xml = res.pkg.text('xl/worksheets/sheet1.xml')
  assert.ok(xml.includes('<printOptions horizontalCentered="1" headings="1" gridLines="1"/>'))
  assert.ok(xml.includes('<pageSetup orientation="landscape" paperSize="9" scale="85"/>'))
})

test('charts: change source references and caches without replacing series formatting', async () => {
  const wb = X.newWorkbook(), s = wb.sheets[0]
  for (const [key,v] of Object.entries({A1:'Month',B1:'Cost',A2:'Jan',B2:1,A3:'Feb',B3:20,A4:'Mar',B4:35})) s.cells.set(key,{v,t:typeof v==='number'?'n':'s'})
  s.charts.push(X.createChart(s,{r1:0,c1:0,r2:1,c2:1},'line','Costs'))
  const bytes = async (w,opts) => new Uint8Array(await (await X.writeXlsx(w,opts)).arrayBuffer())
  const pkg = await Package.open(await bytes(wb)), part = 'xl/charts/chart1.xml'
  pkg.setPart(part,pkg.text(part).replace('</c:tx><c:cat>', '</c:tx><c:spPr><a:solidFill><a:srgbClr val="AABBCC"/></a:solidFill></c:spPr><c:cat>'))
  const src = await X.readXlsx(new Uint8Array(await (await pkg.save()).arrayBuffer()))
  const copy = X.cloneWorkbook(src.wb), sheet = copy.sheets[0], chart = sheet.charts[0]
  for (const range of ['A1:C4','A1:B1048577','A1','A1:XFE2']) assert.throws(() => X.chartRange(sheet,chart,range),RangeError)
  sheet.charts[0] = X.chartRange(sheet,chart,'$A$1:$B$4')
  const out = await X.readXlsx(await bytes(copy,src))
  const series = out.wb.sheets[0].charts[0].series[0]
  assert.equal(series.values,"'Sheet1'!$B$2:$B$4")
  assert.equal(series.color,'#AABBCC')
  assert.match(out.pkg.text(part),/<c:v>35<\/c:v>/)
  assert.doesNotMatch(src.pkg.text(part),/<c:v>35<\/c:v>/)
})

test('charts: append without duplication, preserve source, rename references and edit titles', async () => {
  const wb = X.newWorkbook(), s = wb.sheets[0]
  s.name = "O'Brien & Co"
  for (const [key, v] of Object.entries({ A1:'Month', B1:'Net', C1:'Gross', A2:'Mar', B2:-3, C2:5, A3:'Apr', C3:8 })) {
    s.cells.set(key, { v, t: typeof v === 'number' ? 'n' : 's' })
  }
  const range = { r1:0, c1:0, r2:2, c2:2 }
  s.charts.push(X.createChart(s, range, 'bar', 'Profit & loss'))
  const round = async (wb, pkg) => X.readXlsx(new Uint8Array(await (await X.writeXlsx(wb, { pkg })).arrayBuffer()))
  const first = await round(wb)
  const original = first.pkg.text('xl/charts/chart1.xml')
  assert.match(original, /<c:pt idx="0"><c:v>-3<\/c:v>/)
  const copy = X.cloneWorkbook(first.wb), sheet = copy.sheets[0]
  assert.equal(sheet.charts[0].series[1].values, "'O''Brien & Co'!$C$2:$C$3")
  sheet.charts.push(X.createChart(sheet, range, 'line', 'Line'))
  const appended = await round(copy, first.pkg)
  assert.equal(appended.pkg.text('xl/charts/chart1.xml'), original)
  assert.deepEqual(appended.wb.sheets[0].charts.map(c => c.type), ['bar','line'])
  X.renameWorksheet(copy, 0, 'Results')
  Object.assign(sheet.charts[0], { title: 'New <title>', titleEdited: true })
  const edited = await round(copy, first.pkg)
  const charts = edited.wb.sheets[0].charts
  assert.equal(charts[0].title, 'New <title>')
  assert.equal(charts.length, 2)
  for (const chart of charts) assert.equal(chart.series[0].nameRef, "'Results'!$B$1")
  assert.equal(first.pkg.text('xl/charts/chart1.xml'), original)
  assert.ok(!first.pkg.has('xl/charts/chart2.xml'))
})

test('charts: reads embedded bar chart anchor and series references', async () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.cells.set('A1', { v: 'Jan', t: 's' }); s.cells.set('A2', { v: 'Feb', t: 's' })
  s.cells.set('B1', { v: 10, t: 'n' }); s.cells.set('B2', { v: 20, t: 'n' })
  const base = await X.writeXlsx(wb)
  const pkg = await Package.open(new Uint8Array(await base.arrayBuffer()))
  const sheetPart = 'xl/worksheets/sheet1.xml'
  const drawingPart = 'xl/drawings/drawing1.xml'
  const chartPart = 'xl/charts/chart1.xml'
  const chartXml = `<?xml version="1.0" encoding="UTF-8"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="${NS.a}"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:ser><c:tx><c:v>Revenue</c:v></c:tx><c:cat><c:strRef><c:f>Sheet1!$A$1:$A$2</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$B$1:$B$2</c:f></c:numRef></c:val><c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`
  const drawingXml = `<?xml version="1.0" encoding="UTF-8"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${NS.a}" xmlns:r="${NS.rel}"><xdr:twoCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:row>2</xdr:row></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:row>16</xdr:row></xdr:to><xdr:graphicFrame><xdr:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId1"/></a:graphicData></xdr:graphic></xdr:graphicFrame></xdr:twoCellAnchor></xdr:wsDr>`
  const drawingRel = pkg.addRel(drawingPart, NS.rel + '/chart', '../charts/chart1.xml')
  pkg.addPart(chartPart, chartXml, 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml')
  pkg.addPart(drawingPart, drawingXml.replace('r:id="rId1"', `r:id="${drawingRel}"`), 'application/vnd.openxmlformats-officedocument.drawing+xml')
  const sheetRel = pkg.addRel(sheetPart, NS.rel + '/drawing', '../drawings/drawing1.xml')
  pkg.setPart(sheetPart, pkg.text(sheetPart).replace('</worksheet>', `<drawing r:id="${sheetRel}"/></worksheet>`))
  const res = await X.readXlsx(new Uint8Array(await pkg.save('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet').then((b) => b.arrayBuffer())))
  assert.equal(res.wb.sheets[0].charts.length, 1)
  const chart = res.wb.sheets[0].charts[0]
  assert.equal(chart.type, 'bar')
  assert.equal(chart.title, 'Sales')
  assert.deepEqual(chart.anchor, { r: 2, c: 2, r2: 16, c2: 8 })
  assert.equal(chart.series[0].name, 'Revenue')
  assert.equal(chart.series[0].values, 'Sheet1!$B$1:$B$2')

  const saved = await X.writeXlsx(res.wb, { pkg: res.pkg, sheetParts: res.sheetParts })
  const reopened = await X.readXlsx(new Uint8Array(await saved.arrayBuffer()))
  assert.equal(reopened.wb.sheets[0].charts.length, 1)
  assert.deepEqual(reopened.wb.sheets[0].charts[0].anchor, chart.anchor)
  assert.equal(reopened.pkg.has('xl/charts/chart1.xml'), true)
})

test('hyperlinks: external relationships and internal locations round-trip', async () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.cells.set('A1', { v: 'VibeOffice', t: 's' })
  s.cells.set('B1', { v: 'Jump', t: 's' })
  const base = await X.writeXlsx(wb)
  const pkg = await Package.open(new Uint8Array(await base.arrayBuffer()))
  const part = 'xl/worksheets/sheet1.xml'
  const rid = pkg.addRel(part, NS.rel + '/hyperlink', 'https://vibeoffice.work', 'External')
  const xml = pkg.text(part).replace('</worksheet>', `<hyperlinks><hyperlink ref="A1" r:id="${rid}" display="VibeOffice" tooltip="Open site"/><hyperlink ref="B1" location="Sheet1!A1" display="Jump"/></hyperlinks></worksheet>`)
  pkg.setPart(part, xml)
  const opened = await X.readXlsx(new Uint8Array(await pkg.save().then((b) => b.arrayBuffer())))
  assert.equal(opened.wb.sheets[0].links.length, 2)
  assert.deepEqual(opened.wb.sheets[0].links[0].ref, { r1: 0, c1: 0, r2: 0, c2: 0 })
  assert.equal(opened.wb.sheets[0].links[0].target, 'https://vibeoffice.work')
  assert.equal(opened.wb.sheets[0].links[0].tooltip, 'Open site')
  assert.equal(opened.wb.sheets[0].links[1].location, 'Sheet1!A1')
  const saved = await X.writeXlsx(opened.wb, { pkg: opened.pkg, sheetParts: opened.sheetParts })
  const reopened = await X.readXlsx(new Uint8Array(await saved.arrayBuffer()))
  assert.equal(reopened.wb.sheets[0].links.length, 2)
  assert.equal(reopened.wb.sheets[0].links[0].target, 'https://vibeoffice.work')
  assert.equal(reopened.wb.sheets[0].links[1].location, 'Sheet1!A1')
  const fresh = await X.readXlsx(await (await X.writeXlsx(reopened.wb)).arrayBuffer())
  assert.equal(fresh.wb.sheets[0].links[0].target, 'https://vibeoffice.work')
  assert.equal(fresh.pkg.relsOf('').filter(r => r.type === NS.rel + '/officeDocument').length, 1)
})

test('pivot and slicer metadata: preserve view XML and follow local cache sheet renames', async () => {
  const pkg = await Package.open(new Uint8Array(await (await X.writeXlsx(X.newWorkbook())).arrayBuffer()))
  const sheet = 'xl/worksheets/sheet1.xml', pivot = 'xl/pivotTables/pivotTable1.xml', cache = 'xl/pivotCache/pivotCacheDefinition1.xml', slicer = 'xl/slicers/slicer1.xml'
  pkg.addRel(sheet,NS.rel+'/pivotTable','../pivotTables/pivotTable1.xml')
  pkg.addRel(pivot,NS.rel+'/pivotCacheDefinition','../pivotCache/pivotCacheDefinition1.xml')
  pkg.addRel(sheet,'http://schemas.microsoft.com/office/2007/relationships/slicer','../slicers/slicer1.xml')
  pkg.addPart(pivot,`<pivotTableDefinition xmlns="${NS.s}" name="Revenue"><location ref="G5:I12"/><rowFields count="1"><field x="0"/></rowFields><dataFields count="1"><dataField fld="1" subtotal="sum"/></dataFields></pivotTableDefinition>`)
  pkg.addPart(cache,`<pivotCacheDefinition xmlns="${NS.s}"><cacheSource type="worksheet"><worksheetSource sheet="Sheet1" ref="A1:B9"/></cacheSource><cacheFields count="2"><cacheField name="Month"/><cacheField name="Amount"/></cacheFields></pivotCacheDefinition>`)
  pkg.addPart(slicer,'<slicers xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><slicer caption="Month" cache="Monthly"/></slicers>')
  const src = await X.readXlsx(new Uint8Array(await (await pkg.save()).arrayBuffer()))
  const copy = X.cloneWorkbook(src.wb)
  X.renameWorksheet(copy,0,'New & Old')
  const out = await X.readXlsx(new Uint8Array(await (await X.writeXlsx(copy,src)).arrayBuffer()))
  const [report,view] = out.wb.sheets[0].reports
  assert.deepEqual(report.fields,['Month','Amount'])
  assert.equal(report.location,'G5:I12')
  assert.equal(report.sourceSheet,'New & Old')
  assert.equal(src.wb.sheets[0].reports[0].sourceSheet,'Sheet1')
  assert.equal(view.source,'Monthly')
  for (const part of [pivot,slicer]) assert.equal(out.pkg.text(part),src.pkg.text(part))
  const data = out.wb.sheets[0]
  for (const [key,v] of Object.entries({A1:'Month',B1:'Amount',A2:'May',B2:4,A3:'June',B3:6,A4:'may',B4:-1})) data.cells.set(key,{v})
  const second = X.newSheet('Summary')
  second.reports = [{...report,name:'Second'}]; out.wb.sheets.push(second)
  assert.equal(X.changePivotSource(out.wb,report,'A2:B4'),false)
  assert.equal(X.changePivotSource(out.wb,report,'A1:B4'),true)
  assert.equal(second.reports[0].source,'A1:B4')
  assert.deepEqual(X.pivotSummary(out.wb,report),[{label:'May',value:3},{label:'June',value:6}])
  const saved = await X.readXlsx(new Uint8Array(await (await X.writeXlsx(out.wb,out)).arrayBuffer()))
  assert.equal(saved.wb.sheets[0].reports[0].source,'A1:B4')
  assert.equal(saved.wb.sheets[0].reports[0].refreshOnLoad,true)
  assert.equal(out.pkg.xml(cache).getAttribute('refreshOnLoad'),null)
  assert.equal(saved.pkg.text(pivot),src.pkg.text(pivot))
  assert.equal(X.changePivotSource(out.wb,report,'A1:B4','average'),true)
  assert.equal(second.reports[0].summary.operation,'sum')
  assert.equal(X.pivotSummary(out.wb,report)[0].value,1.5)
  Object.assign(view,{name:'Month & year',captionEdited:true})
  const changed = await X.readXlsx(new Uint8Array(await (await X.writeXlsx(out.wb,out)).arrayBuffer()))
  assert.equal(changed.wb.sheets[0].reports[0].summary.operation,'average')
  assert.equal(changed.wb.sheets[0].reports[1].name,'Month & year')
  assert.equal(changed.wb.sheets[0].reports[1].source,'Monthly')
  assert.equal(out.pkg.text(pivot),src.pkg.text(pivot))
  const fresh = X.cloneWorkbook(saved.wb), first = fresh.sheets[0].reports[0]
  const cacheXml = saved.pkg.text(cache).replace(/<cacheField name="(Month|Amount)"\s*\/>/g,'<cacheField name="$1"><sharedItems/></cacheField>')
  saved.pkg.setPart(cache,cacheXml)
  const input = await X.readXlsx(new Uint8Array(await (await saved.pkg.save()).arrayBuffer()))
  const view1 = input.wb.sheets[0].reports[0]
  const amount = input.wb.sheets[0].cells.get('B2')
  amount.f = '2+2'
  assert.equal(X.changePivotSource(input.wb,view1,'A1:B4','sum',true),false)
  delete amount.f
  assert.equal(X.changePivotSource(input.wb,view1,'A1:B5','sum',true),false)
  assert.equal(X.changePivotSource(fresh,first,'A1:B4','sum',true),false)
  assert.ok(X.changePivotSource(input.wb,view1,'A1:B4','sum',true))
  const round = async src => X.readXlsx(new Uint8Array(await (await X.writeXlsx(src.wb,src)).arrayBuffer()))
  const cached = await round(input), again = cached.wb.sheets[0].reports[0]
  assert.deepEqual(again.cacheLabels,['May','June','may'])
  assert.equal((await round(input)).pkg.text(cache),cached.pkg.text(cache))
  const numeric = cached.pkg.xml(cache).getElementsByTagNameNS(NS.s,'sharedItems')[1]
  assert.deepEqual(['minValue','maxValue','containsInteger'].map(k=>numeric.getAttribute(k)),['-1','6','1'])
  cached.wb.sheets[0].cells.get('A2').v = 'New & Old'
  assert.ok(X.changePivotSource(cached.wb,again,'A1:B3','sum',true))
  const updated = await round(cached), targets = updated.pkg.related(cache,NS.rel+'/pivotCacheRecords')
  assert.equal(targets.length,1)
  assert.deepEqual(updated.pkg.xml(targets[0]).children.map(r => r.children.map(c=>Number(c.getAttribute('v')))),[[3,4],[1,6]])
  assert.equal(input.pkg.related(cache,NS.rel+'/pivotCacheRecords').length,0)
  const x14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
  const selection = 'xl/slicerCaches/slicerCache1.xml', book = cached.pkg
  book.addRel('xl/workbook.xml','http://schemas.microsoft.com/office/2007/relationships/slicerCache','slicerCaches/slicerCache1.xml')
  book.addPart(selection,`<slicerCacheDefinition xmlns="${x14}" name="Monthly" sourceName="Month"><pivotTables><pivotTable tabId="1" name="Revenue"/></pivotTables><data><tabular pivotCacheId="42"><items count="3"><i x="2" s="1"/><i x="0" s="1"/><i x="1" s="1"/></items></tabular></data></slicerCacheDefinition>`)
  book.setPart(cache,book.text(cache).replace('</pivotCacheDefinition>',`<extLst><ext uri="test"><x14:pivotCacheDefinition xmlns:x14="${x14}" pivotCacheId="42"/></ext></extLst></pivotCacheDefinition>`))
  book.setPart(pivot,book.text(pivot).replace('<rowFields','<pivotFields count="2"><pivotField axis="axisRow"><items count="3"><item x="0"/><item x="1"/><item x="2"/></items></pivotField><pivotField/></pivotFields><rowFields'))
  const original = await X.readXlsx(new Uint8Array(await (await book.save()).arrayBuffer()))
  const filtered = X.cloneWorkbook(original.wb), control = filtered.sheets[0].reports[1]
  assert.deepEqual(control.selection.selected,[2,0,1])
  assert.equal(X.selectSlicer(filtered,control,[]),false)
  assert.ok(X.selectSlicer(filtered,control,[1]))
  assert.deepEqual(original.wb.sheets[0].reports[1].selection.selected,[2,0,1])
  const reopened = await round({...original,wb:filtered})
  assert.deepEqual(reopened.wb.sheets[0].reports[1].selection.selected,[1])
  assert.deepEqual(reopened.pkg.xml(pivot).getElementsByTagNameNS(NS.s,'item').map(i=>i.getAttribute('h')),['1','0','1'])
  assert.equal(reopened.pkg.text(slicer),original.pkg.text(slicer))
})

test('interactive filters intersect columns, preserve manual hiding and restore snapshots', async () => {
  const wb = X.newWorkbook(), s = wb.sheets[0]
  const ref = { r1: 0, c1: 1, r2: 6, c2: 2 }
  for (const [i, v] of ['Name', 'Ada', 'Bob', '', 'ADA', 'A*', 'Ada'].entries()) {
    s.cells.set(`B${i+1}`, { v, t: 's' })
    s.cells.set(`C${i+1}`, { v: i * 10, t: 'n' })
  }
  s.hiddenRows.add(4)
  X.setFilterColumn(s, ref, 0, { col: 0, values: ['ada'], blank: true })
  const before = X.cloneWorkbook(wb)
  X.setFilterColumn(s, ref, 1, { col: 1, custom: { and: true, list: [{ op: 'greaterThan', val: '10' }, { op: 'lessThanOrEqual', val: '40' }] } })
  assert.deepEqual(s.filteredRows, new Set([1,2,5,6]))
  const reopened = (await X.readXlsx(new Uint8Array(await (await X.writeXlsx(wb)).arrayBuffer()))).wb.sheets[0]
  assert.match(reopened.sheetPrRaw, /filterMode="1"/)
  assert.deepEqual(reopened.filteredRows, s.filteredRows)
  X.applyFilter(reopened)
  assert.deepEqual(reopened.hiddenRows, new Set([4]))
  assert.doesNotMatch(reopened.sheetPrRaw, /filterMode/)
  assert.deepEqual(before.sheets[0].filteredRows, new Set([2,5]))
  X.setFilterColumn(s, ref, 1)
  X.setFilterColumn(s, ref, 0, { col: 0, custom: { and: false, list: [{ val: 'a?a' }, { val: 'A~*' }] } })
  assert.deepEqual(s.filteredRows, new Set([2,3]))
})

test('auto filter: value, blank and custom criteria round-trip', async () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.cells.set('A1', { v: 'Name', t: 's' }); s.cells.set('B1', { v: 'Score', t: 's' })
  s.cells.set('A2', { v: 'Ada', t: 's' }); s.cells.set('B2', { v: 10, t: 'n' })
  s.autoFilter = {
    ref: { r1: 0, c1: 0, r2: 10, c2: 1 },
    cols: [
      { col: 0, values: ['Ada', 'Grace'], blank: true },
      { col: 1, custom: { and: true, list: [{ op: 'greaterThan', val: '5' }, { op: 'lessThanOrEqual', val: '100' }] } },
    ],
  }
  const first = await X.readXlsx(new Uint8Array(await (await X.writeXlsx(wb)).arrayBuffer()))
  assert.deepEqual(first.wb.sheets[0].autoFilter?.ref, { r1: 0, c1: 0, r2: 10, c2: 1 })
  assert.deepEqual(first.wb.sheets[0].autoFilter?.cols[0].values, ['Ada', 'Grace'])
  assert.equal(first.wb.sheets[0].autoFilter?.cols[0].blank, true)
  assert.deepEqual(first.wb.sheets[0].autoFilter?.cols[1].custom?.list, [{ op: 'greaterThan', val: '5' }, { op: 'lessThanOrEqual', val: '100' }])
  const saved = await X.writeXlsx(first.wb, { pkg: first.pkg, sheetParts: first.sheetParts })
  const reopened = await X.readXlsx(new Uint8Array(await saved.arrayBuffer()))
  assert.equal(reopened.wb.sheets[0].autoFilter?.cols.length, 2)
  assert.equal(reopened.wb.sheets[0].autoFilter?.cols[1].custom?.and, true)
})

test('tables: preserves worksheet tableParts and table relationships', async () => {
  const wb = X.newWorkbook()
  wb.sheets[0].cells.set('A1', { v: 'Name', t: 's' })
  const base = await X.writeXlsx(wb)
  const pkg = await Package.open(new Uint8Array(await base.arrayBuffer()))
  const sheetPart = 'xl/worksheets/sheet1.xml'
  const tablePart = 'xl/tables/table1.xml'
  pkg.addPart(tablePart, `<?xml version="1.0" encoding="UTF-8"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="People" displayName="People" ref="A1:A2"><autoFilter ref="A1:A2"/><tableColumns count="1"><tableColumn id="1" name="Name"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml')
  const rid = pkg.addRel(sheetPart, NS.rel + '/table', '../tables/table1.xml')
  pkg.setPart(sheetPart, pkg.text(sheetPart).replace('</worksheet>', `<tableParts count="1"><tablePart r:id="${rid}"/></tableParts></worksheet>`))
  const opened = await X.readXlsx(new Uint8Array(await pkg.save().then((b) => b.arrayBuffer())))
  assert.match(opened.wb.sheets[0].tablePartsRaw, /tablePart/)
  const saved = await X.writeXlsx(opened.wb, { pkg: opened.pkg, sheetParts: opened.sheetParts })
  const reopened = await X.readXlsx(new Uint8Array(await saved.arrayBuffer()))
  assert.match(reopened.wb.sheets[0].tablePartsRaw, /tablePart/)
  assert.equal(reopened.pkg.has(tablePart), true)
  assert.equal(reopened.pkg.relsOf(sheetPart).some((r) => r.type === NS.rel + '/table'), true)
})

test('sheet protection: preserves protection settings through save', async () => {
  const wb = X.newWorkbook()
  wb.sheets[0].cells.set('A1', { v: 'Locked', t: 's' })
  const base = await X.writeXlsx(wb)
  const pkg = await Package.open(new Uint8Array(await base.arrayBuffer()))
  const part = 'xl/worksheets/sheet1.xml'
  pkg.setPart(part, pkg.text(part).replace('</worksheet>', '<sheetProtection sheet="1" objects="1" scenarios="1" selectLockedCells="1" password="DAA7"/></worksheet>'))
  const opened = await X.readXlsx(new Uint8Array(await pkg.save().then((b) => b.arrayBuffer())))
  assert.match(opened.wb.sheets[0].sheetProtectionRaw, /password="DAA7"/)
  const saved = await X.writeXlsx(opened.wb, { pkg: opened.pkg, sheetParts: opened.sheetParts })
  const reopened = await X.readXlsx(new Uint8Array(await saved.arrayBuffer()))
  assert.match(reopened.wb.sheets[0].sheetProtectionRaw, /selectLockedCells="1"/)
  assert.match(reopened.wb.sheets[0].sheetProtectionRaw, /password="DAA7"/)
})

test('header and footer: preserves worksheet headerFooter XML', async () => {
  const wb = X.newWorkbook()
  const base = await X.writeXlsx(wb)
  const pkg = await Package.open(new Uint8Array(await base.arrayBuffer()))
  const part = 'xl/worksheets/sheet1.xml'
  pkg.setPart(part, pkg.text(part).replace('</worksheet>', '<headerFooter differentFirst="1"><oddHeader>&amp;CQuarterly Report</oddHeader><oddFooter>&amp;LConfidential&amp;R&amp;P of &amp;N</oddFooter></headerFooter></worksheet>'))
  const opened = await X.readXlsx(new Uint8Array(await pkg.save().then((b) => b.arrayBuffer())))
  assert.match(opened.wb.sheets[0].headerFooterRaw, /Quarterly Report/)
  const saved = await X.writeXlsx(opened.wb, { pkg: opened.pkg, sheetParts: opened.sheetParts })
  const reopened = await X.readXlsx(new Uint8Array(await saved.arrayBuffer()))
  assert.match(reopened.wb.sheets[0].headerFooterRaw, /differentFirst="1"/)
  assert.match(reopened.wb.sheets[0].headerFooterRaw, /Confidential/)
})

test('hidden rows and columns: preserve visibility and zero layout size', async () => {
  const wb = X.newWorkbook()
  const s = wb.sheets[0]
  s.cells.set('A1', { v: 'Visible', t: 's' }); s.cells.set('B2', { v: 'Hidden', t: 's' })
  s.colWidths.set(1, 90); s.hiddenCols.add(1); s.rowHeights.set(1, 24); s.hiddenRows.add(1)
  s.hiddenRows.add(2); s.rowHeights.set(8, 21.75); s.hiddenCols.add(2)
  const first = await X.readXlsx(new Uint8Array(await (await X.writeXlsx(wb)).arrayBuffer()))
  assert.equal(first.wb.sheets[0].hiddenCols.has(1), true)
  assert.equal(first.wb.sheets[0].hiddenRows.has(1), true)
  const saved = await X.writeXlsx(first.wb, { pkg: first.pkg, sheetParts: first.sheetParts })
  const reopened = await X.readXlsx(new Uint8Array(await saved.arrayBuffer()))
  assert.equal(reopened.wb.sheets[0].hiddenCols.has(1), true)
  assert.equal(reopened.wb.sheets[0].hiddenRows.has(1), true)
  const sheet = reopened.wb.sheets[0]
  assert.ok(sheet.hiddenRows.has(2))
  assert.equal(sheet.rowHeights.get(8), 21.75)
  const layout = X.computeLayout(sheet, 5, 5)
  assert.deepEqual(X.pointToCell(layout, layout.xs[1], layout.ys[1]), { r: 3, c: 3 })
  assert.equal(X.visibleStep(layout.ys, 3, -1), 0)
  assert.equal(X.visibleStep(layout.xs, 0, 1), 3)
  assert.equal(X.pointToCell(layout, layout.xs[5], layout.ys[1]), null)
})

test('worksheet: views, split panes, filters, page breaks and extensions retain schema order', async () => {
  const part = 'xl/worksheets/sheet1.xml'
  const pkg = await Package.open(new Uint8Array(await (await X.writeXlsx(X.newWorkbook())).arrayBuffer()))
  pkg.setPart(part, `<worksheet xmlns="${NS.s}" xmlns:s="${NS.s}">
    <s:sheetPr><s:tabColor rgb="FF112233"/></s:sheetPr>
    <sheetViews><sheetView workbookViewId="0" zoomScale="135" showGridLines="false" showRowColHeaders="0"><pane ySplit="2" state="frozen" topLeftCell="A12"/><selection pane="bottomLeft" activeCell="D14" sqref="D14"/></sheetView></sheetViews>
    <sheetFormatPr defaultRowHeight="16.5" defaultColWidth="12"/><sheetData/><sheetProtection sheet="1"/>
    <autoFilter ref="A1:B9"><filterColumn colId="1" showButton="0"><top10 val="3"/></filterColumn><sortState ref="A2:B9"><sortCondition ref="B2:B9"/></sortState></autoFilter>
    <rowBreaks count="1" manualBreakCount="1"><brk id="19" max="16383" man="1"/></rowBreaks>
    <colBreaks count="1" manualBreakCount="1"><brk id="4" max="1048575" man="1"/></colBreaks>
    <extLst><ext uri="other"><other xmlns="urn:test"/></ext></extLst></worksheet>`)
  const opened = await X.readXlsx(await (await pkg.save()).arrayBuffer())
  const wb = X.cloneWorkbook(opened.wb), s = wb.sheets[0]
  assert.equal(s.zoom, 135); assert.equal(s.showGrid, false); assert.equal(s.showHeaders, false)
  assert.equal(s.autoFilter.cols[0].hiddenButton, true)
  assert.equal(s.autoFilter.unsupported, true)
  X.setFilterColumn(s, s.autoFilter.ref, 1)
  assert.equal(s.autoFilter.cols.length, 1)
  assert.deepEqual(X.pointToCell(X.computeLayout(s), 0, 0), { r: 0, c: 0 })
  s.zoom = 120; s.showGrid = true
  s.merges.push({ r1: 11, c1: 2, r2: 12, c2: 4 })
  s.links.push({ ref: { r1: 11, c1: 2, r2: 11, c2: 2 }, location: 'Sheet1!D14' })
  for (const x14 of [false, true]) s.dv.push({ type: 'whole', f1: '1', f2: '3', ranges: [s.links[0].ref], x14 })
  const saved = await X.readXlsx(await (await X.writeXlsx(wb, opened)).arrayBuffer())
  const root = saved.pkg.xml(part), xml = saved.pkg.text(part)
  assert.deepEqual(root.children.map(c => c.localName), ['sheetPr','dimension','sheetViews','sheetFormatPr','sheetData','sheetProtection','autoFilter','mergeCells','dataValidations','hyperlinks','pageMargins','rowBreaks','colBreaks','extLst'])
  assert.equal(root.children[0].namespaceURI, NS.s)
  for (const token of ['FF112233', 'C12:E13', 'topLeftCell="A12"', 'activeCell="D14"', 'top10', 'sortCondition', 'id="19"', 'id="4"', 'urn:test']) assert.ok(xml.includes(token), token)
  assert.equal(saved.wb.sheets[0].dv.length, 2)
  assert.equal(saved.wb.sheets[0].zoom, 120); assert.equal(saved.wb.sheets[0].showGrid, true)
  assert.equal(saved.wb.sheets[0].defaultRowHeight, 16.5)
  s.frozen = { rows: 0, cols: 2 }
  const changed = await X.readXlsx(await (await X.writeXlsx(wb, saved)).arrayBuffer())
  assert.deepEqual(changed.wb.sheets[0].frozen, s.frozen)
  assert.match(changed.pkg.text(part), /<pane [^>]*activePane="topRight"[^>]*\/><selection/)
})

test('real workbooks: merge extents and rich text line endings survive XLSX save', async () => {
  for (const [name, count, ref] of [['Excel.Test', 37, 'A1:Y13'], ['merge-cases', 4, 'B2:D20']]) {
    const src = await X.readXlsx(readFileSync(new URL(`../from-issues/22/${name}.xlsx`, import.meta.url)))
    const out = await X.readXlsx(await (await X.writeXlsx(src.wb, src)).arrayBuffer())
    assert.equal(out.wb.sheets[0].merges.length, count)
    assert.deepEqual(out.pkg.bytes('xl/styles.xml'), src.pkg.bytes('xl/styles.xml'))
    const style = X.styleIndex(src.wb, { font: { bold: true }, fill: '#ffeedd', numFmt: '0.0000' })
    src.wb.sheets[0].cells.set('AB42', { v: 22, s: style })
    const edited = await X.readXlsx(await (await X.writeXlsx(src.wb, src)).arrayBuffer())
    assert.deepEqual(edited.wb.styles.slice(0, style), out.wb.styles)
    assert.equal(edited.wb.styles[edited.wb.sheets[0].cells.get('AB42').s].numFmt, '0.0000')
    assert.equal(out.pkg.xml(out.sheetParts[0]).children.find(c => c.localName === 'dimension').getAttribute('ref'), ref)
    if (name === 'Excel.Test') assert.equal(out.wb.sheets[0].cells.get('N11').v, 'Urel=0.067%\nk=2')
  }
})

/* ---------- VWord DOCX round trip ---------- */
test('docx round trip: text, bold, table', async () => {
  const doc = W.newDoc()
  doc.blocks = [
    { kind: 'p', id: 'p1', runs: [{ text: 'Hello ' }, { text: 'Bold', rPr: { bold: true, size: 16, color: '#ff0000' } }], pPr: { align: 'center' } },
    { kind: 'tbl', id: 't1', widths: [100, 100], rows: [[{ paras: [{ kind: 'p', id: 'c1', runs: [{ text: 'a' }] }] }, { paras: [{ kind: 'p', id: 'c2', runs: [{ text: 'b' }] }] }]] },
  ]
  const blob = await W.writeDocx(doc)
  const res = await W.readDocx(new Uint8Array(await blob.arrayBuffer()))
  const p = res.doc.blocks[0]
  assert.equal(p.runs.map((r) => r.text).join(''), 'Hello Bold')
  assert.equal(p.runs[1].rPr.bold, true)
  assert.equal(p.runs[1].rPr.size, 16)
  assert.equal(p.pPr.align, 'center')
  const tbl = res.doc.blocks[1]
  assert.equal(tbl.kind, 'tbl')
  assert.equal(tbl.rows[0].length, 2)
})

test('docx: default header/footer relationships survive edits, undo and body regeneration', async () => {
  const doc = W.newDoc()
  doc.section.header = 'Heading & first\nSecond'
  doc.section.footer = 'Footer'
  const round = async (d, opts) => W.readDocx(new Uint8Array(await (await W.writeDocx(d,opts)).arrayBuffer()))
  const src = await round(doc)
  const copy = W.cloneDoc(src.doc)
  assert.equal(copy.section.header, doc.section.header)
  copy.section.header = 'Updated'
  copy.blocks[0].runs.push({ text: 'Body changed' })
  const out = await round(copy,src)
  assert.equal(out.doc.section.header,'Updated')
  assert.equal(out.doc.section.footer,'Footer')
  assert.equal(out.pkg.xml(out.part).getElementsByTagNameNS(NS.w,'headerReference').length,1)
  assert.equal(out.pkg.text('word/footer1.xml'),src.pkg.text('word/footer1.xml'))
  assert.equal((await round(src.doc,src)).doc.section.header,doc.section.header)
})

test('docx: refresh simple fields by page, retaining formatting, locks and unsupported switches', async () => {
  const doc = W.newDoc(), second = W.emptyPara({pageBreakBefore:true})
  doc.blocks.push(second)
  const field = (code,lock='') => ({raw:`<w:fldSimple w:instr=" ${code} " ${lock}><w:r><w:rPr><w:b/></w:rPr><w:t>old</w:t></w:r></w:fldSimple>`})
  doc.blocks[0].runs = [field('NUMPAGES'),field('FILENAME')]
  second.runs = [field('PAGE \\* MERGEFORMAT'),field('PAGE','w:fldLock="true"'),field('PAGE \\* Roman'),field('DATE')]
  const round = async (d,opts) => W.readDocx(new Uint8Array(await (await W.writeDocx(d,opts)).arrayBuffer()))
  const src = await round(doc), copy = W.cloneDoc(src.doc), pages = copy.blocks.map(b=>[b])
  assert.equal(W.updateSimpleFields(pages,'A & B.docx'),3)
  assert.equal(W.updateSimpleFields(pages,'A & B.docx'),0)
  const out = await round(copy,src)
  assert.deepEqual(out.doc.blocks.flatMap(b=>b.runs.map(r=>r.display)),['2','A & B.docx','2','old','old','old'])
  assert.equal(out.pkg.xml(out.part).getElementsByTagNameNS(NS.w,'b').length,6)
  assert.equal(src.doc.blocks[0].runs[0].display,'old')
})

test('docx: split complex instructions update once, preserving locked results and formatting', async () => {
  const doc = W.newDoc(), round = async (d,opts) => W.readDocx(new Uint8Array(await (await W.writeDocx(d,opts)).arrayBuffer()))
  const field = lock => ({raw:`<w:r><w:fldChar w:fldCharType="begin" w:fldLock="${lock}"/></w:r><w:r><w:instrText> FILE</w:instrText></w:r><w:r><w:instrText>NAME </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>old</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`})
  doc.blocks[0].runs = [field(0),field(1)]
  const src = await round(doc)
  assert.equal(W.updateSimpleFields([src.doc.blocks],'A & B.docx'),1)
  const out = await round(src.doc,src)
  assert.equal(W.docText(out.doc),'A & B.docxold')
  assert.equal(out.pkg.xml(out.part).getElementsByTagNameNS(NS.w,'b').length,2)
  assert.equal(out.pkg.xml(out.part).getElementsByTagNameNS(NS.w,'fldChar').length,6)
})

test('docx: keep field codes, anchors and pending edits when resolving text revisions', async () => {
  const doc = W.newDoc(), p = doc.blocks[0]
  p.runs.push({raw:`<w:bookmarkStart w:id="3" w:name="Bookmark"/><w:r><w:instrText> PAGE </w:instrText></w:r><w:bookmarkEnd w:id="3"/>`},
    {raw:`<w:ins w:id="4" w:author="A"><w:r><w:t>New</w:t></w:r></w:ins><w:del w:id="5" w:author="B"><w:r><w:delText>Old</w:delText></w:r></w:del>`})
  const round = async (d,opts) => W.readDocx(new Uint8Array(await (await W.writeDocx(d,opts)).arrayBuffer()))
  const src = await round(doc), copy = W.cloneDoc(src.doc)
  assert.equal(W.docText(copy),'New')
  assert.ok(W.resolveRevision(copy,1,false))
  const out = await round(copy,src)
  assert.equal(W.docText(out.doc),'NewOld')
  assert.deepEqual(W.revisions(out.doc).map(r=>r.change.author),['A'])
  assert.equal(W.revisions(src.doc).length,2)
  assert.equal(out.pkg.xml(out.part).getElementsByTagNameNS(NS.w,'instrText')[0].textContent,' PAGE ')
  assert.match(out.pkg.text(out.part),/bookmarkStart/)
  assert.ok(W.resolveRevision(out.doc,0,false))
  assert.equal(W.docText(out.doc),'Old')
})

test('docx: anchor selected Unicode text across styled runs and resolve editable revisions in bulk', async () => {
  const doc = W.newDoc(), p = doc.blocks[0]
  p.runs = [{text:'A😀',rPr:{bold:true}},{text:'BCD',rPr:{italic:true}}]
  assert.equal(W.commentParagraph(doc,p.id,'Ada','bad',{start:2,end:4}),false)
  assert.ok(W.commentParagraph(doc,p.id,'Ada','good',{start:1,end:5}))
  const other = W.emptyPara(); other.runs = [{text:'old'}]; doc.blocks.push(other)
  W.trackText(doc,other,'new','Ada')
  const out = await W.readDocx(new Uint8Array(await (await W.writeDocx(doc)).arrayBuffer()))
  const runs = out.doc.blocks[0].runs
  assert.deepEqual(runs.slice(2,4).map(r=>r.text),['😀','BC'])
  assert.equal(runs[2].rPr.bold,true); assert.equal(runs[3].rPr.italic,true)
  for (const accept of [true,false]) {
    const copy = W.cloneDoc(out.doc)
    assert.equal(W.resolveTextRevisions(copy,accept),2)
    assert.equal(W.docText(copy),'A😀BCD\n'+(accept?'new':'old'))
  }
})

test('docx: tracked paragraph marks split and join formatted text across save and review',async () => {
  const d = W.newDoc(), p = d.blocks[0]
  p.runs = [{text:'A😀B',rPr:{bold:true}}]
  assert.equal(W.trackBreak(d,p,2,'ins','Ada'),undefined)
  assert.ok(W.trackBreak(d,p,3,'ins','Ada'))
  const round = async doc => W.readDocx(new Uint8Array(await (await W.writeDocx(doc)).arrayBuffer()))
  const src = await round(d)
  assert.equal(W.docText(src.doc),'A😀\nB')
  assert.equal(W.revisions(src.doc)[0].change.kind,'ins')
  assert.ok(W.trackBreak(d,p,3,'del','Ada')); assert.equal(W.revisions(d).length,0)
  const rejected = W.cloneDoc(src.doc)
  assert.equal(W.resolveTextRevisions(rejected,false),1); assert.equal(W.docText(rejected),'A😀B')
  assert.ok(W.resolveRevision(src.doc,0,true))
  assert.ok(W.trackBreak(src.doc,src.doc.blocks[0],3,'del','Ada'))
  const removed = (await round(src.doc)).doc
  assert.equal(W.revisions(removed)[0].change.kind,'del')
  assert.ok(W.resolveRevision(removed,0,true)); assert.equal(W.docText(removed),'A😀B')
  assert.ok(removed.blocks[0].runs.every(r=>r.rPr.bold))
  const typing = W.newDoc(), initial = typing.blocks[0]
  W.trackText(typing,initial,'FirstSecond','Ada')
  assert.ok(W.trackBreak(typing,initial,5,'ins','Ada'))
  assert.equal(new Set(W.revisions(typing).map(r => r.change.localId)).size,3)
  const split = (await round(typing)).doc
  assert.equal(W.docText(split),'First\nSecond')
  assert.equal(W.resolveTextRevisions(split,false),3)
  assert.equal(W.docText(split),'')
})

test('docx: multi-paragraph comment splits only its end runs and rejects reversed anchors',async () => {
  const d = W.newDoc(), first = d.blocks[0], last = W.emptyPara()
  first.runs = [{text:'Start alpha',rPr:{bold:true}}]; last.runs = [{text:'beta end',rPr:{italic:true}}]
  d.blocks.push(W.emptyPara(),last)
  assert.equal(W.commentParagraph(d,last.id,'Ada','bad',{start:0,end:2,endId:first.id}),false)
  assert.ok(W.commentParagraph(d,first.id,'Ada','ok',{start:6,end:4,endId:last.id}))
  const out = await W.readDocx(new Uint8Array(await (await W.writeDocx(d)).arrayBuffer()))
  const [a,,b] = out.doc.blocks
  assert.match(a.runs[1].raw,/commentRangeStart/); assert.match(b.runs[1].raw,/commentRangeEnd/)
  assert.equal(a.runs[2].text,'alpha'); assert.equal(b.runs[0].text,'beta')
  assert.ok(a.runs[2].rPr.bold && b.runs[0].rPr.italic)
})

test('docx: create and append paragraph comments without modifying prior authors or anchors', async () => {
  const doc = W.newDoc(), p = doc.blocks[0]
  p.runs.push({text:'Body',rPr:{bold:true}})
  const round = async (d,opts) => W.readDocx(new Uint8Array(await (await W.writeDocx(d,opts)).arrayBuffer()))
  assert.ok(W.commentParagraph(doc,p.id,'Ada','First'))
  const src = await round(doc), copy = W.cloneDoc(src.doc)
  assert.ok(W.commentParagraph(copy,copy.blocks[0].id,'B & C','Next\n<line>'))
  for (const out of [await round(copy,src),await round(copy,src)]) {
    assert.deepEqual(out.doc.comments.map(c => [c.author,c.text]),[['Ada','First'],['B & C','Next\n<line>']])
    for (const tag of ['commentRangeStart','commentRangeEnd','commentReference']) {
      assert.deepEqual(out.pkg.xml(out.part).getElementsByTagNameNS(NS.w,tag).map(el => el.getAttributeNS(NS.w,'id')).sort(),['0','1'])
    }
    assert.equal(W.docText(out.doc),'Body')
    assert.ok(out.doc.blocks[0].runs.find(r => r.text === 'Body').rPr.bold)
  }
  assert.equal((await round(src.doc,src)).doc.comments.length,1)
})

test('docx: tracked replacements preserve formatting, cancel typed text and round-trip review decisions', async () => {
  const doc = W.newDoc(), p = doc.blocks[0]
  p.runs = [{text:'A😀',rPr:{bold:true}},{text:' name'}]
  assert.ok(W.trackText(doc,p,'A😁 name','Ada & Co'))
  W.trackText(doc,p,'A😁! name','Ada & Co')
  W.trackText(doc,p,'A😁 name','Ada & Co')
  assert.equal(W.docText(doc),'A😁 name')
  const src = await W.readDocx(new Uint8Array(await (await W.writeDocx(doc)).arrayBuffer()))
  assert.deepEqual(W.revisions(src.doc).map(r => [r.change.kind,r.change.text,r.change.author]),[['del','😀','Ada & Co'],['ins','😁','Ada & Co']])
  for (const accept of [true,false]) {
    const copy = W.cloneDoc(src.doc)
    while (W.revisions(copy).length) assert.ok(W.resolveRevision(copy,0,accept))
    assert.equal(W.docText(copy),accept ? 'A😁 name' : 'A😀 name')
    assert.equal(copy.blocks[0].runs[1].rPr.bold,true)
  }
})

test('docx corpus round trip preserves word count', async () => {
  const bytes = readFileSync(new URL('../../tests/quire/lines/linecases.docx', import.meta.url))
  const a = await W.readDocx(bytes)
  const before = W.wordCount(a.doc)
  const blob = await W.writeDocx(a.doc, { pkg: a.pkg, part: a.part })
  const b = await W.readDocx(new Uint8Array(await blob.arrayBuffer()))
  assert.equal(W.wordCount(b.doc), before)
  assert.ok(before > 0)
})

/* ---------- VPptx PPTX round trip ---------- */
test('pptx round trip: shapes, preset, text; new-deck part set', async () => {
  const pres = P.newPresentation()
  pres.slides[0].shapes.push(
    { id: 's1', kind: 'sp', x: 100000, y: 100000, w: 4000000, h: 2000000, preset: 'roundRect', fill: { color: '#4472c4' }, line: { color: '#000000', width: 1 }, text: [{ align: 'center', runs: [{ text: 'Title', rPr: { bold: true, size: 28 } }] }] },
    { id: 's2', kind: 'sp', x: 100000, y: 2500000, w: 3000000, h: 1500000, preset: 'ellipse', fill: null, line: null, text: [] },
  )
  const blob = await P.writePptx(pres)
  const res = await P.readPptx(new Uint8Array(await blob.arrayBuffer()))
  assert.equal(res.pres.slides.length, 1)
  const sh = res.pres.slides[0].shapes
  assert.equal(sh.length, 2)
  assert.equal(sh[0].preset, 'roundRect')
  assert.equal(sh[0].fill.color, '#4472c4')
  assert.equal(sh[0].text[0].runs[0].text, 'Title')
  assert.equal(sh[0].text[0].runs[0].rPr.bold, true)
  assert.equal(sh[1].preset, 'ellipse')
  // a brand-new deck must carry the master/layout/theme parts
  assert.ok(res.pkg.has('ppt/slideMasters/slideMaster1.xml'))
  assert.ok(res.pkg.has('ppt/slideLayouts/slideLayout1.xml'))
  assert.ok(res.pkg.has('ppt/theme/theme1.xml'))
})

test('pptx: slide order, duplicates, notes and timed transitions survive successive exports', async () => {
  const pres = P.newPresentation()
  pres.slides[0].notes = 'First & second\n第三行'
  pres.slides.push({ ...P.newSlide(), notes: 'Next', transition: 'fade', advanceMs: 1200 })
  const round = async (p, src) => P.readPptx(new Uint8Array(await (await P.writePptx(p,src)).arrayBuffer()))
  const src = await round(pres)
  assert.equal(src.pkg.related('',NS.rel+'/officeDocument').length,1)
  const p = P.clonePresentation(src.pres)
  p.slides.reverse()
  const reordered = await round(p,src)
  assert.deepEqual(reordered.slideParts,[...src.slideParts].reverse())
  assert.deepEqual(reordered.pres.slides.map(s => s.notes),['Next','First & second\n第三行'])
  const duplicate = { ...p.slides[0], part: undefined, duplicateOf: p.slides[0].part, notes: 'Copy' }
  p.slides.splice(1,1,duplicate,{...P.newSlide(), notes:'Added'})
  Object.assign(p.slides[0], { notes:'Changed', transition:'wipe', transitionEdited:true })
  const result = await round(p,src)
  assert.deepEqual(result.pres.slides.map(s => s.notes),['Changed','Copy','Added'])
  assert.deepEqual(result.pres.slides.map(s => s.transition),['wipe','fade',undefined])
  assert.equal(result.pres.slides[1].advanceMs,1200)
  assert.equal(new Set(result.slideParts).size,3)
  for (const part of result.slideParts) {
    const [note] = result.pkg.related(part,NS.rel+'/notesSlide')
    assert.deepEqual(result.pkg.related(note,NS.rel+'/slide'),[part])
    assert.equal(result.pkg.related(part,NS.rel+'/slideLayout').length,1)
  }
  assert.deepEqual((await round(src.pres,src)).pres.slides.map(s => s.notes), ['First & second\n第三行','Next'])
})

test('pptx: create, reorder, duplicate and remove native click effects',async () => {
  const deck = P.newPresentation(), slide = deck.slides[0]
  const round = async (d,src) => P.readPptx(new Uint8Array(await (await P.writePptx(d,src)).arrayBuffer()))
  for (const label of ['Alpha','Bravo','Charlie']) slide.shapes.push(P.newTextShape(0,0,1000000,1000000,label))
  assert.ok(P.setEntrance(slide,slide.shapes[2],'appear',0))
  assert.ok(P.setEntrance(slide,slide.shapes[1],'fade',0))
  const src = await round(deck), s = src.pres.slides[0]
  assert.equal(s.timingLocked,false)
  assert.deepEqual(s.entrances,[s.shapes[1].sourceId,s.shapes[2].sourceId])
  assert.equal(s.effects[s.entrances[0]],'fade')
  const copy = P.clonePresentation(src.pres).slides[0]
  copy.duplicateOf = copy.part; delete copy.part; src.pres.slides.push(copy)
  assert.ok(P.setEntrance(copy,copy.shapes[2],'fade',0))
  assert.ok(P.setEntrance(s,s.shapes[1],undefined,0)); s.shapes.splice(1,1)
  for (const out of [await round(src.pres,src),await round(src.pres,src)]) {
    assert.deepEqual(out.pres.slides.map(sl => sl.entrances),[s.entrances,copy.entrances])
    const nodes = out.pkg.xml(out.slideParts[1]).getElementsByTagNameNS(NS.p,'cTn')
    assert.equal(new Set(nodes.map(n=>n.getAttribute('id'))).size,nodes.length)
  }
  assert.ok(P.setEntrance(s,s.shapes[1],undefined,0))
  assert.equal((await round(src.pres,src)).pres.slides[0].entrances,undefined)
})

test('pptx: click entrances reveal objects in timing order without hiding them in thumbnails', async () => {
  const deck = P.newPresentation()
  for (const label of ['Alpha','Bravo']) deck.slides[0].shapes.push(P.newTextShape(0,0,1000000,1000000,label))
  const pkg = await Package.open(new Uint8Array(await (await P.writePptx(deck)).arrayBuffer()))
  const part = 'ppt/slides/slide1.xml'
  const ids = pkg.xml(part).getElementsByTagNameNS(NS.p,'cNvPr').slice(1).map(el=>el.getAttribute('id')).reverse()
  const sequence = ids.map(id=>`<p:par><p:cTn nodeType="clickEffect" presetClass="entr" presetID="1"><p:childTnLst><p:set><p:cBhvr><p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl></p:cBhvr></p:set></p:childTnLst></p:cTn></p:par>`).join('')
  pkg.setPart(part,pkg.text(part).replace('</p:sld>',`<p:timing><p:tnLst>${sequence}</p:tnLst></p:timing></p:sld>`))
  const open = async () => P.readPptx(new Uint8Array(await (await pkg.save()).arrayBuffer()))
  const src = await open(), slide = src.pres.slides[0]
  const html = step => P.slideHtml(slide,src.pres,600,step)
  assert.equal(P.setEntrance(slide,slide.shapes[0],'fade',0),false)
  assert.doesNotMatch(html(0),/Alpha|Bravo/)
  assert.match(html(1),/Bravo/); assert.doesNotMatch(html(1),/Alpha/)
  assert.match(html(2),/Alpha/); assert.match(html(),/Alpha/)
  const saved = await Package.open(new Uint8Array(await (await P.writePptx(src.pres,src)).arrayBuffer()))
  assert.equal(saved.text(part),pkg.text(part))
  pkg.setPart(part,pkg.text(part).replace('clickEffect','afterEffect'))
  assert.equal((await open()).pres.slides[0].entrances,undefined)
})

test('pptx: master fills respect slide overrides and preserve untouched parts', async () => {
  const deck = P.newPresentation()
  deck.slides.push({...P.newSlide(),background:'#ffeecc'})
  const round = async (p,src) => P.readPptx(new Uint8Array(await (await P.writePptx(p,src)).arrayBuffer()))
  const src = await round(deck), p = P.clonePresentation(src.pres), layout = p.layouts[0]
  p.masters[layout.master] = {background:'#abc123',edited:true}
  const out = await round(p,src)
  assert.deepEqual(out.pres.slides.map(s => P.slideBackground(out.pres,s)),['#abc123','#ffeecc'])
  assert.notEqual(src.pkg.text(layout.master),out.pkg.text(layout.master))
  for (const part of [...src.slideParts,layout.part]) assert.equal(out.pkg.text(part),src.pkg.text(part))
})

test('pptx: layout inheritance, text edits and missing placeholder fallback', async () => {
  const deck = P.newPresentation(), s = deck.slides[0]
  s.shapes.push({...P.newTextShape(0,0,0,0,'Title'),placeholder:{type:'title',index:0}})
  const pkg = await Package.open(new Uint8Array(await (await P.writePptx(deck)).arrayBuffer()))
  const layout = 'ppt/slideLayouts/slideLayout1.xml', blank = 'ppt/slideLayouts/slideLayout2.xml'
  pkg.addPart(blank,pkg.text(layout),'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml')
  pkg.addRel('ppt/slideMasters/slideMaster1.xml',NS.rel+'/slideLayout','../slideLayouts/slideLayout2.xml')
  pkg.setPart(layout,pkg.text(layout).replace('</p:spTree>','<p:sp><p:nvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="10" y="20"/><a:ext cx="2000000" cy="500000"/></a:xfrm></p:spPr></p:sp></p:spTree>'))
  const src = await P.readPptx(new Uint8Array(await (await pkg.save()).arrayBuffer()))
  const p = P.clonePresentation(src.pres), slide = p.slides[0]
  const round = async () => P.readPptx(new Uint8Array(await (await P.writePptx(p,src)).arrayBuffer()))
  assert.equal(P.displayShapes(p,slide)[0].w,2000000)
  slide.shapes[0].text[0].runs[0].text = 'Changed'
  assert.equal((await round()).pres.slides[0].shapes[0].w,0)
  assert.ok(P.applySlideLayout(p,slide,blank))
  const out = await round()
  assert.equal(out.pres.slides[0].layoutPart,blank)
  assert.equal(out.pres.slides[0].shapes[0].w,2000000)
  assert.equal(src.pres.slides[0].shapes[0].w,0)
  assert.equal(out.pkg.text(layout),pkg.text(layout))
})

test('pptx: skip hidden slides in both directions and restore visibility on export', async () => {
  const p = P.newPresentation()
  p.slides.push(P.newSlide(),P.newSlide(),P.newSlide())
  p.slides[0].hidden = p.slides[2].hidden = true
  const round = async (deck,opts) => P.readPptx(new Uint8Array(await (await P.writePptx(deck,opts)).arrayBuffer()))
  const src = await round(p), slides = src.pres.slides
  assert.equal(P.visibleSlide(slides,0,1),1)
  assert.equal(P.visibleSlide(slides,2,1),3)
  assert.equal(P.visibleSlide(slides,2,-1),1)
  assert.equal(P.visibleSlide(slides,0,-1),-1)
  const copy = P.clonePresentation(src.pres)
  copy.slides[0].hidden = false
  const out = await round(copy,src)
  assert.equal(P.visibleSlide(out.pres.slides,0,1),0)
  assert.equal(src.pkg.xml(src.slideParts[0]).getAttribute('show'),'0')
  assert.equal(out.pkg.text(src.slideParts[2]),src.pkg.text(src.slideParts[2]))
})

test('pptx: native table URI, geometry, cell edits and source isolation', async () => {
  const p = P.newPresentation(), shape = P.newTable(2,3,p.slideW,p.slideH)
  shape.table.rows[0][1] = 'Title & <value>'
  p.slides[0].shapes.push(shape)
  const round = async (deck,opts) => P.readPptx(new Uint8Array(await (await P.writePptx(deck,opts)).arrayBuffer()))
  const src = await round(p)
  const root = src.pkg.xml(src.slideParts[0])
  assert.equal(root.getElementsByTagNameNS(NS.a,'graphicData')[0].getAttribute('uri'),'http://schemas.openxmlformats.org/drawingml/2006/table')
  const copy = P.clonePresentation(src.pres), table = copy.slides[0].shapes[0]
  assert.equal(table.x,shape.x)
  table.table.rows[1][2] = 'A\nB'; table.w *= 2
  const edited = (await round(copy,src)).pres.slides[0].shapes[0]
  assert.deepEqual(edited.table.rows,[['','Title & <value>',''],['','','A\nB']])
  assert.equal(edited.table.widths[0],shape.table.widths[0]*2)
  assert.equal(src.pres.slides[0].shapes[0].table.rows[1][2],'')
})

test('pptx: cached chart preview escapes labels and retains missing values and chart relationships', async () => {
  const p = P.newPresentation(), table = P.newTable(1,1,p.slideW,p.slideH)
  p.slides[0].shapes.push(table)
  const round = async (deck,opts) => P.readPptx(new Uint8Array(await (await P.writePptx(deck,opts)).arrayBuffer()))
  const {pkg,slideParts:[part]} = await round(p)
  const ns = 'http://schemas.openxmlformats.org/drawingml/2006/chart', target = 'ppt/charts/chart1.xml'
  const rid = pkg.addRel(part,NS.rel+'/chart','../charts/chart1.xml')
  pkg.setPart(part,pkg.text(part).replace(/<a:graphicData[\s\S]*?<\/a:graphicData>/,`<a:graphicData uri="${ns}"><c:chart xmlns:c="${ns}" r:id="${rid}"/></a:graphicData>`))
  pkg.addPart(target,`<c:chartSpace xmlns:c="${ns}"><c:chart><c:plotArea><c:lineChart><c:grouping val="standard"/><c:ser><c:tx><c:v>&lt;img&gt;</c:v></c:tx><c:val><c:numLit><c:pt idx="0"><c:v>-2</c:v></c:pt><c:pt idx="2"><c:v>4</c:v></c:pt></c:numLit></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>`,'application/vnd.openxmlformats-officedocument.drawingml.chart+xml')
  const src = await P.readPptx(new Uint8Array(await (await pkg.save()).arrayBuffer()))
  const shape = src.pres.slides[0].shapes[0]
  assert.match(P.shapeHtml(shape),/&lt;img&gt;/)
  shape.x += 12345; shape.w *= 2
  const out = await round(src.pres,src), moved = out.pres.slides[0].shapes[0]
  assert.deepEqual(moved.chart.series[0].values,[-2,null,4])
  assert.equal(moved.x,shape.x); assert.equal(moved.w,shape.w)
  assert.equal(out.pkg.text(target),pkg.text(target))
  assert.equal(await P.canEditChart(src.pkg,shape.chart),false)
  const embedded = 'ppt/embeddings/data.xlsx', wb = X.newWorkbook()
  const bookBytes = async () => new Uint8Array(await (await X.writeXlsx(wb)).arrayBuffer())
  wb.sheets[0].cells.set('B2',{t:'n',v:-2})
  wb.sheets[0].cells.set('B3',{t:'n',v:4})
  pkg.addPart(embedded,await bookBytes(),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
  const link = pkg.addRel(target,NS.rel+'/package','../embeddings/data.xlsx')
  pkg.setPart(target,pkg.text(target).replace(/<c:numLit>.*<\/c:numLit>/,'<c:numRef><c:f>Sheet1!$B$2:$B$3</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>-2</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt></c:numCache></c:numRef>')
    .replace('</c:chartSpace>',`<c:externalData xmlns:r="${NS.r}" r:id="${link}"/></c:chartSpace>`))
  const editable = await P.readPptx(new Uint8Array(await (await pkg.save()).arrayBuffer()))
  const chart = editable.pres.slides[0].shapes[0].chart
  assert.ok(await P.canEditChart(editable.pkg,chart))
  chart.series[0].values[1] = 42.25; chart.edited = true
  for (const saved of [await round(editable.pres,editable),await round(editable.pres,editable)]) {
    assert.equal(saved.pkg.text(part),editable.pkg.text(part))
    assert.equal(saved.pres.slides[0].shapes[0].chart.series[0].values[1],42.25)
    assert.equal((await X.readXlsx(saved.pkg.bytes(embedded))).wb.sheets[0].cells.get('B3').v,42.25)
  }
  assert.equal((await X.readXlsx(editable.pkg.bytes(embedded))).wb.sheets[0].cells.get('B3').v,4)
  wb.sheets[0].cells.set('B3',{t:'n',v:7})
  editable.pkg.setPart(embedded,await bookBytes())
  assert.equal(await P.canEditChart(editable.pkg,chart),false)
})

test('pptx: picture bytes stored and re-read', async () => {
  const pres = P.newPresentation()
  // 1x1 transparent PNG
  const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='
  pres.slides[0].shapes.push({ id: 'p1', kind: 'pic', x: 0, y: 0, w: 914400, h: 914400, image: { part: '', rId: '', url: png } })
  const blob = await P.writePptx(pres)
  const res = await P.readPptx(new Uint8Array(await blob.arrayBuffer()))
  const pic = res.pres.slides[0].shapes.find((s) => s.kind === 'pic')
  assert.ok(pic)
  assert.ok(pic.image.url.startsWith('blob:'))
  assert.ok(res.pkg.has(pic.image.part))
  assert.equal(pres.slides[0].shapes[0].image.part,'')
  const copy = P.clonePresentation(res.pres)
  copy.slides.unshift(P.newSlide())
  copy.slides.push({ ...copy.slides[1], duplicateOf:copy.slides[1].part, part:undefined })
  const out = await P.readPptx(new Uint8Array(await (await P.writePptx(copy,res)).arrayBuffer()))
  for (const slide of out.pres.slides.slice(1)) assert.equal(slide.shapes[0].image.part,pic.image.part)
})
