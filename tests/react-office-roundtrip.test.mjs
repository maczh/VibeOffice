import assert from 'node:assert/strict'
import { test } from 'node:test'

test('Ledger shifts only references to the edited sheet, retaining absolute markers, functions and literals', async () => {
  const { shiftFormula } = await import('@voffice/rexcel/engine')
  const insert = (formula, axis, at) => shiftFormula(formula, 'Details', 'Sheet1', axis, at)
  assert.equal(insert('SUM(Sheet1!$A$1:B4) + A4', 'r', 1), 'SUM(Sheet1!$A$1:B5) + A4')
  assert.equal(insert('LOG10(sheet1!Z$4) + B2', 'c', 0), 'LOG10(sheet1!AA$4) + B2')
  assert.equal(insert('IF(A1="Sheet1!A1",Sheet1!$B1,0)', 'c', 0), 'IF(A1="Sheet1!A1",Sheet1!$C1,0)')
  assert.equal(shiftFormula("'A B'!$C$3+Z3", 'A B', 'A B', 'r', 2), "'A B'!$C$4+Z4")
  assert.throws(() => insert('SUM(Table1[Amount])', 'r', 0))
  assert.throws(() => insert('Sheet1!XFD1', 'c', 0))
})

test('React office engines round-trip minimal OOXML documents', async () => {
  const word = await import('@voffice/rword/engine')
  const doc = word.newDoc()
  doc.blocks[0].runs = [{ text: 'React Quire' }]
  const docx = await word.writeDocx(doc)
  const reopenedDoc = await word.readDocx(new Uint8Array(await docx.arrayBuffer()))
  assert.match(word.docText(reopenedDoc.doc), /React Quire/)

  const excel = await import('@voffice/rexcel/engine')
  const workbook = excel.newWorkbook()
  excel.setCell(workbook.sheets[0], 0, 0, { v: 'React Ledger', t: 's' })
  workbook.sheets[0].frozen = { rows: 1, cols: 2 }
  const xlsx = await excel.writeXlsx(workbook)
  const reopenedWorkbook = await excel.readXlsx(new Uint8Array(await xlsx.arrayBuffer()))
  assert.equal(reopenedWorkbook.wb.sheets[0].cells.get('A1')?.v, 'React Ledger')
  assert.deepEqual(reopenedWorkbook.wb.sheets[0].frozen, { rows: 1, cols: 2 })

  const pptx = await import('@voffice/rpptx/engine')
  const presentation = pptx.newPresentation()
  presentation.slides[0].shapes.push(pptx.newTextShape(0, 0, 1000, 1000, 'React Lectern'))
  const deck = await pptx.writePptx(presentation)
  const reopenedDeck = await pptx.readPptx(new Uint8Array(await deck.arrayBuffer()))
  assert.match(reopenedDeck.pres.slides[0].shapes.flatMap((s) => s.text ?? []).flatMap((p) => p.runs.map((r) => r.text)).join(''), /React Lectern/)
})
