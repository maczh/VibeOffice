import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import test, { beforeEach } from 'node:test'

// A closing daemon can still own its socket when the next case starts.
let session = 0
beforeEach(() => { session++ })
const browser = (...args) => execFileSync('agent-browser', args, {
  env: { ...process.env, AGENT_BROWSER_SESSION: `rword-history-${process.pid}-${session}` },
  encoding: 'utf8', timeout: 20000,
}).trim()
const evaluate = script => JSON.parse(browser('eval', script))

function savedContent() {
  browser('press', 'Control+s')
  return evaluate(`(async () => {
    const blob = await window.download
    const {readDocx} = await import('/src/engine.ts')
    const {doc} = await readDocx(new Uint8Array(await blob.arrayBuffer()))
    const text = p => p.runs.map(r => r.text || '').join('')
    const table = doc.blocks.find(b => b.kind === 'tbl')
    const cell = table.rows[0][0]
    window.resetDownload()
    return { headerRows: table.headerRows ?? 0, rows: table.rows.map(row => row.map(c => [c.vMerge ?? '', c.gridSpan ?? 1, c.paras.map(text).join('')])), grid: table.widths, widths: table.rows.map(row => row.map(c => c.width)), heights: table.rowHeights, span: cell.gridSpan ?? 1, heading: doc.blocks[0].pPr?.style, first: doc.blocks.slice(0, 2).map(text), cell: cell.paras.map(text), fill: cell.fill, neighbor: doc.blocks.find(b => b.kind === 'p' && text(b).startsWith('A word processor'))?.runs }
  })()`)
}

test('RWord saves cell deletions and split/joined paragraphs without rewriting adjacent runs', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col td .p')
  browser('eval', `window.resetDownload = () => {
    window.download = new Promise(resolve => { URL.createObjectURL = blob => { resolve(blob); return 'blob:captured' } })
  }; resetDownload(); HTMLAnchorElement.prototype.click = () => {};
  window.place = selector => {
    const p = document.querySelector(selector)
    p.closest('.pg-col').focus()
    getSelection().collapse(document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode(), 3)
  }; place('.pg-col td .p')`)
  const before = savedContent()
  browser('eval', `place('.pg-col .p')`)
  browser('click', '#tb-style + button')
  browser('click', '.combo-list [role=menuitem]:nth-child(3)')
  assert.equal(savedContent().heading, 'Heading2')
  browser('press', 'Control+z')
  assert.equal(savedContent().heading, before.heading)
  browser('eval', `place('.pg-col td .p')`)
  assert.equal(before.cell[0], 'Feature')
  browser('press', 'Backspace')
  const shorter = savedContent()
  assert.deepEqual(shorter.cell, ['Feture'])
  assert.equal(shorter.fill, before.fill)
  assert.ok(before.neighbor?.length)
  assert.deepEqual(shorter.neighbor, before.neighbor)
  browser('eval', `place('.pg-col .p')`)
  browser('press', 'Enter')
  assert.deepEqual(savedContent().first, ['Wel', 'come to Quire'])
  assert.equal(evaluate(`new Set(Array.from(document.querySelectorAll('.pg-col [data-id]'), e => e.dataset.id)).size === document.querySelectorAll('.pg-col [data-id]').length`), true)
  browser('press', 'Backspace')
  assert.deepEqual(savedContent().first, before.first)
  browser('press', 'Control+z')
  assert.deepEqual(savedContent().first, ['Wel', 'come to Quire'])
  assert.equal(browser('errors'), '')
})

test('Quire Eraser merges from either side without changing the DOCX grid', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col td')
  browser('click', 'button[data-cmd=tb_tables]')
  browser('click', '#tb-tables button[data-cmd=eraser]')
  browser('eval', `window.row = () => document.querySelector('.pg-col table').rows[0];
    window.resetDownload = () => {
      window.download = new Promise(resolve => { URL.createObjectURL = blob => { resolve(blob); return 'blob:captured' } })
    }; resetDownload(); HTMLAnchorElement.prototype.click = () => {}`)
  const hit = (i, side) => {
    const point = evaluate(`(() => {
      const cell = row().cells[${i}]
      cell.scrollIntoView({block:'center'})
      const r = cell.getBoundingClientRect()
      const x = Math.round(${side === 'left' ? 'r.left + 2' : side === 'right' ? 'r.right - 2' : 'r.left + r.width / 2'})
      const y = Math.round(r.top + r.height / 2)
      return [x, y, document.elementFromPoint(x,y)?.closest('td') === cell]
    })()`)
    assert.equal(point[2], true)
    browser('mouse', 'move', String(point[0]), String(point[1]))
    browser('mouse', 'down')
    browser('mouse', 'up')
  }
  const check = (span) => {
    assert.deepEqual(evaluate(`Array.from(row().cells, c => [c.colSpan,c.textContent])`),
      [[span, ['Feature','Menu','Shortcut'].slice(0,span).join('')], ...['Feature','Menu','Shortcut'].slice(span).map(s => [1,s])])
    const saved = savedContent()
    assert.deepEqual(saved.cell, ['Feature','Menu','Shortcut'].slice(0,span))
    assert.deepEqual(saved.grid, [192,192,192])
    assert.equal(saved.span, span)
  }
  hit(0, 'left')
  hit(1, 'center')
  check(1)
  hit(1, 'left')
  check(2)
  hit(0, 'right')
  check(3)
  browser('press', 'Control+z')
  check(2)
  browser('press', 'Control+y')
  check(3)
  browser('press', 'Escape')
  assert.notEqual(evaluate(`document.querySelector('button[data-cmd=eraser]').ariaPressed`), 'true')
  browser('press', 'Control+z')
  browser('press', 'Control+z')
  browser('eval', `document.querySelector('.pg-col').focus(); getSelection().setBaseAndExtent(row().cells[1].querySelector('.p'),1,row().cells[0].querySelector('.p'),0)`)
  browser('click', 'button[data-cmd=mergeCells]')
  check(2)
  assert.equal(browser('errors'), '')
})

function openTable(t, tool) {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col td')
  if (tool) {
    browser('click', 'button[data-cmd=tb_tables]')
    browser('click', `#tb-tables button[data-cmd=${tool}]`)
  }
  browser('eval', `window.table = () => document.querySelector('.pg-col table');
    window.resetDownload = () => {
      window.download = new Promise(resolve => { URL.createObjectURL = blob => { resolve(blob); return 'blob:captured' } })
    }; resetDownload(); HTMLAnchorElement.prototype.click = () => {}`)
}

function stroke(row, edge, dx = 0, dy = 0) {
  const [x,y,hit] = evaluate(`(() => {
    const cell = table().rows[${row}].cells[0]
    cell.scrollIntoView({block:'center'})
    const r = cell.getBoundingClientRect()
    const x = Math.round(${edge === 'right' ? 'r.right - 2' : 'r.left + r.width / 2'} - ${dx}/2)
    const y = Math.round(${edge === 'top' ? 'r.top + 2' : edge === 'bottom' ? 'r.bottom - 2' : 'r.top + r.height/2'} - ${dy}/2)
    return [x,y,document.elementFromPoint(x,y)?.closest('td') === cell]
  })()`)
  assert.ok(hit)
  browser('mouse', 'move', String(x), String(y))
  browser('mouse', 'down')
  if (dx || dy) browser('mouse', 'move', String(x+dx), String(y+dy))
  browser('mouse', 'up')
}

test('Quire resizes a vertically merged cell using the boundary row height', async t => {
  openTable(t, 'eraser')
  stroke(0, 'bottom')
  browser('press', 'Escape')
  const geometry = evaluate(`(() => {
    const table = document.querySelector('.pg-col table')
    const cell = table.rows[0].cells[0]
    const start = table.rows[0].getBoundingClientRect()
    const merged = cell.getBoundingClientRect()
    return [Math.round(merged.left + merged.width / 2), Math.round(merged.bottom - 2), Math.round(start.height)]
  })()`)
  browser('mouse', 'move', String(geometry[0]), String(geometry[1]))
  browser('mouse', 'down')
  browser('mouse', 'move', String(geometry[0]), String(geometry[1] + 16))
  browser('mouse', 'up')
  await new Promise(resolve => setTimeout(resolve, 100))
  assert.equal(evaluate(`Math.round(parseFloat(table().rows[1].style.height))`), geometry[2] + 16)
  const resized = savedContent()
  assert.deepEqual(resized.heights, [null,{px:geometry[2]+16,rule:'atLeast'},null,null])
  assert.deepEqual(resized.rows.slice(0,2).map(row => row[0][0]), ['restart','continue'])
  browser('press', 'Control+z')
  assert.equal(savedContent().heights, undefined)
  browser('press', 'Control+y')
  assert.deepEqual(savedContent().heights, resized.heights)
  assert.equal(browser('errors'), '')
})

async function dragColumn(dx, shift = false, cancel = false) {
  const [x,y,hit] = evaluate(`(() => {
    const cell = table().rows[0].cells[0]
    cell.scrollIntoView({block:'center'})
    const r = cell.getBoundingClientRect()
    const x = Math.round(r.right - 2), y = Math.round(r.top + r.height / 2)
    return [x,y,document.elementFromPoint(x,y)?.closest('td') === cell]
  })()`)
  assert.ok(hit)
  browser('mouse', 'move', String(x), String(y))
  browser('mouse', 'down')
  browser('mouse', 'move', String(x + dx), String(y))
  if (cancel) browser('press', 'Escape')
  if (!shift) return browser('mouse', 'up')
  // agent-browser's mouse up does not forward held keyboard modifiers.
  const {host} = new URL(browser('get', 'cdp-url'))
  const targets = await (await fetch(`http://${host}/json/list`)).json()
  const page = targets.find(p => p.type === 'page' && p.url === browser('get', 'url'))
  const socket = new WebSocket(page.webSocketDebuggerUrl)
  try {
    await new Promise((resolve, reject) => {
      socket.onerror = reject
      socket.onopen = () => socket.send(JSON.stringify({id:1, method:'Input.dispatchMouseEvent', params:{
        type:'mouseReleased', button:'left', x:x+dx, y, modifiers:8, clickCount:1,
      }}))
      socket.onmessage = ({data}) => {
        const response = JSON.parse(data)
        if (response.id === 1) response.error ? reject(new Error(response.error.message)) : resolve()
      }
    })
  } finally { socket.close() }
}

test('Quire resizes the boundary of a 2x2 merge and saves both row widths', async t => {
  openTable(t, 'eraser')
  stroke(0, 'right')
  stroke(1, 'right')
  stroke(0, 'bottom')
  browser('press', 'Escape')
  assert.deepEqual(evaluate('Array.from(table().rows[0].cells, c => [c.colSpan,c.rowSpan])'), [[2,2],[1,1]])
  const original = savedContent()
  const check = (middle, right) => {
    const saved = savedContent()
    assert.deepEqual(saved.grid, [192,middle,right])
    assert.deepEqual(saved.rows, original.rows)
    assert.deepEqual(saved.widths.slice(0,3), [[192+middle,right],[192+middle,right],[192,middle,right]])
    assert.equal(evaluate('Math.round(table().rows[0].cells[0].getBoundingClientRect().width)'), 192+middle)
  }
  await dragColumn(20)
  check(212,172)
  await dragColumn(20,true)
  check(232,172)
  await dragColumn(-30, false, true)
  check(232,172)
  browser('press','Control+z')
  check(212,172)
  browser('press','Control+y')
  check(232,172)
  assert.equal(browser('errors'), '')
})

test('Quire resizes adjacent columns and Shift-adjusts one column', async t => {
  openTable(t, 'eraser')
  browser('press', 'Escape')
  await dragColumn(20)
  assert.deepEqual(savedContent().grid, [212, 172, 192])
  await dragColumn(20, true)
  assert.deepEqual(savedContent().grid, [232, 172, 192])
  assert.equal(browser('errors'), '')

  const rowSize = evaluate(`(() => {
    const cell = document.querySelector('.pg-col table').rows[0].cells[0]
    const r = cell.getBoundingClientRect()
    return [Math.round(r.left + r.width / 2), Math.round(r.bottom - 2), Math.round(r.height)]
  })()`)
  browser('mouse', 'move', String(rowSize[0]), String(rowSize[1]))
  browser('mouse', 'down')
  browser('mouse', 'move', String(rowSize[0]), String(rowSize[1] + 16))
  browser('mouse', 'up')
  await new Promise(resolve => setTimeout(resolve, 100))
  assert.equal(evaluate(`Math.round(parseFloat(document.querySelector('.pg-col table').rows[0].style.height))`), rowSize[2] + 16)
})

test('Quire cleans vertical merges when splitting a table', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col td')
  const result = evaluate(`(async () => {
    const {newDoc, createTable} = await import('/src/engine.ts')
    const {documentCommands, locate} = await import('/src/services/documentCommands.ts')
    const doc = newDoc()
    const table = createTable(3, 2)
    table.rows[0][0].vMerge = 'restart'
    table.rows[1][0].vMerge = 'continue'
    doc.blocks.unshift(table)
    const loc = locate(doc, table.rows[1][0].paras[0].id)
    documentCommands.splitTable({doc, loc, selection: ''})
    return doc.blocks.filter(block => block.kind === 'tbl').map(t => t.rows.map(row => row.map(cell => cell.vMerge || '')))
  })()`)
  assert.deepEqual(result, [
    [['', '']],
    [['', ''], ['', '']],
  ])
  assert.equal(browser('errors'), '')
})

test('Quire merges rows repeatedly and edits the neighbor without shifting DOCX cells', t => {
  openTable(t, 'eraser')
  const spans = () => evaluate(`Array.from(table().rows, r => [r.cells.length,r.cells[0].rowSpan])`)
  stroke(0, 'top')
  assert.deepEqual(spans()[0], [3,1])
  stroke(0, 'bottom')
  assert.deepEqual(spans(), [[3,2],[2,1],[3,1],[3,1]])
  stroke(0, 'bottom')
  assert.deepEqual(spans(), [[3,3],[2,1],[2,1],[3,1]])
  browser('press', 'Control+z')
  assert.deepEqual(spans()[0], [3,2])
  browser('press', 'Control+y')
  browser('press', 'Escape')
  browser('eval', `document.querySelector('.pg-col').focus();getSelection().selectAllChildren(table().rows[1].cells[0].querySelector('.p'))`)
  browser('keyboard', 'type', 'Changed')
  const result = savedContent()
  assert.deepEqual(result.cell, ['Feature','Find and Replace','Insert footnote'])
  assert.deepEqual(result.rows.map(r => r[0][0]), ['restart','continue','continue',''])
  assert.deepEqual(result.rows[1].map(c => c[2]), ['', 'Changed', 'Ctrl+H'])
  assert.equal(result.rows[2][1][2], 'Insert ▸ Reference')
  browser('press', 'Control+s')
  const edits = evaluate(`(async () => {
    const {readDocx,writeDocx} = await import('/src/engine.ts')
    const {tableCommands,locate} = await import('/src/services/documentCommands.ts')
    const {doc} = await readDocx(new Uint8Array(await (await window.download).arrayBuffer()))
    const t = doc.blocks.find(b => b.kind === 'tbl')
    const run = (command,row) => tableCommands[command]({doc,loc:locate(doc,t.rows[row][1].paras[0].id),selection:''})
    run('rowAbove',1)
    const inserted = t.rows.map(r => r[0].vMerge ?? '')
    run('deleteRows',0)
    const opened = await readDocx(new Uint8Array(await (await writeDocx(doc)).arrayBuffer()))
    const rows = opened.doc.blocks.find(b => b.kind === 'tbl').rows
    return [inserted,rows.map(r=>r[0].vMerge ?? ''),rows[0][0].paras.map(p=>p.runs.map(r=>r.text).join(''))]
  })()`)
  assert.deepEqual(edits, [['restart','continue','continue','continue',''],['restart','continue','continue',''],result.cell])
  assert.equal(browser('errors'), '')
})

test('Quire Draw Table splits a cell in both directions and keeps the surrounding grid', t => {
  openTable(t, 'drawTable')
  stroke(0, 'center', 100, 0)
  assert.equal(evaluate('table().rows.length'), 5)
  assert.equal(evaluate('table().rows[0].cells[1].rowSpan'), 2)
  assert.deepEqual(savedContent().rows[1], [['',1,''],['continue',1,''],['continue',1,'']])
  browser('press', 'Control+z')
  assert.equal(evaluate('table().rows.length'), 4)
  stroke(0, 'center', 0, 14)
  const result = savedContent()
  assert.equal(result.grid.length, 4)
  assert.equal(result.grid[0] + result.grid[1], 192)
  assert.deepEqual(result.rows[0].map(c => c[2]), ['Feature','','Menu','Shortcut'])
  assert.deepEqual(result.rows[1][0], ['',2,'Find and Replace'])
  browser('press', 'Control+z')
  assert.deepEqual(savedContent().grid, [192,192,192])
  browser('press', 'Control+y')
  assert.deepEqual(savedContent().rows, result.rows)
  browser('press', 'Control+s')
  const columns = evaluate(`(async () => {
    const {readDocx,writeDocx} = await import('/src/engine.ts')
    const {tableCommands,locate} = await import('/src/services/documentCommands.ts')
    const {doc} = await readDocx(new Uint8Array(await (await window.download).arrayBuffer()))
    const t = doc.blocks.find(b => b.kind === 'tbl')
    const run = (command,col) => tableCommands[command]({doc,loc:locate(doc,t.rows[0][col].paras[0].id),selection:''})
    const snapshot = async () => {
      const opened = await readDocx(new Uint8Array(await (await writeDocx(doc)).arrayBuffer()))
      const table = opened.doc.blocks.find(b => b.kind === 'tbl')
      return [table.widths.length,table.rows[1].map(c => [c.gridSpan || 1,c.paras[0].runs.map(r=>r.text).join('')])]
    }
    run('colRight',0)
    const inserted = await snapshot()
    run('deleteCols',1)
    const restored = await snapshot()
    run('deleteCols',1)
    return [inserted,restored,await snapshot()]
  })()`)
  assert.deepEqual(columns, [3,2,1].map(span => [span+2,[[span,'Find and Replace'],[1,'Edit'],[1,'Ctrl+H']]]))
  assert.equal(browser('errors'), '')
})

test('Quire Split Cells validates counts, cancels and splits columns before rows', t => {
  openTable(t, 'eraser')
  browser('press', 'Escape')
  const open = () => {
    browser('eval', `table().scrollIntoView({block:'center'})`)
    browser('click', '.pg-col table tr:first-child td:first-child .p')
    browser('click', '#tb-tables button[data-cmd=splitCells]')
    assert.deepEqual(evaluate(`Array.from(document.querySelectorAll('[role=dialog] input'), i => i.type === 'checkbox' ? i.checked : [i.value,i.min,i.max])`), [['2','1','63'],['1','1','100'],false])
    assert.equal(evaluate('document.activeElement.id'), 'sc-c')
  }
  open()
  browser('fill', '#sc-c', '64')
  browser('press', 'Enter')
  assert.equal(evaluate('document.querySelector("#sc-c")?.validity.rangeOverflow'), true)
  browser('press', 'Escape')
  assert.deepEqual(savedContent().grid, [192,192,192])
  open()
  browser('fill', '#sc-c', '3')
  browser('fill', '#sc-r', '2')
  browser('press', 'Enter')
  const result = savedContent()
  assert.deepEqual(result.grid, [64,64,64,192,192])
  assert.deepEqual(result.rows[0], [['',1,'Feature'],['restart',1,''],['restart',1,''],['restart',1,'Menu'],['restart',1,'Shortcut']])
  assert.deepEqual(result.rows[1].map(c => c[0]), ['', 'continue','continue','continue','continue'])
  assert.deepEqual(evaluate('Array.from(table().rows[0].cells,c=>c.rowSpan)'), [1,2,2,2,2])
  browser('press', 'Control+z')
  assert.deepEqual(savedContent().grid, [192,192,192])
  browser('press', 'Control+y')
  assert.deepEqual(savedContent().rows, result.rows)
  assert.equal(browser('errors'), '')
})

test('Quire Split Cells restores a cancelled selection and reuses rows under a vertical merge', t => {
  openTable(t, 'eraser')
  browser('press', 'Escape')
  browser('eval', `table().scrollIntoView({block:'center'}); document.querySelector('.pg-col').focus(); getSelection().setBaseAndExtent(table().rows[0].cells[0].querySelector('.p'),0,table().rows[0].cells[1].querySelector('.p'),1)`)
  const button = '#tb-tables button[data-cmd=splitCells]'
  browser('click', button)
  browser('click', '[role=dialog] form button[type=button]')
  browser('click', button)
  assert.equal(evaluate(`document.querySelector('[role=dialog] input[type=checkbox]').checked`), true)
  browser('fill', '#sc-c', '1')
  browser('fill', '#sc-r', '3')
  browser('press', 'Enter')
  const result = savedContent()
  assert.deepEqual(result.grid, [192,192,192])
  assert.deepEqual(result.cell, ['Feature','Menu'])
  assert.equal(result.rows.length, 6)
  assert.deepEqual(result.rows.slice(0,3).map(row => row[1][0]), ['restart','continue','continue'])
  assert.deepEqual(result.rows.slice(0,3).map(row => row[0].slice(0,2)), [['',2],['',2],['',2]])
  browser('eval', `table().scrollIntoView({block:'center'})`)
  browser('click', '.pg-col table tr:first-child td:nth-child(2) .p')
  browser('click', button)
  browser('fill', '#sc-c', '1')
  browser('fill', '#sc-r', '3')
  browser('press', 'Enter')
  const reused = savedContent()
  assert.equal(reused.rows.length, 6)
  assert.deepEqual(reused.rows.slice(0,3).map(row => row[1]), [['',1,'Shortcut'],['',1,''],['',1,'']])
  assert.deepEqual(reused.rows.slice(3), result.rows.slice(3))
  assert.equal(browser('errors'), '')
})

test('Quire Split Cells merges a reversed rectangle first or splits each selected cell', t => {
  openTable(t, 'eraser')
  browser('press', 'Escape')
  const open = () => {
    browser('eval', `document.querySelector('.pg-col').focus(); getSelection().setBaseAndExtent(table().rows[1].cells[1].querySelector('.p'),1,table().rows[0].cells[0].querySelector('.p'),0)`)
    browser('click', '#tb-tables button[data-cmd=splitCells]')
    assert.equal(evaluate(`document.querySelector('[role=dialog] input[type=checkbox]')?.checked`), true)
  }
  open()
  browser('click', '[role=dialog] input[type=checkbox]')
  browser('click', '[role=dialog] button[type=submit]')
  const individual = savedContent()
  assert.deepEqual(individual.grid, [96,96,96,96,192])
  assert.deepEqual(individual.rows.slice(0,2).map(row=>row.map(c=>c[2])), [['Feature','','Menu','','Shortcut'],['Find and Replace','','Edit','','Ctrl+H']])
  browser('press', 'Control+z')
  open()
  browser('fill', '#sc-c', '3')
  browser('click', '[role=dialog] button[type=submit]')
  const combined = savedContent()
  assert.deepEqual(combined.grid, [128,64,64,128,192])
  assert.deepEqual(combined.rows[0], [['restart',1,'Feature'],['restart',2,'Menu'],['restart',1,'Find and ReplaceEdit'],['',1,'Shortcut']])
  assert.deepEqual(combined.rows[1], [['continue',1,''],['continue',2,''],['continue',1,''],['',1,'Ctrl+H']])
  browser('press', 'Control+z')
  assert.deepEqual(savedContent().cell, ['Feature','Menu','Find and Replace','Edit'])
  browser('press', 'Control+z')
  assert.deepEqual(savedContent().rows[0].map(c=>c[2]), ['Feature','Menu','Shortcut'])
  assert.equal(browser('errors'), '')
})

test('Quire row and column selection spans merged cells for insert and delete commands', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col table')
  const result = evaluate(`(async () => {
    const {newDoc, createTable, tableGrid} = await import('/src/engine.ts')
    const {documentCommands, locate} = await import('/src/services/documentCommands.ts')
    const {mergeTableRange} = await import('/src/services/tables.ts')
    const make = () => { const doc = newDoc(); const table = createTable(3,3); table.rows.forEach((row,r) => row.forEach((cell,c) => cell.paras[0].runs.push({text:String(r*3+c+1)}))); mergeTableRange(table,0,0,1,1); doc.blocks.unshift(table); return [doc,table] }
    const run = (command, range, arg) => {
      const [doc, table] = make()
      const loc = locate(doc, table.rows[range.r0][0].paras[0].id)
      documentCommands[command]({doc, loc, range:{table,...range}, selection:'', arg})
      const text = cell => cell.paras.flatMap(p => p.runs).map(r => r.text || '').join('')
      return {rows: table.rows.map(row => row.map(text)), grid: table.widths.length, merges: tableGrid(table).map(row => row.map(e => e.rowSpan))}
    }
    return {row:run('deleteRows',{r0:0,r1:0,c0:0,c1:2}), col:run('deleteCols',{r0:0,r1:2,c0:0,c1:0}), insertRow:run('insertCells',{r0:1,r1:1,c0:0,c1:2},'row:1'), insertCol:run('insertCells',{r0:0,r1:2,c0:0,c1:1},'col:1')}
  })()`)
  assert.equal(result.row.rows.length, 2)
  assert.equal(result.row.grid, 3)
  assert.equal(result.col.grid, 2)
  assert.equal(result.col.rows[0].length, 2)
  assert.equal(result.insertRow.rows.length, 4)
  assert.equal(result.insertCol.grid, 4)
  assert.equal(result.insertCol.merges[0][0], 2)
  assert.equal(browser('errors'), '')
})

test('Quire Insert and Delete Cells expose classic directions and preserve row or column semantics', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col table')
  const result = evaluate(`(async () => {
    const {newDoc, createTable, emptyPara} = await import('/src/engine.ts')
    const {documentCommands, locate} = await import('/src/services/documentCommands.ts')
    const make = () => { const doc = newDoc(); const table = createTable(3,3); table.rows.forEach((row,r) => row.forEach((cell,c) => { cell.paras[0].runs.push({text: String(r*3+c+1)}) })); doc.blocks.unshift(table); return [doc,table] }
    const run = (mode, arg) => {
      const [doc, table] = make()
      const loc = locate(doc, table.rows[1][1].paras[0].id)
      documentCommands[mode]({doc, loc, selection:'', arg})
      const text = cell => cell.paras.flatMap(p => p.runs).map(r => r.text || '').join('')
      return {rows: table.rows.map(row => row.map(text)), grid: table.widths.length}
    }
    return {right:run('insertCells','right:1'), down:run('insertCells','down:1'), row:run('insertCells','row:1'), col:run('insertCells','col:1'), left:run('deleteCells','left'), up:run('deleteCells','up'), delrow:run('deleteCells','row'), delcol:run('deleteCells','col')}
  })()`)
  assert.deepEqual(result.right.rows[1], ['4','', '5','6'])
  assert.deepEqual(result.down.rows.map(row => row[1]), ['2','','5','8'])
  assert.equal(result.row.rows.length, 4)
  assert.equal(result.col.grid, 4)
  assert.deepEqual(result.left.rows[1], ['4','6'])
  assert.deepEqual(result.up.rows.map(row => row[1]), ['2','8',''])
  assert.equal(result.delrow.rows.length, 2)
  assert.equal(result.delcol.grid, 2)
  assert.equal(browser('errors'), '')
})

test('Quire edits row grid gaps and vertical merges through two DOCX saves', t => {
  openTable(t)
  browser('eval', `(async () => {
    const {newDoc, writeDocx, readDocx} = await import('/src/engine.ts')
    const {pkg, part} = await readDocx(new Uint8Array(await (await writeDocx(newDoc())).arrayBuffer()))
    const grid = [60,70,80,90,100].map(w => '<w:gridCol w:w="'+w*15+'"/>').join('')
    const cell = (text, props='') => '<w:tc><w:tcPr>'+props+'</w:tcPr><w:p><w:r><w:t>'+text+'</w:t></w:r></w:p></w:tc>'
    const full = '<w:tr>'+['A','B','C','D','E'].map(s => cell(s)).join('')+'</w:tr>'
    const partial = (text, vm) => '<w:tr><w:trPr><w:gridBefore w:val="2"/><w:gridAfter w:val="1"/></w:trPr>'+cell(text,'<w:gridSpan w:val="2"/>'+vm)+'</w:tr>'
    const xml = '<w:tbl><w:tblGrid>'+grid+'</w:tblGrid>'+full+partial('Middle','<w:vMerge w:val="restart"/>')+partial('','<w:vMerge/>')+'</w:tbl>'
    pkg.setPart(part,pkg.text(part).replace('<w:body>', '<w:body>'+xml))
    const transfer = new DataTransfer()
    transfer.items.add(new File([await pkg.save('application/octet-stream')], 'gaps.docx'))
    const input = document.querySelector('#rword-file')
    input.files = transfer.files
    input.dispatchEvent(new Event('change', {bubbles:true}))
  })()`)
  browser('wait', '.pg-col td[rowspan="2"]')
  const position = () => evaluate(`(() => {
    const cell = table().querySelector('td[rowspan="2"]')
    const ref = table().rows[0].cells[Number(cell.dataset.grid)]
    return [Number(cell.dataset.grid), cell.colSpan, Math.abs(cell.getBoundingClientRect().left-ref.getBoundingClientRect().left)<1]
  })()`)
  assert.deepEqual(position(), [2,2,true])
  browser('click', '.pg-col td[rowspan="2"] .p')
  browser('press', 'End')
  browser('keyboard', 'type', '!')
  const check = (before, after, span, width) => {
    browser('press', 'Control+s')
    const actual = evaluate(`(async () => {
      const {readDocx, writeDocx, tableGrid} = await import('/src/engine.ts')
      const snapshot = async blob => {
        const {doc,pkg,part} = await readDocx(new Uint8Array(await blob.arrayBuffer()))
        const table = doc.blocks.find(b => b.kind === 'tbl')
        const xml = new DOMParser().parseFromString(pkg.text(part),'application/xml')
        const rows = Array.from(xml.getElementsByTagNameNS('*','tr')).slice(1)
        const gaps = rows.map(r => ['gridBefore','gridAfter'].map(k => Number(r.getElementsByTagNameNS('*',k)[0]?.getAttribute('w:val') || 0)))
        const cells = tableGrid(table).slice(1).map(row => row.map(e => [e.start,e.span,e.rowSpan,e.cell.width,e.cell.paras[0].runs.map(r=>r.text).join('')]))
        return {doc,pkg,part, result:[gaps,cells]}
      }
      const first = await snapshot(await window.download)
      window.resetDownload()
      const second = await snapshot(await writeDocx(first.doc,{pkg:first.pkg,part:first.part}))
      return [first.result,second.result]
    })()`)
    const expected = [[[before,after],[before,after]], [[[before,span,2,width,'Middle!']],[[before,span,0,width,'']]]]
    assert.deepEqual(actual, [expected,expected])
  }
  check(2,1,2,170)
  browser('click', '.pg-col tr:first-child td:first-child .p')
  tableMenu('Insert','colLeft')
  assert.deepEqual(position(), [3,2,true])
  check(3,1,2,170)
  tableMenu('Delete','deleteCols')
  check(2,1,2,170)
  browser('click', '.pg-col tr:first-child td:last-child .p')
  tableMenu('Delete','deleteCols')
  check(2,0,2,170)
  browser('press','Control+z')
  browser('click', '.pg-col tr:first-child td:nth-child(3) .p')
  tableMenu('Delete','deleteCols')
  check(2,1,1,90)
  browser('press','Control+z')
  browser('click', '.pg-col tr:first-child td:first-child .p')
  tableMenu('Insert','rowAbove')
  assert.equal(evaluate(`table().rows.length`),4)
  assert.deepEqual(position(), [2,2,true])
  tableMenu('Delete','deleteRows')
  check(2,1,2,170)
  assert.equal(browser('errors'), '')
})

test('Quire splits columns inside row gaps and keeps offsets with the split table', t => {
  openTable(t)
  const result = evaluate(`(async () => {
    const {newDoc,createTable,tableGrid,removeTableColumn,writeDocx,readDocx} = await import('/src/engine.ts')
    const {splitCellDown} = await import('/src/services/tables.ts')
    const {documentCommands,locate} = await import('/src/services/documentCommands.ts')
    const doc = newDoc(), table = createTable(3,5)
    table.widths = [60,70,80,90,100]
    table.rowGridBefore = [0,2,2]
    table.rowGridAfter = [0,1,1]
    for (const r of [1,2]) {
      table.rows[r] = [{paras:table.rows[r][0].paras,gridSpan:2,vMerge:r===1?'restart':'continue'}]
    }
    doc.blocks.unshift(table)
    const snapshot = t => [t.rowGridBefore?.slice(),t.rowGridAfter?.slice(),tableGrid(t).map(row => row.map(e => [e.start,e.span,e.rowSpan]))]
    const split = [splitCellDown(table,0,0,0.5),splitCellDown(table,0,5,0.5)]
    const expanded = snapshot(table)
    removeTableColumn(table,6)
    removeTableColumn(table,0)
    const restored = snapshot(table)
    const loc = locate(doc, table.rows[1][0].paras[0].id)
    documentCommands.splitTable({doc,loc,selection:''})
    const saved = await readDocx(new Uint8Array(await (await writeDocx(doc)).arrayBuffer()))
    return [split,expanded,restored,saved.doc.blocks.filter(b=>b.kind==='tbl').map(snapshot)]
  })()`)
  const [split,expanded,restored,tables] = result
  assert.deepEqual(split,[true,true])
  assert.deepEqual(expanded.slice(0,2),[[0,3,3],[0,2,2]])
  assert.deepEqual(restored.slice(0,2),[[0,2,2],[0,1,1]])
  assert.deepEqual(restored[2].slice(1),[[[2,2,2]],[[2,2,0]]])
  assert.equal(tables[0][2].length,1)
  assert.deepEqual(tables[1],[[2,2],[1,1],[[[2,2,2]],[[2,2,0]]]])
  assert.equal(browser('errors'), '')
})

test('Quire shift cells uses rectangular ranges through merged-cell DOCX round trips', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col table')
  const result = evaluate(`(async () => {
    const {newDoc, createTable, tableGrid} = await import('/src/engine.ts')
    const {documentCommands, locate} = await import('/src/services/documentCommands.ts')
    const {mergeTableRange} = await import('/src/services/tables.ts')
    const {writeDocx, readDocx} = await import('/src/engine.ts')
    const text = cell => cell.paras.flatMap(p => p.runs).map(r => r.text || '').join('')
    const make = () => {
      const doc = newDoc()
      const table = createTable(4, 4)
      table.widths = [65, 80, 90, 110]
      table.rows.forEach((row, r) => row.forEach((cell, c) => cell.paras[0].runs.push({text: String(r * 4 + c + 1)})))
      mergeTableRange(table, 0, 0, 1, 1)
      doc.blocks.unshift(table)
      return {doc, table}
    }
    const run = async (command, mode, range, repeats = 1) => {
      const {doc, table} = make()
      const loc = locate(doc, table.rows[range.r0][0].paras[0].id)
      for (let i = 0; i < repeats; i++) documentCommands[command]({doc, loc, range: {table, ...range}, selection: '', arg: mode})
      const saved = await readDocx(new Uint8Array(await (await writeDocx(doc)).arrayBuffer()))
      const reopened = saved.doc.blocks.find(block => block.kind === 'tbl')
      return {
        rows: reopened.rows.length,
        grid: reopened.widths.length,
        widths: reopened.widths,
        text: reopened.rows.map(row => row.map(text)),
        spans: tableGrid(reopened).map(row => row.map(entry => [entry.start, entry.span, entry.rowSpan, entry.cell.vMerge || ''])),
      }
    }
    return {
      right: await run('insertCells', 'right:1', {r0: 0, r1: 1, c0: 0, c1: 1}),
      twice: await run('insertCells', 'right:1', {r0: 0, r1: 1, c0: 0, c1: 1}, 2),
      down: await run('insertCells', 'down:1', {r0: 1, r1: 2, c0: 1, c1: 2}),
      left: await run('deleteCells', 'left', {r0: 0, r1: 1, c0: 0, c1: 1}),
      up: await run('deleteCells', 'up', {r0: 1, r1: 2, c0: 1, c1: 2}),
    }
  })()`)
  assert.deepEqual(result.twice.widths, [65, 80, 90, 110, 110, 110, 110, 110])
  assert.deepEqual(result.twice.spans[0][4], [4, 2, 2, 'restart'])
  assert.deepEqual(result.right.widths, [65, 80, 90, 110, 110, 110])
  assert.deepEqual(result.right.spans[0].slice(0, 2), [[0, 1, 1, ''], [1, 1, 1, '']])
  assert.deepEqual(result.left.text[0], ['3', '4'])
  assert.deepEqual(result.down.text.slice(2).map(row => row[2]), ['', '7', '11', '15'])
  assert.deepEqual(result.up.text.slice(2).map(row => row[2]), ['', ''])
  assert.deepEqual(result.right.spans[0].slice(2, 4), [[2, 2, 2, 'restart'], [4, 1, 1, '']])
  assert.equal(result.down.rows, 6)
  assert.equal(result.left.rows, 4)
  assert.equal(result.left.grid, 4)
  assert.equal(result.up.rows, 4)
  assert.equal(browser('errors'), '')
})

test('Quire Split Table keeps the separator before the second table and focuses it', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col table')
  const check = evaluate(`(async () => {
    const {newDoc, createTable} = await import('/src/engine.ts')
    const {documentCommands, locate} = await import('/src/services/documentCommands.ts')
    const run = row => {
      const doc = newDoc()
      const table = createTable(3, 2)
      doc.blocks.unshift(table)
      const loc = locate(doc, table.rows[row][0].paras[0].id)
      const result = documentCommands.splitTable({doc, loc, selection: ''})
      return {
        result,
        blocks: doc.blocks.map(block => block.kind),
        tables: doc.blocks.filter(block => block.kind === 'tbl').map(block => block.rows.length),
        separator: doc.blocks.findIndex(block => block.kind === 'p')
      }
    }
    return [run(0), run(1), run(2)]
  })()`)
  assert.deepEqual(check.map(item => item.blocks), [['p','tbl','p'],['tbl','p','tbl','p'],['tbl','p','tbl','p']])
  assert.deepEqual(check.map(item => item.tables), [[3],[1,2],[2,1]])
  assert.deepEqual(check.map(item => item.separator), [0,1,1])
  assert.ok(check.every(item => item.result.startsWith('__LOCATE__')))
  assert.equal(browser('errors'), '')
})

test('Quire toolbar splits only the selected cell and merges a reversed rectangle', t => {
  openTable(t, 'eraser')
  browser('press', 'Escape')
  browser('eval', `document.querySelector('.pg-col').focus(); getSelection().collapse(table().rows[0].cells[0].querySelector('.p'), 0)`)
  browser('click', 'button[data-cmd=splitCells]')
  browser('click', '[role=dialog] button[type=submit]')
  const split = savedContent()
  assert.deepEqual(split.grid, [96,96,192,192])
  assert.deepEqual(split.rows[1][0], ['',2,'Find and Replace'])
  browser('press', 'Control+z')
  browser('eval', `document.querySelector('.pg-col').focus(); getSelection().setBaseAndExtent(table().rows[1].cells[1].querySelector('.p'),1,table().rows[0].cells[0].querySelector('.p'),0)`)
  browser('click', 'button[data-cmd=mergeCells]')
  const merged = savedContent()
  assert.deepEqual(merged.cell, ['Feature','Menu','Find and Replace','Edit'])
  assert.deepEqual(merged.rows[1], [['continue',2,''],['',1,'Ctrl+H']])
  browser('press', 'Control+s')
  assert.deepEqual(evaluate(`(async () => {
    const {readDocx} = await import('/src/engine.ts')
    const {pkg} = await readDocx(new Uint8Array(await (await window.download).arrayBuffer()))
    window.resetDownload()
    const xml = new DOMParser().parseFromString(pkg.text('word/document.xml'),'application/xml')
    return Array.from(xml.getElementsByTagName('w:tr')).slice(0,2).map(r => {
      const cell = r.getElementsByTagName('w:tc')[0]
      return ['w:tcW','w:gridSpan','w:vMerge'].map(tag => cell.getElementsByTagName(tag)[0].getAttribute(tag === 'w:tcW' ? 'w:w' : 'w:val'))
    })
  })()`), [['5760','2','restart'],['5760','2',null]])
  assert.deepEqual(evaluate('Array.from(table().rows[0].cells, c => [c.rowSpan,c.colSpan])'), [[2,2],[1,1]])
  browser('press', 'Control+z')
  assert.deepEqual(savedContent().cell, ['Feature'])
  assert.equal(browser('errors'), '')
})

test('Quire expands a partial selection upward and splits both rows of the merged rectangle', t => {
  openTable(t, 'eraser')
  browser('press', 'Escape')
  const merge = (r1, c1, r2, c2) => {
    browser('eval', `(() => {
      const p = (r,c) => table().rows[r].cells[c].querySelector('.p')
      document.querySelector('.pg-col').focus()
      getSelection().setBaseAndExtent(p(${r2},${c2}),1,p(${r1},${c1}),0)
    })()`)
    browser('click', 'button[data-cmd=mergeCells]')
  }
  merge(0,1,1,1)
  assert.equal(evaluate('table().rows[0].cells[1].rowSpan'), 2)
  merge(1,0,1,1)
  const merged = savedContent()
  assert.deepEqual(merged.cell, ['Feature','Menu','Edit','Shortcut','Find and Replace','Ctrl+H'])
  assert.deepEqual(merged.rows[1], [['continue',3,'']])
  browser('eval', `document.querySelector('.pg-col').focus(); getSelection().collapse(table().rows[0].cells[0].querySelector('.p'),0)`)
  browser('click', 'button[data-cmd=splitCells]')
  browser('click', '[role=dialog] button[type=submit]')
  const split = savedContent()
  assert.deepEqual(split.grid, [192,96,96,192])
  assert.deepEqual(split.rows[0], [['restart',2,'Feature'],['restart',2,merged.cell.slice(1).join('')]])
  assert.deepEqual(split.rows[1], [['continue',2,''],['continue',2,'']])
  assert.deepEqual(split.rows[2].map(c => c[1]), [1,2,1])
  browser('press', 'Control+z')
  assert.deepEqual(savedContent().rows, merged.rows)
  browser('press', 'Control+y')
  assert.deepEqual(savedContent().rows, split.rows)
  assert.equal(browser('errors'), '')
})

test('Quire pencil divides a vertical merge without moving the original text', t => {
  openTable(t, 'eraser')
  stroke(0, 'bottom')
  browser('click', '#tb-tables button[data-cmd=drawTable]')
  stroke(0, 'center', 0, 14)
  const result = savedContent()
  assert.deepEqual(result.cell, ['Feature','Find and Replace'])
  assert.deepEqual(result.rows[0].slice(0,2), [['restart',1,'FeatureFind and Replace'],['restart',1,'']])
  assert.deepEqual(result.rows[1].slice(0,2), [['continue',1,''],['continue',1,'']])
  assert.deepEqual(evaluate('Array.from(table().rows[0].cells,c=>c.rowSpan)'), [2,2,1,1])
  assert.deepEqual(evaluate(`(async () => {
    const {createTable,splitCellDown} = await import('/src/services/tables.ts')
    const t = createTable(2,2)
    t.widths = [1439/15,1441/15]
    t.rows[0] = [{ ...t.rows[0][0], gridSpan: 2 }]
    splitCellDown(t,0,0,0.5)
    return [t.widths.map(w => Math.round(w*15)),t.rows[0].map(c => Math.round(c.width*15))]
  })()`), [[1439,1441],[1439,1441]])
  assert.equal(browser('errors'), '')
})

test('Quire Draw Table cancels a drag and inserts one cell after the targeted paragraph', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col td')
  browser('click', 'button[data-cmd=tb_tables]')
  const draw = 'button[data-cmd=drawTable]'
  const drag = cancel => {
    browser('click', draw)
    const [x,y] = evaluate(`(() => {
      const p = document.querySelector('.pg-col > .p')
      p.scrollIntoView({block:'center'})
      const r = p.getBoundingClientRect()
      return [Math.round(r.right-10),Math.round(r.top+r.height/2)]
    })()`)
    browser('mouse', 'move', String(x), String(y))
    browser('mouse', 'down')
    browser('mouse', 'move', String(x-192), String(y+48))
    if (cancel) browser('press', 'Escape')
    browser('mouse', 'up')
  }
  const count = () => evaluate(`document.querySelectorAll('.pg-col table').length`)
  drag(true)
  assert.equal(count(), 1)
  drag(false)
  assert.equal(count(), 2)
  assert.deepEqual(evaluate(`Array.from(document.querySelectorAll('.pg-col > .p:first-child + table'), t => [t.rows.length,t.rows[0].cells.length])`), [[1,1]])
  browser('press', 'Control+z')
  assert.equal(count(), 1)
  browser('press', 'Control+y')
  assert.equal(count(), 2)
  browser('eval', `window.resetDownload = () => {
    window.download = new Promise(resolve => { URL.createObjectURL = blob => { resolve(blob); return 'blob:captured' } })
  }; resetDownload(); HTMLAnchorElement.prototype.click = () => {}`)
  browser('press', 'Control+s')
  assert.deepEqual(evaluate(`(async () => {
    const {readDocx,writeDocx} = await import('/src/engine.ts')
    let blob = await window.download
    const sizes = []
    for (let i=0;i<2;i++) {
      const {doc,pkg} = await readDocx(new Uint8Array(await blob.arrayBuffer()))
      const table = doc.blocks[1]
      sizes.push([table.widths[0],table.autoFit,table.rowHeights?.[0]])
      if (!i) blob = await writeDocx(doc,{pkg})
    }
    return sizes
  })()`), Array(2).fill([192,'fixed',{px:48,rule:'atLeast'}]))
  assert.equal(evaluate(`document.querySelector('.pg-col table tr').offsetHeight`), 48)
  assert.equal(browser('errors'), '')
})

test('Quire selection states, numbering and Replace All keep the document structure', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col td .p')
  browser('eval', `window.pick = selector => {
    const p = document.querySelector(selector)
    p.closest('.pg-col').focus()
    getSelection().selectAllChildren(p)
  };window.button = id => document.querySelector('button[data-cmd=' + id + ']')`)
  assert.equal(evaluate(`button('cut').disabled`), true)
  browser('eval', `pick('.pg-col td .p')`)
  assert.deepEqual(evaluate(`[button('cut').disabled, button('mergeCells').disabled]`), [false, false])
  browser('eval', `(() => {
    const menu = [...document.querySelectorAll('button')].find(button => button.textContent?.trim() === 'Table')
    menu?.click()
    const item = [...document.querySelectorAll('[role=menuitem],button')].find(element => element.textContent?.trim() === 'Column')
    item?.click()
  })()`)
  assert.equal(evaluate(`window.getSelection().toString().includes('Feature')`), true)
  assert.equal(evaluate(`window.getSelection().toString().includes('Welcome')`), false)
  browser('eval', `pick('.pg-col .p')`)
  assert.deepEqual(evaluate(`[button('bold').ariaPressed, button('alignCenter').ariaPressed, button('mergeCells').disabled]`), ['true', 'true', true])
  browser('click', 'button[data-cmd=numbering]')
  assert.equal(evaluate(`button('numbering').ariaPressed`), 'true')
  assert.match(evaluate(`document.querySelector('.pg-col .p').textContent`), /^1\. Welcome/)
  browser('click', 'button[data-cmd=numbering]')
  browser('press', 'Control+h')
  browser('click', '.dlg-body .row:first-child input')
  browser('keyboard', 'type', 'feature')
  browser('fill', '.dlg-body .row:nth-child(2) input', 'Capability')
  browser('click', '.dlg-body .tp-btns button:nth-child(3)')
  browser('press', 'Escape')
  assert.equal(evaluate(`document.querySelector('.pg-col td .p').textContent`), 'Capability')
  assert.equal(evaluate(`document.querySelector('.pg-col .p').textContent`), 'Welcome to Quire')
  browser('press', 'Control+z')
  assert.equal(evaluate(`document.querySelector('.pg-col td .p').textContent`), 'Feature')
  assert.equal(browser('errors'), '')
})

test('RWord keeps input, history, and split buttons in sync', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col .p')
  const initial = evaluate(`(() => {
    window.firstPara = () => document.querySelector('.pg-col .p')
    window.placeCaret = () => {
      const p = firstPara()
      p.closest('.pg-col').focus()
      getSelection().collapse(document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode(), 3)
    }
    placeCaret()
    return firstPara().textContent
  })()`)
  const state = (text, undo, redo) => {
    assert.deepEqual(evaluate(`[firstPara().textContent, ...['undo','redo'].flatMap(id =>
      Array.from(document.querySelectorAll('.tb-split[data-cmd=' + id + '] button'), b => !b.disabled))]`),
    [text, undo, undo, redo, redo])
  }
  const inserted = value => initial.slice(0, 3) + value + initial.slice(3)
  state(initial, false, false)
  browser('press', 'x')
  browser('press', 'y')
  state(inserted('xy'), true, false)
  browser('click', 'button[data-cmd=undo]')
  state(inserted('x'), true, true)
  browser('press', 'Control+z')
  state(initial, false, true)
  browser('press', 'Control+y')
  state(inserted('x'), true, true)
  browser('eval', 'placeCaret()')
  browser('press', 'a')
  state(inserted('ax'), true, false)
  browser('click', '.tb-split[data-cmd=undo] .tb-dd')
  browser('click', '.menu .style-list button:nth-child(2)')
  state(initial, false, true)
  browser('click', 'button[data-cmd=showMarks]')
  assert.deepEqual(evaluate(`[document.querySelector('button[data-cmd=showMarks]').ariaPressed,
    document.querySelector('#pages').classList.contains('marks')]`), ['true', true])
  assert.equal(browser('errors'), '')
})


test('Quire pastes plain text into the model and undo restores the prior content', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col .p')
  browser('eval', `(() => {
    const p = document.querySelector('.pg-col .p')
    p.closest('.pg-col').focus()
    getSelection().collapse(document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode(), 3)
    const data = new DataTransfer()
    data.setData('text/plain', 'PASTE')
    p.closest('.pg-col').dispatchEvent(new ClipboardEvent('paste', { bubbles: true, clipboardData: data }))
    return p.textContent
  })()`)
  assert.equal(evaluate(`document.querySelector('.pg-col .p').textContent`), 'WelPASTEcome to Quire')
  browser('press', 'Control+z')
  assert.equal(evaluate(`document.querySelector('.pg-col .p').textContent`), 'Welcome to Quire')
  assert.equal(browser('errors'), '')
})

function tableMenu(group, command) {
  browser('click', '.menubar .mb-item:nth-child(7)')
  const index = {Insert: 2, Delete: 3, Select: 4}[group]
  browser('hover', `.menu > .m-item:nth-child(${index})`)
  const selector = `.menu [data-cmd=${command}]`
  assert.equal(evaluate(`!!document.querySelector('${selector}:not([aria-disabled=true])')`), true, command)
  browser('click', selector)
  if (command.endsWith('Cells')) assert.equal(evaluate(`document.querySelectorAll('[role=dialog] input[type=radio]').length`), 4, command)
}

function dragCells(r, c) {
  const points = evaluate(`(() => {
    table().scrollIntoView({block:'center'})
    return [table().rows[0].cells[0], table().rows[${r}].cells[${c}]].map(cell => {
      const rect = cell.querySelector('.p').getBoundingClientRect()
      const x = Math.round(rect.left + 8), y = Math.round(rect.top + rect.height / 2)
      return [x, y, document.elementFromPoint(x,y)?.closest('td') === cell]
    })
  })()`)
  assert.ok(points.every(p => p[2]))
  browser('mouse','move', ...points[0].slice(0,2).map(String))
  browser('mouse','down')
  browser('mouse','move', ...points[1].slice(0,2).map(String))
  browser('mouse','up')
  assert.equal(evaluate('getSelection().isCollapsed'), false)
}

test('Quire Table menu shifts a dragged range, cancels, undoes and redoes', t => {
  openTable(t)
  dragCells(0, 1)
  const selected = evaluate('getSelection().toString()')
  tableMenu('Insert', 'insertCells')
  browser('click', '[role=dialog] .tp-btns button:last-child')
  assert.equal(evaluate('getSelection().toString()'), selected)
  tableMenu('Insert', 'insertCells')
  browser('click', '[role=dialog] input[value=right]')
  browser('click', '[role=dialog] .tp-btns button:first-child')
  const row = () => savedContent().rows[0].map(cell => cell[2])
  const original = ['Feature', 'Menu', 'Shortcut']
  assert.deepEqual(row(), ['', '', ...original])
  browser('press', 'Control+z')
  assert.deepEqual(row(), original)
  browser('press', 'Control+y')
  assert.deepEqual(row(), ['', '', ...original])
  dragCells(0, 1)
  tableMenu('Delete', 'deleteCells')
  browser('click', '[role=dialog] .tp-btns button:first-child')
  assert.deepEqual(row(), original)
  browser('click', '.pg-col tr:first-child td:first-child .p')
  tableMenu('Insert', 'colRight')
  assert.deepEqual(row(), ['Feature', '', 'Menu', 'Shortcut'])
  tableMenu('Delete', 'deleteCols')
  assert.deepEqual(row(), original)
  assert.equal(browser('errors'), '')
})

test('Quire repeats selected heading rows through insertion, deletion and undo', t => {
  openTable(t)
  const toggle = () => {
    browser('click', '.menubar .mb-item:nth-child(7)')
    browser('click', '.menu [data-cmd=headingRows]')
  }
  dragCells(1, 1)
  toggle()
  assert.equal(savedContent().headerRows, 2)
  browser('click', '.pg-col tr:nth-child(2) td:first-child .p')
  tableMenu('Insert', 'rowAbove')
  assert.equal(savedContent().headerRows, 3)
  tableMenu('Delete', 'deleteRows')
  assert.equal(savedContent().headerRows, 2)
  toggle()
  assert.equal(savedContent().headerRows, 0)
  browser('press','Control+z')
  assert.equal(savedContent().headerRows, 2)
  assert.equal(browser('errors'), '')
})

test('Quire Table menu preserves multiple rows and columns and deletes the whole table', t => {
  openTable(t)
  const original = savedContent()
  dragCells(1, 1)
  tableMenu('Select', 'selectRow')
  assert.equal(evaluate(`table().querySelectorAll('td.csel').length`), 6)
  tableMenu('Insert', 'rowBelow')
  const added = savedContent().rows
  assert.equal(added.length, original.rows.length + 2)
  assert.deepEqual(added.slice(2,4).flat().map(c => c[2]), Array(6).fill(''))
  browser('press', 'Control+z')
  dragCells(0, 1)
  tableMenu('Select', 'selectCol')
  assert.deepEqual(evaluate(`Array.from(table().rows, r => Array.from(r.querySelectorAll('td.csel'), c => c.cellIndex))`), original.rows.map(() => [0,1]))
  tableMenu('Insert', 'insertCells')
  browser('click', '[role=dialog] input[value=col]')
  assert.equal(evaluate(`document.querySelector('[role=dialog] input[type=number]').valueAsNumber`), 2)
  browser('press', 'Escape')
  assert.equal(evaluate(`!!document.querySelector('[role=dialog]')`), false)
  tableMenu('Delete', 'deleteCols')
  assert.deepEqual(savedContent().rows, original.rows.map(row => row.slice(2)))
  browser('click', '.pg-col tr:first-child td:first-child .p')
  tableMenu('Select', 'selectTable')
  tableMenu('Delete', 'deleteRows')
  assert.equal(evaluate('!!table()'), false)
  browser('press', 'Control+z')
  assert.equal(savedContent().grid.length, 1)
  assert.equal(browser('errors'), '')
})

test('Quire Table menu edits one physical column and row crossing a 2x2 merge', t => {
  openTable(t, 'eraser')
  stroke(0, 'right')
  stroke(1, 'right')
  stroke(0, 'bottom')
  browser('press', 'Escape')
  const original = savedContent()
  browser('click', '.pg-col tr:nth-child(3) td:nth-child(2) .p')
  tableMenu('Select', 'selectCol')
  tableMenu('Insert', 'colLeft')
  assert.equal(savedContent().span, 3)
  browser('press', 'Control+z')
  browser('click', '.pg-col tr:nth-child(3) td:nth-child(2) .p')
  tableMenu('Select', 'selectCol')
  tableMenu('Delete', 'deleteCols')
  assert.deepEqual(savedContent().rows[0][0], ['restart', 1, original.rows[0][0][2]])
  browser('press', 'Control+z')
  browser('click', '.pg-col tr:first-child td:last-child .p')
  tableMenu('Select', 'selectRow')
  tableMenu('Delete', 'deleteCells')
  browser('click', '[role=dialog] input[value=row]')
  browser('click', '[role=dialog] .tp-btns button:first-child')
  assert.deepEqual(savedContent().rows[0][0], ['', 2, original.rows[0][0][2]])
  assert.equal(browser('errors'), '')
})
