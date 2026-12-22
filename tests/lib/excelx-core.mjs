import assert from 'node:assert/strict';

/** Exercise the real grid, React formula bar and the engine's calculation chain. */
export async function checkExcelxCore(page) {
  const key = async (key, code, vk, modifiers = 0, text = '') => {
    for (const type of ['keyDown','keyUp']) {
      await page.send('Input.dispatchKeyEvent', {type, key, code, modifiers, windowsVirtualKeyCode:vk,
        nativeVirtualKeyCode:vk, ...(type === 'keyDown' && text ? {text} : {})});
    }
  };
  const snapshot = () => page.evaluate(`(async () => {
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
    const {grid,app,editor} = L;
    const {r,c} = grid.sel();
    const row = [0,1,2].map(i => grid.sheet().get(0,i));
    return {cell:L.formula.cellName(r,c), name:app.nameBox.value, active:editor.active,
      bar:editor.formulaBar.value, values:row.map(x => x?.v ?? null), formulas:row.map(x => x?.f || null)};
  })()`);
  const clickCell = async (r,c) => {
    const point = await page.evaluate(`(() => {
      const g=L.grid, b=g.canvas.getBoundingClientRect(), cell=g.cellRect(${r},${c});
      const x = b.left + cell.x + cell.w/2, y = b.top + cell.y + cell.h/2;
      return {x,y,hit:document.elementFromPoint(x,y)?.id};
    })()`);
    assert.ok(point.x > 0 && point.y > 0, JSON.stringify(point));
    for (const type of ['mousePressed','mouseReleased']) await page.send('Input.dispatchMouseEvent', {type,x:point.x,y:point.y,button:'left',clickCount:1});
  };
  const empty = {cell:'A1',name:'A1',active:false,bar:'',values:[null,null,null],formulas:[null,null,null]};
  assert.deepEqual(await snapshot(),empty,'new workbook starts with a blank A1');
  await clickCell(0,0);
  await key('2','Digit2',50,0,'2');
  await key('Tab','Tab',9);
  assert.deepEqual(await snapshot(),{...empty,cell:'B1',name:'B1',values:[2,null,null]},'typing in the grid and Tab commits A1 and advances to B1');
  const formula = async (text, commit) => {
    await page.evaluate('L.editor.formulaBar.focus()');
    await page.send('Input.insertText',{text});
    assert.equal(await page.evaluate('L.editor.text()'),text,'formula bar and cell editor agree');
    await key(commit,commit,commit === 'Tab' ? 9 : 13);
  };
  await formula('=A1*3','Tab');
  await formula('=SUM(A1:B1)','Enter');
  const chain = {...empty,cell:'C2',name:'C2',values:[2,6,8],formulas:[null,'A1*3','SUM(A1:B1)']};
  assert.deepEqual(await snapshot(),chain,'Enter advances after a two-level dependency chain');
  await clickCell(0,0);
  await key('5','Digit5',53,0,'5');
  await key('Enter','Enter',13);
  const changed = await snapshot();
  assert.deepEqual(changed,{...chain,cell:'A2',name:'A2',values:[5,15,20]},'replacing A1 recalculates both dependents');
  await key('z','KeyZ',90,2);
  assert.deepEqual((await snapshot()).values,chain.values,'Ctrl+Z recalculates the prior chain');
  await key('y','KeyY',89,2);
  assert.deepEqual((await snapshot()).values,changed.values,'Ctrl+Y recalculates the replacement');
  await clickCell(0,2);
  assert.deepEqual(await snapshot(),{...changed,cell:'C1',name:'C1',bar:'=SUM(A1:B1)'},'selecting C1 shows the source formula, not its calculated value');
  await key('ArrowLeft','ArrowLeft',37);
  const b1 = {...changed,cell:'B1',name:'B1',bar:'=A1*3'};
  assert.deepEqual(await snapshot(),b1,'ArrowLeft selects B1 and refreshes both React inputs');
  await key('9','Digit9',57,0,'9');
  await key('Escape','Escape',27);
  assert.deepEqual(await snapshot(),b1,'Escape restores the formula rather than committing a replacement');

  // Use Chromium clipboard events with isolated payloads, leaving the system clipboard untouched.
  const copied = await page.evaluate(`(() => {
    const clipboardData = new DataTransfer();
    const event = new ClipboardEvent('copy',{clipboardData,bubbles:true,cancelable:true});
    document.activeElement.dispatchEvent(event);
    return {handled:event.defaultPrevented, text:clipboardData.getData('text/plain'), html:clipboardData.getData('text/html')};
  })()`);
  assert.equal(copied.handled,true);
  assert.equal(copied.text.trim(),'15');
  assert.match(copied.html,/excelx-clip/);
  await key('ArrowRight','ArrowRight',39);
  await key('ArrowRight','ArrowRight',39);
  assert.equal((await snapshot()).cell,'D1');
  assert.equal(await page.evaluate(`(() => {
    const clipboardData = new DataTransfer();
    clipboardData.setData('text/plain',${JSON.stringify(copied.text)});
    clipboardData.setData('text/html',${JSON.stringify(copied.html)});
    const event = new ClipboardEvent('paste',{clipboardData,bubbles:true,cancelable:true});
    document.activeElement.dispatchEvent(event);
    return event.defaultPrevented;
  })()`),true);
  const pasted = () => page.evaluate(`(() => {const c=L.grid.sheet().get(0,3); return [c?.f ?? null,c?.v ?? null];})()`);
  assert.deepEqual(await pasted(),['C1*3',60],'internal paste translates relative formula references and calculates D1');
  await key('Escape','Escape',27);
  await key('z','KeyZ',90,2);
  assert.deepEqual(await pasted(),[null,null],'undo removes only the pasted formula');
  await key('y','KeyY',89,2);
  assert.deepEqual(await pasted(),['C1*3',60],'redo restores the translated formula');
  await clickCell(0,0);
  await key('7','Digit7',55,0,'7');
  await key('Enter','Enter',13);
  assert.deepEqual((await snapshot()).values,[7,21,28]);
  assert.deepEqual(await pasted(),['C1*3',84],'redo restores the live dependency graph, not just cached results');
  const switching = await page.evaluate(`(async () => {
    const {app,ui,grid} = L;
    const {msg} = ui, {discard} = VO;
    let answer, discarded = false;
    try {
      ui.msg = () => new Promise(resolve => { answer = resolve; });
      VO.discard = () => { discarded = true; };
      const pending = app.closeWorkbook();
      app.newWorkbook();
      const fresh = grid.wb;
      const blank = fresh.sheets.length === (app.opts.sheetsInNew || 3) && fresh.sheets.every(s => !s.get(0,0));
      answer(1);
      const closed = await pending;
      return {blank, closed, discarded, count:app.books.length, fresh:grid.wb === fresh};
    } finally { ui.msg = msg; VO.discard = discard; }
  })()`);
  assert.deepEqual(switching,{blank:true,closed:false,discarded:false,count:2,fresh:true},'a stale close prompt cannot discard the edited workbook or close the new one');
  await key('8','Digit8',56,0,'8');
  const pending = await page.evaluate(`(async () => {
    const {app,ui,grid} = L;
    const {msg,compatibility} = ui, {saveFile} = L;
    let prompted = false, writes = 0;
    try {
      ui.msg = async () => {prompted = true; return 2;};
      const closed = await app.closeWorkbook();
      const value = grid.sheet().get(0,0)?.v;
      L.saveFile = async () => { writes++; return 'saved'; };
      ui.compatibility = async () => { app.switchBook(0); return []; };
      const saved = await app.save();
      return {closed,prompted,value,writes,saved};
    } finally { ui.msg = msg; ui.compatibility = compatibility; L.saveFile = saveFile; }
  })()`);
  assert.deepEqual(pending,{closed:false,prompted:true,value:8,writes:0,saved:false},'an unfinished cell is committed before prompting and switching before write prevents a cross-book save');
  assert.deepEqual(await pasted(),['C1*3',84],'returning to the first workbook restores its calculated cells');

  await page.evaluate(`L.dlg.find('find'); L.dlg.reactFindAction('set','what','3'); L.dlg.reactFindAction('all')`);
  const selection = () => page.evaluate(`(async () => {
    await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
    const rows = [...document.querySelectorAll('.excelx-find-dialog__results tbody tr')];
    return rows.map(row=>{
      const td = row.cells[3], b = td.getBoundingClientRect();
      const x = b.left+b.width/2, y = b.top+b.height/2;
      return {x,y,hit:td.contains(document.elementFromPoint(x,y)),cell:td.textContent,
        selected:row.classList.contains('on'),background:getComputedStyle(td).backgroundColor};
    });
  })()`);
  const rows = await selection();
  assert.deepEqual(rows.map(r=>r.cell),['$B$1','$D$1']);
  for (const {x,y,hit,cell} of rows) {
    assert.ok(hit,'the result is not covered by the worksheet');
    for (const type of ['mousePressed','mouseReleased']) await page.send('Input.dispatchMouseEvent',{type,x,y,button:'left',clickCount:1});
    await page.send('Input.dispatchMouseEvent',{type:'mouseMoved',x:1,y:1});
    const after = await selection();
    assert.equal((await snapshot()).cell,cell.replaceAll('$',''));
    assert.deepEqual(after.filter(r=>r.selected).map(r=>r.cell),[cell],'only the clicked result stays selected after pointer exit');
    assert.notEqual(after[0].background,after[1].background);
  }
  await page.evaluate(`L.dlg.reactFindAction('all')`);
  assert.deepEqual((await selection()).map(r=>r.selected),[false,false],'a new search clears the selection');
  await page.evaluate(`L.dlg.reactFindAction('close')`);
}
