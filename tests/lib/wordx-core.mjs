import assert from 'node:assert/strict';

/** Drive the real startup document, without replacing the engine or injecting a selection. */
export async function checkWordxCore(page) {
  const key = async (key, code, vk, modifiers = 0) => {
    for (const type of ['keyDown', 'keyUp']) {
      await page.send('Input.dispatchKeyEvent', { type, key, code, modifiers, windowsVirtualKeyCode: vk, nativeVirtualKeyCode: vk });
    }
  };
  const snapshot = () => page.evaluate(`new Promise(resolve => requestAnimationFrame(() => {
    const p = L.D.firstPara(L.D.doc.main.blocks);
    const [start, end] = L.ed.range();
    const page = L.layout.pages[0].el;
    resolve({ text:L.D.ptext(p), rendered:page.querySelector('.pg-body .p').textContent.replace(/\\u200b/g, ''),
      range:[start.o, end.o], selection:window.getSelection().toString(), dirty:!!L.D.doc.dirty });
  }))`);
  assert.deepEqual(await page.evaluate(`(async () => {
    L.ed.focus();
    await new Promise(resolve => requestAnimationFrame(resolve));
    const rect = L.ed.caretRect();
    return [L.layout.pages.length, L.D.doc.main.blocks.length, L.D.ptext(L.D.firstPara(L.D.doc.main.blocks)), rect?.height > 0 && L.ed.readDom()?.f.o === 0];
  })()`), [1, 1, '', true], 'Wordx starts with a blank laid-out page and a caret');
  await page.send('Input.insertText', {text:'alpha'});
  await page.send('Input.insertText', {text:' beta'});
  await key('ArrowLeft', 'ArrowLeft', 37, 10); // Ctrl+Shift+Left
  const selected = await snapshot();
  assert.deepEqual(selected, {text:'alpha beta', rendered:'alpha beta', range:[6,10], selection:'beta', dirty:true}, 'keyboard word selection agrees with the page and model');
  await page.send('Input.insertText', {text:'delta'});
  const replaced = await snapshot();
  assert.deepEqual(replaced, {text:'alpha delta', rendered:'alpha delta', range:[11,11], selection:'', dirty:true}, 'typing replaces only the selected word');
  await key('z','KeyZ',90,2);
  assert.deepEqual(await snapshot(), selected, 'Undo restores the text and selected word');
  await key('y','KeyY',89,2);
  assert.deepEqual(await snapshot(), replaced, 'Redo restores the replacement and caret');

  const layout = () => page.evaluate(`(async () => {
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
    const {pages, scroller} = L.layout;
    const bounds = scroller.getBoundingClientRect();
    const caret = L.ed.caretRect();
    const boxes = pages.map(p => p.el.getBoundingClientRect());
    return {
      text: pages.map(p => p.el.querySelector('.pg-body').textContent.replace(/\\u200b/g, '').trim()),
      separate: boxes.every((b,i) => b.height > 0 && (!i || b.top >= boxes[i-1].bottom)),
      page: pages.findIndex(p => p.el.contains(getSelection().focusNode)) + 1,
      visible: !!caret && caret.height > 0 && caret.top >= Math.max(0,bounds.top) && caret.bottom <= Math.min(innerHeight,bounds.bottom),
    };
  })()`);
  await key('Enter','Enter',13,2);
  const split = {text:['alpha delta',''], separate:true, page:2, visible:true};
  assert.deepEqual(await layout(), split, 'Ctrl+Enter lays out a second page and scrolls to its caret');
  await page.send('Input.insertText', {text:'second page'});
  assert.deepEqual(await layout(), {...split,text:['alpha delta','second page']}, 'new text renders on the second page only');
  await key('z','KeyZ',90,2);
  assert.deepEqual(await layout(), split, 'undoing text leaves the page break intact');
  await key('z','KeyZ',90,2);
  assert.deepEqual(await layout(), {text:['alpha delta'], separate:true, page:1, visible:true}, 'undoing the page break returns the caret to page one');
  await key('y','KeyY',89,2);
  assert.deepEqual(await layout(), split, 'redo restores the page break and caret');
  await key('z','KeyZ',90,2);
  await key('z','KeyZ',90,2);
  await key('z','KeyZ',90,2);
  const initial = await snapshot();
  assert.equal(initial.dirty, false, 'undoing all edits restores the clean startup state');
  assert.deepEqual([initial.text,initial.range,await page.evaluate('L.D.canUndo()')], ['', [0,0], false], 'two undo steps return to the blank page and exhaust history');
}
