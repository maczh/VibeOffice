import test from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import net from 'node:net';
import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { openPage } from '../../tools/ooxml/cdp.mjs';

const text = Array.from({ length: 500 }, (_, i) => `Line ${i}: natural pagination and editing.`).join(' ');

async function measure(directory, route, react) {
  const probe = net.createServer();
  await new Promise(resolve => probe.listen(0, '127.0.0.1', resolve));
  const {port} = probe.address();
  await new Promise(resolve => probe.close(resolve));
  const base = `http://127.0.0.1:${port}`;
  const root = fileURLToPath(new URL('../../', import.meta.url));
  const server = spawn('python3', ['tools/serve.py', String(port), directory], {cwd:root, stdio:'ignore'});
  let page;
  try {
    for (let i = 0; i < 40 && !await fetch(base + route).then(r => r.ok).catch(() => false); i++) await new Promise(resolve => setTimeout(resolve,100));
    page = await openPage(undefined, {url:base + route + '?lang=qps', ready:'!!window.L?.D?.doc?.main', timeout:15000, bypassServiceWorker:true});
    await page.send('Emulation.setDeviceMetricsOverride', {width:1280,height:800,deviceScaleFactor:1,mobile:false});
    await page.evaluate(`(async () => {
      await document.fonts.ready;
      if (VO.look.get() !== 'classic') VO.look.set('classic');
      const {D,app,ed} = L;
      const d = D.newDoc();
      d.main.blocks = [D.para([D.text(${JSON.stringify(text)})])];
      app.loadDoc(d,'Pagination');
      app.setView('print'); app.zoomTo(100);
      await document.fonts.ready;
      L.layout.render();
      ed.setSel(D.pos(d.main.blocks[0],0)); ed.focus();
      L.layout.scroller.scrollTop=0;
      await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
    })()`);
    const geometry = await page.evaluate(`(async () => {
      const end = performance.now() + 1500;
      const counter = () => [...L.$('#statusbar').querySelectorAll('.sb-cell')].find(el => el.textContent === '1/6');
      while ((!counter() || L.$('#tb-zoom')?.value !== '100%') && performance.now() < end) await new Promise(r => requestAnimationFrame(r));
      const app = L.$('#app').getBoundingClientRect();
      const bar = L.$('#statusbar').getBoundingClientRect();
      const count = counter()?.getBoundingClientRect();
      const combos = [...L.$('#app').querySelectorAll('.combo')].filter(el=>el.offsetWidth).map(el=>el.querySelector('input')?.value ?? el.outerHTML.slice(0,250));
      const positions = Object.fromEntries(['#main','#work','#scroller','.pg','.pg-body .p'].map(selector => {
        const b = L.$(selector).getBoundingClientRect();
        return [selector,[b.x,b.y-app.y,b.width, b.height - (selector.startsWith('#') ? app.height : 0)].map(Math.round)];
      }));
      return {positions, combos, inBar:!!count && count.top >= bar.top && count.bottom <= bar.bottom};
    })()`);
    assert.equal(geometry.inBar,true,'the page counter is inside the status bar, not over the editor');
    assert.equal(geometry.combos.length,4,'the Classic toolbar has zoom, style, font and size controls');
    assert.ok(geometry.combos.every(value => value && !value.startsWith('<')), 'each toolbar input has a current value');
    if (process.env.WORDX_SHOTS) {
      await mkdir(process.env.WORDX_SHOTS,{recursive:true});
      const {data} = await page.send('Page.captureScreenshot',{format:'png'});
      await writeFile(join(process.env.WORDX_SHOTS,react?'wordx.png':'quire.png'),Buffer.from(data,'base64'));
    }
    await page.evaluate(`L.ed.setSel(L.D.pos(L.D.doc.main.blocks[0],${text.length})); L.ed.focus()`);
    const state = () => page.evaluate(`(async () => {
      await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
      const {layout:ly, ed, D} = L;
      const p = D.doc.main.blocks[0];
      const parts = ly.frags(p.id);
      const caret = ed.caretRect(), bounds = ly.scroller.getBoundingClientRect();
      return {
        spans:parts.map(f => [+f.dataset.from,+f.dataset.to]),
        pages:ly.pages.map(pg => {const b=pg.el.getBoundingClientRect(); return [Math.round(b.width/ly.zoom),Math.round(b.height/ly.zoom)];}),
        content:(() => {
          const rendered = parts.map(f => f.textContent.replace(/\\u200b/g,'')).join('');
          const model = D.ptext(p);
          if (rendered === model) return true;
          const i = [...model].findIndex((c,i) => rendered[i] !== c);
          return [rendered.length, model.length, i, rendered.slice(i,i+50), model.slice(i,i+50)];
        })(),
        visible:!!caret && caret.top >= Math.max(0,bounds.top) && caret.bottom <= Math.min(innerHeight,bounds.bottom),
        offset:ed.readDom()?.f.o, dirty:!!D.doc.dirty
      };
    })()`);
    const baseline = await state();
    assert.ok(baseline.pages.length >= 3 && baseline.pages.length === baseline.spans.length);
    assert.equal(baseline.content,true,'fragments preserve the full paragraph');
    baseline.spans.forEach(([from,to],i) => { assert.equal(from,i ? baseline.spans[i-1][1] : 0); assert.ok(to > from); });
    assert.equal(baseline.spans.at(-1)[1],text.length);
    if (react) {
      assert.equal(baseline.visible,true,'end caret visible after natural pagination');
      assert.equal(baseline.offset,text.length);
      for (const zoom of [75,125,100]) {
        await page.evaluate(`L.app.zoomTo(${zoom})`);
        assert.deepEqual(await state(),baseline,`zoom ${zoom}% preserves pagination, caret and document state`);
        assert.equal(await page.evaluate(`L.$('#tb-zoom')?.value`),`${zoom}%`,'toolbar zoom tracks the current layout');
      }
      assert.equal(await page.evaluate(`(() => {
        L.layout.scroller.scrollTop = 0;
        L.app.zoomTo(85);
        return L.layout.scroller.scrollTop;
      })()`), 0, 'zoom while reading page one does not jump to the last-page caret');
      const boundary = baseline.spans[1][0];
      await page.evaluate(`(() => {
        L.app.zoomTo(100);
        L.ed.setSel(L.D.pos(L.D.doc.main.blocks[0],${boundary}));
        L.ed.focus();
      })()`);
      const before = await state();
      assert.equal(before.offset,boundary);
      assert.equal(before.visible,true);
      await page.send('Input.insertText',{text:'Reflow at page boundary. '.repeat(50)});
      const edited = await state();
      assert.deepEqual([edited.content,edited.visible,edited.dirty,edited.offset], [true,true,true,boundary + 'Reflow at page boundary. '.length * 50], `page boundary edit: ${JSON.stringify(edited)}`);
      assert.notDeepEqual(edited.spans,before.spans);
      await page.evaluate('L.D.undo()');
      assert.deepEqual(await state(),before,'undo restores exact fragment boundaries and caret');
    }
    assert.deepEqual(page.errors, []);
    assert.deepEqual(page.requests, []);
    return {geometry, spans:baseline.spans, pages:baseline.pages};
  } finally {
    if (page) await page.close();
    server.kill();
  }
}

test('Wordx matches classic natural pagination and survives zoom', {timeout:60000}, async () => {
  const reference = await measure('public','/quire/',false);
  assert.deepEqual(await measure('wordx/standalone','/',true),reference);
});
