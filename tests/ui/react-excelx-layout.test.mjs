import test from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { mkdir, writeFile } from 'node:fs/promises';
import net from 'node:net';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { openPage } from '../../tools/ooxml/cdp.mjs';

async function measure(react) {
  const probe = net.createServer();
  await new Promise(resolve => probe.listen(0,'127.0.0.1',resolve));
  const {port} = probe.address();
  await new Promise(resolve => probe.close(resolve));
  const url = `http://127.0.0.1:${port}/${react ? '' : 'ledger/'}?lang=qps`;
  const cwd = fileURLToPath(new URL('../../',import.meta.url));
  const server = spawn('python3',['tools/serve.py',String(port),react?'excelx/standalone':'public'],{cwd,stdio:'ignore'});
  let page;
  try {
    for (let n=0;n<40 && !await fetch(url).then(r=>r.ok).catch(()=>false);n++) await new Promise(resolve=>setTimeout(resolve,100));
    page = await openPage(undefined,{url,ready:'!!window.L?.grid?.wb?.sheets?.length',timeout:15000,bypassServiceWorker:true});
    await page.send('Emulation.setDeviceMetricsOverride',{width:1280,height:800,deviceScaleFactor:1,mobile:false});
    const result = await page.evaluate(`(async () => {
      if (VO.look.get() !== 'classic') VO.look.set('classic');
      const {grid,app,ops} = L;
      app.newWorkbook();
      const sh=grid.sheet();
      ops.tx(grid.wb,'Layout fixture',()=>{
        [['Units','Price','Total'],['12','5','=A2*B2'],['8','10','=A3*B3']].forEach((row,r)=>row.forEach((v,c)=>ops.enter(sh,r,c,v)));
      });
      grid.select(1,2); grid.focus();
      await document.fonts.ready;
      const bar = () => L.$('#react-fbar textarea') || L.$('#fbinput');
      const name = () => L.$('#react-namebox input') || L.$('#namebox');
      const end = performance.now()+2000;
      do { await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r))); }
      while ((bar()?.value!=='=A2*B2' || name()?.value!=='C2') && performance.now()<end);
      const bounds = L.$('#app').getBoundingClientRect();
      const rect = el => {
        const b=el.getBoundingClientRect();
        return [b.x,b.y-bounds.top,b.width,b.height].map(Math.round);
      };
      const canvas = L.$('#gridwrap canvas.gcv');
      const gridBox = canvas.getBoundingClientRect();
      const bottom = el => Math.round(bounds.bottom-el.getBoundingClientRect().bottom);
      const {x,y,w,h}=grid.cellRect(1,2);
      return {
        values:[name().value,bar().value,sh.get(1,2)?.v,sh.get(2,2)?.v],
        formula:rect(bar()),name:rect(name()),row:rect(L.$('#fbar')),
        grid:[gridBox.x,gridBox.top-bounds.top,gridBox.width,bottom(canvas)].map(Math.round),
        cell:[x,y,w,h],tabs:bottom(L.$('#tabs')),status:bottom(L.$('#statusbar')),
        combos:[...L.$('#app').querySelectorAll('.combo')].filter(el=>el.offsetWidth).map(el=>el.querySelector('input')?.value),
      };
    })()`);
    if (process.env.EXCELX_SHOTS) {
      await mkdir(process.env.EXCELX_SHOTS,{recursive:true});
      const {data}=await page.send('Page.captureScreenshot',{format:'png'});
      await writeFile(join(process.env.EXCELX_SHOTS,react?'excelx.png':'ledger.png'),Buffer.from(data,'base64'));
    }
    const point = await page.evaluate(`(() => {
      const rect = (L.$('#react-fbar textarea') || L.$('#fbinput')).getBoundingClientRect();
      return {x:rect.right-10,y:rect.top+rect.height/2};
    })()`);
    for (const type of ['mousePressed','mouseReleased']) await page.send('Input.dispatchMouseEvent',{type,...point,button:'left',clickCount:1});
    await page.send('Input.insertText',{text:'+1'});
    const editing = await page.evaluate(`(async () => {
      const input = L.$('#react-fbar textarea') || L.$('#fbinput');
      const end = performance.now()+1500;
      do { await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r))); }
      while (!L.$('.fb-ok')?.offsetWidth && performance.now()<end);
      const rect = el => {
        const b=el.getBoundingClientRect();
        return [b.x,b.y-L.$('#app').getBoundingClientRect().top,b.width,b.height].map(Math.round);
      };
      const buttons = [...L.$('#fbar').querySelectorAll('.fb-btns button')].filter(el=>el.offsetWidth);
      return {active:L.editor.active,buttons:buttons.map(rect),input:rect(input),value:input.value};
    })()`);
    assert.equal(editing.active,true);
    assert.equal(editing.buttons.length,3,'Cancel, Enter and Insert Function are visible during editing');
    if (process.env.EXCELX_SHOTS) {
      const {data}=await page.send('Page.captureScreenshot',{format:'png'});
      await writeFile(join(process.env.EXCELX_SHOTS,react?'excelx-edit.png':'ledger-edit.png'),Buffer.from(data,'base64'));
    }
    assert.deepEqual(page.errors,[]);
    assert.deepEqual(page.requests,[]);
    assert.deepEqual(result.values,['C2','=A2*B2',60,80]);
    assert.deepEqual(result.grid.slice(0,3),[0,80,1263],'worksheet canvas starts directly below the formula bar and fills the host width');
    assert.deepEqual(result.combos,['100%','Arial','10'],'toolbar controls expose their current values');
    return {...result,editing};
  } finally {
    if (page) await page.close();
    server.kill();
  }
}

test('Excelx grid, formula controls and selection match the classic spreadsheet editor', {timeout:60000}, async () => {
  const reference = await measure(false);
  assert.deepEqual(await measure(true),reference);
});
