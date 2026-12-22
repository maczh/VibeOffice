import test from 'node:test';
import assert from 'node:assert/strict';
import { checkCombo } from '../lib/combo-parity.mjs';
import { spawn } from 'node:child_process';
import net from 'node:net';
import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { openPage } from '../../tools/ooxml/cdp.mjs';

async function exercise(react) {
  const probe = net.createServer();
  await new Promise(resolve=>probe.listen(0,'127.0.0.1',resolve));
  const {port} = probe.address();
  await new Promise(resolve=>probe.close(resolve));
  const url = `http://127.0.0.1:${port}/${react ? '' : 'lectern/'}?new&lang=qps`;
  const cwd = fileURLToPath(new URL('../../',import.meta.url));
  const server = spawn('python3',['tools/serve.py',String(port),react?'pptx/standalone':'public'],{cwd,stdio:'ignore'});
  let page;
  try {
    let ready = 0;
    for (let n=0;n<60 && ready<2;n++) {
      ready = await fetch(url).then(r=>r.ok ? ready+1 : 0).catch(()=>0);
      if (ready<2) await new Promise(r=>setTimeout(r,100));
    }
    assert.equal(ready,2,url);
    page = await openPage(undefined,{url,ready:'!!window.L?.ed?.canvas && !!L.pres?.slides?.length',timeout:15000,bypassServiceWorker:true});
    // Give both editors an 800px work area below the standalone host strip.
    const strip = react ? 32 : 0;
    await page.send('Emulation.setDeviceMetricsOverride',{width:1280,height:800+strip,deviceScaleFactor:1,mobile:false});
    await page.evaluate(`(async () => {
      if (VO.look.get() !== 'classic') VO.look.set('classic');
      await document.fonts.ready;
      await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
    })()`);
    const state = () => page.evaluate(`(async () => {
      await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
      const {ed,pres,txt,te}=L, slide=pres.slides[ed.idx];
      const last=slide.shapes.at(-1);
      return {slides:pres.slides.length,index:ed.idx,count:slide.shapes.length,editing:!!te.active(),
        selected:ed.sel.includes(last.id),text:last.tx ? txt.plain(last.tx) : '',
        geo:[last.x,last.y,last.w,last.h].map(Math.round)};
    })()`);
    assert.deepEqual(await page.evaluate(`(() => { const b=L.$('#app').getBoundingClientRect(); return [b.top,b.width,b.height]; })()`),[strip,1280,800]);
    const key = async (key,vk,ctrl=false) => {
      for (const type of ['keyDown','keyUp']) await page.send('Input.dispatchKeyEvent',{
        type,key,code:ctrl?'Key'+key.toUpperCase():key,windowsVirtualKeyCode:vk,nativeVirtualKeyCode:vk,modifiers:ctrl?2:0});
      return state();
    };
    const mouse = (type,x,y,buttons=0) => page.send('Input.dispatchMouseEvent',{type,x,y,buttons,button:'left',clickCount:1});
    const drag = async (x,y,dx=0,dy=0) => {
      const {left,top,scale}=await page.evaluate(`(() => { const {left,top}=L.ed.host.getBoundingClientRect(); return {left,top,scale:L.ed.scale}; })()`);
      const a=left+x*scale, b=top+y*scale;
      await mouse('mouseMoved',a,b);
      await mouse('mousePressed',a,b,1);
      if (dx || dy) for (let i=1;i<=6;i++) await mouse('mouseMoved',a+dx*scale*i/6,b+dy*scale*i/6,1);
      await mouse('mouseReleased',a+dx*scale,b+dy*scale);
    };
    const layout = async phase => {
      const result = await page.evaluate(`(async () => {
        // Greeting can start after the initial frame. Check the assistant separately in react-standalone.
        L.assistant.hide(true);
        const end = performance.now()+2500;
        const scout = L.assistant.scout();
        while (scout && !scout.hidden && performance.now()<end) await new Promise(r=>requestAnimationFrame(r));
        if (scout && !scout.hidden) throw new Error('Scout hide did not complete');
        await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
        const root = L.$('#app'), bounds = root.getBoundingClientRect();
        const box = el => {
          const b=el.getBoundingClientRect();
          return b.width ? [b.x,b.y-bounds.y,b.width,b.height].map(Math.round) : null;
        };
        return {panes:Object.fromEntries(['menurow','toolbars','leftpane','editorwrap','notes','taskpane','drawrow','statusbar'].map(id=>[id,box(L.$('#'+id))])),
          paneTabs:[...root.querySelectorAll('.lp-tab')].filter(el=>el.offsetWidth).map(box),
          footer:[...root.querySelectorAll('#viewbar .tb-btn,#drawrow .tb-btn')].filter(el=>el.offsetWidth).map(box),
          formatting:[...root.querySelectorAll('#toolbars .combo')].filter(el=>el.offsetWidth).map(el=>[box(el),el.querySelector('input').disabled,getComputedStyle(el).opacity]),
          taskWeight:[...root.querySelectorAll('.tp-title')].filter(el=>el.offsetWidth).map(el=>getComputedStyle(el).fontWeight),
          tools:[...root.querySelectorAll('.tp-tools .tb-btn')].filter(el=>el.offsetWidth).map(box),
          slide:box(L.ed.host),combos:[...root.querySelectorAll('.combo')].filter(el=>el.offsetWidth).map(el=>el.querySelector('input')?.value)};
      })()`);
      assert.equal(result.paneTabs.length,2);
      if (phase==='edited') assert.ok(result.tools.length>0 && result.tools[0][3]===22,'Drawing Tools uses compact controls');
      if (process.env.PPTX_SHOTS) {
        await mkdir(process.env.PPTX_SHOTS,{recursive:true});
        const {data}=await page.send('Page.captureScreenshot',{format:'png'});
        await writeFile(join(process.env.PPTX_SHOTS,`${react?'pptx':'lectern'}-${phase}.png`),Buffer.from(data,'base64'));
      }
      return result;
    };
    const initial = await state();
    const blank = await layout('blank');
    if (react) assert.equal(await page.evaluate(`(() => {
      const root = VO.reactDirectHost.root;
      const sentinel = document.createElement('button');
      sentinel.className = 'lp-tab';
      document.body.append(sentinel);
      const clones = [...root.querySelectorAll('style')].filter(el=>el.textContent.includes('.lp-tab {')).map(el=>el.cloneNode(true));
      try {
        document.body.append(...clones);
        return clones.length > 0 && getComputedStyle(sentinel).borderTopStyle !== 'solid';
      } finally { sentinel.remove(); clones.forEach(el=>el.remove()); }
    })()`),true,'cloning the editor styles cannot apply unscoped slide tab rules to the host');
    assert.equal(initial.slides,1,url);
    await drag(10,10);
    const added = await key('m',77,true);
    assert.deepEqual([added.slides,added.index],[2,1],url+' Ctrl+M');
    assert.equal((await key('PageUp',33)).index,0);
    assert.equal((await key('PageDown',34)).index,1);
    await page.evaluate(`L.ui.exec('drawRect')`);
    await drag(150,120,180,90);
    const shape = await state();
    assert.equal(shape.count,added.count+1,url+' '+JSON.stringify(shape));
    assert.ok(shape.selected);
    assert.ok(shape.geo[2]>150 && shape.geo[3]>70);
    await key('F2',113);
    await page.send('Input.insertText',{text:'Slide 2 notes'});
    const typed = await key('Escape',27);
    assert.equal(typed.text,'Slide 2 notes',url+' '+JSON.stringify(typed));
    assert.equal(typed.editing,false);
    assert.equal((await key('z',90,true)).text,'');
    assert.equal((await key('y',89,true)).text,typed.text);
    const [x,y,w,h] = typed.geo;
    await drag(x+w/2,y+h/2,48,24);
    const moved = await state();
    assert.ok(moved.geo[0]>x+30 && moved.geo[1]>y+10,JSON.stringify({url,typed,moved}));
    assert.deepEqual((await key('z',90,true)).geo,typed.geo);
    assert.deepEqual((await key('y',89,true)).geo,moved.geo);
    assert.deepEqual(page.errors,[]);
    assert.deepEqual(page.requests,[]);
    const edited = await layout('edited');
    const colors = await page.evaluate(`(async () => {
      const read = () => [...L.$('#app').querySelectorAll('button.tb-btn[data-cmd]')]
        .filter(el=>el.offsetWidth && L.ui.cmds[el.dataset.cmd]?.swatch)
        .map(el=>[el.dataset.cmd,getComputedStyle(el).getPropertyValue('--icon-swatch').trim(),L.ui.cmds[el.dataset.cmd].swatch()]);
      const initial = read();
      Object.assign(L.app,{lastFill:'#127ABC',lastLineColor:'#983214',lastFontColor:'#526197'});
      L.ui.refresh();
      await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
      return [initial,read()];
    })()`);
    assert.ok(colors[0].length>=3,JSON.stringify(colors));
    for (const group of colors) for (const [cmd,actual,expected] of group) assert.equal(actual,expected,`${url} ${cmd}: ${JSON.stringify(colors)}`);
    assert.notDeepEqual(colors[0],colors[1]);
    if (react) {
      const ribbon = await page.evaluate(`(async () => {
        VO.look.set('paper2016');
        const end = performance.now()+2500;
        do {
          await new Promise(r=>requestAnimationFrame(r));
          const buttons = [...document.querySelectorAll('.vibeoffice-react-ribbon button[data-cmd]')]
            .filter(el=>el.offsetWidth && L.ui.cmds[el.dataset.cmd]?.swatch);
          if (buttons.length) return buttons.map(el=>[el.dataset.cmd,getComputedStyle(el).getPropertyValue('--icon-swatch').trim(),L.ui.cmds[el.dataset.cmd].swatch()]);
        } while (performance.now()<end);
        return [];
      })()`);
      assert.ok(ribbon.length,'Paper 2016 exposes live color tools');
      for (const [cmd,actual,expected] of ribbon) assert.equal(actual,expected,cmd);
      assert.deepEqual(page.errors,[]);
    }
    await checkCombo(page,react?'pptx-ribbon':'lectern');
    return {initial,added,shape,typed,moved,blank,edited,colors};
  } finally {
    if (page) await page.close();
    server.kill();
  }
}

test('PPTX matches classic slide navigation, shape creation, text, drag and history',{timeout:60000},async()=>{
  const reference = await exercise(false);
  assert.deepEqual(await exercise(true),reference);
});
