import test from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import net from 'node:net';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { openPage } from '../../tools/ooxml/cdp.mjs';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');

test('the production React suite can edit and save Office files entirely offline', { timeout: 120000 }, async (t) => {
  const probe = net.createServer();
  await new Promise((resolve) => probe.listen(0, '127.0.0.1', resolve));
  const port = probe.address().port;
  await new Promise((resolve) => probe.close(resolve));
  const origin = `http://127.0.0.1:${port}`;
  const server = spawn('python3', [path.join(root, 'tools/serve.py'), String(port), path.join(root, 'suite/dist')], { stdio: 'ignore' });
  const previousBase = process.env.BASE;
  process.env.BASE = origin;
  let page;
  try {
    for (let attempt = 0; attempt < 80; attempt++) {
      if (await fetch(origin).then((response) => response.ok).catch(() => false)) break;
      await new Promise((resolve) => setTimeout(resolve, 100));
    }
    page = await openPage(undefined, { url: origin + '/?lang=en', timeout: 60000 });
    await page.send('Storage.clearDataForOrigin', { origin, storageTypes: 'all' });
    await page.evaluate("caches.open('legacy-vibeoffice-cache').then((cache)=>cache.put('/index.html',new Response('<!doctype html><title>stale legacy shell</title>',{headers:{'Content-Type':'text/html'}})))");
    await page.evaluate("navigator.serviceWorker.register('/sw.js', { updateViaCache: 'none' })");
    await page.evaluate("new Promise((resolve,reject)=>{const end=Date.now()+30000;const poll=()=>navigator.serviceWorker.ready.then(()=>navigator.serviceWorker.controller?resolve(true):Date.now()>end?reject(new Error('Vite worker did not control the page')):setTimeout(poll,50));poll()})");
    const cached = await page.evaluate("caches.keys().then(async(keys)=>({keys,entries:await Promise.all(['/index.html','/wordx/index.html','/excelx/index.html','/pptx/index.html'].map(async(url)=>({url,hit:!!await caches.match(url)})))}))");
    assert.ok(cached.keys.some((key) => key.startsWith('vibeoffice-react-')), `the production Vite worker creates its own cache: ${JSON.stringify(cached.keys)}`);
    assert.deepEqual(cached.entries, ['/index.html', '/wordx/index.html', '/excelx/index.html', '/pptx/index.html'].map((url) => ({ url, hit: true })), 'Start Center and all independent React editor entries are precached');
    assert.equal(await page.evaluate("caches.open('legacy-vibeoffice-cache').then((cache)=>cache.match('/index.html').then((response)=>response.text()))"), '<!doctype html><title>stale legacy shell</title>', 'the independent legacy cache remains untouched during React worker activation');
    const shortcutTargets = await page.evaluate("fetch('/manifest.webmanifest').then((response)=>response.json()).then((manifest)=>manifest.shortcuts.map((shortcut)=>{const target=new URL(shortcut.url,location.origin+'/manifest.webmanifest');return target.pathname+target.search}))");
    assert.deepEqual(shortcutTargets, ['/?new=wordx', '/?new=excelx', '/?new=pptx'], 'installed app shortcuts resolve to the React Start Center deep links rather than legacy editor pages');

    await page.send('Page.addScriptToEvaluateOnNewDocument',{source:`Object.defineProperty(window,'launchQueue',{configurable:true,value:{setConsumer(fn){window.receiveLaunch=fn}}})`});
    await page.send('Network.emulateNetworkConditions', { offline: true, latency: 0, downloadThroughput: 0, uploadThroughput: 0, connectionType: 'none' });
    await page.send('Page.navigate', { url: origin + '/?lang=en' });
    const offlineStart = await page.evaluate("new Promise((resolve)=>{const end=Date.now()+10000;const poll=()=>document.querySelector('.suite-start')?resolve({title:document.title,text:document.body.innerText}):Date.now()>end?resolve(false):setTimeout(poll,30);poll()})");
    assert.ok(offlineStart && !offlineStart.title.includes('stale legacy shell') && offlineStart.text.includes('Create File'), JSON.stringify(offlineStart));
    const waitFor = expr => page.evaluate(`new Promise(resolve=>{const end=Date.now()+8000;const poll=()=>(${expr})?resolve(true):Date.now()>end?resolve(false):setTimeout(poll,30);poll()})`);
    const settings = async () => {
      await page.evaluate(`document.querySelector('.suite-footer-links button').click()`);
      assert.ok(await waitFor(`document.querySelector('.suite-preferences[open] .suite-fonts')`));
    };
    const closeSettings = async () => {
      await page.evaluate(`document.querySelector('.suite-preferences').dispatchEvent(new Event('cancel',{cancelable:true}))`);
      assert.ok(await waitFor(`!document.querySelector('.suite-preferences')`));
    };
    await page.evaluate(`(() => {
      window.startFonts=VO.localFonts;
      window.fontCalls=0;
      Object.defineProperty(window,'queryLocalFonts',{configurable:true,value:async()=>{
        window.fontCalls++;
        if (window.fontCalls===1) throw new DOMException('Denied','NotAllowedError');
        if (window.fontCalls>2) return new Promise(resolve=>window.finishFonts=()=>resolve([{family:'Late'}]));
        return [{family:'Test Z'},{family:'Test A'},{family:'Test Z'}];
      }});
    })()`);
    await page.send('Emulation.setDeviceMetricsOverride',{width:360,height:440,deviceScaleFactor:1,mobile:false});
    await settings();
    assert.deepEqual(await page.evaluate(`(() => {
      const dialog=document.querySelector('.suite-preferences[open]'), select=dialog.querySelector('select');
      const rect=dialog.getBoundingClientRect();
      return {groups:[...dialog.querySelectorAll('legend')].map(el=>el.textContent),
        auto:select.querySelector('[value=auto]').textContent, focused:document.activeElement===select,
        zoom:dialog.innerText.includes('Ctrl and 0'), fits:rect.top>=0 && rect.bottom<=innerHeight && dialog.scrollWidth<=dialog.clientWidth};
    })()`),{groups:['Language','UI size','Fonts on this computer'],auto:'Auto (as the browser)',focused:true,zoom:true,fits:true});
    assert.equal(await page.evaluate('window.fontCalls'),0,'permission only on explicit request');
    const loadFonts = () => page.evaluate(`document.querySelector('.suite-font-load').click()`);
    await loadFonts();
    assert.ok(await waitFor(`document.querySelector('.suite-fonts [role=alert]')?.textContent.includes('permission')`));
    await loadFonts();
    assert.ok(await waitFor(`document.querySelector('.suite-font-forget')`));
    assert.deepEqual(await page.evaluate(`JSON.parse(localStorage.getItem('vibeoffice.localFonts'))`),['Test A','Test Z']);
    for (const type of ['rawKeyDown','keyUp']) await page.send('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    assert.ok(await waitFor(`!document.querySelector('.suite-preferences')`));
    await page.send('Emulation.clearDeviceMetricsOverride');
    const dir = await mkdtemp(path.join(tmpdir(),'suite-drop-'));
    t.after(() => rm(dir,{recursive:true,force:true}));
    const csv=path.join(dir,'Dropped.CSV'), unknown=path.join(dir,'Ignored.unknown');
    await writeFile(csv,'Delivery,Total\nLocal,42\n');
    const bare=path.join(dir,'csv'), prn=path.join(dir,'Report.PrN'), ppt=path.join(dir,'Old.PPT');
    await writeFile(bare,'unsupported');
    await writeFile(prn,'Branch\tCount\r\nNorth\t57\r\n');
    await writeFile(ppt,'unsupported binary format');
    await writeFile(unknown,'unsupported');
    const drag = async (type, file, x=100) => {
      await page.send('Input.dispatchDragEvent',{type,x,y:130,data:{items:[],files:[file],dragOperationsMask:1}});
      await page.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
    };
    const extensions = await page.evaluate(`document.querySelector('.suite-start input[type=file]').accept.split(',')`);
    assert.equal(new Set(extensions).size,extensions.length);
    for (const ext of ['.docx','.xlsx','.csv','.pptx','.prn','.doc','.xls','.ppt']) assert.ok(extensions.includes(ext),ext);
    await page.send('Input.dispatchDragEvent',{type:'dragEnter',x:100,y:130,data:{items:[{mimeType:'text/plain',data:'not a file'}],dragOperationsMask:1}});
    assert.equal(await page.evaluate(`!!document.querySelector('.suite-drop')`),false);
    // CDP dragCancel alone does not dispatch dragleave to the last hovered element.
    await page.send('Input.dispatchDragEvent',{type:'dragOver',x:-30,y:130,data:{items:[{mimeType:'text/plain',data:'not a file'}],dragOperationsMask:1}});
    await page.send('Input.dispatchDragEvent',{type:'dragCancel',x:-30,y:130,data:{items:[],dragOperationsMask:1}});
    await drag('dragEnter',csv);
    assert.equal(await page.evaluate(`!!document.querySelector('.suite-drop')?.offsetWidth`),true,'file entry shows the drop target');
    await drag('dragOver',csv,350);
    assert.equal(await page.evaluate(`getComputedStyle(document.querySelector('.suite-drop')).pointerEvents`),'none');
    await drag('dragOver',csv,-30);
    await drag('dragCancel',csv);
    assert.equal(await page.evaluate(`!!document.querySelector('.suite-drop')`),false,'leaving the page clears the drop target');
    for (const file of [unknown,bare,csv]) {
      await drag('dragEnter',file);
      await drag('dragOver',file);
      await drag('drop',file);
      if (file!==csv) {
        assert.equal(await page.evaluate(`!!document.querySelector('.suite-main [role=alert]') && !document.querySelector('.suite-drop')`),true);
        await page.evaluate(`document.querySelector('.suite-main [role=alert] button').click()`);
      }
    }
    assert.ok(await waitFor(`window.L?.grid?.wb && L.grid.sheet().get(1,1)?.v===42`),'local dropped CSV reaches the workbook offline');
    await page.evaluate(`document.querySelector('.suite-editor > .back').click()`);
    assert.ok(await waitFor(`document.querySelector('.suite-start')`));
    assert.deepEqual(extensions,await page.evaluate(`VO.accept().split(',')`),'picker matches every extension in the classic catalog');
    for (const file of [prn,ppt]) {
      for (const event of ['dragEnter','dragOver','drop']) await drag(event,file);
      if (file===prn) {
        assert.ok(await waitFor(`document.body.innerText.includes('North→57')`),'PRN opens the text import wizard');
        await page.evaluate(`[...document.querySelectorAll('button')].find(button=>button.textContent.trim()==='Finish').click()`);
        assert.ok(await waitFor(`window.L?.grid?.wb && L.grid.sheet().get(1,1)?.v===57`),await page.evaluate('document.body.innerText.slice(-500)'));
      } else {
        assert.ok(await waitFor(`window.L?.APP_ID==='pptx' && document.body.innerText.includes('Old.PPT') && document.body.innerText.includes('97–2003')`),await page.evaluate('document.body.innerText.slice(-500)'));
        await page.evaluate(`document.querySelector('.dlg-foot button,dialog:modal button').click()`);
      }
      await page.evaluate(`document.querySelector('.suite-editor > .back').click()`);
      assert.ok(await waitFor(`document.querySelector('.suite-start')`));
    }
    assert.ok(await page.evaluate('VO.localFonts===window.startFonts'), 'editor startup preserves the subscribed service');
    await settings();
    await loadFonts();
    await closeSettings();
    await page.evaluate('window.finishFonts()');
    assert.deepEqual(await page.evaluate('VO.localFonts.list()'),['Test A','Test Z'],'late permission result ignored after closing Settings');
    for (const [index, app] of ['wordx', 'excelx', 'pptx'].entries()) {
      if (!index) {
        await page.send('Page.navigate', { url: new URL(`./?new=${app}`, `${origin}/manifest.webmanifest`).href });
      } else {
        await page.evaluate("document.querySelector('.suite-editor > .back')?.click()");
        const closeState = await page.evaluate("new Promise((resolve)=>{const end=Date.now()+5000;const poll=()=>document.querySelector('.suite-start .app .cards button')?resolve('start'):document.querySelector('dialog:modal,.dlg[role=dialog]')?resolve('prompt'):Date.now()>end?resolve('timeout'):setTimeout(poll,30);poll()})");
        if (closeState === 'prompt') await page.evaluate("[...document.querySelectorAll('dialog:modal button,.dlg-foot button')].find((button)=>/^(?:No|否|Discard|Don’t Save|Don't Save)/.test(button.textContent.trim()))?.click()");
        const returned = await page.evaluate("new Promise((resolve)=>{const end=Date.now()+8000;const poll=()=>document.querySelector('.suite-start .app .cards button')?resolve(true):Date.now()>end?resolve({body:document.body.innerText.slice(-500),dialogs:[...document.querySelectorAll('dialog:modal,.dlg[role=dialog]')].map((dialog)=>dialog.innerText)}):setTimeout(poll,30);poll()})");
        assert.equal(returned, true, `the React Start Center returns without reloading the offline page after close state ${closeState}: ${JSON.stringify(returned)}`);
      }
      if (index) {
        const startReady = await page.evaluate("new Promise((resolve)=>{const end=Date.now()+10000;const poll=()=>document.querySelector('.suite-start .app .cards button')?resolve(true):Date.now()>end?resolve(false):setTimeout(poll,30);poll()})");
        assert.equal(startReady, true, 'the cached React Start Center returns while offline');
        t.diagnostic(`${app}: Start Center available offline`);
        await page.evaluate(`(() => [...document.querySelectorAll('.suite-start .app')].find((section)=>section.querySelector('.suite-app-mark.${app}'))?.querySelector('.cards button')?.click())()`);
      }
      const documentReady = app === 'wordx' ? '!!L.D?.doc?.main' : app === 'excelx' ? '!!L.grid?.wb?.sheets?.length' : '!!L.pres?.slides?.length';
      const ready = await page.evaluate(`new Promise((resolve)=>{const end=Date.now()+15000;const poll=()=>document.querySelector('.vibe-editor__engine #app')&&window.L?.APP_ID==='${app}'&&window.L?.app&&(${documentReady})?resolve({app:L.APP_ID,name:L.APP_NAME}):Date.now()>end?resolve(false):setTimeout(poll,50);poll()})`);
      const diagnostic = ready ? null : await page.evaluate("({url:location.href,start:!!document.querySelector('.suite-start'),body:document.body.innerText.slice(0,600),host:!!document.querySelector('.vibe-editor__engine #app'),app:window.L?.APP_ID,requests:performance.getEntriesByType('resource').slice(-20).map((entry)=>entry.name)})");
      assert.deepEqual(ready, { app, name: app === 'pptx' ? 'PPTX' : app[0].toUpperCase() + app.slice(1) }, `${app} React package opens from cached production assets while offline: ${JSON.stringify({ diagnostic, errors: page.errors })}`);
      assert.equal(await page.evaluate('location.search'), '', `${app} consumes its PWA shortcut query before mounting the editor`);
      assert.deepEqual(await page.evaluate('L.localFonts()'),['Test A','Test Z'],`${app} reads saved font families after navigation`);
      t.diagnostic(`${app}: React editor mounted offline`);

      const edited = app === 'wordx'
        ? await page.evaluate("(()=>{const paragraph=L.D.firstPara(L.D.doc.main.blocks);L.ed.edit('Offline edit',()=>L.O.insertText(L.D.pos(paragraph,L.D.plen(paragraph)),' offline',{offline:true}));return L.D.ptext(paragraph).includes('offline')})()")
        : app === 'excelx'
          ? await page.evaluate("(()=>{L.ops.tx(L.grid.wb,'Offline edit',()=>L.ops.enter(L.grid.sheet(),0,0,'Offline edit'));return L.editor.cellText(L.grid.sheet(),0,0)==='Offline edit'})()")
          : await page.evaluate("(()=>{const before=L.pres.slides.length;L.ui.exec('newSlide');return L.pres.slides.length===before+1})()");
      assert.equal(edited, true, `${app} can edit its document model while offline`);
      t.diagnostic(`${app}: document model edited offline`);
      await page.evaluate(`(() => {
        window.__offlineSaved = null;
        window.__offlineFile = null;
        window.__offlinePickerCalls = 0;
        Object.defineProperty(window, 'showSaveFilePicker', { configurable: true, value: async ({ suggestedName }) => {
          window.__offlinePickerCalls++;
          return {
            async createWritable() { return {
              async write(blob) {
                window.__offlineFile = new File([blob], suggestedName, { type: blob.type });
                window.__offlineSaved = { name: suggestedName, size: blob.size, type: blob.type, signature: Array.from(new Uint8Array(await blob.slice(0, 4).arrayBuffer())) };
              },
              async close() {}, async abort() {},
            }; },
            async getFile() { return window.__offlineFile ?? new File([], suggestedName); },
          };
        } });
      })()`);
      const writer = app === 'wordx'
        ? "L.docx.write(L.D.doc,{stats:L.app.docStats()})"
        : app === 'excelx'
          ? "L.xlsxWrite.write(L.grid.wb,{type:'xlsx'})"
          : "L.pptx.write(L.pres,{format:'pptx'})";
      const name = app === 'wordx' ? 'Offline.docx' : app === 'excelx' ? 'Offline.xlsx' : 'Offline.pptx';
      await page.evaluate(`(() => { window.__offlineSaveState='writing'; window.__offlineSavePromise=${writer}.then(async(blob)=>{window.__offlineBlob={size:blob.size,type:blob.type};window.__offlineSaveState=await VO.reactFileSave('${name}',blob)}).catch((error)=>{window.__offlineSaveState={error:String(error),stack:error?.stack}});return true; })()`);
      t.diagnostic(`${app}: OOXML writer started`);
      let saved = 'writing';
      for (let attempt = 0; attempt < 240 && saved === 'writing'; attempt++) {
        await new Promise((resolve) => setTimeout(resolve, 50));
        saved = await page.evaluate('window.__offlineSaveState');
      }
      assert.equal(saved, 'saved', `${app} saves the edited OOXML document through its local file picker while offline: ${JSON.stringify({ saved, pickerCalls: await page.evaluate('window.__offlinePickerCalls'), blob: await page.evaluate('window.__offlineBlob') })}`);
      t.diagnostic(`${app}: local file save completed offline`);
      // Read the actual picker payload, not the in-memory model or the writer promise.
      const roundTrip = await page.evaluate(`(async () => {
        const bytes = await window.__offlineFile.arrayBuffer();
        if (L.APP_ID === 'wordx') {
          const { doc } = await L.docx.read(bytes);
          return doc !== L.D.doc && L.D.ptext(L.D.firstPara(doc.main.blocks)).includes('offline');
        }
        if (L.APP_ID === 'excelx') {
          const book = await L.xlsxRead.read(new Uint8Array(bytes));
          return book !== L.grid.wb && L.editor.cellText(book.sheets[0], 0, 0) === 'Offline edit';
        }
        const deck = await L.pptx.read(bytes);
        return deck !== L.pres && deck.slides.length === L.pres.slides.length && deck.slides.length > 1;
      })()`);
      assert.equal(roundTrip, true, `${app} reads the edited content back from the file saved offline`);
      t.diagnostic(`${app}: offline OOXML round trip verified`);
      await page.evaluate(`(async()=>{
        const dir=await navigator.storage.getDirectory();
        const handle=await dir.getFileHandle('${name}',{create:true});
        const writer=await handle.createWritable();
        await writer.write(window.__offlineFile);
        await writer.close();
      })()`);
      const localWrite = await page.evaluate('window.__offlineSaved');
      assert.ok(localWrite && localWrite.name.endsWith(app === 'wordx' ? '.docx' : app === 'excelx' ? '.xlsx' : '.pptx') && localWrite.size > 100 && localWrite.signature.join(',') === '80,75,3,4', `${app} writes a non-empty ZIP-based Office document to local storage: ${JSON.stringify({ localWrite, pickerCalls: await page.evaluate('window.__offlinePickerCalls') })}`);
    }
    // Simulate only OS dispatch; the handles and offline OOXML files are real.
    await page.evaluate(`document.querySelector('.suite-editor > .back').click()`);
    await waitFor(`document.querySelector('.suite-start,dialog:modal,.dlg[role=dialog]')`);
    await page.evaluate(`[...document.querySelectorAll('dialog:modal button,.dlg-foot button')].find(button=>/^(No|否|Discard|Don’t Save|Don't Save)/.test(button.textContent.trim()))?.click()`);
    assert.ok(await waitFor(`document.querySelector('.suite-start')`),await page.evaluate(`document.body.innerText.slice(-500)`));
    assert.equal(await page.evaluate('typeof window.receiveLaunch'),'function','Start Center accepts installed file launches offline');
    await settings();
    await page.evaluate(`document.querySelector('.suite-font-forget').click()`);
    assert.ok(await waitFor(`!document.querySelector('.suite-font-forget') && !VO.localFonts.list().length && localStorage.getItem('vibeoffice.localFonts')===null`));
    await closeSettings();
    await page.send('Emulation.setDeviceMetricsOverride',{width:390,height:700,deviceScaleFactor:1,mobile:false});
    await page.evaluate(`document.querySelector('.suite-footer-links button:nth-child(2)').click()`);
    assert.ok(await waitFor(`document.querySelectorAll('.suite-look-card').length===3`));
    assert.ok(await page.evaluate(`(() => {
      const dialog=document.querySelector('.suite-preferences');
      const card=document.querySelector('.suite-look-card [data-look=paper]').closest('button');
      card.focus();
      return dialog.scrollWidth<=dialog.clientWidth && dialog.getBoundingClientRect().height<=innerHeight;
    })()`),'theme previews fit a narrow window');
    await page.send('Input.dispatchKeyEvent',{type:'keyDown',key:'Enter',code:'Enter',text:'\r',windowsVirtualKeyCode:13});
    await page.send('Input.dispatchKeyEvent',{type:'keyUp',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
    assert.ok(await waitFor(`VO.look.get()==='paper' && document.documentElement.dataset.look==='paper'`), await page.evaluate(`JSON.stringify([document.activeElement.className,VO.look.get(),document.documentElement.dataset.look])`));
    await page.evaluate(`(async()=>{
      const dir=await navigator.storage.getDirectory();
      const files=await Promise.all(['Offline.xlsx','Offline.pptx','Offline.docx'].map(name=>dir.getFileHandle(name)));
      window.receiveLaunch({files:[{getFile:async()=>{throw new Error('Handle revoked')}} , ...files.slice(0,2)]});
      window.nextLaunch=files[2];
    })()`);
    await page.evaluate(`new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))`);
    assert.ok(await page.evaluate(`!!document.querySelector('.suite-preferences[open] .suite-look-card[aria-pressed=true] [data-look=paper]') && !document.querySelector('.suite-main [role=alert]')`),'launch waits for Themes to close');
    for (const type of ['rawKeyDown','keyUp']) await page.send('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await page.send('Emulation.clearDeviceMetricsOverride');
    assert.ok(await waitFor(`document.querySelector('.suite-main [role=alert]')?.textContent.includes('Handle revoked')`));
    await page.evaluate(`document.querySelector('.suite-main [role=alert] button').click()`);
    const content = {
      excelx: `L.grid?.wb && L.editor.cellText(L.grid.wb.sheets[0],0,0)==='Offline edit'`,
      pptx: `L.pres?.slides.length>1`,
      wordx: `L.D?.doc && L.D.ptext(L.D.firstPara(L.D.doc.main.blocks)).includes('offline')`,
    };
    for (const [app,check] of Object.entries(content)) {
      assert.ok(await waitFor(`document.querySelector('[data-vibeoffice-react-shell="${app}"]') && document.title.includes('Offline') && (${check})`),`${app}: ${await page.evaluate('document.title')}`);
      if (app==='excelx') {
        await page.evaluate(`window.receiveLaunch({files:[window.nextLaunch]})`);
        assert.ok(await page.evaluate(`new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(L.APP_ID==='excelx'))))`),'additional launches do not replace the active workbook');
      }
      if (app!=='wordx') await page.evaluate(`document.querySelector('.suite-editor > .back').click()`);
    }
    t.diagnostic('offline file-launch queue delivered all three documents in order');
  } finally {
    if (page) {
      await page.send('Network.emulateNetworkConditions', { offline: false, latency: 0, downloadThroughput: -1, uploadThroughput: -1 }).catch(() => {});
      await page.send('Storage.clearDataForOrigin', { origin, storageTypes: 'all' }).catch(() => {});
      await page.close();
    }
    server.kill();
    if (previousBase === undefined) delete process.env.BASE;
    else process.env.BASE = previousBase;
  }
});
