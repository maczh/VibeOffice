import test from 'node:test';
import { checkWordxCore } from '../lib/wordx-core.mjs';
import { checkExcelxCore } from '../lib/excelx-core.mjs';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import net from 'node:net';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { openPage } from '../../tools/ooxml/cdp.mjs';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');

async function unusedPort() {
  const probe = net.createServer();
  await new Promise((resolve) => probe.listen(0, '127.0.0.1', resolve));
  const port = probe.address().port;
  await new Promise((resolve) => probe.close(resolve));
  return port;
}

test('an external React host wires its remote provider into direct editor Open and Save', { timeout: 60000 }, async () => {
  const previousBase = process.env.BASE;
  const previousCdp = process.env.CDP;
  const port = await unusedPort();
  const base = `http://127.0.0.1:${port}`;
  const server = spawn(process.execPath, [path.join(root, 'node_modules/vite/bin/vite.js'), '--config', 'tests/vite/host.vite.config.ts', '--host', '127.0.0.1', '--port', String(port), '--strictPort'], { cwd: root, stdio: 'ignore' });
  process.env.BASE = base;
  process.env.CDP ||= 'http://127.0.0.1:9223';
  let page, mountPage, errorPage;
  try {
    for (let attempt = 0; attempt < 80 && !await fetch(`${base}/tests/vite/host-fixture.html`).then((response) => response.ok).catch(() => false); attempt++) await new Promise((resolve) => setTimeout(resolve, 100));
    page = await openPage(undefined, { url: `${base}/tests/vite/host-fixture.html?lang=qps&n=77#workspace`, ready: "document.readyState === 'complete'", timeout: 20000, bypassServiceWorker: true });
    const ready = await page.evaluate(`new Promise((resolve) => { const end=Date.now()+20000; const poll=()=>{const open=[...document.querySelectorAll('button')].find((button)=>button.textContent.includes('Open host-provider sample')); open && !open.disabled ? resolve(true) : Date.now()>end ? resolve(false) : setTimeout(poll,50);}; poll(); })`);
    assert.equal(ready, true, `host fixture readiness: ${JSON.stringify({ body: await page.evaluate('document.body.innerText.slice(0,400)'), errors: page.errors })}`);
    assert.equal(await page.evaluate('document.title'), 'VibeOffice host fixture', 'mounting Wordx does not overwrite the embedding page title');
    const wordxShell = await page.evaluate("(() => ({roots:[...document.querySelectorAll('.vibe-editor__engine > .vibeoffice-legacy-root')].map((root)=>({owner:root.dataset.vibeofficeReactShell,html:root.innerHTML.slice(0,100)})),app:document.querySelector('.vibe-editor__engine > .vibeoffice-legacy-root > #app')?.outerHTML.slice(0,300)}))()");
    assert.equal(wordxShell.roots.length, 1, `Wordx host has one shell root: ${JSON.stringify(wordxShell)}`);
    assert.equal(wordxShell.roots[0].owner, 'wordx', `Wordx shell root is React-owned: ${JSON.stringify(wordxShell)}`);
    assert.match(wordxShell.app || '', /id="app" class="app"/, 'the React shell contains the engine app mount node');
    const runtimeAssets = await page.evaluate("performance.getEntriesByType('resource').map(({name})=>new URL(name).pathname).filter((pathname)=>pathname==='/wordx/runtime.json'||pathname==='/wordx/'||pathname==='/wordx/index.html')");
    assert.deepEqual(runtimeAssets, ['/wordx/runtime.json'], 'React-mounted editors fetch build-generated runtime metadata instead of parsing the legacy HTML shell');
    assert.deepEqual(await page.evaluate('({ id: L.APP_ID, name: L.APP_NAME, app: L.APP })'), { id: 'wordx', name: 'Wordx', app: 'Wordx' }, 'Wordx engine identity is independent of the embedding document metadata');
    assert.deepEqual(await page.evaluate("({ language: VO.i18n.lang, editorLanguage: VO.reactDirectHost.root.lang, hostLanguage: document.documentElement.lang, hostText: document.querySelector('#host-language-sentinel').textContent })"), { language: 'qps', editorLanguage: 'qps-ploc', hostLanguage: 'en', hostText: 'Create File' }, 'pseudo-localization is scoped to the mounted editor and does not rewrite the embedding host DOM');
    assert.deepEqual(await page.evaluate('[VO.launch, location.search, location.hash]'), [{ new: true }, '?lang=qps&n=77', '#workspace'], 'host query parameters do not renumber editor documents');
    await checkWordxCore(page);
    const earlyTabSelection = await page.evaluate(`(async () => {
      const shows = [];
      const tabs = L.ui.tabs(['First', 'Second'].map((label, index) => ({
        label, body: L.h('div'), onShow: () => shows.push(index),
      })));
      tabs.select(1);
      VO.reactDirectHost.root.append(tabs);
      const end = Date.now() + 1500;
      while (!tabs.querySelector('[role=tab]') && Date.now() < end) await new Promise(resolve => setTimeout(resolve, 10));
      const active = [...tabs.querySelectorAll('[role=tab]')].findIndex(button => button.ariaSelected === 'true');
      tabs.remove();
      while (tabs.querySelector('[role=tab]') && Date.now() < end) await new Promise(resolve => setTimeout(resolve, 10));
      tabs.select(0);
      return { active, shows };
    })()`);
    assert.deepEqual(earlyTabSelection, { active: 1, shows: [0, 1] }, 'React tabs honor selection before commit and ignore a retained action after removal');
    await page.evaluate(`window.oldSettingsCalls = 0; VO.settings.on(() => window.oldSettingsCalls++);`);
    await page.evaluate(`window.oldEngine = L; window.oldRibbon = L.ribbonUI.select; window.oldColor = L.ui.colorMenu;
      window.oldNotices = [L.ui.toast, L.ui.busy, L.ui.reactStatus];
      window.oldFileActions = [VO.reactFileOpen, VO.reactFileSave, VO.reactFileSaveAs];
      window.oldPageEvent = L.ed.reactEvent;
      oldPageEvent('compositionstart', {});
      window.debounceCalls = 0;
      window.scheduleStatus = L.debounce(() => { debounceCalls++; }, 100);
      scheduleStatus();
      window.promptResult = 'pending';
      L.ui.prompt('Pending host request').then(value => { window.promptResult = value; });
      window.busyChanges = [];
      window.trackBusy = e => busyChanges.push(e.detail.on);
      window.addEventListener('vo-busy', trackBusy);
      L.ui.busy(true)`);
    await page.evaluate(`(() => {
      const engine = window.L;
      const fonts = VO.localFonts, key = 'vibeoffice.localFonts';
      const descriptor = Object.getOwnPropertyDescriptor(window, 'queryLocalFonts');
      let resolveFonts, notices = 0, calls = 0;
      Object.defineProperty(window, 'queryLocalFonts', {configurable:true, value:() => {
        calls++;
        return calls === 1 ? new Promise(resolve => { resolveFonts = resolve; }) : [];
      }});
      fonts.subscribe(() => notices++);
      const pendingFonts = fonts.load();
      window.finishLateFonts = async () => {
        try {
          localStorage.setItem(key, '["New owner"]');
          resolveFonts([{family:'Late family'}]);
          await pendingFonts;
          const afterLoad = localStorage.getItem(key);
          fonts.forget();
          await fonts.load();
          return [afterLoad, localStorage.getItem(key), notices, calls];
        } finally {
          localStorage.removeItem(key);
          if (descriptor) Object.defineProperty(window,'queryLocalFonts',descriptor); else delete window.queryLocalFonts;
          delete window.finishLateFonts;
        }
      };
      const original = {pick: engine.pickFiles, add: engine.media.add, read: engine.readAsArrayBuffer};
      let release, writes = 0;
      engine.pickFiles = async () => [new File(['late'], 'late.png', {type:'image/png'})];
      engine.readAsArrayBuffer = () => new Promise(resolve => { release = resolve; });
      engine.media.add = () => { writes++; return 'late'; };
      const dialog = engine.dlg.fillEffects(null);
      const action = engine.dlg.reactFillEffectsAction('picture');
      window.finishLatePicture = async () => {
        try {
          release(new ArrayBuffer(4));
          await action;
          const result = await Promise.race([dialog, new Promise(resolve => setTimeout(() => resolve('timeout'), 1000))]);
          return {result, writes, released: !engine.dlg.reactFillEffectsAction};
        } finally {
          engine.pickFiles = original.pick; engine.media.add = original.add; engine.readAsArrayBuffer = original.read;
          delete window.finishLatePicture;
        }
      };
    })()`);
    const serviceTeardown = await page.evaluate(`new Promise((resolve)=>{const engine=window.L,active={toolbar:engine.ui.toolbar,button:engine.ui.button,combo:engine.ui.combo,openMenu:engine.ui.openMenu},selector=document.querySelector('select[aria-label="VibeOffice editors"]');selector.value='none';selector.dispatchEvent(new Event('change',{bubbles:true}));const end=Date.now()+2500;const poll=()=>{if(!document.querySelector('.vibe-editor'))resolve({toolbar:engine.ui.toolbar!==active.toolbar,button:engine.ui.button!==active.button,combo:engine.ui.combo!==active.combo,openMenu:engine.ui.openMenu!==active.openMenu});else if(Date.now()>end)resolve(false);else setTimeout(poll,10)};poll()})`);
    assert.deepEqual(serviceTeardown, { toolbar: true, button: true, combo: true, openMenu: true }, 'unmount restores the engine namespace shared UI methods before another editor package mounts');
    assert.deepEqual(await page.evaluate('finishLateFonts()'), ['["New owner"]','["New owner"]',0,1], 'disposed font requests and retained methods cannot affect the new owner');
    assert.deepEqual(await page.evaluate('finishLatePicture()'), {result:null, writes:0, released:true}, 'a picture read completed after unmount cannot add media or retain Fill Effects');
    assert.equal(await page.evaluate(`oldEngine.ribbonUI?.select !== oldRibbon && oldEngine.ui.colorMenu !== oldColor`), true, 'the cached namespace releases Ribbon and color methods');
    assert.deepEqual(await page.evaluate(`(() => {
      window.removeEventListener('vo-busy', trackBusy);
      return [busyChanges, oldNotices.every(fn => !Object.values(oldEngine.ui).includes(fn))];
    })()`), [[true, false], true], 'unmount balances busy state and removes notice APIs');
    assert.equal(await page.evaluate('window.promptResult'), null, 'Wordx unmount cancels its unanswered prompt');
    assert.deepEqual(await page.evaluate(`(() => {
      const { layout, ed, D } = oldEngine;
      return { layout: ['scroller', 'sizer', 'root', 'hfEdit'].filter(k => layout[k]),
        pages: layout.pages.length, blocks: layout.lastBlocks.length, document: !!D.doc,
        selection: !!ed.sel, composing: ed.composing, handler: !!ed.reactEvent };
    })()`), { layout: [], pages: 0, blocks: 0, document: false, selection: false, composing: false, handler: false }, 'unmounted Wordx releases its page tree, document and in-progress composition');
    const detachedLaunch = await page.evaluate('[VO.reactReady, VO.launch]');
    // Start with no editor mounted, then count actual browser resources until all three have disposed.
    await page.evaluate(`(() => {
      const originals = { MutationObserver, ResizeObserver, IntersectionObserver, setInterval, clearInterval };
      const active = new Map(), intervals = new Map(), observed = new Set();
      let startedInterval = false;
      for (const type of ['MutationObserver', 'ResizeObserver', 'IntersectionObserver']) {
        window[type] = class extends originals[type] {
          observe(target, options) {
            super.observe(target, options);
            if (window.L?.APP_ID) observed.add(L.APP_ID);
            if (!active.has(this)) active.set(this, new Set());
            active.get(this).add(target);
          }
          unobserve(target) {
            super.unobserve(target);
            const targets = active.get(this);
            if (targets && targets.delete(target) && !targets.size) active.delete(this);
          }
          disconnect() { super.disconnect(); active.delete(this); }
        };
      }
      window.setInterval = (...args) => {
        const id = originals.setInterval.apply(window, args);
        startedInterval = true;
        intervals.set(id, args[1]);
        return id;
      };
      window.clearInterval = id => { intervals.delete(id); originals.clearInterval.call(window, id); };
      window.finishResourceProbe = () => {
        Object.assign(window, originals);
        delete window.finishResourceProbe;
        return { observed: [...observed].sort(), startedInterval, intervals: [...intervals.values()], observers: [...active.values()].flatMap(targets =>
          [...targets].map(node => node.id || node.className || node.nodeName)) };
      };
    })()`);
    const remountedWordx = await page.evaluate(`new Promise((resolve)=>{const selector=document.querySelector('select[aria-label="VibeOffice editors"]');selector.value='wordx';selector.dispatchEvent(new Event('change',{bubbles:true}));const end=Date.now()+10000;const poll=()=>document.querySelector('.vibe-editor__engine > .vibeoffice-legacy-root[data-vibeoffice-react-shell="wordx"]')&&![...document.querySelectorAll('button')].find((button)=>button.textContent.includes('Open host-provider sample'))?.disabled?resolve(true):Date.now()>end?resolve(false):setTimeout(poll,20);poll()})`);
    assert.equal(remountedWordx, true, `Wordx remount: ${JSON.stringify({errors:page.errors,body:await page.evaluate('document.body.innerText.slice(0,350)')})}`);
    const rebound = await page.evaluate(`(async () => {
      const host = VO.reactDirectHost, calls = [];
      const { open, save, saveAs } = host;
      try {
        for (const key of ['open', 'save', 'saveAs']) host[key] = () => calls.push(key);
        for (const action of oldFileActions) await action('stale', new Blob());
        const stale = calls.splice(0);
        VO.reactFileOpen(); VO.reactFileSave('live', new Blob()); VO.reactFileSaveAs('live', new Blob());
        return [VO.reactReady, VO.launch === host.launch, stale, calls];
      } finally {
        Object.assign(host, { open, save, saveAs });
        delete window.oldFileActions;
      }
    })()`);
    assert.deepEqual({ detachedLaunch, rebound }, { detachedLaunch: [false, null], rebound: [true, true, [], ['open', 'save', 'saveAs']] }, 'the shared suite binds launch and file actions to the current editor only');
    assert.deepEqual(await page.evaluate(`(() => {
      let calls = 0;
      const root = VO.reactDirectHost.root;
      oldPageEvent('compositionstart', {});
      delete window.oldPageEvent;
      if (L.ed.composing || !L.ed.sel || !L.layout.root?.isConnected) return 'stale composition';
      const record = () => calls++;
      root.addEventListener('vibeoffice-react-ribbon-select', record);
      root.addEventListener('vibeoffice-react-color-menu', record);
      const notices = ['vibeoffice-react-toast', 'vibeoffice-react-busy', 'vibeoffice-react-status'];
      notices.forEach(type => root.addEventListener(type, record));
      oldNotices[0]('stale'); oldNotices[1](true); oldNotices[2]('stale');
      notices.forEach(type => root.removeEventListener(type, record));
      delete window.oldNotices; delete window.trackBusy; delete window.busyChanges;
      oldRibbon('insert');
      oldColor({}, {}, () => {});
      root.removeEventListener('vibeoffice-react-ribbon-select', record);
      root.removeEventListener('vibeoffice-react-color-menu', record);
      delete window.oldEngine; delete window.oldRibbon; delete window.oldColor;
      const off = VO.settings.on(() => calls++);
      window.dispatchEvent(new StorageEvent('storage', { key: 'test-remount', storageArea: localStorage }));
      off();
      return [window.oldSettingsCalls, calls];
    })()`), [0, 1], 'only the current editor receives storage changes after remount');
    assert.match(await page.evaluate("document.querySelector('[aria-label=\"Editor title\"]')?.textContent || ''"), /Wordx/, 'Wordx reports its document title through the host callback');
    await page.evaluate("[...document.querySelectorAll('button')].find((button)=>button.textContent.includes('Open host-provider sample'))?.click()");
    const opened = await page.evaluate(`new Promise((resolve) => { const end=Date.now()+15000; const poll=()=>{const blocks=window.L?.D?.doc?.main?.blocks; const text=blocks?.length ? L.D.plainText(blocks[0]) : ''; text.includes('Opened through the host-provided storage adapter') ? resolve(text) : Date.now()>end ? resolve(false) : setTimeout(poll,50);}; poll(); })`);
    assert.ok(typeof opened === 'string', 'the editor opened the provider-selected sample');
    assert.equal(await page.evaluate('document.title'), 'VibeOffice host fixture', 'opening through Wordx leaves the host page title unchanged');
    assert.equal(await page.evaluate('debounceCalls'), 0, 'pending debounced status work is cancelled on unmount');
    await page.evaluate('delete window.scheduleStatus; delete window.debounceCalls');
    const tabLifecycle = await page.evaluate(`(async()=>{
      const callbacks=[];
      const bodies=[document.createElement('div'),document.createElement('div')];
      bodies[0].textContent='First panel'; bodies[1].textContent='Second panel';
      const tabs=L.ui.tabs([{label:'First',body:bodies[0],onShow:()=>callbacks.push({index:0,hidden:bodies.map((body)=>body.hidden)})},{label:'Second',body:bodies[1],onShow:()=>callbacks.push({index:1,hidden:bodies.map((body)=>body.hidden)})}]);
      VO.reactDirectHost.root.append(tabs); window.__tabLifecycle={tabs,bodies,callbacks};
      const ready=await new Promise((resolve)=>{const end=Date.now()+1500;const poll=()=>tabs.querySelectorAll('[role=tabpanel]').length===2?resolve(true):Date.now()>end?resolve(false):setTimeout(poll,10);poll()});
      if(!ready)return {ready:false}; callbacks.length=0;
      tabs.querySelectorAll('[role=tab]')[1].click();
      const afterClick={selected:tabs.querySelectorAll('[role=tab]')[1].getAttribute('aria-selected'),hidden:bodies.map((body)=>body.hidden),callback:callbacks.at(-1)};
      tabs.select(0);
      const afterApi={selected:tabs.querySelectorAll('[role=tab]')[0].getAttribute('aria-selected'),hidden:bodies.map((body)=>body.hidden),callback:callbacks.at(-1)};
      tabs.remove();
      const released=await new Promise((resolve)=>{const end=Date.now()+1000;const poll=()=>bodies.every((body)=>!body.hasAttribute('role')&&!body.hasAttribute('id')&&!body.hasAttribute('aria-labelledby')&&!body.hasAttribute('hidden')&&!body.classList.contains('tab-pane'))?resolve(true):Date.now()>end?resolve(false):setTimeout(poll,10);poll()});
      const accessible=[...tabs.querySelectorAll('[role=tab]')].every((tab)=>{const panel=document.getElementById(tab.getAttribute('aria-controls'));return panel?.getAttribute('aria-labelledby')===tab.id;});
      return {ready,afterClick,afterApi,released,accessible};
    })()`);
    assert.deepEqual(tabLifecycle, {
      ready: true,
      afterClick: { selected: 'true', hidden: [true, false], callback: { index: 1, hidden: [true, false] } },
      afterApi: { selected: 'true', hidden: [false, true], callback: { index: 0, hidden: [false, true] } },
      released: true,
      accessible: true,
    }, 'shared React tabs own panel visibility before onShow callbacks and restore reusable panel DOM on unmount');
    await page.evaluate("[...document.querySelectorAll('button')].find((button)=>button.textContent.includes('Save through host provider'))?.click()");
    const saved = await page.evaluate(`new Promise((resolve) => { const end=Date.now()+10000; const poll=()=>{const text=document.querySelector('[aria-label="Host provider status"]')?.textContent||''; text==='Saved sample.txt at revision 2' ? resolve(text) : Date.now()>end ? resolve(false) : setTimeout(poll,50);}; poll(); })`);
    assert.equal(saved, 'Saved sample.txt at revision 2', 'the opened revision reaches the host provider on Save');
    const deferPrint = method => page.evaluate(`(() => {
      const engine = L, app = engine.app;
      const build = app.buildPDF;
      let finish;
      app.buildPDF = () => new Promise(resolve => { finish = resolve; });
      let pending;
      try { pending = app[${JSON.stringify(method)}](); }
      finally { app.buildPDF = build; }
      window.finishPrint = async () => {
        const save = engine.saveFile;
        let saves = 0;
        engine.saveFile = () => { saves++; return 'saved'; };
        try { finish(new Blob()); await pending; return saves; }
        finally { engine.saveFile = save; delete window.finishPrint; }
      };
    })()`);
    const deferExport = type => page.evaluate(`(() => {
      const type = ${JSON.stringify(type)};
      const writer = L[type];
      const original = writer.write;
      writer.write = () => new Promise(resolve => { window.finishExport = () => resolve(new Blob()); });
      try { window.exportResult = L.app.exportAs(type, 'pending').catch(() => 'threw'); }
      finally { writer.write = original; }
      if (!window.finishExport) throw new Error('Export did not reach writer');
    })()`);
    const finishExport = () => page.evaluate(`(async () => {
      finishExport();
      const result = await exportResult;
      delete window.finishExport;
      delete window.exportResult;
      return result;
    })()`);
    const deferTextOpen = () => page.evaluate(`new Promise(resolve => {
      const engine = L;
      // The text-import fixture marks the outline dirty; avoid a discard modal.
      if (engine.APP_ID === 'pptx') engine.hist.dirty = false;
      const original = engine.readAsText;
      const app = engine.app;
      const name = app.fileName;
      engine.readAsText = () => new Promise(done => {
        engine.readAsText = original;
        window.finishRead = async () => {
          done('late text');
          await opened;
          return app.fileName === name;
        };
        resolve(true);
      });
      const opened = app.openFile(new File(['late text'], 'obsolete.txt'));
      opened.then(() => resolve(false), () => resolve(false));
    })`);
    const finishRead = () => page.evaluate(`(async () => {
      try { return await finishRead(); } finally { delete window.finishRead; }
    })()`);
    await page.evaluate(`(() => {
      L.app.loadDoc(L.app.buildSample(), 'second-window', { newWindow: true });
      L.ed.clip = { text: 'old clip', blocks: [] };
      L.bus.emit('clip', L.ed.clip);
      L.panes.task.show('help');
      L.panes.docmap.collapsed.add('old-heading');
      window.initialRulerTab = L.rulers.reactTabState().kind;
      L.rulers.reactTabNext();
      window.previousWord = L;
    })()`);
    assert.equal(await deferTextOpen(), true);
    await deferExport('docx');
    await deferPrint('printPDF');
    await page.evaluate('performance.setResourceTimingBufferSize(5000)');
    for (const [app, title, revision] of [['excelx', 'Excelx editor', 3], ['pptx', 'PPTX editor', 4]]) {
      await page.evaluate(`(() => {const select=document.querySelectorAll('select')[1];select.value=${JSON.stringify(app)};select.dispatchEvent(new Event('change',{bubbles:true}))})()`);
      const mounted = await page.evaluate(`new Promise((resolve) => {const end=Date.now()+15000;const poll=()=>{const ready=document.querySelector('.vibe-editor')?.getAttribute('aria-label')===${JSON.stringify(title)}&&![...document.querySelectorAll('button')].find((button)=>button.textContent.includes('Open host-provider sample'))?.disabled;ready?resolve(true):Date.now()>end?resolve(false):setTimeout(poll,50)};poll()})`);
      assert.equal(mounted, true, `${title} mounts independently in the external host: ${JSON.stringify(page.errors)}`);
      assert.equal(await page.evaluate("document.querySelector('.vibe-editor__engine > .vibeoffice-legacy-root')?.dataset.vibeofficeReactShell || ''"), app, `${title} engine shell is owned by its React package`);
      const appRuntimeAssets = await page.evaluate(`performance.getEntriesByType('resource').map(({name})=>new URL(name).pathname).filter((pathname)=>pathname==='/${app}/runtime.json'||pathname==='/${app}/'||pathname==='/${app}/index.html')`);
      assert.deepEqual(appRuntimeAssets, [`/${app}/runtime.json`], `${title} loads its generated runtime manifest and not its legacy HTML entry`);
      const expectedName = app === 'excelx' ? 'Excelx' : 'PPTX';
      assert.deepEqual(await page.evaluate('({ id: L.APP_ID, name: L.APP_NAME, app: L.APP })'), { id: app, name: expectedName, app: expectedName }, `${title} refreshes the engine identity when the host switches packages`);
      assert.equal(await page.evaluate('document.title'), 'VibeOffice host fixture', `${title} leaves the external host title unchanged`);
      assert.match(await page.evaluate("document.querySelector('[aria-label=\"Editor title\"]')?.textContent || ''"), new RegExp(app === 'excelx' ? 'Excelx' : 'PPTX'), `${title} reports its title through the optional callback`);
      await page.evaluate("[...document.querySelectorAll('button')].find((button)=>button.textContent.includes('Open host-provider sample'))?.click()");
      const openedAppFile = await page.evaluate(`new Promise((resolve) => {const end=Date.now()+15000;const poll=()=>{if (L.APP_ID === 'excelx' && L.csv.reactImportCatalog()) L.csv.reactImportAction('finish'); const name=(L.APP_ID === 'excelx' ? L.app.books[L.app.cur]?.name : L.app.fileName)||'';name.includes('sample')?resolve(name):Date.now()>end?resolve(false):setTimeout(poll,50)};poll()})`);
      assert.ok(typeof openedAppFile === 'string', `${title} opens the host provider's selected document`);
      await page.evaluate("[...document.querySelectorAll('button')].find((button)=>button.textContent.includes('Save through host provider'))?.click()");
      const savedAppFile = await page.evaluate(`new Promise((resolve) => {const expected=${JSON.stringify(`Saved sample.txt at revision ${revision}`)},end=Date.now()+10000;const poll=()=>{const text=document.querySelector('[aria-label="Host provider status"]')?.textContent||'';text===expected?resolve(text):Date.now()>end?resolve(false):setTimeout(poll,50)};poll()})`);
      assert.equal(savedAppFile, `Saved sample.txt at revision ${revision}`, `${title} preserves the provider revision through Save`);
      if (app === 'excelx') {
        assert.equal(await page.evaluate('finishPrint()'), 0, 'late Wordx printing must not save under Excelx');
        assert.equal(await page.evaluate(`(async () => {
          const pages = L.print.allPages, setup = L.dlg.pageSetup;
          let calls = 0, finish;
          L.print.allPages = () => { calls++; return []; };
          L.dlg.pageSetup = () => new Promise(resolve => { finish = resolve; });
          try {
            await L.print.preview();
            const buttons = document.querySelectorAll('.pp-overlay .pp-bar button');
            buttons[4].click(); // Setup
            buttons[7].click(); // Close before the setup result arrives
            finish();
            await Promise.resolve();
            return calls;
          } finally { L.print.allPages = pages; L.dlg.pageSetup = setup; }
        })()`), 1, 'closed Excelx preview ignores the late page setup result');
        assert.equal(await finishRead(), true, 'late text cannot replace the old Wordx document');
        assert.equal(await finishExport(), 'declined', 'Wordx cannot export into Excelx');
        await page.evaluate(`(() => {
          const engine = L;
          const { clip, panes, drawing } = engine;
          window.excelModules = { model: engine.model, panes, drawing, grid: engine.grid, app: engine.app };
          const descriptor = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
          let finishPaste, pendingPaste;
          try {
            Object.defineProperty(navigator, 'clipboard', { configurable: true, value: {
              readText: () => new Promise(resolve => { finishPaste = resolve; }),
            } });
            pendingPaste = engine.clip.pasteCommand();
          } finally {
            if (descriptor) Object.defineProperty(navigator, 'clipboard', descriptor);
            else delete navigator.clipboard;
          }
          engine.clip.copy({ clipboardData: new DataTransfer() }, false);
          engine.clip.clearMarquee();
          if (!engine.clip.get() || !engine.panes.clips.length) throw new Error('Copy did not seed clipboard history');
          engine.drawing.clipboard = { marker: true };
          window.checkClipboard = async () => {
            delete window.checkClipboard;
            const messages = [];
            const record = event => messages.push(event.type);
            window.addEventListener('vo-message', record);
            try {
              finishPaste('');
              await pendingPaste;
              return [clip.get() === null, panes.clips.length, drawing.clipboard === null, messages];
            } finally { window.removeEventListener('vo-message', record); }
          };
          const original = L.xlsxWrite.write;
          L.xlsxWrite.write = () => new Promise(resolve => { window.finishWorkbook = () => resolve(new Blob()); });
          try { window.pendingWorkbook = L.app.saveAs('xlsx', 'pending.xlsx'); }
          finally { L.xlsxWrite.write = original; }
          if (!window.finishWorkbook) throw new Error('Workbook writer did not start');
          engine.panes.task.show('help');
          window.oldGridAttach = engine.grid.reactMountInteractions;
          engine.editor.begin('enter', '=SUM(');
          if (!engine.editor.active) throw new Error('Expected an unfinished Excelx cell edit');
          window.checkGrid = () => {
            delete window.checkGrid;
            const { grid, editor } = engine;
            return { grid: ['wb', 'canvas', 'input', 'reactMountInteractions', 'reactInteractionMounted'].filter(k => grid[k]),
              frame: !!grid.frame(), editor: ['initialized', 'active', 'sheet', 'formulaBar'].filter(k => editor[k]) };
          };
        })()`);
      } else {
        assert.deepEqual(await page.evaluate(`(() => {
          const panes = [previousWord.panes, excelModules.panes];
          return panes.map(({ task, docmap }) => ({
            nodes: Object.keys(task).filter(key => task[key] instanceof Node),
            navigation: [task.stack.length, task.pos, !!task.current],
            map: !!docmap?.el || !!docmap?.collapsed.size,
          }));
        })()`), Array(2).fill({ nodes: [], navigation: [0, -1, false], map: false }), 'Wordx and Excelx release task navigation and document map state');
        assert.deepEqual(await page.evaluate('checkGrid()'), { grid: [], frame: false, editor: [] }, 'Excelx disposal releases the workbook, canvas, frame and unfinished edit');
        assert.deepEqual(await page.evaluate('checkClipboard()'), [true, 0, true, []], 'Excelx releases internal clipboard data and ignores a late paste after unmount');
        assert.deepEqual(await page.evaluate(`(async () => {
          const events = [];
          const record = event => events.push(event.type);
          window.addEventListener('vo-busy', record);
          try {
            finishWorkbook();
            return [await pendingWorkbook, events, document.querySelector('[aria-label="Host provider status"]').textContent];
          } finally {
            window.removeEventListener('vo-busy', record);
            delete window.finishWorkbook;
            delete window.pendingWorkbook;
          }
        })()`), [false, [], savedAppFile], 'a late Excelx writer cancels without affecting PPTX');
      }
    }
    assert.equal(await deferTextOpen(), true);
    await page.evaluate(`(() => {
      window.previousDeck = L;
      window.oldCanvas = L.ed;
      L.app.clip = { text: 'old slide' };
      L.app.clipHistory.push(L.app.clip);
      const shape = L.ed.slide().shapes.find(item => item.tx);
      L.te.begin(shape.id, { selectAll: true });
      if (!L.te.active()) throw new Error('Expected a live PPTX text edit');
      L.hist.push('before switch');
    })()`);
    await deferExport('pptx');
    await deferPrint('previewPDF');
    await page.evaluate(`(async () => {
      const host = VO.reactDirectHost, ready = host.ready;
      window.oldRestore = window.__vibeofficeDraftRecoveries.pptx.restore;
      const timers = new Map(), calls = [];
      const schedule = window.setTimeout, cancel = window.clearTimeout;
      host.ready = undefined;
      try {
        await VO.attach('pptx', {
          snapshot() { return new Promise(resolve => { window.finishDraft = resolve; }); },
          docInfo() { calls.push('info'); return { name: 'Quarterly Ledger - Quire and Lectern.pptx' }; },
          templates() { return ['old deck']; }
        });
      } finally { host.ready = ready; }
      window.setTimeout = (fn, delay, ...args) => {
        if (delay !== 15000) return schedule(fn, delay, ...args);
        const id = -1 - timers.size;
        timers.set(id, fn);
        return id;
      };
      window.clearTimeout = id => { if (!timers.delete(id)) cancel(id); };
      try {
        const originalSave = host.saveDraft;
        host.saveDraft = draft => calls.push(draft.editor);
        try {
          VO.changed({});
          const active = timers.get(-1)();
          timers.delete(-1);
          finishDraft(new Blob(['current']));
          await active;
          if (calls.join() !== 'info,pptx') throw Error('active draft was not saved by PPTX');
          calls.length = 0;
          const doc={}, saved=[], now=Date.now;
          host.saveDraft = draft => saved.push(draft.snapshot);
          try {
            VO.changed(doc);
            const earlier=timers.get(-1)(), finishEarlier=window.finishDraft;
            timers.delete(-1);
            // Advance past the per-document autosave gap without waiting two minutes.
            Date.now=()=>now()+130000;
            VO.changed(doc);
            const later=timers.get(-1)();
            timers.delete(-1);
            window.finishDraft(new Blob(['latest'])); await later;
            finishEarlier(new Blob(['obsolete'])); await earlier;
            const writes=await Promise.all(saved.map(blob=>blob.text()));
            if (writes.join()!=='latest') throw Error('out-of-order draft writes: '+writes.join());
            const other={};
            VO.changed(other);
            const valid=timers.get(-1)(), finishValid=window.finishDraft;
            timers.delete(-1);
            Date.now=()=>now()+260000;
            VO.changed(other);
            const skipped=timers.get(-1)();
            timers.delete(-1);
            window.finishDraft(null); await skipped;
            finishValid(new Blob(['fallback'])); await valid;
            if (saved.length!==2 || await saved[1].text()!=='fallback') throw Error('a skipped snapshot suppressed a usable draft');
          } finally { Date.now=now; }
          VO.changed({});
          const oversized=timers.get(-1)();
          timers.delete(-1);
          const translate=L.t, repeated=[];
          L.t=(text,...args)=>{ if(text?.includes('Quarterly Ledger')) repeated.push(text); return translate(text,...args); };
          try { window.finishDraft({size: 51*1024*1024}); await oversized; }
          finally { L.t=translate; }
          if (repeated.length) throw Error('translated the formatted size warning again: '+repeated);
          await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
          const warning=document.querySelector('.vibeoffice-toast > span')?.textContent;
          if (!warning?.includes('Quarterly Ledger - Quire and Lectern.pptx') || saved.length!==2) throw Error('unexpected size warning: '+warning);
          calls.length = 0;
        } finally { host.saveDraft = originalSave; }
        VO.changed({}); VO.changed({});
        const pending = timers.get(-1)();
        timers.delete(-1);
        window.checkDraft = async () => {
          const save = host.saveDraft;
          host.saveDraft = draft => calls.push(draft.editor);
          try { finishDraft(new Blob(['deck'])); await pending; return calls; }
          finally { host.saveDraft = save; delete window.checkDraft; delete window.finishDraft; }
        };
        window.stopDraftProbe = () => {
          window.clearTimeout = cancel;
          delete window.stopDraftProbe;
          return [timers.size, VO.templates(), ['saveDraft','removeDraft','openUrl','titleChanged'].filter(k => typeof host[k] === 'function')];
        };
      } finally { window.setTimeout = schedule; }
    })()`);
    await page.evaluate(`new Promise(resolve => {
      const selector = document.querySelector('select[aria-label="VibeOffice editors"]');
      const signal = window.__VIBE_OFFICE_DIRECT_HOST__.mountSignal;
      signal.addEventListener('abort', () => resolve(true), { once: true });
      selector.value = 'none';
      selector.dispatchEvent(new Event('change', { bubbles: true }));
    })`);
    assert.equal(await page.evaluate('finishPrint()'), 0, 'late PPTX preview must not save after disposal');
    assert.equal(await finishRead(), true, 'late text cannot replace the old presentation');
    assert.equal(await finishExport(), 'declined', 'PPTX cannot export after unmount');
    const disposedDraft = await page.evaluate('stopDraftProbe()');
    assert.deepEqual(await page.evaluate('finishResourceProbe()'), { observed: ['excelx', 'pptx', 'wordx'], startedInterval: true, intervals: [], observers: [] }, 'Wordx → Excelx → PPTX → none disconnects observers and stops repeating timers');
    assert.deepEqual(await page.evaluate(`(() => {
      const { app, hist, pres, te, panes } = previousDeck;
      const retained = Object.entries(panes).flatMap(([name, pane]) =>
        Object.keys(pane).filter(k => pane[k] instanceof Node).map(k => name + '.' + k));
      if (retained.length) return { retained };
      const canvas = ['wrap', 'scroller', 'canvas', 'host', 'gridEl', 'overlay', 'empty', 'rulerH', 'rulerV', 'reactEvents'].filter(k => oldCanvas[k]);
      delete window.oldCanvas;
      return { presentation: !!pres, editing: te.active(), history: hist.undo.length + hist.redo.length, canvas,
        app: ['toolbarsEl', 'altView', 'sbSlide', 'sbMsg', 'sbDesign', 'sbLang', 'sbZoom', 'reactAppEvents', 'reactSplitterEvents'].filter(k => app[k]) };
    })()`), { presentation: false, editing: false, history: 0, canvas: [], app: [] }, 'PPTX releases its slide canvas, text edit, document and history before re-entry');
    const reentry = await page.evaluate(`new Promise(resolve => {
      const selector = document.querySelector('select[aria-label="VibeOffice editors"]');
      selector.value = 'excelx';
      selector.dispatchEvent(new Event('change', { bubbles: true }));
      const end = Date.now() + 7000;
      const check = () => {
        const ready = window.L?.APP_ID === 'excelx' && L.grid?.reactInteractionMounted &&
          [...document.querySelectorAll('button')].some(button => button.textContent.includes('Open host-provider sample') && !button.disabled);
        if (!ready && Date.now() < end) return setTimeout(check, 30);
        const replaced = Object.keys(excelModules).filter(key => L[key] !== excelModules[key]);
        delete window.excelModules;
        oldGridAttach()();
        delete window.oldGridAttach;
        resolve({ ready: !!ready && L.grid.reactInteractionMounted && !L.editor.active && L.grid.canvas?.isConnected, replaced, sheets: L.grid?.wb?.sheets?.length > 0, books: L.app?.books?.length, clipboard: L.panes?.clips?.length });
      };
      check();
    })`);
    assert.deepEqual(reentry, { ready: true, replaced: [], sheets: true, books: 1, clipboard: 0 }, `Excelx re-entry after PPTX: ${JSON.stringify(page.errors)}`);
    assert.deepEqual([disposedDraft, await page.evaluate('checkDraft()')], [[0, [], []], []], 'PPTX draft timers, hooks and pending snapshots cannot reach Excelx');
    await checkExcelxCore(page);
    const revisit = app => page.evaluate(`new Promise(resolve => {
      const selector = document.querySelector('.fixture-head option[value="excelx"]').parentElement;
      selector.value = ${JSON.stringify(app)};
      selector.dispatchEvent(new Event('change', { bubbles: true }));
      const end = Date.now() + 7000;
      const check = () => {
        if (window.L?.APP_ID === selector.value && [...document.querySelectorAll('button')].some(b => b.textContent.includes('Open host-provider sample') && !b.disabled)) return resolve(true);
        if (Date.now() > end) return resolve(false);
        setTimeout(check, 30);
      };
      check();
    })`);
    assert.deepEqual(await page.evaluate('[previousDeck.app.clip, previousDeck.app.clipHistory.length]'), [null, 0], 'PPTX releases clipboard state on disposal, not just on re-entry');
    assert.equal(await revisit('wordx'), true);
    assert.deepEqual(await page.evaluate(`(() => {
      const reset = initialRulerTab === L.rulers.reactTabState().kind;
      delete window.initialRulerTab;
      const task = L.panes.task;
      task.show('help');
      return [reset, task.current, task.stack.filter(id => id === 'help').length, task.el.isConnected];
    })()`), [true, 'help', 1, true], 'Wordx recreates its ruler and task navigation on the new host');
    const wordState = await page.evaluate(`(() => {
      const initial = L.app.clipItems.length;
      L.bus.emit('clip', { text: 'fresh', blocks: [] });
      L.app.editTrail.length = 0;
      L.bus.emit('doc-changed', {});
      return [L === previousWord, L.app.docs.length, !L.ed.clip, initial, L.app.clipItems.map(c => c.text), L.app.editTrail.length];
    })()`);
    assert.equal(await revisit('pptx'), true);
    assert.equal(await page.evaluate(`(async () => {
      const original = L.app.openFile;
      let opens = 0;
      L.app.openFile = () => { opens++; };
      try {
        oldRestore({ id: 'pptx:stale', editor: 'pptx', updatedAt: Date.now(), name: 'old.pptx', snapshot: new Blob(['old']) });
        await Promise.resolve();
        return opens;
      } finally { L.app.openFile = original; delete window.oldRestore; }
    })()`), 0, 'a retained recovery callback cannot open a file in a replacement PPTX mount');
    const deckState = await page.evaluate(`(() => {
      const state = [L === previousDeck, !L.app.clip, L.app.clipHistory.length, previousWord.app.docs.length, previousWord.app.clipItems.length];
      delete window.previousWord; delete window.previousDeck;
      return state;
    })()`);
    assert.deepEqual({ wordState, deckState }, { wordState: [true, 1, true, 0, ['fresh'], 1], deckState: [true, true, 0, 0, 0] });
    assert.deepEqual(await page.evaluate(`(async () => {
      const slide = L.pres.slides[0], original = slide.trans;
      let exits = 0;
      Object.defineProperties(document, {
        fullscreenElement: { configurable: true, value: document.documentElement },
        exitFullscreen: { configurable: true, value: async () => { exits++; } }
      });
      try {
        slide.trans = { type: 'comb', dur: 30000 };
        L.show.start({ preview: 0 });
        const end = Date.now() + 2500;
        while (!L.show.active && Date.now() < end) await new Promise(resolve => setTimeout(resolve, 20));
        const stage = document.querySelector('.show .stage');
        const before = stage?.querySelectorAll('.layer').length;
        await L.show.end();
        return [before, stage?.querySelectorAll('.layer').length, exits, L.show.active];
      } finally {
        delete document.fullscreenElement;
        delete document.exitFullscreen;
        slide.trans = original;
      }
    })()`), [3, 2, 0, false], 'ending a live transition removes its temporary layer without leaving host fullscreen');
    assert.deepEqual(page.errors, []);

    errorPage = await openPage(undefined, { url: `${base}/tests/vite/host-fixture.html?error-boundary=1`, ready: "document.readyState === 'complete'", timeout: 20000, bypassServiceWorker: true });
    const renderFailure = await errorPage.evaluate(`new Promise((resolve) => { const end=Date.now()+2500; const poll=()=>{const fallback=document.querySelector('[data-host-render-fallback]');const error=document.querySelector('[aria-label="Host provider status"]')?.textContent;const editor=document.querySelector('.vibe-editor');fallback&&error==='Host-provided React layer failed'&&editor?resolve({fallback:fallback.textContent,role:fallback.getAttribute('role'),editor:editor.getAttribute('aria-label'),error}):Date.now()>end?resolve(false):setTimeout(poll,50)};poll(); })`);
    assert.deepEqual(renderFailure, { fallback: 'Editor layer unavailable', role: 'alert', editor: 'Wordx editor', error: 'Host-provided React layer failed' }, 'a host-provided React layer failure is isolated, reported with its original error, and rendered accessibly without removing the editor');

    mountPage = await openPage(undefined, { url: `${base}/tests/vite/engine-mount-fixture.html`, ready: "typeof window.mountEngineFixture === 'function'", timeout: 10000, bypassServiceWorker: true });
    const mountOwnership = await mountPage.evaluate("(async()=>{const host=document.querySelector('#engine-host'),dispose=await window.mountEngineFixture(host);const mounted={before:!!host.querySelector('#host-before'),shell:host.textContent.includes('Mounted engine shell'),root:!!host.querySelector('[data-vibeoffice-engine-root]')};const after=document.createElement('span');after.id='host-after';host.append(after);dispose();return {...mounted,after:host.contains(after),before:!!host.querySelector('#host-before'),rootRemoved:!host.querySelector('[data-vibeoffice-engine-root]'),hostConnected:host.isConnected}})()");
    assert.deepEqual(mountOwnership, { before: true, shell: true, root: true, after: true, rootRemoved: true, hostConnected: true }, 'mount and disposal preserve host-owned content and remove only the editor root');
    const cancelledScriptHook = await mountPage.evaluate("(async()=>{const host=document.querySelector('#engine-host'),controller=new AbortController(),calls=[],previous=Object.getOwnPropertyDescriptor(window,'L'),hostApp={name:'embedding app'};Object.defineProperty(window,'L',{configurable:true,enumerable:true,writable:true,value:hostApp});try{await window.mountEngineFixture(host,{signal:controller.signal,beforeLegacyScript:(_runtime,script)=>{calls.push(script.pathname);if(calls.length===1)controller.abort()}});return {resolved:true,calls,root:!!host.querySelector('[data-vibeoffice-engine-root]')}}catch(error){return {name:error.name,calls,root:!!host.querySelector('[data-vibeoffice-engine-root]'),hostRestored:window.L===hostApp,hostUntouched:hostApp.name==='embedding app'}}finally{if(previous)Object.defineProperty(window,'L',previous);else delete window.L}})()");
    assert.deepEqual(cancelledScriptHook, { name: 'AbortError', calls: ['/fixture/pre-xml.js'], root: false, hostRestored: true, hostUntouched: true }, 'an aborted engine mount stops before subsequent compatibility hooks, removes its temporary root, and restores the embedding window.L namespace');
    const abortedBridgeMount = await mountPage.evaluate("(async()=>{const host=document.querySelector('#engine-host'),controller=new AbortController(),previous=Object.getOwnPropertyDescriptor(window,'L'),hostApp={name:'embedding app'};Object.defineProperty(window,'L',{configurable:true,enumerable:true,writable:true,value:hostApp});let startedResolve,stopped=0,started=false;const startedPromise=new Promise(resolve=>startedResolve=resolve);try{const mounting=window.mountBridgeFixture(host,controller.signal,()=>{started=true;startedResolve()},()=>stopped++);const start=await Promise.race([startedPromise.then(()=>true),new Promise(resolve=>setTimeout(()=>resolve(false),5000))]);if(!start){const settled=await Promise.race([mounting.then(()=>({ok:true}),error=>({error:String(error)})),new Promise(resolve=>setTimeout(()=>resolve(null),100))]);return {started,settled,root:!!host.querySelector('[data-vibeoffice-engine-root]'),errors:window.__vibeofficeDraftRecoveries};}const mountedRoot=!!host.querySelector('[data-vibeoffice-engine-root]');controller.abort();const removedOnAbort=!host.querySelector('[data-vibeoffice-engine-root]'),hostRestoredOnAbort=window.L===hostApp;window.finishBridgeFixtureMount();const cleanup=await mounting;cleanup();return {mountedRoot,removedOnAbort,hostRestoredOnAbort,stopped,hostConnected:host.isConnected};}finally{delete window.finishBridgeFixtureMount;if(previous)Object.defineProperty(window,'L',previous);else delete window.L}})()");
    assert.deepEqual(abortedBridgeMount, { mountedRoot: true, removedOnAbort: true, hostRestoredOnAbort: true, stopped: 1, hostConnected: true }, 'aborting during an asynchronous app mount immediately releases the engine document and later invokes its returned disposer exactly once');
    const abortedBridgePreparation = await mountPage.evaluate("(async()=>{const host=document.querySelector('#engine-host'),controller=new AbortController(),previous=Object.getOwnPropertyDescriptor(window,'L'),hostApp={name:'embedding app'};Object.defineProperty(window,'L',{configurable:true,enumerable:true,writable:true,value:hostApp});let started=false,stopped=0;try{await window.mountBridgeFixture(host,controller.signal,()=>{started=true;window.finishBridgeFixtureMount?.()},()=>stopped++,()=>controller.abort());return {name:'resolved',started,root:!!host.querySelector('[data-vibeoffice-engine-root]'),hostRestored:window.L===hostApp,stopped};}catch(error){return {name:error.name,started,root:!!host.querySelector('[data-vibeoffice-engine-root]'),hostRestored:window.L===hostApp,stopped};}finally{delete window.finishBridgeFixtureMount;if(previous)Object.defineProperty(window,'L',previous);else delete window.L}})()");
    assert.deepEqual(abortedBridgePreparation, { name: 'AbortError', started: false, root: false, hostRestored: true, stopped: 0 }, 'cancellation during runtime configuration is observed before any async app mount starts');
    const failedBridgeConfiguration = await mountPage.evaluate("(async()=>{const host=document.querySelector('#engine-host'),previous=Object.getOwnPropertyDescriptor(window,'L'),hostApp={name:'embedding app'};Object.defineProperty(window,'L',{configurable:true,enumerable:true,writable:true,value:hostApp});let started=false,stopped=0;try{await window.mountBridgeFixture(host,new AbortController().signal,()=>{started=true},()=>stopped++,()=>{throw new Error('host runtime configuration failed')});return {message:'resolved',started,root:!!host.querySelector('[data-vibeoffice-engine-root]'),hostRestored:window.L===hostApp,stopped};}catch(error){return {message:error.message,started,root:!!host.querySelector('[data-vibeoffice-engine-root]'),hostRestored:window.L===hostApp,stopped};}finally{if(previous)Object.defineProperty(window,'L',previous);else delete window.L}})()");
    assert.deepEqual(failedBridgeConfiguration, { message: 'host runtime configuration failed', started: false, root: false, hostRestored: true, stopped: 0 }, 'a rejected host runtime configuration releases the mounted engine document before returning its error');
    const hostNamespace = await mountPage.evaluate("(async()=>{const host=document.querySelector('#engine-host'),previous=Object.getOwnPropertyDescriptor(window,'L'),hostApp={name:'embedding app'};Object.defineProperty(window,'L',{configurable:true,enumerable:true,writable:true,value:hostApp});let stop,cached=null,checks=0;const hook=(runtime)=>{if(!cached){runtime.L={engine:true};cached=runtime.L}else if(runtime.L!==cached)throw new Error('the cached engine namespace was not restored');checks++};try{stop=await window.mountEngineFixture(host,{beforeLegacyScript:hook});const firstOwned=window.L!==hostApp&&window.L===cached;stop();stop=null;const firstRestored=window.L===hostApp;stop=await window.mountEngineFixture(host,{beforeLegacyScript:hook});const remountOwned=window.L!==hostApp&&window.L===cached;stop();stop=null;return {firstOwned,firstRestored,remountOwned,restored:window.L===hostApp,hostUntouched:hostApp.name==='embedding app',hookChecks:checks};}finally{stop?.();if(previous)Object.defineProperty(window,'L',previous);else delete window.L}})()");
    assert.deepEqual(hostNamespace, { firstOwned: true, firstRestored: true, remountOwned: true, restored: true, hostUntouched: true, hookChecks: 4 }, 'direct engine remounts reuse their isolated legacy namespace while restoring the embedding window.L after every disposal');
    const hostAccessor = await mountPage.evaluate("(async()=>{const host=document.querySelector('#engine-host'),previous=Object.getOwnPropertyDescriptor(window,'L'),hostApp={name:'getter-backed embedding app'},getHostNamespace=()=>hostApp;Object.defineProperty(window,'L',{configurable:true,enumerable:true,get:getHostNamespace});let stop;try{stop=await window.mountEngineFixture(host,{beforeLegacyScript(runtime){runtime.L={engine:true}}});const engineOwned=window.L!==hostApp&&window.L.engine===true;stop();stop=null;const restored=Object.getOwnPropertyDescriptor(window,'L');return {engineOwned,getterRestored:restored.get===getHostNamespace,hostRestored:window.L===hostApp,descriptorRestored:restored.configurable&&restored.enumerable&&!('value'in restored)};}finally{stop?.();if(previous)Object.defineProperty(window,'L',previous);else delete window.L}})()");
    assert.deepEqual(hostAccessor, { engineOwned: true, getterRestored: true, hostRestored: true, descriptorRestored: true }, 'mount and disposal preserve a getter-backed embedding window.L property descriptor');
    const concurrentMounts = await mountPage.evaluate("(async()=>{const host=document.querySelector('#engine-host');const results=await Promise.allSettled([window.mountEngineFixture(host),window.mountEngineFixture(host)]);const mounted=results.filter(result=>result.status==='fulfilled');const rejected=results.filter(result=>result.status==='rejected');mounted.forEach(result=>result.value());return {fulfilled:mounted.length,rejected:rejected.length,error:rejected[0]?.reason?.message,roots:host.querySelectorAll('[data-vibeoffice-engine-root]').length}})()");
    assert.deepEqual(concurrentMounts, { fulfilled: 1, rejected: 1, error: 'Only one VibeOffice editor can be mounted in a host document at a time', roots: 0 }, 'concurrent editor mounts reserve the host window before asynchronous stylesheet loading');
    assert.deepEqual(mountPage.errors, []);
  } finally {
    if (mountPage) await mountPage.close();
    if (errorPage) await errorPage.close();
    if (page) await page.close();
    server.kill();
    if (previousBase === undefined) delete process.env.BASE; else process.env.BASE = previousBase;
    if (previousCdp === undefined) delete process.env.CDP; else process.env.CDP = previousCdp;
  }
});
