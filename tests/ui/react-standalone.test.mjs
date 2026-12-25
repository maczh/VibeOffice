import test from 'node:test';
import { checkWordxCore } from '../lib/wordx-core.mjs';
import { checkExcelxCore } from '../lib/excelx-core.mjs';
import { checkExcelxFiles } from '../lib/excelx-files.mjs';
import { checkPptxFiles } from '../lib/pptx-files.mjs';
import assert from 'node:assert/strict';
import { checkCombo } from '../lib/combo-parity.mjs';
import { spawn } from 'node:child_process';
import net from 'node:net';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { openPage } from '../../tools/ooxml/cdp.mjs';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const editors = [
  { id: 'wordx', ready: '!!window.L?.D?.doc?.main' },
  { id: 'excelx', ready: '!!window.L?.app?.books?.[window.L.app.cur]?.wb?.sheets?.length' },
  { id: 'pptx', ready: '!!window.L?.pres?.slides?.length' },
];

async function unusedPort() {
  const probe = net.createServer();
  await new Promise((resolve) => probe.listen(0, '127.0.0.1', resolve));
  const port = probe.address().port;
  await new Promise((resolve) => probe.close(resolve));
  return port;
}

test('each editor production package runs independently from its standalone directory', { timeout: 60000 }, async () => {
  const previousBase = process.env.BASE;
  try {
    for (const editor of editors) {
      const port = await unusedPort();
      const base = `http://127.0.0.1:${port}`;
      const server = spawn('python3', [path.join(root, 'tools/serve.py'), String(port), path.join(root, editor.id, 'standalone')], { stdio: 'ignore' });
      process.env.BASE = base;
      let page;
      try {
        for (let n = 0; n < 40 && !await fetch(base).then((response) => response.ok).catch(() => false); n++) await new Promise((resolve) => setTimeout(resolve, 100));
        page = await openPage(undefined, { timeout: 15000, bypassServiceWorker: true });
        const mounted = await page.evaluate(`new Promise((resolve) => { const end=Date.now()+10000; const poll=()=>document.querySelector('.vibe-editor__engine #app') && (${editor.ready}) ? resolve(true) : Date.now()>end ? resolve(false) : setTimeout(poll,50); poll(); })`);
        const diagnostic = mounted ? null : await page.evaluate("({url:location.href,title:document.title,body:document.body.innerText.slice(0,1000),editor:!!document.querySelector('.vibe-editor__engine #app'),scriptErrors:window.__capturedErrors||[]})");
        assert.equal(mounted, true, `${editor.id} standalone loads its React editor and document engine: ${JSON.stringify({ diagnostic, errors: page.errors, requests: page.requests })}`);
        await checkCombo(page, editor.id);
        const lookState = await page.evaluate("new Promise((resolve)=>{const end=Date.now()+3000;const poll=()=>{const root=window.__VIBE_OFFICE_DIRECT_HOST__?.root,select=document.querySelector('.vibe-editor__chrome select[aria-label=Look]');if(window.VO?.look&&root?.isConnected&&select){const hostLook=document.documentElement.dataset.look;const paper=[...select.options].find((option)=>option.value==='paper2016');if(!paper)return resolve({missingPaper:true});select.value=paper.value;select.dispatchEvent(new Event('change',{bubbles:true}));return resolve({look:VO.look.get(),layout:VO.look.layout(),root:root.dataset.look,hostLookBefore:hostLook,hostLookAfter:document.documentElement.dataset.look})}if(Date.now()>end)return resolve(false);setTimeout(poll,30)};poll()})");
        assert.deepEqual({ look: lookState.look, layout: lookState.layout, root: lookState.root }, { look: 'paper2016', layout: 'ribbon', root: 'paper2016' }, `${editor.id} installs the shared look service and scopes look changes to its directly mounted editor`);
        assert.equal(lookState.hostLookAfter, lookState.hostLookBefore, `${editor.id} look changes do not mutate the host document's existing look`);
        const theme = await page.evaluate(`({ meta:document.querySelector('meta[name="theme-color"]')?.content, active:getComputedStyle(VO.reactDirectHost.root).getPropertyValue('--theme-color').trim() })`);
        assert.equal(theme.meta, theme.active, `${editor.id} browser theme follows the mounted editor`);
        assert.deepEqual(await page.evaluate(`window.__VIBE_OFFICE_DIRECT_HOST__?.loadedLegacyScripts.filter((path)=>path.startsWith('/${editor.id}/js/')) || []`), [], `${editor.id} standalone does not load the app-specific legacy JavaScript runtime`);
        assert.equal(await page.evaluate("document.querySelectorAll('iframe').length"), 0, `${editor.id} standalone mounts directly without an iframe`);
        const balloon = await page.evaluate(`(async () => {
          const scout = L.assistant.scout();
          scout.stop();
          const answer = scout.ask('Continue editing?', ['Keep working on this file']);
          const end = performance.now()+5000;
          while (performance.now()<end) {
            const choice = document.querySelector('.scout-choices:not([hidden]) button');
            if (choice?.offsetWidth) {
              const box = choice.closest('.scout-balloon').getBoundingClientRect();
              const b = choice.getBoundingClientRect();
              const text = document.querySelector('.scout-text');
              const info = {width:box.width, height:box.height, textHeight:text.offsetHeight,
                fits:b.left>=box.left && b.right<=box.right && box.left>=0 && box.right<=innerWidth && box.top>=0 && box.bottom<=innerHeight,
                clickable:choice.contains(document.elementFromPoint(b.left+b.width/2,b.top+b.height/2))};
              choice.click();
              return {...info,answer:await answer};
            }
            await new Promise(r=>requestAnimationFrame(r));
          }
          return null;
        })()`);
        assert.ok(balloon?.fits && balloon.clickable && balloon.width>120 && balloon.textHeight<40 && balloon.answer==='Keep working on this file',`${editor.id} speech and choices fit the visible assistant balloon: ${JSON.stringify(balloon)}`);
        if (editor.id === 'pptx') await checkPptxFiles(page);
        if (editor.id === 'excelx') {
          await checkExcelxCore(page);
          await checkExcelxFiles(page);
        }
        if (editor.id === 'wordx') {
          await checkWordxCore(page);
          const history = await page.evaluate(`(async () => {
            const {D, ed, app, saveFile} = L;
            const states = [];
            const record = () => states.push([D.ptext(D.firstPara(D.doc.main.blocks)), D.doc.dirty]);
            try {
              ed.typeText('base');
              L.saveFile = async (name, blob) => blob.size > 0 ? 'saved' : 'declined';
              await app.exportAs('docx', 'History'); record();
              ed.typeText(' extra'); record();
              D.undo(); record(); D.undo(); record(); D.redo(); record();
              D.undo(); ed.typeText('branch'); record();
              L.saveFile = async () => 'declined';
              await app.exportAs('docx', 'Cancelled'); record();
              D.undo(); record();
              L.saveFile = async () => 'saved';
              await app.exportAs('docx', 'Tracking');
              L.review.toggleTracking(); ed.typeText('tracked'); D.undo(); record();
              const saved = VO.saved;
              let cleared = false;
              try {
                VO.saved = () => { cleared = true; };
                L.saveFile = async () => { L.review.toggleTracking(); return 'saved'; };
                await app.exportAs('docx', 'InFlight');
                states.push([cleared, D.doc.dirty]);
              } finally { VO.saved = saved; }
              return states;
            } finally { L.saveFile = saveFile; }
          })()`);
          assert.deepEqual(history, [['base',false],['base extra',true],['base',false],['',true],['base',false],
            ['branch',true],['branch',true],['',true],['',true],[false,true]], 'save boundaries survive undo/redo; branches, cancelled saves and tracking changes stay dirty without clearing newer drafts');
          await page.evaluate("(()=>{const d=L.D.newDoc();d.main.blocks=[L.D.para([L.D.text('Sep')])];L.app.opts.autoComplete=true;L.app.loadDoc(d,'Standalone AutoComplete');const p=L.D.firstPara(L.D.doc.main.blocks);L.ed.setSel(L.D.pos(p,L.D.plen(p)));L.ed.focus()})()");
          const caretReady = await page.evaluate("new Promise((resolve)=>{const end=Date.now()+3000;const poll=()=>{L.ed.caretRect()?resolve(true):Date.now()>end?resolve(false):setTimeout(poll,20)};poll()})");
          assert.equal(caretReady, true, 'standalone Wordx has a laid-out caret before typing');
          await page.send('Input.insertText', { text: 't' });
          const suggestion = await page.evaluate("new Promise((resolve)=>{const end=Date.now()+1200;const poll=()=>{const tip=document.querySelector('[data-react-autocomplete=wordx]');tip?resolve(tip.textContent):Date.now()>end?resolve(false):setTimeout(poll,20)};poll()})");
          assert.equal(suggestion, 'September (Press ENTER to Insert)', `standalone Wordx renders its AutoComplete suggestion through the React package: ${JSON.stringify({ errors: page.errors })}`);
          await page.send('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13, nativeVirtualKeyCode: 13 });
          await page.send('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13, nativeVirtualKeyCode: 13 });
          const completed = await page.evaluate("new Promise((resolve)=>{const end=Date.now()+1000;const poll=()=>{const text=L.D.ptext(L.D.firstPara(L.D.doc.main.blocks));text==='September'?resolve(text):Date.now()>end?resolve(text):setTimeout(poll,20)};poll()})");
          assert.equal(completed, 'September', 'standalone React Wordx accepts the suggestion using the existing document transaction');
          const closeRace = await page.evaluate(`(async () => {
            const {app, D, ui, ed} = L;
            const first = D.doc, {msg} = ui, {discard} = VO;
            const discarded = [];
            let answer;
            try {
              ui.msg = () => new Promise(resolve => { answer = resolve; });
              VO.discard = d => discarded.push(d === first ? 'first' : 'second');
              const pending = app.closeDocument();
              await app.newDocument();
              const second = D.doc;
              ed.typeText('Keep this window');
              answer(1);
              const closed = await pending;
              return {closed, windows:app.docs.length, active:D.doc === second, discarded};
            } finally { ui.msg = msg; VO.discard = discard; }
          })()`);
          assert.deepEqual(closeRace, {closed:false, windows:2, active:true, discarded:[]}, 'a stale No answer cannot discard or close another document');
          const decisions = await page.evaluate(`(async () => {
            const {app, D, ed, ui, saveFileAs} = L;
            const {msg} = ui, {discard} = VO;
            const second = D.doc;
            let discarded = 0, writes = 0, answer;
            try {
              VO.discard = d => { if (d === second) discarded++; };
              ui.msg = () => new Promise(resolve => { answer = resolve; });
              L.saveFileAs = async () => { writes++; return 'saved'; };
              const pending = app.closeDocument();
              app.switchTo(0); app.switchTo(1);
              answer(0);
              const switched = await pending;
              ui.msg = async () => 2;
              const cancelled = await app.closeDocument();
              ui.msg = async () => 0;
              L.saveFileAs = async () => { writes++; ed.typeText(' during save'); return 'saved'; };
              const saved = await app.closeDocument();
              const kept = D.doc === second && D.doc.dirty && D.ptext(D.firstPara(D.doc.main.blocks)).endsWith(' during save');
              ui.msg = async () => 1;
              const closed = await app.closeDocument();
              const restored = D.ptext(D.firstPara(D.doc.main.blocks));
              D.undo();
              return {switched, cancelled, saved, kept, closed, writes, discarded, restored, windows:app.docs.length,
                previousText:D.ptext(D.firstPara(D.doc.main.blocks))};
            } finally { ui.msg = msg; VO.discard = discard; L.saveFileAs = saveFileAs; }
          })()`);
          assert.deepEqual(decisions, {switched:false, cancelled:false, saved:false, kept:true, closed:true, writes:1,
            discarded:1, restored:'September', windows:1, previousText:'Sept'}, 'closing honors the prompt version, protects edits during save and restores the previous window history');
          const actualPrompt = await page.evaluate(`(async () => {
            const {app, D, saveFileAs} = L;
            const target = D.doc;
            let written = false;
            try {
              L.saveFileAs = async (name, blob) => {
                written = name === 'Standalone AutoComplete.docx' && blob.size > 0;
                return 'saved';
              };
              const pending = app.closeDocument();
              const end = performance.now() + 2000;
              let button;
              do {
                await new Promise(resolve => requestAnimationFrame(resolve));
                button = document.querySelector('.vibeoffice-message-dialog__actions .primary');
              } while (!button?.checkVisibility() && performance.now() < end);
              const body = document.querySelector('.vibeoffice-message-dialog__body');
              if (!button?.checkVisibility() || !body?.textContent.includes(app.fileName)) return false;
              button.click();
              return [await pending, written, target.dirty, target !== D.doc, D.doc.dirty];
            } finally { L.saveFileAs = saveFileAs; }
          })()`);
          assert.deepEqual(actualPrompt, [true,true,false,true,false], 'the visible Save prompt names the document and closes it only after a successful write');
        }
        if (editor.id === 'wordx') {
          const localFiles = await page.evaluate(`(async () => {
            const {D,app,ed} = L;
            const root = await navigator.storage.getDirectory();
            const folderName = crypto.randomUUID();
            const dir = await root.getDirectoryHandle(folderName,{create:true});
            const {showOpenFilePicker,showSaveFilePicker} = window;
            try {
              const make = async name => {
                const h = await dir.getFileHandle(name+'.docx',{create:true});
                const doc = D.newDoc();
                doc.main.blocks = [D.para([D.text(name)])];
                const bytes = await L.docx.write(doc,{format:'docx'});
                const stream = await h.createWritable();
                await stream.write(bytes); await stream.close();
                return h;
              };
              const read = async h => {
                const f = await h.getFile();
                const {doc} = await app.readDocx(await f.arrayBuffer(),f.name);
                return D.ptext(D.firstPara(doc.main.blocks));
              };
              const first = await make('First'), second = await make('Second'), copy = await make('Copy');
              const choices = [first,second];
              window.showOpenFilePicker = async () => [choices.shift()];
              let saveAs = 0;
              window.showSaveFilePicker = async () => { saveAs++; return copy; };
              await VO.reactFileOpen();
              const index = app.cur;
              await VO.reactFileOpen();
              const secondIndex = app.cur;
              app.switchTo(index);
              ed.typeText('Edited ');
              await app.save();
              const inPlace = [await read(first), await read(second), D.doc.dirty];
              await app.saveAs();
              ed.typeText('copy ');
              await app.save();
              app.switchTo(secondIndex);
              ed.typeText('Updated ');
              await app.save();
              const {compatibility} = L.ui;
              let interrupted;
              try {
                L.ui.compatibility = async () => { app.switchTo(index); return []; };
                interrupted = await app.save();
              } finally { L.ui.compatibility = compatibility; }
              return {inPlace, saveAs, interrupted, final:[await read(first),await read(second),await read(copy)]};
            } finally {
              window.showOpenFilePicker = showOpenFilePicker;
              window.showSaveFilePicker = showSaveFilePicker;
              await root.removeEntry(folderName,{recursive:true});
            }
          })()`);
          assert.deepEqual(localFiles, {inPlace:['Edited First','Second',false],saveAs:1,interrupted:'declined',
            final:['Edited First','Updated Second','Edited copy First']}, 'in-place saves and Save As follow each Wordx window, not the last file picked');
          await page.evaluate('L.app.loadDoc(L.D.newDoc(),"Recovery")');
          // Shorten only the idle delay; use real DOCX snapshots, IndexedDB and a fresh page.
          const autosave = `async text => {
            const timer = window.setTimeout;
            const previous = window.__vibeofficeDraftRecoveries?.wordx;
            try {
              window.setTimeout = (fn, ms, ...args) => timer(fn, ms >= 14990 ? 1 : ms, ...args);
              L.ed.typeText(text);
            } finally { window.setTimeout = timer; }
            const end = performance.now() + 4000;
            while (performance.now() < end) {
              const update = window.__vibeofficeDraftRecoveries?.wordx;
              if (update !== previous && update?.drafts.length) return update.drafts.map(d => d.id);
              await new Promise(resolve => timer(resolve, 20));
            }
            return [];
          }`;
          const ids = await page.evaluate(`(${autosave})('Recover this text')`);
          assert.equal(ids.length, 1, 'Wordx persists a DOCX draft in the default browser store');
          assert.deepEqual(page.errors, []);
          assert.deepEqual(page.requests, []);
          await page.close();
          page = await openPage(undefined, {timeout:15000, bypassServiceWorker:true});
          const restored = await page.evaluate(`(async () => {
            const end = performance.now() + 6000;
            const poll = () => new Promise(resolve => setTimeout(resolve, 20));
            while (!window.__vibeofficeDraftRecoveries?.wordx && performance.now() < end) await poll();
            const update = window.__vibeofficeDraftRecoveries.wordx;
            const draft = update.drafts.find(item => item.id === ${JSON.stringify(ids[0])});
            update.restore(draft);
            while (!L.D.doc.dirty && performance.now() < end) await poll();
            return [L.D.ptext(L.D.firstPara(L.D.doc.main.blocks)), L.D.doc.dirty, L.app.saved];
          })()`);
          assert.deepEqual(restored, ['Recover this text',true,false], 'fresh page recovers unsaved text from the persisted DOCX');
          assert.deepEqual(await page.evaluate(`(${autosave})(' again')`), ids, 'editing a recovered document replaces its own draft instead of creating a duplicate');
          assert.equal(await page.evaluate(`(async () => {
            const {saveFileAs} = L;
            try {
              L.saveFileAs = async () => 'saved';
              await L.app.save();
              const end = performance.now() + 2000;
              while (window.__vibeofficeDraftRecoveries.wordx.drafts.length && performance.now() < end) await new Promise(resolve => setTimeout(resolve,20));
              return window.__vibeofficeDraftRecoveries.wordx.drafts.length;
            } finally { L.saveFileAs = saveFileAs; }
          })()`), 0, 'saving a recovered document removes its persisted draft');
          assert.equal((await page.evaluate(`(${autosave})(' undo me')`)).length, 1);
          assert.deepEqual(await page.evaluate(`(async () => {
            L.D.undo();
            const end = performance.now() + 2000;
            while (window.__vibeofficeDraftRecoveries.wordx.drafts.length && performance.now() < end) await new Promise(resolve => setTimeout(resolve,20));
            return [L.D.doc.dirty, window.__vibeofficeDraftRecoveries.wordx.drafts.length];
          })()`), [false,0], 'undo to the saved version removes the obsolete draft');
          assert.equal((await page.evaluate(`(${autosave})(' competing tab')`)).length,1);
          const concurrentSave=await page.evaluate(`(async()=>{
            const previous=window.__vibeofficeDraftRecoveries.wordx;
            const [draft]=previous.drafts;
            await new Promise((resolve,reject)=>{
              const request=indexedDB.open('vibeoffice-react-drafts');
              request.onerror=()=>reject(request.error);
              request.onsuccess=()=>{
                const db=request.result,tx=db.transaction('documents','readwrite');
                tx.objectStore('documents').put({...draft,storageRevision:'another-tab',name:'Other tab.docx'});
                tx.oncomplete=()=>{db.close(); resolve()}; tx.onabort=()=>reject(tx.error);
              };
            });
            const write=async text=>{
              await VO.reactDirectHost.saveDraft({...draft,snapshot:new Blob([text])},L.D.doc);
              return window.__vibeofficeDraftRecoveries.wordx.drafts;
            };
            const first=await write('local change');
            const second=await write('next change');
            const local=second.find(d=>d.id!==draft.id);
            const conflict=[first.length,second.length,!!local && first.some(d=>d.id===local.id),await local?.snapshot.text()];
            const refreshed=window.__vibeofficeDraftRecoveries.wordx;
            const {saveFile,saveFileAs}=L;
            try {
              L.saveFile=L.saveFileAs=async()=> 'saved';
              await L.app.save();
              const end=performance.now()+2000;
              while(window.__vibeofficeDraftRecoveries.wordx===refreshed && performance.now()<end) await new Promise(r=>requestAnimationFrame(r));
              const updated=window.__vibeofficeDraftRecoveries.wordx;
              const result=[L.D.doc.dirty,updated.drafts.map(d=>d.storageRevision),conflict];
              if(updated.drafts.length) await updated.discard(draft.id);
              return result;
            } finally { L.saveFile=saveFile; L.saveFileAs=saveFileAs; }
          })()`);
          assert.deepEqual(concurrentSave,[false,['another-tab'],[2,2,true,'next change']],'conflicting autosaves keep one local copy and saving only clears that copy');
        }
        assert.equal(await page.evaluate(`(() => {
          const container = document.querySelector('.vibe-editor');
          const app = container.querySelector('.vibe-editor__engine #app').getBoundingClientRect();
          return getComputedStyle(container).display === 'flex' && app.height > 0 && app.bottom <= innerHeight + 1;
        })()`), true, `${editor.id} loads shared frame styles and fits the viewport`);
        assert.equal(await page.evaluate('location.pathname'), '/');
        assert.equal(await page.evaluate("document.querySelectorAll('iframe').length"), 0);
        assert.deepEqual(page.errors, []);
        assert.deepEqual(page.requests, []);
      } finally {
        if (page) await page.close();
        server.kill();
      }
    }
  } finally {
    if (previousBase === undefined) delete process.env.BASE; else process.env.BASE = previousBase;
  }
});
