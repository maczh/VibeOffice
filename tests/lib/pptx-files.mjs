import assert from 'node:assert/strict';
import { openPage } from '../../tools/ooxml/cdp.mjs';

export async function checkPptxFiles(page) {
  const folder = await page.evaluate('crypto.randomUUID()');
  let second;
  try {
    const result = await page.evaluate(`(async () => {
      const dir = await (await navigator.storage.getDirectory()).getDirectoryHandle('${folder}',{create:true});
      const handle = await dir.getFileHandle('Plan.v2.pptx',{create:true});
      const {showOpenFilePicker,showSaveFilePicker,setTimeout:timer} = window;
      const {app,ui} = L, {msg} = ui;
      try {
        const blank = L.pres.slides.length;
        ui.exec('newSlide');
        const out = await handle.createWritable();
        await out.write(await L.pptx.write(L.pres,{format:'pptx'}));
        await out.close();
        ui.msg = async () => 1;
        window.showOpenFilePicker = async () => [handle];
        window.showSaveFilePicker = async () => { throw new Error('Save must reuse the opened handle'); };
        await VO.reactFileOpen();
        const opened = [app.fileName,L.pres.slides.length,L.hist.dirty];
        ui.exec('newSlide');
        const status = await app.save();
        const saved = await L.pptx.read(await (await handle.getFile()).arrayBuffer());
        window.setTimeout = (fn,ms,...args) => timer(fn,ms>=14990 ? 1 : ms,...args);
        ui.exec('newSlide');
        window.setTimeout = timer;
        const end = performance.now()+4000;
        let draft;
        do {
          await new Promise(r=>timer(r,20));
          draft = window.__vibeofficeDraftRecoveries?.pptx?.drafts.find(d=>d.name==='Plan.v2.pptx');
        } while (!draft && performance.now()<end);
        return {blank,opened,status,count:saved.slides.length,id:draft?.id};
      } finally {
        ui.msg = msg;
        window.showOpenFilePicker = showOpenFilePicker;
        window.showSaveFilePicker = showSaveFilePicker;
        window.setTimeout = timer;
      }
    })()`);
    const {id,...roundtrip} = result;
    assert.deepEqual(roundtrip,{blank:1,opened:['Plan.v2',2,false],status:'saved',count:3});
    assert.ok(id,'the fourth slide is in a persistent recovery draft');
    second = await openPage(undefined,{ready:`!!window.__vibeofficeDraftRecoveries?.pptx?.drafts.some(d=>d.id===${JSON.stringify(id)})`,timeout:15000,bypassServiceWorker:true});
    const restored = await second.evaluate(`(async () => {
      const {app,ui} = L;
      const recovery = window.__vibeofficeDraftRecoveries.pptx;
      const draft = recovery.drafts.find(d=>d.id===${JSON.stringify(id)});
      const {msg} = ui, {showSaveFilePicker} = window;
      try {
        ui.exec('newSlide');
        const original = L.pres, name = app.fileName;
        let prompts = 0;
        ui.msg = async () => { prompts++; return 2; };
        recovery.restore(draft);
        await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
        const cancelled = [prompts,L.pres===original,app.fileName===name,L.hist.dirty];
        ui.msg = async () => 1;
        recovery.restore(draft);
        const end = performance.now()+5000;
        while (original===L.pres && performance.now()<end) await new Promise(r=>setTimeout(r,20));
        const state = [app.fileName,L.pres.slides.length,L.hist.dirty];
        const dir = await (await navigator.storage.getDirectory()).getDirectoryHandle('${folder}');
        const handle = await dir.getFileHandle('Restored.pptx',{create:true});
        window.showSaveFilePicker = async () => handle;
        await app.save();
        const saved = await L.pptx.read(await (await handle.getFile()).arrayBuffer());
        const pending = () => window.__vibeofficeDraftRecoveries.pptx.drafts.some(d=>d.id===draft.id);
        while (pending() && performance.now()<end) await new Promise(r=>setTimeout(r,20));
        return {cancelled,state,saved:[saved.slides.length,L.hist.dirty,pending()]};
      } finally { ui.msg = msg; window.showSaveFilePicker = showSaveFilePicker; }
    })()`);
    assert.deepEqual(restored,{cancelled:[1,true,true,true],state:['Plan.v2',4,true],saved:[4,false,false]});
    assert.deepEqual(second.errors,[]);
    assert.deepEqual(second.requests,[]);
  } finally {
    if (second) await second.close();
    await page.evaluate(`navigator.storage.getDirectory().then(root=>root.removeEntry('${folder}',{recursive:true}))`);
  }
}
