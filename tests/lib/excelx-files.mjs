import assert from 'node:assert/strict';
import { openPage } from '../../tools/ooxml/cdp.mjs';

// Use the dependency chain created by checkExcelxCore: D1 = (A1 + A1*3)*3.
export async function checkExcelxFiles(page) {
  const folder = await page.evaluate('crypto.randomUUID()');
  let recovered;
  try {
    const result = await page.evaluate(`(async () => {
      const {app,grid,ops} = L;
      const dir = await (await navigator.storage.getDirectory()).getDirectoryHandle('${folder}',{create:true});
      const source = await dir.getFileHandle('Source.xlsx',{create:true});
      const copy = await dir.getFileHandle('Copy.xlsx',{create:true});
      const stream = await source.createWritable();
      await stream.write(await L.xlsxWrite.write(grid.wb,{type:'xlsx'}));
      await stream.close();
      const read = async handle => {
        const w = await L.xlsxRead.read(new Uint8Array(await (await handle.getFile()).arrayBuffer()));
        return [w.sheets[0].get(0,0).v,w.sheets[0].get(0,3).f,w.sheets[0].get(0,3).v];
      };
      const {showOpenFilePicker,showSaveFilePicker} = window;
      const enter = v => ops.tx(grid.wb,'Update source',()=>ops.enter(grid.sheet(),0,0,String(v)));
      try {
        app.newWorkbook();
        window.showOpenFilePicker = async () => [source];
        let picks = 0;
        window.showSaveFilePicker = async () => { picks++; return copy; };
        await VO.reactFileOpen();
        const book = app.books[app.cur];
        const opened = [book.name,book.dirty,grid.sheet().get(0,3)?.v];
        enter(8);
        await app.save();
        enter(9);
        await app.saveAs();
        enter(10);
        await app.save();
        const saved = {opened,picks,dirty:book.dirty,source:await read(source),copy:await read(copy)};
        const timer = window.setTimeout;
        try {
          window.setTimeout = (fn,ms,...args) => timer(fn,ms >= 14990 ? 1 : ms,...args);
          enter(11);
        } finally { window.setTimeout = timer; }
        const end = performance.now()+4000;
        while (performance.now()<end) {
          const draft = window.__vibeofficeDraftRecoveries?.excelx?.drafts.find(d=>d.name===book.name);
          if (draft) return {...saved,id:draft.id};
          await new Promise(resolve=>timer(resolve,20));
        }
        return saved;
      } finally {
        window.showOpenFilePicker = showOpenFilePicker;
        window.showSaveFilePicker = showSaveFilePicker;
      }
    })()`);
    const {id,...saved} = result;
    assert.deepEqual(saved,{opened:['Source.xlsx',false,84],picks:1,dirty:false,source:[8,'C1*3',96],copy:[10,'C1*3',120]},'Excelx saves source and copy independently with live formulas and cached values');
    assert.ok(id,'automatic XLSX recovery snapshot was persisted');
    recovered = await openPage(undefined,{ready:'!!window.__vibeofficeDraftRecoveries?.excelx',timeout:15000,bypassServiceWorker:true});
    const recovery = await recovered.evaluate(`(async () => {
      const {app,grid,ops} = L;
      const update = window.__vibeofficeDraftRecoveries.excelx;
      const draft = update.drafts.find(item => item.id === ${JSON.stringify(id)});
      const current = () => app.books[app.cur];
      const original = current(), originalName = original.name;
      const {elsewhere} = VO;
      let cancelled;
      try {
        VO.elsewhere = async () => true;
        update.restore(draft);
        await new Promise(resolve=>requestAnimationFrame(resolve));
        cancelled = current() === original && !original.dirty && original.name === originalName;
      } finally { VO.elsewhere = elsewhere; }
      update.restore(draft);
      const end = performance.now()+5000;
      while (current() === original && performance.now()<end) await new Promise(resolve=>setTimeout(resolve,20));
      const restored = [current().dirty,current().untitled,current().saved,grid.sheet().get(0,3)?.v];
      ops.tx(grid.wb,'Recalculate after recovery',()=>ops.enter(grid.sheet(),0,0,'12'));
      const {showSaveFilePicker} = window;
      try {
        const dir = await (await navigator.storage.getDirectory()).getDirectoryHandle('${folder}');
        const handle = await dir.getFileHandle('Recovered.xlsx',{create:true});
        window.showSaveFilePicker = async () => handle;
        await app.save();
        const w = await L.xlsxRead.read(new Uint8Array(await (await handle.getFile()).arrayBuffer()));
        const pending = () => window.__vibeofficeDraftRecoveries.excelx.drafts.some(d=>d.id===draft.id);
        while (pending() && performance.now()<end) await new Promise(resolve=>setTimeout(resolve,20));
        return {cancelled,restored,dirty:current().dirty,bound:current().saved && !current().untitled,remaining:pending(),saved:w.sheets[0].get(0,3)?.v};
      } finally { window.showSaveFilePicker = showSaveFilePicker; }
    })()`);
    assert.deepEqual(recovery,{cancelled:true,restored:[true,true,false,132],dirty:false,bound:true,remaining:false,saved:144},'cancelled recovery leaves the active book untouched; successful recovery recalculates and clears only its own draft');
    assert.deepEqual(recovered.errors,[]);
    assert.deepEqual(recovered.requests,[]);
  } finally {
    if (recovered) await recovered.close();
    await page.evaluate(`navigator.storage.getDirectory().then(root=>root.removeEntry('${folder}',{recursive:true}))`);
  }
}
