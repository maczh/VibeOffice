import test from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import net from 'node:net';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { openPage } from '../../tools/ooxml/cdp.mjs';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const editors = [
  { id: 'wordx', extension: '.docx' },
  { id: 'excelx', extension: '.xlsx' },
  { id: 'pptx', extension: '.pptx' },
];

async function unusedPort() {
  const probe = net.createServer();
  await new Promise((resolve) => probe.listen(0, '127.0.0.1', resolve));
  const port = probe.address().port;
  await new Promise((resolve) => probe.close(resolve));
  return port;
}

test('standalone React editors retain real Ribbon pointer workflows and local-save shortcuts in all three editors', { timeout: 90000 }, async () => {
  const previousBase = process.env.BASE;
  const previousCdp = process.env.CDP;

  try {
  for (const editor of editors) {
    const port = await unusedPort();
    const base = `http://127.0.0.1:${port}`;
    const server = spawn('python3', [path.join(root, 'tools/serve.py'), String(port), path.join(root, editor.id, 'standalone')], { stdio: 'ignore' });
    process.env.BASE = base;
    process.env.CDP ||= 'http://127.0.0.1:9250';
    let page;
    const waitFor = (expression, timeout = 15000) => page.evaluate(`new Promise((resolve) => { const end = Date.now() + ${timeout}; const poll = () => { const value = (${expression}); value ? resolve(true) : Date.now() > end ? resolve(false) : setTimeout(poll, 40); }; poll(); })`);

    try {
      for (let attempt = 0; attempt < 80 && !await fetch(base).then((response) => response.ok).catch(() => false); attempt++) await new Promise((resolve) => setTimeout(resolve, 100));
      page = await openPage(undefined, { url: `${base}/?new`, ready: 'document.readyState === "complete"', timeout: 40000, bypassServiceWorker: true });
      await page.send('Emulation.setDeviceMetricsOverride', { width: 1280, height: 800, deviceScaleFactor: 1, mobile: false });
      const ready = await waitFor(`document.querySelector('.vibe-editor__engine #app') && window.L?.APP_ID === ${JSON.stringify(editor.id)}`);
      assert.ok(ready, `${editor.id} standalone app mounts: ${JSON.stringify({ errors: page.errors.slice(-4) })}`);

      await page.evaluate("window.VO?.look?.set?.('paper2016')");
      const insertVisible = await waitFor(`(() => { const rect = document.querySelector('.vibeoffice-react-ribbon .rb-tab[data-tab="insert"]')?.getBoundingClientRect(); return !!rect && rect.width > 0 && rect.height > 0; })()`);
      assert.ok(insertVisible, `${editor.id} standalone renders the Paper 2016 Ribbon`);
      const point = await page.evaluate(`(() => { const rect = document.querySelector('.vibeoffice-react-ribbon .rb-tab[data-tab="insert"]').getBoundingClientRect(); return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 }; })()`);
      await page.send('Input.dispatchMouseEvent', { type: 'mouseMoved', x: point.x, y: point.y });
      await page.send('Input.dispatchMouseEvent', { type: 'mousePressed', x: point.x, y: point.y, button: 'left', buttons: 1, clickCount: 1 });
      await page.send('Input.dispatchMouseEvent', { type: 'mouseReleased', x: point.x, y: point.y, button: 'left', buttons: 0, clickCount: 1 });
      assert.equal(await page.evaluate("document.querySelector('.vibeoffice-react-ribbon .rb-tab[aria-selected=true]')?.dataset.tab"), 'insert', `${editor.id} selects the React Ribbon tab through real pointer input`);

      const deckName = editor.id === 'pptx' ? await page.evaluate('L.app.fileName') : null;
      await page.evaluate(`(() => { window.__standaloneSaved = null; window.__standalonePickerCalls = 0; Object.defineProperty(window, 'showSaveFilePicker', { configurable: true, value: async ({ suggestedName }) => { window.__standalonePickerCalls++; return { async createWritable() { return { async write(blob) { window.__standaloneSaved = { name: suggestedName, size: blob.size, signature: Array.from(new Uint8Array(await blob.slice(0, 4).arrayBuffer())) }; }, async close() {}, async abort() {} }; }, async getFile() { return new File([new Uint8Array([1])], suggestedName); } }; } }); })()`);
      const editorPoint = await page.evaluate(`(() => { const rect = document.querySelector('.vibe-editor__engine').getBoundingClientRect(); return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 }; })()`);
      await page.send('Input.dispatchMouseEvent', { type: 'mousePressed', x: editorPoint.x, y: editorPoint.y, button: 'left', buttons: 1, clickCount: 1 });
      await page.send('Input.dispatchMouseEvent', { type: 'mouseReleased', x: editorPoint.x, y: editorPoint.y, button: 'left', buttons: 0, clickCount: 1 });
      for (let attempt = 0; attempt < (editor.id === 'pptx' ? 2 : 1); attempt++) {
        if (editor.id === 'pptx') {
          const corner = await page.evaluate(`(async () => {
            window.__standaloneSaved = null;
            L.ui.exec('newSlide');
            await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
            const rect = L.ed.canvas.getBoundingClientRect();
            return { x:rect.left + 10, y:rect.top + 10 };
          })()`);
          for (const type of ['mousePressed','mouseReleased']) await page.send('Input.dispatchMouseEvent',{type,...corner,button:'left',clickCount:1});
          assert.deepEqual(await page.evaluate('[L.hist.dirty,L.ed.scroller.contains(document.activeElement),document.activeElement.tagName]'),[true,true,'DIV']);
        }
        for (const [type, key, code, modifiers] of [
          ['keyDown', 'Control', 'ControlLeft', 2],
          ['keyDown', 's', 'KeyS', 2],
          ['keyUp', 's', 'KeyS', 2],
          ['keyUp', 'Control', 'ControlLeft', 0],
        ]) await page.send('Input.dispatchKeyEvent', { type, key, code, modifiers, ...(key === 's' ? { windowsVirtualKeyCode: 83, nativeVirtualKeyCode: 83 } : {}) });

        const saved = await waitFor('window.__standaloneSaved && window.__standaloneSaved.size > 100', 12000);
        const result = await page.evaluate('window.__standaloneSaved');
        assert.ok(saved && result.name.endsWith(editor.extension) && result.signature.join(',') === '80,75,3,4', `${editor.id} saves an Office package through real Ctrl+S input: ${JSON.stringify({ result, pickerCalls: await page.evaluate('window.__standalonePickerCalls'), app: await page.evaluate('({id:L?.APP_ID,file:L?.app?.fileName,dirty:L?.app?.dirty,command:!!L?.ui?.cmds?.save,focus:document.activeElement.tagName})'), errors: page.errors.slice(-4) })}`);
        if (editor.id === 'pptx') {
          assert.equal(result.name, `${deckName}.pptx`);
          assert.ok(await waitFor('!L.hist.dirty'));
          assert.deepEqual(await page.evaluate('[L.app.fileName,window.__standalonePickerCalls]'), [deckName,1]);
        }
      }
      if (editor.id === 'pptx') {
        const races = await page.evaluate(`(async () => {
          const {app,ui,model} = L;
          const {compatibility,msg} = ui, {saveFile} = L, {saved,discard} = VO;
          const replace = name => app.loadPres(model.newPresentation(app.newSize()), name);
          let writes = 0, cleanups = 0;
          try {
            VO.saved = VO.discard = () => { cleanups++; };
            L.saveFile = async () => { writes++; return 'saved'; };
            ui.compatibility = async () => { replace('Second'); return []; };
            const stale = await app.save();
            const afterSwitch = [stale,app.fileName,writes,app.saved];
            ui.compatibility = async () => [];
            L.saveFile = async () => { ui.exec('newSlide'); return 'saved'; };
            const changed = await app.save();
            const afterEdit = [changed,L.hist.dirty,cleanups];
            ui.msg = async () => { replace('Third'); return 1; };
            await app.newPresentation();
            return {afterSwitch,afterEdit,afterPrompt:[app.fileName,cleanups]};
          } finally {
            ui.compatibility = compatibility; ui.msg = msg; L.saveFile = saveFile;
            VO.saved = saved; VO.discard = discard;
          }
        })()`);
        assert.deepEqual(races, {afterSwitch:['declined','Second',0,false],afterEdit:['saved',true,0],afterPrompt:['Third',0]}, 'stale save and discard decisions cannot replace another presentation or clear newer edits');
      }
      assert.deepEqual(page.errors, []);
      assert.deepEqual(page.requests, []);
    } finally {
      if (page) await page.close();
      server.kill();
    }
  }
  } finally {
    if (previousBase === undefined) delete process.env.BASE; else process.env.BASE = previousBase;
    if (previousCdp === undefined) delete process.env.CDP; else process.env.CDP = previousCdp;
  }
});
