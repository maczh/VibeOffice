import assert from 'node:assert/strict';
import { mkdir, writeFile } from 'node:fs/promises';

export async function checkCombo(page, app) {
  const paint = () => page.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  const click = async selector => {
    const point = await page.evaluate(`(() => {const b=document.querySelector('${selector}').getBoundingClientRect();return {x:b.left+b.width/2,y:b.top+b.height/2}})()`);
    for (const type of ['mousePressed','mouseReleased']) await page.send('Input.dispatchMouseEvent',{type,...point,button:'left',clickCount:1});
    await page.send('Input.dispatchMouseEvent',{type:'mouseMoved',x:5,y:5});
    await paint();
  };
  const key = async (key,code) => {
    for (const type of ['rawKeyDown','keyUp']) await page.send('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:code});
    await paint();
  };
  await page.evaluate(`(() => {
    let current = 'Option 95';
    const control = L.ui.combo({id:'parity-select',value:()=>current,onChange:value=>{current=value},
      options:()=>[{heading:'Options'},...Array.from({length:100},(_,i)=>'Option '+i)]});
    control.id='parity-combo';
    control.style.cssText='position:fixed;top:105px;left:300px;width:140px;z-index:100';
    document.querySelector('#app').append(control);
    L.ui.refresh();
  })()`);
  await paint();
  await click('#parity-select');
  const focus = await page.evaluate(`document.querySelector('#parity-combo').classList.contains('focus')`);
  await page.send('Input.insertText',{text:'discard'});
  await key('Escape',27);
  assert.deepEqual(await page.evaluate(`[document.querySelector('#parity-select').value,document.querySelector('#parity-combo').classList.contains('focus')]`),['Option 95',false]);
  const row = cls => page.evaluate(`(() => {
    const panel=document.querySelector('.menu.combo-list'),item=panel?.querySelector('.m-item.${cls}');
    if (!item) return null;
    const r=item.getBoundingClientRect(),p=panel.getBoundingClientRect();
    return [item.querySelector('.m-lbl').textContent,r.top>=p.top && r.bottom<=p.bottom && item.contains(document.elementFromPoint(r.left+10,r.top+r.height/2))];
  })()`);
  for (let i=0;i<2;i++) {
    await click('#parity-combo .combo-btn');
    const checked=await row('chk');
    if (!i && process.env.COMBO_SHOTS) {
      await mkdir(process.env.COMBO_SHOTS,{recursive:true});
      const {data}=await page.send('Page.captureScreenshot',{format:'png'});
      await writeFile(`${process.env.COMBO_SHOTS}/${app}.png`,Buffer.from(data,'base64'));
    }
    assert.deepEqual({focus,checked},{focus:true,checked:['Option 95',true]},app);
    if (app !== 'lectern') {
      // On short viewports the popup can overlap its trigger and receive pointerenter.
      const active = await row('act');
      const start = active ? Number(active[0].split(' ')[1]) : -1;
      await key('ArrowDown',40);
      assert.deepEqual(await row('act'),[`Option ${(start+1)%100}`,true]);
      await key('ArrowUp',38);
      assert.deepEqual(await row('act'),[`Option ${(start+100)%100}`,true]);
      assert.equal(await page.evaluate(`document.querySelectorAll('.combo-list .act').length`),1);
    }
    await key('Escape',27);
    assert.equal(await page.evaluate(`!!document.querySelector('.menu.combo-list')`),false);
  }
  // Heading and separator entries count in the model but are not selectable rows.
  await page.evaluate(`L.ui.openMenu([{heading:'Group'},{sep:true},{label:'Parent',raw:true,sub:[
    {heading:'Actions'},{label:'Unavailable',disabled:true},{sep:true},
    {label:'Child',raw:true,run:()=>document.querySelector('#parity-combo').dataset.picked='child'}
  ]}],{left:320,bottom:170})`);
  await paint();
  await key('ArrowDown',40);
  for (let pass=0;pass<2;pass++) {
    await key('ArrowRight',39);
    assert.deepEqual(await page.evaluate(`[...document.querySelectorAll('.menu .m-item.act .m-lbl')].map(el=>el.textContent)`),['Parent','Child'],app);
    if (!pass) {
      await key('ArrowLeft',37);
      if (app !== 'lectern') assert.equal(await page.evaluate(`document.activeElement===document.querySelector('.vibeoffice-menu-layer')`),true);
    } else {
      await key('Enter',13);
      assert.equal(await page.evaluate(`document.querySelector('#parity-combo').dataset.picked`),'child');
    }
  }
  await page.evaluate(`(() => {
    let opens = 0;
    L.ui.openMenu([{label:'Dynamic',raw:true,sub:()=>{
      const label='Choice '+(++opens);
      return [{label,raw:true,run:()=>document.querySelector('#parity-combo').dataset.picked=label}];
    }}],{left:320,bottom:170});
  })()`);
  await paint();
  await key('ArrowDown',40);
  for (let n=1;n<=2;n++) {
    await key('ArrowRight',39);
    assert.deepEqual(await page.evaluate(`[...document.querySelectorAll('.menu .m-item.act .m-lbl')].map(el=>el.textContent)`),['Dynamic',`Choice ${n}`],`${app} resolves dynamic submenu ${n}: ${JSON.stringify(page.errors)}`);
    await key(n===1?'ArrowLeft':'Enter',n===1?37:13);
  }
  assert.equal(await page.evaluate(`document.querySelector('#parity-combo').dataset.picked`),'Choice 2');
  // Escape and a command without a focus target must not strand typing on body.
  await page.evaluate(`(() => {
    const input=document.createElement('input');
    input.id='parity-focus';
    input.style.cssText='position:absolute;left:0;top:32px;width:120px';
    document.querySelector('#parity-combo').append(input);
  })()`);
  for (const action of ['cancel','accept','redirect']) {
    await page.evaluate(`(() => {
      const input=document.querySelector('#parity-focus');
      input.focus();
      L.ui.openMenu([{label:'Action',run:()=>{
        input.dataset.action='${action}';
        if ('${action}'==='redirect') document.querySelector('#parity-select').focus();
      }}],{left:320,bottom:170},{selectFirst:true});
    })()`);
    await paint();
    if (action==='cancel') await key('Escape',27); else await key('Enter',13);
    assert.deepEqual(await page.evaluate(`[document.activeElement.id,document.querySelector('#parity-focus').dataset.action||'',!!document.querySelector('.menu')]`),
      [action==='redirect'?'parity-select':'parity-focus',action==='cancel'?'':action,false],`${app} ${action} focus`);
    if (action==='cancel') {
      await page.send('Input.insertText',{text:'continued'});
      assert.equal(await page.evaluate(`document.querySelector('#parity-focus').value`),'continued');
    }
  }
  if (app !== 'lectern') {
    await page.evaluate(`(() => {
      document.querySelector('#parity-focus').focus();
      L.ui.openMenu([{label:'Cancel'}],{left:550,bottom:170});
    })()`);
    await paint();
    // The outer host owns this input, independently of the editor's Ribbon.
    await page.evaluate(`(() => {
      const input=document.createElement('input');
      input.id='parity-outside';
      input.style.cssText='position:fixed;left:40px;top:200px;width:100px;z-index:99999';
      document.body.append(input);
    })()`);
    await click('#parity-outside');
    assert.deepEqual(await page.evaluate(`[document.activeElement.id,!!document.querySelector('.menu')]`),['parity-outside',false],`${app} outside click owns focus`);
    await page.evaluate(`(() => {
      document.querySelector('#parity-outside').remove();
      document.querySelector('#parity-focus').focus();
      L.ui.openMenu([{label:'Detached'}],{left:550,bottom:170});
    })()`);
    await paint();
    await page.evaluate(`document.querySelector('#parity-combo').remove()`);
    await key('Escape',27);
    assert.equal(await page.evaluate(`!!document.querySelector('.menu')`),false);
  } else await page.evaluate(`document.querySelector('#parity-combo').remove()`);
  if (app === 'wordx') {
    await page.evaluate(`VO.look.set('classic')`);
    await paint();
    const insert = await page.evaluate(`L.ui.menus.findIndex(menu=>menu.label==='&Insert')`);
    assert.ok(insert>=0);
    await click(`.menubar .mb-item:nth-child(${insert+1})`);
    const autoText = await page.evaluate(`(() => {
      const menu=L.ui.menus.find(menu=>menu.label==='&Insert');
      const items=typeof menu.items==='function'?menu.items():menu.items;
      return items.findIndex(item=>item.label==='&AutoText');
    })()`);
    assert.ok(autoText>=0);
    await click(`.vibeoffice-menu-layer [data-menu-index="${autoText}"]`);
    assert.equal(await page.evaluate(`document.querySelectorAll('.vibeoffice-menu-layer').length===2 && !!document.querySelectorAll('.vibeoffice-menu-layer')[1].querySelector('.m-item')`),true,'Wordx Insert > AutoText opens its actual dynamic options');
    await key('Escape',27);
    await key('Escape',27);
  }
}
