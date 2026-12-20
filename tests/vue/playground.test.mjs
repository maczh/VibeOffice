// Run after npm run build. Use the real production host, including its download handler.
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { preview } from 'vite'
import { open } from '../lib/input.mjs'
import { readDocx, docText } from '@voffice/vword/engine'
import { readPptx } from '@voffice/vpptx/engine'
import { readXlsx } from '@voffice/vexcel/engine'

test('Playground: keyboard edits reach the exported DOCX, XLSX and PPTX', async context => {
  const server = await preview({ configFile:false, root:'playground', preview:{ host:'127.0.0.1', port:0, open:false } })
  context.after(() => server.close())
  const t = await open('', { base:`http://127.0.0.1:${server.httpServer.address().port}`, ready:`!!document.querySelector('.pg .pg-body .p')` })
  context.after(() => t.close())
  // Capture only the download in this tab. No files go into the user's Downloads folder.
  await t.evaluate(`(() => {
    const create = URL.createObjectURL.bind(URL), blobs = new Map()
    URL.createObjectURL = blob => { const url = create(blob); blobs.set(url,blob); return url }
    document.addEventListener('click', event => {
      const link = event.target.closest('a[download]')
      if (link) { event.preventDefault(); window.saved = blobs.get(link.href) }
    },true)
  })()`)
  async function click(selector, dx, dy) {
    const point = await t.evaluate(`(() => { const r = document.querySelector(${JSON.stringify(selector)}).getBoundingClientRect();
      return { x:r.x + (${dx} ?? r.width/2), y:r.y + (${dy} ?? r.height/2) } })()`)
    await t.click(point)
  }
  async function save() {
    await t.evaluate('window.saved = null')
    await t.key('s', {ctrl:true})
    const bytes = await t.evaluate(`(async () => {
      for (let i=0; !window.saved && i<100; i++) await new Promise(r=>setTimeout(r,30))
      return Array.from(new Uint8Array(await window.saved.arrayBuffer()))
    })()`)
    return Uint8Array.from(bytes)
  }
  await click('.pg .pg-body .p')
  await t.type('Typed text')
  assert.equal(docText((await readDocx(await save())).doc).trim(),'Typed text')
  await t.evaluate(`(() => {
    const p = document.querySelector('.pg .pg-body .p')
    const text = document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode()
    getSelection().setBaseAndExtent(text, 1, text, 4)
  })()`)
  const colorButton = '.toolbar [title="Font Color"]'
  const dialog = '[role="dialog"][aria-label="Font Color"]'
  await click(colorButton)
  assert.ok(await t.evaluate(`!!document.querySelector('${dialog}')?.offsetWidth`), 'font color dialog opens')
  const gap = await t.evaluate(`(() => {
    const button = document.querySelector('${colorButton}').getBoundingClientRect()
    const popup = document.querySelector('${dialog}').getBoundingClientRect()
    return [popup.left-button.left,popup.top-button.bottom]
  })()`)
  await t.key('Escape')
  assert.equal(await t.evaluate('getSelection().toString()'), 'ype')
  await click(colorButton)
  await click(`${dialog} [title="#0070C0"]`)
  assert.equal(await t.evaluate(`getComputedStyle(document.querySelector('.pg .p [style*="color"]')).color`), 'rgb(0, 112, 192)')
  const colored = (await readDocx(await save())).doc.blocks[0].runs
  assert.equal(colored.filter(r => r.rPr?.color?.toUpperCase() === '#0070C0').map(r=>r.text).join(''), 'ype')
  await click(colorButton)
  await t.evaluate(`(() => {
    const picker = document.querySelector('${dialog} input[type=color]')
    picker.value = '#8033ab'
    picker.dispatchEvent(new Event('input', {bubbles:true}))
  })()`)
  await click(`${dialog} .primary`)
  const custom = (await readDocx(await save())).doc.blocks[0].runs
  assert.equal(custom.map(r=>r.text).join(''), 'Typed text')
  assert.equal(custom.filter(r=>r.rPr?.color === '#8033ab').map(r=>r.text).join(''), 'ype')
  // Select across plain and colored text, then use both real dropdown menus.
  await t.evaluate(`(() => {
    const p = document.querySelector('.pg .pg-body .p')
    getSelection().setBaseAndExtent(p.firstChild, 0, p.lastChild, 1)
  })()`)
  for (const [index, label] of [[1,'Courier New'], [2,'16']]) {
    await click(`.toolbar .combo:nth-of-type(${index}) .combo-btn`)
    await t.click(await t.evaluate(`(() => {
      const item = [...document.querySelectorAll('.menu .m-item')].find(el=>el.textContent.trim()==='${label}')
      const r = item.getBoundingClientRect()
      return {x:r.left+12,y:r.top+r.height/2}
    })()`))
  }
  const styles = await t.evaluate(`(() => {
    const p = document.querySelector('.pg .pg-body .p')
    const walker = document.createTreeWalker(p,NodeFilter.SHOW_TEXT)
    let text = '', node
    while ((node = walker.nextNode())) {
      const css = getComputedStyle(node.parentElement)
      if (css.fontFamily.includes('Courier New') && Math.abs(parseFloat(css.fontSize)-16*4/3)<0.01) text += node.data
    }
    return {text, html:p.innerHTML}
  })()`)
  assert.equal(styles.text, 'Typed', JSON.stringify({gap,styles}))
  const formatted = (await readDocx(await save())).doc.blocks[0].runs
  assert.equal(formatted.filter(r=>r.rPr?.font === 'Courier New' && r.rPr.size === 16).map(r=>r.text).join(''), 'Typed', JSON.stringify({gap,formatted}))
  assert.equal(formatted.filter(r=>r.rPr?.color === '#8033ab').map(r=>r.text).join(''), 'ype')
  assert.ok(Math.abs(gap[0]) < 10 && gap[1] >= 0 && gap[1] <= 10, `palette offset: ${gap}`)
  await t.evaluate(`getSelection().collapseToEnd()`)
  await click('.toolbar .combo:nth-of-type(2) .combo-in')
  await t.key('a',{ctrl:true}); await t.type('13.5'); await t.key('Enter')
  await t.type('abc')
  const typed = (await readDocx(await save())).doc.blocks[0].runs
  assert.equal(typed.map(r=>r.text).join(''), 'Typedabc text')
  assert.equal(typed.filter(r=>r.rPr?.size === 13.5).map(r=>r.text).join(''), 'abc')
  await click('.pg-tab:nth-of-type(2)')
  await click('.gridscroll',70,30)
  await t.type('123'); await t.key('Enter')
  assert.equal((await readXlsx(await save())).wb.sheets[0].cells.get('A1')?.v,123)
  await click('.pg-tab:nth-of-type(3)')
  await click('.notes textarea'); await t.type('Note!'); await t.key('Backspace')
  await click('.thumb'); await t.key('d',{ctrl:true}); await t.key('z',{ctrl:true})
  const { pres } = await readPptx(await save())
  assert.deepEqual(pres.slides.map(s => s.notes),['Note'])
  await t.key('m',{ctrl:true})
  for (const [selector,label] of [['.mb-item','Slide Show'],['.m-item','Hide Slide']]) {
    const point = await t.evaluate(`(() => {
      const item = [...document.querySelectorAll('${selector}')].find(el => el.offsetWidth && el.textContent.trim() === '${label}')
      const r = item.getBoundingClientRect()
      return {x:r.x+r.width/2,y:r.y+r.height/2}
    })()`)
    await t.click(point)
  }
  await t.key('F5')
  assert.equal(await t.evaluate(`!!document.querySelector('.show-slide')`),true)
  await t.key('ArrowRight')
  assert.equal(await t.evaluate(`!!document.querySelector('.show-slide')`),false)
  assert.deepEqual((await readPptx(await save())).pres.slides.map(s => s.hidden),[false,true])
  t.clean()
})
