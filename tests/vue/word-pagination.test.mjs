// Run after building vword and playground, with Chromium on the test CDP port.
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { preview } from 'vite'
import { open } from '../lib/input.mjs'
import { newDoc, writeDocx } from '@voffice/vword/engine'

test('VWord keeps wrapped rich text above both the bottom margin and the footer', async context => {
  const server = await preview({ configFile:false, root:'playground', preview:{ host:'127.0.0.1', port:0, open:false } })
  context.after(() => server.close())
  const t = await open('', { base:`http://127.0.0.1:${server.httpServer.address().port}`, ready:`!!document.querySelector('.pg .pg-body .p')` })
  context.after(() => t.close())
  const doc = newDoc()
  const cellText = '预订信息'.repeat(9)
  const table = { kind:'tbl', id:'t', widths:[180,180,180], rows:Array.from({length:3}, (_,i) =>
    [0,1,2].map(j => ({ paras:[{ kind:'p', id:`c${i}${j}`, runs:[{text:cellText, rPr:{size:16}}] }] }))) }
  for (const footer of ['', '自动换行页脚'.repeat(32)]) {
    doc.section.footer = footer
    const label = footer ? '正文' : '标题'
    const paragraphs = Array.from({length:24}, (_,i) => ({ kind:'p', id:`p${i}`, runs:[
      {text:`${label}${i}`, rPr:{bold:true, size:18}}, {text:'中文段落自动折行测试'.repeat(10)},
    ] }))
    doc.blocks = [table, ...paragraphs]
    const bytes = Buffer.from(await (await writeDocx(doc)).arrayBuffer()).toString('base64')
    const result = await t.evaluate(`(async () => {
      const click = HTMLInputElement.prototype.click
      HTMLInputElement.prototype.click = function () {
        const dt = new DataTransfer()
        dt.items.add(new File([Uint8Array.from(atob('${bytes}'), c => c.charCodeAt(0))], 'pagination.docx'))
        this.files = dt.files
        this.dispatchEvent(new Event('change'))
      }
      document.querySelector('.pg-open').click()
      HTMLInputElement.prototype.click = click
      const pages = () => [...document.querySelectorAll('.pg .pg-body')]
      for (let i=0; i<100 && !pages().at(-1)?.textContent.endsWith('${label}23'+'中文段落自动折行测试'.repeat(10)); i++) await new Promise(r=>setTimeout(r,20))
      await document.fonts.ready
      await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))
      return pages().map(body => {
        const sheet = body.parentElement.getBoundingClientRect()
        const foot = body.parentElement.querySelector('.page-footer')
        const bottom = Math.min(sheet.bottom-96, foot?.textContent ? foot.getBoundingClientRect().top : Infinity)
        const last = Math.max(...[...body.children].map(b=>b.getBoundingClientRect().bottom))
        return { text:body.textContent, width:body.clientWidth, overflow:last-bottom, footer:foot?.textContent || '' }
      })
    })()`)
    assert.equal(result.map(p=>p.text).join(''), cellText.repeat(9)+paragraphs.flatMap(p=>p.runs.map(r=>r.text)).join(''))
    assert.ok(result.length > 1 && result.every(p=>p.width === 624 && p.footer === footer))
    assert.ok(result.every(p=>p.overflow <= 0.5), `page overflow (px): ${result.map(p=>p.overflow)}`)
  }
  t.clean()
})
