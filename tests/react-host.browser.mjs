import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { mkdtempSync, readFileSync, readdirSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { setTimeout as delay } from 'node:timers/promises'
import test from 'node:test'
import { readDocx } from '@voffice/rword/engine'
import { readXlsx } from '@voffice/rexcel/engine'
import { readPptx } from '@voffice/rpptx/engine'

test('host preserves inactive documents and saves only the active editor', async t => {
  const dir = mkdtempSync(join(tmpdir(), 'vo-host-'))
  const browser = (...args) => execFileSync('agent-browser', args, {
    env: { ...process.env, AGENT_BROWSER_SESSION: `vo-host-${process.pid}`, AGENT_BROWSER_DOWNLOAD_PATH: dir },
    encoding: 'utf8', timeout: 20000,
  }).trim()
  t.after(() => {
    browser('close')
    rmSync(dir, { recursive: true, force: true })
  })
  const evaluate = script => JSON.parse(browser('eval', script))
  const select = n => browser('click', `.vo-host-bar button:nth-of-type(${n})`)
  const save = async name => {
    browser('press', 'Control+s')
    for (let i = 0; i < 100 && !readdirSync(dir).includes(name); i++) await delay(50)
    return readFileSync(join(dir, name))
  }
  browser('open', 'http://127.0.0.1:5195/')
  browser('wait', '.pg-col .p')
  browser('eval', `let p=document.querySelector('.pg-col .p');p.closest('.pg-col').focus();getSelection().collapse(p.firstChild.firstChild,3)`)
  browser('press', 'x')
  select(2)
  browser('fill', '[aria-label="Spreadsheet editor"]', 'Sample')
  select(3)
  browser('fill', '[aria-label="Presentation editor"]', 'Hello')
  select(1)
  assert.equal(evaluate(`document.querySelector('.pg-col .p').textContent`), 'Welxcome to Quire')
  const { doc } = await readDocx(await save('Document.docx'))
  assert.equal(doc.blocks[0].runs.map(r => r.text).join(''), 'Welxcome to Quire')
  assert.deepEqual(readdirSync(dir), ['Document.docx'])
  select(2)
  const { wb } = await readXlsx(await save('Book1.xlsx'))
  assert.equal(wb.sheets[0].cells.get('A1').v, 'Sample')
  select(3)
  const { pres } = await readPptx(await save('Presentation.pptx'))
  assert.equal(pres.slides[0].shapes[0].text[0].runs[0].text, 'Hello')
  assert.equal(readdirSync(dir).length, 3)
  select(4)
  browser('upload', '#react-host-file', join(dir, 'Book1.xlsx'))
  browser('wait', '--text', 'Book1.xlsx')
  browser('wait', '.vo-host-bar button:nth-of-type(4):not([disabled])')
  assert.equal(evaluate(`document.querySelector('.vo-host-bar button.active').textContent`), 'Ledger')
  assert.match(evaluate(`document.querySelector('[aria-label="Spreadsheet editor"]').value`), /Sample/)
  select(4)
  browser('click', '.start-actions button:nth-child(2)')
  assert.equal(evaluate(`document.querySelector('.pg-col').innerText.trim()`), '')
  assert.equal(browser('errors'), '')
})
