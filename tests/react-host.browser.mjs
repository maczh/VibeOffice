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

for (const [kind, ext, selector] of [['word', 'docx', '.pg-col .p'], ['excel', 'xlsx', '[aria-label="Spreadsheet editor"]'], ['pptx', 'pptx', '[aria-label="Presentation editor"]']]) {
  test(`${kind} keeps unsaved edits through cancellation, failed writes and out-of-order opens`, t => {
    const browser = (...args) => execFileSync('agent-browser', args, {
      env: { ...process.env, AGENT_BROWSER_SESSION: `io-${kind}-${process.pid}` }, encoding: 'utf8', timeout: 20000,
    }).trim()
    t.after(() => browser('close'))
    const evaluate = script => JSON.parse(browser('eval', script))
    browser('open', 'http://127.0.0.1:5198/react-session.html')
    browser('eval', `mountEditor('${kind}')`)
    browser('wait', selector)
    const edit = text => {
      if (kind === 'word') {
        browser('eval', `(() => {const p=document.querySelector('.pg-col .p'); p.closest('.pg-col').focus(); getSelection().collapse(p,0)})()`)
        browser('press', text)
      } else browser('fill', selector, text)
    }
    edit('x')
    assert.equal(evaluate('api().dirty'), true)
    const save = () => {
      browser('eval', 'window.pending=null')
      browser('press', 'Control+s')
      browser('wait', '--fn', '!!window.pending')
      assert.equal(evaluate('api().dirty'), true)
    }
    save()
    browser('eval', 'pending.resolve(false)')
    assert.equal(evaluate('api().dirty'), true)
    save()
    browser('eval', `pending.reject(new Error('write failed'))`)
    assert.deepEqual(evaluate('[api().dirty, failures]'), [true, ['write failed']])
    browser('press', 'Control+n')
    assert.deepEqual(evaluate('[api().dirty, prompts.length]'), [true, 1])
    save()
    edit('y')
    browser('eval', 'pending.resolve()')
    assert.equal(evaluate('api().dirty'), true)
    save()
    browser('eval', 'pending.resolve()')
    browser('wait', '--fn', '!api().dirty')
    edit('z')
    save()
    assert.equal(evaluate(`raceOpen('${ext}')`), `latest.${ext}`)
    browser('eval', 'pending.resolve()')
    browser('wait', '--fn', '!api().dirty')
    assert.deepEqual(evaluate(`(async () => {
      const downloads = []
      const click = HTMLAnchorElement.prototype.click
      HTMLAnchorElement.prototype.click = function () { downloads.push(this.download) }
      try {
        const saving = api().saveAs('stale.${ext}')
        api().newDocument()
        await saving
        return downloads
      } finally { HTMLAnchorElement.prototype.click = click }
    })()`), [])
    assert.equal(browser('errors'), '')
  })
}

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
