import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import test, { beforeEach } from 'node:test'

// A closing daemon can still own its socket when the next case starts.
let session = 0
beforeEach(() => { session++ })
const browser = (...args) => execFileSync('agent-browser', args, {
  env: { ...process.env, AGENT_BROWSER_SESSION: `rword-history-${process.pid}-${session}` },
  encoding: 'utf8', timeout: 20000,
}).trim()
const evaluate = script => JSON.parse(browser('eval', script))

function savedContent() {
  browser('press', 'Control+s')
  return evaluate(`(async () => {
    const blob = await window.download
    const {readDocx} = await import('/src/engine.ts')
    const {doc} = await readDocx(new Uint8Array(await blob.arrayBuffer()))
    const text = p => p.runs.map(r => r.text || '').join('')
    const cell = doc.blocks.find(b => b.kind === 'tbl').rows[0][0]
    window.resetDownload()
    return { heading: doc.blocks[0].pPr?.style, first: doc.blocks.slice(0, 2).map(text), cell: cell.paras.map(text), fill: cell.fill, neighbor: doc.blocks.find(b => b.kind === 'p' && text(b).startsWith('A word processor'))?.runs }
  })()`)
}

test('RWord saves cell deletions and split/joined paragraphs without rewriting adjacent runs', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col td .p')
  browser('eval', `window.resetDownload = () => {
    window.download = new Promise(resolve => { URL.createObjectURL = blob => { resolve(blob); return 'blob:captured' } })
  }; resetDownload(); HTMLAnchorElement.prototype.click = () => {};
  window.place = selector => {
    const p = document.querySelector(selector)
    p.closest('.pg-col').focus()
    getSelection().collapse(document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode(), 3)
  }; place('.pg-col td .p')`)
  const before = savedContent()
  browser('eval', `place('.pg-col .p')`)
  browser('click', '#tb-style + button')
  browser('click', '.combo-list [role=menuitem]:nth-child(3)')
  assert.equal(savedContent().heading, 'Heading2')
  browser('press', 'Control+z')
  assert.equal(savedContent().heading, before.heading)
  browser('eval', `place('.pg-col td .p')`)
  assert.equal(before.cell[0], 'Feature')
  browser('press', 'Backspace')
  const shorter = savedContent()
  assert.deepEqual(shorter.cell, ['Feture'])
  assert.equal(shorter.fill, before.fill)
  assert.ok(before.neighbor?.length)
  assert.deepEqual(shorter.neighbor, before.neighbor)
  browser('eval', `place('.pg-col .p')`)
  browser('press', 'Enter')
  assert.deepEqual(savedContent().first, ['Wel', 'come to Quire'])
  assert.equal(evaluate(`new Set(Array.from(document.querySelectorAll('.pg-col [data-id]'), e => e.dataset.id)).size === document.querySelectorAll('.pg-col [data-id]').length`), true)
  browser('press', 'Backspace')
  assert.deepEqual(savedContent().first, before.first)
  browser('press', 'Control+z')
  assert.deepEqual(savedContent().first, ['Wel', 'come to Quire'])
  assert.equal(browser('errors'), '')
})

test('Quire selection states, numbering and Replace All keep the document structure', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col td .p')
  browser('eval', `window.pick = selector => {
    const p = document.querySelector(selector)
    p.closest('.pg-col').focus()
    getSelection().selectAllChildren(p)
  };window.button = id => document.querySelector('button[data-cmd=' + id + ']')`)
  assert.equal(evaluate(`button('cut').disabled`), true)
  browser('eval', `pick('.pg-col td .p')`)
  assert.deepEqual(evaluate(`[button('cut').disabled, button('mergeCells').disabled]`), [false, false])
  browser('eval', `pick('.pg-col .p')`)
  assert.deepEqual(evaluate(`[button('bold').ariaPressed, button('alignCenter').ariaPressed, button('mergeCells').disabled]`), ['true', 'true', true])
  browser('click', 'button[data-cmd=numbering]')
  assert.equal(evaluate(`button('numbering').ariaPressed`), 'true')
  assert.match(evaluate(`document.querySelector('.pg-col .p').textContent`), /^1\. Welcome/)
  browser('click', 'button[data-cmd=numbering]')
  browser('press', 'Control+h')
  browser('click', '.dlg-body .row:first-child input')
  browser('keyboard', 'type', 'feature')
  browser('fill', '.dlg-body .row:nth-child(2) input', 'Capability')
  browser('click', '.dlg-body .tp-btns button:nth-child(3)')
  browser('press', 'Escape')
  assert.equal(evaluate(`document.querySelector('.pg-col td .p').textContent`), 'Capability')
  assert.equal(evaluate(`document.querySelector('.pg-col .p').textContent`), 'Welcome to Quire')
  browser('press', 'Control+z')
  assert.equal(evaluate(`document.querySelector('.pg-col td .p').textContent`), 'Feature')
  assert.equal(browser('errors'), '')
})

test('RWord keeps input, history, and split buttons in sync', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col .p')
  const initial = evaluate(`(() => {
    window.firstPara = () => document.querySelector('.pg-col .p')
    window.placeCaret = () => {
      const p = firstPara()
      p.closest('.pg-col').focus()
      getSelection().collapse(document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode(), 3)
    }
    placeCaret()
    return firstPara().textContent
  })()`)
  const state = (text, undo, redo) => {
    assert.deepEqual(evaluate(`[firstPara().textContent, ...['undo','redo'].flatMap(id =>
      Array.from(document.querySelectorAll('.tb-split[data-cmd=' + id + '] button'), b => !b.disabled))]`),
    [text, undo, undo, redo, redo])
  }
  const inserted = value => initial.slice(0, 3) + value + initial.slice(3)
  state(initial, false, false)
  browser('press', 'x')
  browser('press', 'y')
  state(inserted('xy'), true, false)
  browser('click', 'button[data-cmd=undo]')
  state(inserted('x'), true, true)
  browser('press', 'Control+z')
  state(initial, false, true)
  browser('press', 'Control+y')
  state(inserted('x'), true, true)
  browser('eval', 'placeCaret()')
  browser('press', 'a')
  state(inserted('ax'), true, false)
  browser('click', '.tb-split[data-cmd=undo] .tb-dd')
  browser('click', '.menu .style-list button:nth-child(2)')
  state(initial, false, true)
  browser('click', 'button[data-cmd=showMarks]')
  assert.deepEqual(evaluate(`[document.querySelector('button[data-cmd=showMarks]').ariaPressed,
    document.querySelector('#pages').classList.contains('marks')]`), ['true', true])
  assert.equal(browser('errors'), '')
})


test('Quire pastes plain text into the model and undo restores the prior content', t => {
  t.after(() => browser('close'))
  browser('open', 'http://127.0.0.1:5194/')
  browser('wait', '.pg-col .p')
  browser('eval', `(() => {
    const p = document.querySelector('.pg-col .p')
    p.closest('.pg-col').focus()
    getSelection().collapse(document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode(), 3)
    const data = new DataTransfer()
    data.setData('text/plain', 'PASTE')
    p.closest('.pg-col').dispatchEvent(new ClipboardEvent('paste', { bubbles: true, clipboardData: data }))
    return p.textContent
  })()`)
  assert.equal(evaluate(`document.querySelector('.pg-col .p').textContent`), 'WelPASTEcome to Quire')
  browser('press', 'Control+z')
  assert.equal(evaluate(`document.querySelector('.pg-col .p').textContent`), 'Welcome to Quire')
  assert.equal(browser('errors'), '')
})
