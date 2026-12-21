// npm run build -w rpptx && node --test tests/react-lectern.browser.mjs
import assert from 'node:assert/strict'
import { execFile, execFileSync } from 'node:child_process'
import { promisify } from 'node:util'
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import test from 'node:test'
import { setTimeout as delay } from 'node:timers/promises'
import { createServer } from 'vite'
import { newPresentation, newSlide, newTextShape, readPptx, writePptx } from '@voffice/rpptx/engine'

test('Lectern edits only the selected shape, restores history and reopens Ctrl+S downloads', async t => {
  const root = resolve(import.meta.dirname, '../rpptx')
  // Mount the real editor in a small Activity host without starting the playground.
  const server = await createServer({ root, server: {
    host: '127.0.0.1', port: 5197, strictPort: true, watch: { usePolling: true, interval: 400 },
  }, plugins: [{
    name: 'lectern-test-host',
    load(id) {
      if (id === join(root, 'src/main.tsx')) return `
        import { Activity, StrictMode, createRef } from 'react'
        import { createRoot } from 'react-dom/client'
        import RPptx from './index'
        const root = createRoot(document.getElementById('root'))
        const api = window.api = createRef()
        window.displayEditor = mode => root.render(<StrictMode><Activity mode={mode}><RPptx ref={api} /></Activity></StrictMode>)
        window.displayEditor('visible')`
    },
  }] })
  t.after(() => server.close())
  await server.listen()
  const dir = mkdtempSync(join(tmpdir(), 'lectern-'))
  const env = { ...process.env, AGENT_BROWSER_SESSION: `lectern-${process.pid}`, AGENT_BROWSER_DOWNLOAD_PATH: dir }
  const browser = (...args) => execFileSync('agent-browser', args, { env, encoding: 'utf8', timeout: 20000 }).trim()
  t.after(() => { browser('close'); rmSync(dir, { recursive: true, force: true }) })
  const editor = '[aria-label="Presentation editor"]'
  const select = (label, value) => browser('select', `select[aria-label="${label}"]`, String(value))
  const state = (slide, shape, text) => assert.deepEqual(JSON.parse(browser('eval', `[
    ...Array.from(document.querySelectorAll('main select'), s => s.selectedIndex), document.querySelector('${editor}').value
  ]`)), [slide, shape, text])
  const upload = path => {
    browser('upload', '#rpptx-file', path)
    browser('wait', '--fn', `document.querySelector('main select').options.length === 2 && !document.querySelector('${editor}').readOnly`)
  }
  const save = async filename => {
    browser('press', 'Control+s')
    const path = join(dir, filename)
    for (let i = 0; i < 100 && !existsSync(path); i++) await delay(50)
    return (await readPptx(readFileSync(path))).pres
  }
  const deck = newPresentation()
  const title = newTextShape(10000, 10000, 6000000, 800000, 'Title')
  const body = newTextShape(10000, 900000, 6000000, 2500000)
  body.fill = { color: '#abcdef' }
  body.text = [
    { align: 'right', bullet: true, runs: [{ text: 'One ', rPr: { bold: true } }, { text: 'two', rPr: { italic: true, size: 24 } }] },
    { align: 'center', runs: [{ text: 'Keep', rPr: { color: '#113355' } }] },
  ]
  deck.slides[0].gradient = { angle: 0, scaled: false, stops: [{ pos: 0, color: '#ffffff', alpha: 100000 }, { pos: 100000, color: '#abcdef', alpha: 50000 }] }
  deck.slides[0].shapes = [title, { ...newTextShape(0, 0, 12345, 56789), kind: 'cxnSp', preset: 'line', text: undefined }, body]
  deck.slides.push({ ...newSlide(), background: '#ddeeff', shapes: [{ ...title, text: [{ runs: [{ text: 'Second' }] }] }] })
  const bytes = new Uint8Array(await (await writePptx(deck)).arrayBuffer())
  const input = join(dir, 'source.pptx')
  const picture = join(dir, 'pixel.png')
  writeFileSync(input, bytes)
  writeFileSync(picture, Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=', 'base64'))
  const baseline = (await readPptx(bytes)).pres
  // Use asynchronous calls while Vite serves module requests in this process.
  const run = promisify(execFile)
  await run('agent-browser', ['open', 'http://127.0.0.1:5197/'], { env })
  await run('agent-browser', ['wait', editor], { env })
  browser('fill', editor, 'xDraft')
  browser('press', 'Home')
  browser('press', 'Delete')
  state(0, 0, 'Draft')
  browser('click', 'main button')
  state(1, 0, '')
  browser('press', 'Control+z')
  state(0, 0, 'Draft')
  browser('press', 'Control+y')
  browser('fill', editor, 'Slide 2\n\nBody')
  assert.equal((await save('Presentation.pptx')).slides.length, 2)
  browser('click', '.vo-toolbar [aria-label="New"]')
  upload(input)
  const checkGradient = selector => assert.match(browser('eval', `getComputedStyle(document.querySelector('${selector} [data-slide="1"] > foreignObject > div')).backgroundImage`), /linear-gradient\(90deg, .*171, 205, 239, 0\.5/)
  checkGradient('main')
  browser('press', 'Control+z')
  state(0, 0, 'Title')
  select('Shape', 1)
  state(0, 1, 'One two\nKeep')
  browser('fill', editor, 'One THREE\n\nKeep')
  select('Slide', 1)
  state(1, 0, 'Second')
  browser('press', 'Shift+F5')
  browser('wait', '.vo-show [data-slide="2"]')
  assert.match(browser('eval', `document.querySelector('.vo-show svg').textContent`), /Second/)
  browser('press', 'ArrowLeft')
  browser('wait', '.vo-show [data-slide="1"]')
  assert.match(browser('eval', `document.querySelector('.vo-show svg').textContent`), /THREE/)
  checkGradient('.vo-show')
  browser('press', 'Escape')
  assert.equal(browser('eval', `!!document.querySelector('.vo-show')`), 'false')
  browser('press', 'Control+z')
  state(0, 1, 'One two\nKeep')
  browser('press', 'Control+Shift+z')
  state(0, 1, 'One THREE\n\nKeep')
  browser('eval', `displayEditor('hidden')`)
  browser('wait', '--fn', 'api.current === null')
  assert.equal(browser('eval', `window.dispatchEvent(new KeyboardEvent('keydown', { key: 's', ctrlKey: true, cancelable: true }))`), 'true')
  browser('eval', `displayEditor('visible')`)
  browser('wait', '--fn', 'api.current?.dirty === true')
  state(0, 1, 'One THREE\n\nKeep')
  rmSync(input)
  const result = await save('source.pptx')
  assert.equal(browser('eval', 'api.current.dirty'), 'false')
  const clean = model => JSON.parse(JSON.stringify(model, (key, value) => key === 'id' ? undefined : value))
  const expected = baseline.slides[0].shapes[2].text
  expected[0].runs[1].text = 'THREE'
  expected.splice(1, 0, { align: 'right', bullet: true, runs: [{ text: '', rPr: { italic: true, size: 24 } }] })
  assert.deepEqual(clean(result), clean(baseline))
  browser('click', '.vo-toolbar [aria-label="New"]')
  upload(input)
  state(0, 0, 'Title')
  select('Shape', 1)
  state(0, 1, 'One THREE\n\nKeep')
  select('Slide', 1)
  state(1, 0, 'Second')
  select('Slide', 0)
  select('Shape', 1)
  const [x, y] = JSON.parse(browser('eval', `(() => {
    const rect = document.querySelector('[data-text-shape] > rect').getBoundingClientRect()
    return [Math.round(rect.x + rect.width / 2), Math.round(rect.y + rect.height / 2)]
  })()`))
  browser('mouse', 'move', String(x), String(y))
  browser('mouse', 'down')
  browser('mouse', 'move', String(x + 24), String(y + 10))
  browser('mouse', 'up')
  state(0, 0, 'Title')
  const resize = (dx = 32, dy = 20) => {
    const [hx, hy, hit] = JSON.parse(browser('eval', `(() => {
      const handle = document.querySelector('[data-resize-handle]')
      const r = handle.getBoundingClientRect()
      const x = Math.round(r.x + r.width / 2), y = Math.round(r.y + r.height / 2)
      return [x, y, document.elementFromPoint(x, y) === handle]
    })()`))
    assert.ok(hit, 'selected resize handle must be on top')
    browser('mouse', 'move', String(hx), String(hy))
    browser('mouse', 'down')
    browser('mouse', 'move', String(hx + dx), String(hy + dy))
    browser('mouse', 'up')
  }
  resize()
  state(0, 0, 'Title')
  rmSync(input)
  const moved = await save('source.pptx')
  assert.ok(moved.slides[0].shapes[0].x > baseline.slides[0].shapes[0].x)
  assert.ok(moved.slides[0].shapes[0].y > baseline.slides[0].shapes[0].y)
  assert.ok(moved.slides[0].shapes[0].w > title.w)
  assert.ok(moved.slides[0].shapes[0].h > title.h)
  assert.deepEqual(clean(moved.slides[0].shapes.slice(1)), clean(baseline.slides[0].shapes.slice(1)))
  assert.deepEqual(clean(moved.slides[1]), clean(baseline.slides[1]))
  browser('click', '.vo-toolbar [aria-label="Text Box"]')
  state(0, 2, '')
  browser('press', 'Control+z')
  state(0, 0, 'Title')
  browser('upload', '#rpptx-picture', picture)
  browser('wait', '--fn', `document.querySelector('select[aria-label="Shape"]').options.length === 3`)
  state(0, 2, '')
  assert.equal(browser('eval', `document.querySelector('${editor}').readOnly`), 'true')
  resize()
  const rotate = '.vo-toolbar [aria-label="Rotate Right 90°"]'
  browser('click', rotate)
  const transform = () => browser('eval', `document.querySelector('[data-resize-handle]').parentElement.getAttribute('transform')`)
  assert.match(transform(), /rotate\(90 /)
  browser('press', 'Control+z')
  assert.match(transform(), /rotate\(0 /)
  browser('press', 'Control+y')
  assert.match(transform(), /rotate\(90 /)
  const pictureRect = () => JSON.parse(browser('eval', `(() => {
    const r = document.querySelector('[data-resize-handle]').parentElement.querySelector('image').getBoundingClientRect()
    return [r.right, r.top, r.width, r.height]
  })()`))
  const before = pictureRect()
  resize(-14, 22)
  const after = pictureRect()
  assert.ok(Math.abs(after[0] - before[0]) < 1 && Math.abs(after[1] - before[1]) < 1)
  assert.ok(Math.abs(after[2] - before[2] - 14) < 1 && Math.abs(after[3] - before[3] - 22) < 1)
  const imageTransform = () => browser('eval', `document.querySelector('[data-resize-handle]').parentElement.querySelector('image').getAttribute('transform')`)
  browser('click', '.vo-toolbar [aria-label="Flip Horizontal"]')
  assert.match(imageTransform(), /scale\(-1 1\)/)
  browser('click', '.vo-toolbar [aria-label="Flip Vertical"]')
  assert.match(imageTransform(), /scale\(-1 -1\)/)
  browser('click', '.vo-toolbar [aria-label="Reset Orientation"]')
  assert.match(transform(), /rotate\(0 /)
  assert.match(imageTransform(), /scale\(1 1\)/)
  browser('press', 'Control+z')
  assert.match(imageTransform(), /scale\(-1 -1\)/)
  browser('click', '.vo-ribbon-tabs button:nth-child(3)')
  const correct = label => browser('click', `.vo-ribbon-items [aria-label="${label}"]`)
  const filters = () => JSON.parse(browser('eval', `getComputedStyle(document.querySelector('[data-resize-handle]').parentElement.querySelector('image')).filter`))
  correct('More Brightness')
  correct('Less Contrast')
  correct('Grayscale')
  assert.equal(filters(), 'grayscale(1) brightness(1.1) contrast(0.9)')
  correct('Reset Corrections')
  assert.equal(filters(), 'none')
  browser('press', 'Control+z')
  assert.equal(filters(), 'grayscale(1) brightness(1.1) contrast(0.9)')
  correct('Crop…')
  browser('fill', 'dialog input[name=l]', '20')
  browser('fill', 'dialog input[name=r]', '80')
  browser('click', 'dialog button[type=submit]')
  assert.equal(browser('eval', '!!document.querySelector("dialog[open]")'), 'true')
  browser('fill', 'dialog input[name=r]', '0')
  browser('click', 'dialog button[type=submit]')
  const cropScale = () => Number(browser('eval', `(() => {
    const image = document.querySelector('[data-resize-handle]').parentElement.querySelector('image')
    return image.width.baseVal.value / image.parentElement.width.baseVal.value
  })()`))
  assert.ok(Math.abs(cropScale() - 1.25) < 0.001)
  correct('Reset Crop')
  assert.equal(cropScale(), 1)
  browser('press', 'Control+z')
  assert.ok(Math.abs(cropScale() - 1.25) < 0.001)
  browser('click', 'select[aria-label="Shape"]')
  browser('press', 'Escape')
  rmSync(join(dir, 'source.pptx'), { force: true })
  const withPicture = await save('source.pptx')
  const pic = withPicture.slides[0].shapes.find(s => s.kind === 'pic')
  assert.ok(pic.image.url && pic.w > 24 * 9525 && pic.h > 24 * 9525)
  assert.deepEqual(clean(withPicture.slides[0].shapes.slice(0, 3)), clean(moved.slides[0].shapes))
  assert.equal(pic.rot, 90)
  assert.deepEqual(pic.crop, { l: 20000, t: 0, r: 0, b: 0 })
  assert.ok(pic.flipH && pic.flipV)
  assert.deepEqual([pic.brightness, pic.contrast, pic.grayscale], [10, -10, true])
  assert.deepEqual(Buffer.from(await (await fetch(pic.image.url)).arrayBuffer()), readFileSync(picture))
  assert.equal(browser('eval', 'document.activeElement.getAttribute("aria-label") === "Shape"'), 'true')
  browser('press', 'Delete')
  browser('wait', '--fn', `document.querySelectorAll('select[aria-label="Shape"] option').length === 2`)
  browser('press', 'Control+z')
  browser('wait', '--fn', `document.querySelectorAll('select[aria-label="Shape"] option').length === 3`)
  select('Shape', 2)
  const placeholderDeck = newPresentation()
  placeholderDeck.slides[0].shapes = [{ ...title, placeholder: { type: 'title' } }]
  placeholderDeck.slides.push(newSlide())
  const { pkg } = await readPptx(await (await writePptx(placeholderDeck)).arrayBuffer())
  const second = 'ppt/slides/slide2.xml'
  const { NS } = await import('@voffice/react-shared')
  pkg.addPart('ppt/media/pixel.png', readFileSync(picture), 'image/png')
  const rid = pkg.addRel(second, NS.rel + '/image', '../media/pixel.png')
  pkg.setPart(second, pkg.text(second).replace('<p:spTree>', `<p:bg><p:bgPr><a:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:bgPr></p:bg><p:spTree>`))
  const part = 'ppt/slides/slide1.xml'
  pkg.setPart(part, pkg.text(part).replace(/<p:txBody>.*?<\/p:txBody>/s, ''))
  const master = 'ppt/slideMasters/slideMaster1.xml'
  const theme = 'ppt/theme/theme1.xml'
  pkg.setPart(theme, pkg.text(theme).replace('</a:majorFont>', '<a:font script="Hans" typeface="SimSun"/></a:majorFont>'))
  pkg.setPart(master, pkg.text(master)
    .replace('<a:srgbClr val="FFFFFF"/>', '<a:schemeClr val="accent1"/>')
    .replace('</p:sldMaster>', '<p:txStyles><p:titleStyle><a:lvl1pPr algn="ctr"><a:defRPr b="1" sz="2400" lang="zh-CN"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill><a:ea typeface="+mj-ea"/></a:defRPr></a:lvl1pPr></p:titleStyle></p:txStyles></p:sldMaster>'))
  const empty = join(dir, 'empty.pptx')
  writeFileSync(empty, new Uint8Array(await (await pkg.save()).arrayBuffer()))
  browser('upload', '#rpptx-file', empty)
  browser('wait', '--fn', `document.querySelector('${editor}').placeholder === 'Enter title'`)
  state(0, 0, '')
  browser('press', 'F5')
  browser('wait', '.vo-show svg')
  assert.doesNotMatch(browser('eval', `document.querySelector('.vo-show svg').textContent`), /Enter title/)
  browser('press', 'Escape')
  browser('fill', editor, 'New title')
  browser('press', 'Control+z')
  state(0, 0, '')
  browser('press', 'Control+y')
  const checkStyle = selector => assert.deepEqual(JSON.parse(browser('eval', `(() => {
    const svg = document.querySelector('${selector} svg')
    const style = getComputedStyle(svg.querySelector('foreignObject span'))
    return [svg.querySelector('rect').getAttribute('fill'), style.color, style.fontWeight, style.fontSize, style.textAlign, style.fontFamily.includes('SimSun')]
  })()`)), ['#4472c4', 'rgb(255, 255, 255)', '700', '32px', 'center', true])
  checkStyle('main')
  assert.equal(browser('eval', `document.querySelector('.vo-toolbar [aria-label="Flip Horizontal"]').disabled`), 'true')
  browser('press', 'F5')
  browser('wait', '.vo-show svg')
  checkStyle('.vo-show')
  browser('press', 'ArrowRight')
  browser('wait', '.vo-show [data-slide="2"] > image')
  assert.equal(browser('eval', ` (async () => {
    const bg = document.querySelector('.vo-show [data-slide="2"] > image')
    const img = new Image()
    img.src = bg.href.baseVal
    await img.decode()
    return img.naturalWidth === 1 && bg.getBoundingClientRect().width > 100
  })()`), 'true')
  browser('press', 'Escape')
  rmSync(empty)
  const edited = (await save('empty.pptx')).slides[0].shapes[0]
  assert.equal(edited.placeholder.type, 'title')
  assert.equal(edited.text[0].runs[0].text, 'New title')
  const errors = browser('errors')
  assert.equal(errors === '' ? '' : JSON.parse(errors), '')
})
