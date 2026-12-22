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
    { align: 'right', bullet: true, marker: { type: 'arabicPeriod', startAt: 3 }, runs: [{ text: 'One ', rPr: { bold: true } }, { text: 'two', rPr: { italic: true, size: 24 } }] },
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
  const range = (start, end) => browser('eval', `document.querySelector('${editor}').focus(); document.querySelector('${editor}').setSelectionRange(${start}, ${end})`)
  range(5, 5)
  browser('press', 'Control+b')
  browser('press', 'x')
  browser('press', 'y')
  state(0, 1, 'One txywo\nKeep')
  assert.equal(browser('eval', `Array.from(document.querySelectorAll('main svg span')).filter(s => getComputedStyle(s).fontWeight === '700').map(s => s.textContent).join('').includes('xy')`), 'true')
  browser('press', 'Control+z')
  browser('press', 'Control+z')
  range(2, 10)
  browser('press', 'Control+u')
  assert.match(browser('eval', `document.querySelector('main svg').innerHTML.includes('underline')`), /true/)
  browser('press', 'Control+z')
  assert.equal(browser('eval', `document.querySelector('main svg').innerHTML.includes('underline')`), 'false')
  browser('press', 'Control+y')
  range(4, 7)
  browser('press', 'Control+i')
  browser('click', '.vo-ribbon-items [aria-label="Bold"]')
  rmSync(input)
  const fillButton = '.vo-ribbon-items [aria-label="Shape Fill"]'
  browser('click', fillButton)
  browser('press', 'Escape')
  browser('click', fillButton)
  browser('eval', `document.querySelector('dialog[open] input[type=color]').value = '#1289ab'`)
  browser('click', 'dialog[open] button[type=submit]')
  const filled = color => browser('eval', `Array.from(document.querySelectorAll('main svg image')).some(img => decodeURIComponent(img.getAttribute('href')).includes('fill="${color}"'))`)
  assert.equal(filled('#1289ab'), 'true')
  const formattedShape = (await save('source.pptx')).slides[0].shapes[2]
  assert.equal(formattedShape.fill.color, '#1289ab')
  browser('press', 'Control+z')
  assert.equal(filled('#abcdef'), 'true')
  const formatted = formattedShape.text
  assert.deepEqual(formatted.flatMap(p => p.runs.map(r => [r.text, !!r.rPr?.underline])), [['On', false], ['e ', true], ['two', true], ['Ke', true], ['ep', false]])
  assert.equal(formatted[0].runs[2].rPr.italic, false)
  assert.equal(formatted[0].runs[2].rPr.bold, true)
  assert.equal(formatted[0].runs[2].rPr.size, 24)
  assert.equal(formatted[1].runs[0].rPr.color, '#113355')
  for (let i = 0; i < 3; i++) browser('press', 'Control+z')
  browser('fill', editor, 'One THREE\n\nKeep')
  select('Slide', 1)
  state(1, 0, 'Second')
  browser('press', 'Shift+F5')
  browser('wait', '.vo-show [data-slide="2"]')
  assert.match(browser('eval', `document.querySelector('.vo-show svg').textContent`), /Second/)
  const screen = () => JSON.parse(browser('eval', `(() => {
    const show = document.querySelector('.vo-show')
    return [getComputedStyle(show).backgroundColor, !!show.querySelector('svg')]
  })()`))
  browser('press', 'b')
  assert.deepEqual(screen(), ['rgb(0, 0, 0)', false])
  browser('press', 'w')
  assert.deepEqual(screen(), ['rgb(255, 255, 255)', false])
  browser('press', 'ArrowLeft')
  assert.equal(screen()[1], true)
  browser('wait', '.vo-show [data-slide="2"]')
  browser('press', '.')
  assert.deepEqual(screen(), ['rgb(0, 0, 0)', false])
  browser('press', 'n')
  assert.equal(screen()[1], true)
  browser('press', 'ArrowLeft')
  browser('wait', '.vo-show [data-slide="1"]')
  assert.match(browser('eval', `document.querySelector('.vo-show svg').textContent`), /3\. One THREE4\. Keep/)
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
  expected.splice(1, 0, { align: 'right', bullet: true, marker: { type: 'arabicPeriod', startAt: 3 }, runs: [{ text: '', rPr: { italic: true, size: 24 } }] })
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
  const checkRibbon = () => assert.equal(browser('eval', `Array.from(document.querySelectorAll('.vo-ribbon-items button')).every(button => {
    const rect = button.getBoundingClientRect()
    return rect.left >= 0 && rect.right <= innerWidth && button.contains(document.elementFromPoint(rect.x + rect.width / 2, rect.y + rect.height / 2))
  })`), 'true')
  browser('click', '.vo-ribbon-tabs button:nth-child(3)')
  checkRibbon()
  browser('set', 'viewport', '800', '720')
  checkRibbon()
  browser('set', 'viewport', '1280', '720')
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
  correct('More Transparency')
  correct('Black and White')
  assert.match(filters(), /opacity\(0.9\).*grayscale\(1\).*contrast\(1000\)/)
  browser('press', 'Control+z')
  assert.equal(filters(), 'opacity(0.9) grayscale(1) brightness(1.1) contrast(0.9)')
  browser('press', 'Control+y')
  correct('Blue Duotone')
  assert.match(filters(), /url\(.*\).*opacity\(0.9\)/)
  assert.equal(browser('eval', `document.querySelector('main feColorMatrix').values.baseVal.numberOfItems`), '20')
  browser('press', 'Control+z')
  assert.match(filters(), /contrast\(1000\)/)
  correct('Custom Duotone…')
  const setColor = (name, color) => assert.equal(JSON.parse(browser('eval', `(() => {
    const input = document.querySelector('dialog input[type=color][name=${name}]')
    input.value = '${color}'
    for (const type of ['input', 'change']) input.dispatchEvent(new Event(type, { bubbles: true }))
    return input.value
  })()`)), color)
  setColor('dark', '#ff0000')
  browser('click', 'dialog button[type=submit]')
  assert.equal(browser('eval', `document.querySelector('main feColorMatrix').values.baseVal.getItem(4).value`), '1')
  browser('press', 'Control+z')
  assert.match(filters(), /contrast\(1000\)/)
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
  assert.deepEqual([pic.brightness, pic.contrast, pic.grayscale, pic.opacity, pic.threshold], [10, -10, false, 0.9, 0.5])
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
  const tabBox = newTextShape(0, 0, 8000000, 2000000, 'Label')
  tabBox.text[0].lnSpc = { unit: 'spcPts', value: 1500 }
  tabBox.text[0].tabs = [{ pos: 95250, align: 'l' }, { pos: 1828800, align: 'l' }]
  tabBox.text[0].runs[0].rPr = { size: 28 }
  placeholderDeck.slides.push({ ...newSlide(), shapes: [tabBox], gradient: {
    ...deck.slides[0].gradient, path: { kind: 'circle', focus: { l: 25000, r: 75000, t: 40000, b: 60000 } },
  } })
  placeholderDeck.slides.push(newSlide())
  const measured = newTextShape(0, 0, 10000000, 2000000)
  measured.text = [{ lnSpc: { unit: 'spcPct', value: 125000 }, tabs: [{ pos: 914400, align: 'r' }, { pos: 2743200, align: 'r' }],
    runs: [{ text: 'Label\t', rPr: { font: 'Arial', size: 18 } }, { text: 'Amount', rPr: { font: 'Arial', size: 24, bold: true } }] }]
  placeholderDeck.slides.push({ ...newSlide(), shapes: [measured] })
  const wrapped = newTextShape(0, 0, 3810000, 4000000)
  wrapped.text = [
    { tabs: [{ pos: 1828800, align: 'dec' }], runs: [{ text: 'DE\t1.234,56', rPr: { lang: 'de-DE' } }] },
    { tabs: [{ pos: 914400, align: 'l' }], runs: [{ text: 'Key\t' + 'LongField'.repeat(5) + '\tNext' }] },
  ]
  wrapped.text.push({ bullet: true, marker: { type: 'circleNumDbPlain', startAt: 21 }, defaults: { underline: true, strike: 'sngStrike' },
    runs: [{ text: 'It' }, { text: 'em', rPr: { strike: 'noStrike' } }] })
  placeholderDeck.slides.push({ ...newSlide(), shapes: [wrapped] })
  const { pkg } = await readPptx(await (await writePptx(placeholderDeck)).arrayBuffer())
  const third = 'ppt/slides/slide3.xml'
  pkg.setPart(third, pkg.text(third).replace('<a:srgbClr val="FFFFFF">', '<a:srgbClr val="336699"><a:shade val="50000"/>'))
  const sixth = 'ppt/slides/slide6.xml'
  pkg.setPart(sixth, pkg.text(sixth).replace('<a:noFill/><a:ln><a:noFill/></a:ln>',
    '<a:solidFill><a:schemeClr val="accent1"><a:inv/></a:schemeClr></a:solidFill><a:ln><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></a:ln>'))
  const second = 'ppt/slides/slide2.xml'
  const { NS } = await import('@voffice/react-shared')
  pkg.addPart('ppt/media/pixel.png', readFileSync(picture), 'image/png')
  const rid = pkg.addRel(second, NS.rel + '/image', '../media/pixel.png')
  pkg.setPart(second, pkg.text(second).replace('<p:spTree>', `<p:bg><p:bgPr><a:blipFill><a:blip r:embed="${rid}"/><a:srcRect l="20000"/><a:stretch><a:fillRect l="12500" t="-10000" r="12500" b="10000"/></a:stretch></a:blipFill></p:bgPr></p:bg><p:spTree>`))
  const fourth = 'ppt/slides/slide4.xml'
  const tileId = pkg.addRel(fourth, NS.rel + '/image', '../media/pixel.png')
  pkg.setPart(fourth, pkg.text(fourth).replace('<p:spTree>', `<p:bg><p:bgPr><a:blipFill dpi="192"><a:blip r:embed="${tileId}"><a:alphaModFix amt="75000"/><a:lum bright="10000"/></a:blip><a:tile tx="95250" ty="190500" sx="200000" sy="300000" flip="xy" algn="tl"/></a:blipFill></p:bgPr></p:bg><p:spTree>`))
  const part = 'ppt/slides/slide1.xml'
  pkg.setPart(part, pkg.text(part).replace(/<p:txBody>.*?<\/p:txBody>/s, '')
    .replace(/<p:spPr><a:xfrm>.*?<\/a:xfrm>/, '<p:spPr><a:xfrm><a:off x="95250" y="190500"/></a:xfrm>'))
  const layout = 'ppt/slideLayouts/slideLayout1.xml'
  pkg.setPart(layout, pkg.text(layout).replace('</p:spTree>', '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:ext cx="6096000" cy="952500"/></a:xfrm></p:spPr></p:sp></p:spTree>'))
  const master = 'ppt/slideMasters/slideMaster1.xml'
  const theme = 'ppt/theme/theme1.xml'
  pkg.setPart(theme, pkg.text(theme).replace('</a:majorFont>', '<a:font script="Hans" typeface="SimSun"/></a:majorFont>'))
  pkg.setPart(master, pkg.text(master)
    .replace('<a:srgbClr val="FFFFFF"/>', '<a:schemeClr val="accent1"/>')
    .replace('</p:sldMaster>', '<p:txStyles><p:titleStyle><a:lvl1pPr algn="ctr" marL="228600" marR="76200" indent="-114300"><a:lnSpc><a:spcPts val="3000"/></a:lnSpc><a:spcBef><a:spcPts val="600"/></a:spcBef><a:spcAft><a:spcPct val="50000"/></a:spcAft><a:defRPr b="1" sz="2400" lang="zh-CN"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill><a:ea typeface="+mj-ea"/></a:defRPr></a:lvl1pPr></p:titleStyle></p:txStyles></p:sldMaster>'))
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
    const box = svg.querySelector('foreignObject')
    const transform = box.parentElement.transform.baseVal.getItem(0).matrix
    if (transform.e !== 10 || transform.f !== 20 || box.width.baseVal.value !== 640 || box.height.baseVal.value !== 100) throw Error('Incorrect partial title transform')
    const p = getComputedStyle(svg.querySelector('foreignObject span').parentElement)
    return [svg.querySelector('rect').getAttribute('fill'), style.color, style.fontWeight, style.fontSize, style.textAlign, style.fontFamily.includes('SimSun'),
      p.paddingLeft, p.paddingRight, p.textIndent, p.lineHeight, p.paddingTop, p.paddingBottom]
  })()`)), ['#4472c4', 'rgb(255, 255, 255)', '700', '32px', 'center', true, '24px', '8px', '-12px', '40px', '8px', '20px'])
  checkStyle('main')
  assert.equal(browser('eval', `document.querySelector('.vo-toolbar [aria-label="Flip Horizontal"]').disabled`), 'true')
  browser('press', 'F5')
  browser('wait', '.vo-show svg')
  checkStyle('.vo-show')
  browser('press', 'ArrowRight')
  browser('wait', '.vo-show [data-slide="2"] > svg > image')
  assert.equal(browser('eval', ` (async () => {
    const bg = document.querySelector('.vo-show [data-slide="2"] > svg > image')
    const img = new Image()
    img.src = bg.href.baseVal
    await img.decode()
    return img.naturalWidth === 1 && bg.getBoundingClientRect().width > 100 && bg.x.baseVal.value === -240 && bg.ownerSVGElement.x.baseVal.value === 160 && bg.ownerSVGElement.y.baseVal.value === -72
  })()`), 'true')
  browser('press', 'Escape')
  select('Slide', 1)
  browser('click', '.vo-ribbon-tabs button:nth-child(5)')
  const backgroundWidth = () => Number(browser('eval', `document.querySelector('main [data-slide="2"] > svg > image').width.baseVal.value`))
  assert.equal(backgroundWidth(), 1200)
  checkRibbon()
  correct('Crop Background…')
  browser('fill', 'dialog input[name=r]', '30')
  browser('click', 'dialog button[type=submit]')
  assert.equal(backgroundWidth(), 1920)
  correct('Reset Background Crop')
  assert.equal(backgroundWidth(), 960)
  browser('press', 'Control+z')
  assert.equal(backgroundWidth(), 1920)
  browser('press', 'Control+y')
  assert.equal(backgroundWidth(), 960)
  browser('press', 'Control+z')
  select('Slide', 2)
  assert.match(browser('eval', `getComputedStyle(document.querySelector('main [data-slide="3"] > foreignObject > div')).backgroundImage`), /radial-gradient\(circle at 25% 40%, rgb\(35, 73, 111\)/)
  browser('click', editor)
  browser('press', 'End')
  browser('press', 'Tab')
  browser('press', 'X')
  const tabMetrics = () => JSON.parse(browser('eval', `(() => {
    const p = document.querySelector('main foreignObject > div > div')
    return [p.offsetHeight, p.children[1].offsetLeft - p.children[0].offsetLeft]
  })()`))
  assert.deepEqual(tabMetrics(), [20, 192])
  browser('press', 'Control+z')
  browser('press', 'Control+z')
  state(2, 0, 'Label')
  browser('press', 'Control+y')
  browser('press', 'Control+y')
  assert.deepEqual(tabMetrics(), [20, 192])
  select('Slide', 3)
  const tileState = selector => JSON.parse(browser('eval', `(() => {
    const pattern = document.querySelector('${selector} pattern')
    return [pattern.x.baseVal.value, pattern.y.baseVal.value, pattern.width.baseVal.value, pattern.height.baseVal.value,
      pattern.children.length, getComputedStyle(pattern.ownerSVGElement).filter]
  })()`))
  assert.deepEqual(tileState('main'), [10, 20, 2, 3, 4, 'opacity(0.75) brightness(1.1)'])
  correct('Crop Background…')
  browser('fill', 'dialog input[name=l]', '25')
  browser('fill', 'dialog input[name=b]', '50')
  browser('click', 'dialog button[type=submit]')
  assert.deepEqual(tileState('main').slice(2, 4), [1.5, 1.5])
  correct('Reset Background Crop')
  assert.deepEqual(tileState('main').slice(2, 4), [2, 3])
  browser('press', 'Control+z')
  assert.deepEqual(tileState('main').slice(2, 4), [1.5, 1.5])
  correct('Background Grayscale')
  correct('More Background Brightness')
  correct('Less Background Contrast')
  const expectedTile = [10, 20, 1.5, 1.5, 4, 'opacity(0.75) grayscale(1) brightness(1.2) contrast(0.9)']
  assert.deepEqual(tileState('main'), expectedTile)
  correct('More Background Transparency')
  correct('Background Black and White')
  assert.match(tileState('main').at(-1), /opacity\(0.65\).*contrast\(1000\)/)
  browser('press', 'Control+z')
  correct('Less Background Transparency')
  assert.deepEqual(tileState('main'), expectedTile)
  correct('Reset Background Corrections')
  assert.equal(tileState('main').at(-1), 'opacity(0.75)')
  browser('press', 'Control+z')
  browser('press', 'Shift+F5')
  browser('wait', '.vo-show [data-slide="4"]')
  assert.deepEqual(tileState('.vo-show'), expectedTile)
  browser('press', 'Escape')
  correct('Background Blue Duotone')
  assert.match(tileState('main').at(-1), /url\(.*\).*opacity\(0.75\)/)
  const matrix = () => browser('eval', `document.querySelector('main feColorMatrix').getAttribute('values')`)
  const blue = matrix()
  correct('Custom Background Duotone…')
  browser('press', 'Escape')
  assert.equal(matrix(), blue)
  correct('Custom Background Duotone…')
  setColor('dark', '#401010')
  setColor('light', '#ffeabc')
  browser('click', 'dialog button[type=submit]')
  assert.notEqual(matrix(), blue)
  browser('press', 'Control+z')
  assert.equal(matrix(), blue)
  browser('press', 'Control+y')
  select('Slide', 4)
  const measuredLayout = selector => JSON.parse(browser('eval', `(() => {
    const p = document.querySelector('${selector} foreignObject > div > div')
    const [first, second] = p.children
    const ctx = document.createElement('canvas').getContext('2d')
    ctx.font = 'bold 24pt Arial, sans-serif'
    const metrics = ctx.measureText('Amount')
    return [first.getBoundingClientRect().right <= second.getBoundingClientRect().left,
      getComputedStyle(second).marginLeft, parseFloat(getComputedStyle(p).lineHeight) === (metrics.fontBoundingBoxAscent + metrics.fontBoundingBoxDescent) * 1.25]
  })()`))
  assert.deepEqual(measuredLayout('main'), [true, '288px', true])
  browser('press', 'Shift+F5')
  browser('wait', '.vo-show [data-slide="5"]')
  assert.deepEqual(measuredLayout('.vo-show'), [true, '288px', true])
  browser('press', 'Escape')
  select('Slide', 5)
  const checkWrap = selector => assert.deepEqual(JSON.parse(browser('eval', `(() => {
    const [decimal, long, numbered] = document.querySelectorAll('${selector} foreignObject > div > div')
    const [, field, next] = long.children
    return [decimal.lastElementChild.textContent, field.offsetHeight > next.offsetHeight,
      field.scrollWidth <= field.clientWidth + 1, next.getBoundingClientRect().top >= field.getBoundingClientRect().bottom - 1,
      numbered.textContent, Array.from(numbered.querySelectorAll('span'), span => getComputedStyle(span).textDecorationLine),
      decodeURIComponent(document.querySelector('${selector} [data-slide="6"] image').href.baseVal)
        .toLowerCase().includes('fill="#bb8d3b" stroke="#ed7d31"')]
  })()`)), [',56', true, true, true, '㉑ Item', ['underline line-through', 'underline'], true])
  checkWrap('main')
  browser('press', 'Shift+F5')
  browser('wait', '.vo-show [data-slide="6"]')
  checkWrap('.vo-show')
  browser('press', 'Escape')
  rmSync(empty)
  const download = await save('empty.pptx')
  assert.match(download.slides[2].shapes[0].text[0].runs[0].text, /^Label\tX$/i)
  const tiled = download.slides[3].backgroundImage
  assert.deepEqual([tiled.tile.flip, tiled.tile.w, tiled.tile.h, tiled.opacity, tiled.grayscale, tiled.brightness, tiled.contrast], ['xy', 0.75, 0.75, 0.75, false, 20, -10])
  assert.deepEqual(tiled.duotone, ['#401010', '#ffeabc'])
  assert.deepEqual(tiled.crop, { l: 25000, t: 0, r: 0, b: 50000 })
  assert.deepEqual(download.slides[1].backgroundImage.stretch, { l: 12500, t: -10000, r: 12500, b: 10000 })
  assert.deepEqual(download.slides[1].backgroundImage.crop, { l: 20000, t: 0, r: 30000, b: 0 })
  const edited = download.slides[0].shapes[0]
  assert.equal(edited.placeholder.type, 'title')
  assert.deepEqual(edited.placeholder.inherited, { w: 6096000, h: 952500 })
  assert.deepEqual([edited.x, edited.y], [95250, 190500])
  assert.equal(edited.text[0].runs[0].text, 'New title')
  select('Slide', 0)
  browser('press', 'Control+m')
  state(1, 0, '')
  browser('press', 'Control+z')
  state(0, 0, 'New title')
  browser('click', '.vo-ribbon-tabs button:nth-child(2)')
  browser('click', '.vo-ribbon-items [aria-label="Duplicate Slide"]')
  state(1, 0, 'New title')
  browser('press', 'Control+z')
  state(0, 0, 'New title')
  browser('press', 'Control+y')
  state(1, 0, 'New title')
  browser('fill', editor, 'Copy title')
  select('Slide', 2)
  browser('click', '.vo-ribbon-items [aria-label="Duplicate Slide"]')
  rmSync(empty)
  const copied = await save('empty.pptx')
  assert.equal(copied.slides.length, 8)
  assert.equal(copied.slides[3].backgroundImage.part, copied.slides[2].backgroundImage.part)
  assert.deepEqual(copied.slides[3].backgroundImage.crop, download.slides[1].backgroundImage.crop)
  assert.equal(copied.slides[0].shapes[0].text[0].runs[0].text, 'New title')
  assert.equal(copied.slides[1].shapes[0].text[0].runs[0].text, 'Copy title')
  assert.deepEqual(copied.slides[1].shapes[0].placeholder.inherited, edited.placeholder.inherited)
  assert.deepEqual(copied.slides[2].backgroundImage.crop, download.slides[1].backgroundImage.crop)
  const errors = browser('errors')
  assert.equal(errors === '' ? '' : JSON.parse(errors), '')
})
