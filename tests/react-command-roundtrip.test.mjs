import assert from 'node:assert/strict'
import { test } from 'node:test'

test('command-created formatting and table state survives DOCX round-trip', async () => {
  const word = await import('@voffice/rword/engine')
  const doc = word.newDoc()
  doc.blocks[0].runs = [{
    text: 'Formatted',
    rPr: { caps: 'all', hidden: true, underline: true, underlineStyle: 'double', vertAlign: 'superscript' },
  }]
  doc.blocks[0].pPr = {
    keepNext: true,
    outlineLvl: 0,
    borders: { bottom: { val: 'single', sz: 1.5, color: 'auto', space: 1 } },
  }
  doc.blocks.push({
    kind: 'tbl', id: 'cmd-table', widths: [144, 144], align: 'center', autoFit: 'content', headerRows: 1,
    rows: [
      [
        { paras: [{ kind: 'p', id: 'cmd-p1', runs: [{ text: 'A' }] }], vAlign: 'center' },
        { paras: [{ kind: 'p', id: 'cmd-p2', runs: [{ text: 'B' }] }], textDirection: 'vertical' },
      ],
      [
        { paras: [{ kind: 'p', id: 'cmd-p3', runs: [{ text: '1' }] }] },
        { paras: [{ kind: 'p', id: 'cmd-p4', runs: [{ text: '2' }] }] },
      ],
    ],
  })

  const blob = await word.writeDocx(doc)
  const { doc: reopened } = await word.readDocx(new Uint8Array(await blob.arrayBuffer()))
  const para = reopened.blocks[0]
  assert.equal(para.runs[0].rPr.caps, 'all')
  assert.equal(para.runs[0].rPr.hidden, true)
  assert.equal(para.runs[0].rPr.underlineStyle, 'double')
  assert.equal(para.runs[0].rPr.vertAlign, 'superscript')
  assert.equal(para.pPr.keepNext, true)
  assert.equal(para.pPr.outlineLvl, 0)
  /* paragraph borders are kept per edge, the way the toolbar sets them */
  assert.equal(para.pPr.borders.bottom.val, 'single')
  assert.equal(para.pPr.borders.bottom.sz, 1.5)
  assert.equal(para.pPr.borders.bottom.color, 'auto')
  assert.equal(para.pPr.borders.bottom.space, 1)

  const table = reopened.blocks[1]
  assert.equal(table.kind, 'tbl')
  assert.equal(table.align, 'center')
  assert.equal(table.autoFit, 'content')
  assert.equal(table.headerRows, 1)
  assert.equal(table.rows[0][0].vAlign, 'center')
  assert.equal(table.rows[0][1].textDirection, 'vertical')
})

test('Lectern keeps title and body placeholder metadata on slide shapes', async () => {
  const pptx = await import('@voffice/rpptx/engine')
  const pres = pptx.newPresentation()
  const title = pptx.newTextShape(0, 0, 1000000, 1000000, 'Title')
  title.placeholder = { type: 'title' }
  const body = pptx.newTextShape(0, 1000000, 1000000, 1000000, 'Body')
  body.placeholder = { type: 'body', idx: 1 }
  pres.slides[0].shapes = [title, body]
  const saved = await pptx.writePptx(pres)
  const reopened = await pptx.readPptx(new Uint8Array(await saved.arrayBuffer()))
  assert.deepEqual(reopened.pres.slides[0].shapes[0].placeholder, { type: 'title' })
  assert.deepEqual(reopened.pres.slides[0].shapes[1].placeholder, { type: 'body', idx: 1 })
})

test('Lectern resolves layout and master bounds without pinning inherited text on save', async () => {
  const { newPresentation, readPptx, writePptx } = await import('@voffice/rpptx/engine')
  const { pkg } = await readPptx(await (await writePptx(newPresentation())).arrayBuffer())
  const slide = 'ppt/slides/slide1.xml', layout = 'ppt/slideLayouts/slideLayout1.xml', master = 'ppt/slideMasters/slideMaster1.xml'
  const ph = (id, attrs, x) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Slot"/><p:cNvSpPr/><p:nvPr><p:ph ${attrs}/></p:nvPr></p:nvSpPr><p:spPr>${x === undefined ? '' : `<a:xfrm><a:off x="${x}" y="40"/><a:ext cx="900000" cy="500000"/></a:xfrm>`}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Text</a:t></a:r></a:p></p:txBody></p:sp>`
  const append = (part, xml) => pkg.setPart(part, pkg.text(part).replace('</p:spTree>', xml + '</p:spTree>'))
  append(master, ph(2, 'type="body" idx="1"', 300))
  append(layout, ph(2, 'type="title"', 100) + ph(3, 'idx="7"'))
  append(slide, ph(2, 'type="title"') + ph(3, 'idx="7"') + ph(4, 'idx="7"', 0))
  const source = await readPptx(await (await pkg.save()).arrayBuffer())
  const shapes = source.pres.slides[0].shapes
  assert.deepEqual(shapes.map(s => s.x), [100, 300, 0])
  assert.equal(shapes[1].placeholder.type, 'obj')
  assert.equal(shapes[1].h, 500000)
  shapes[0].text[0].runs[0].text = 'Edited'
  shapes[1].w += 100
  const result = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  const [title, body] = result.pres.slides[0].shapes
  assert.equal(title.text[0].runs[0].text, 'Edited')
  assert.equal(title.placeholder.inherited.x, 100)
  assert.equal(body.placeholder.inherited, undefined)
  assert.equal(body.w, 900100)
  for (const part of [layout, master]) assert.equal(result.pkg.text(part), pkg.text(part))
  const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
  assert.equal(detached.pres.slides[0].shapes[0].x, 100)
  assert.equal(detached.pres.slides[0].shapes[0].w, 900000)
})

test('Lectern cascades level styles and theme backgrounds without flattening the source', async () => {
  const { newPresentation, newSlide, newTextShape, readPptx, writePptx, styledParagraph, slideHtml } = await import('@voffice/rpptx/engine')
  const deck = newPresentation()
  deck.slides[0].shapes = [{ ...newTextShape(0, 0, 900000, 500000, 'Text'), placeholder: { type: 'body', idx: 7 } }]
  deck.slides.push(newSlide())
  const { pkg } = await readPptx(await (await writePptx(deck)).arrayBuffer())
  const master = 'ppt/slideMasters/slideMaster1.xml', layout = 'ppt/slideLayouts/slideLayout1.xml'
  const slide = 'ppt/slides/slide1.xml'
  pkg.setPart(master, pkg.text(master).replace('</p:sldMaster>', `<p:txStyles><p:bodyStyle><a:lvl2pPr algn="ctr"><a:defRPr sz="3200" b="1"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl2pPr></p:bodyStyle></p:txStyles></p:sldMaster>`))
  pkg.setPart(layout, pkg.text(layout)
    .replace('<p:spTree>', '<p:bg><p:bgRef idx="1001"><a:schemeClr val="accent2"/></p:bgRef></p:bg><p:spTree>')
    .replace('</p:spTree>', `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph idx="7"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle><a:lvl2pPr><a:defRPr sz="2400"/></a:lvl2pPr></a:lstStyle><a:p/></p:txBody></p:sp></p:spTree>`))
  pkg.setPart(slide, pkg.text(slide)
    .replace('<p:spTree>', '<p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></p:bgPr></p:bg><p:spTree>')
    .replace('<a:masterClrMapping/>', '<a:overrideClrMapping bg1="accent3"/>')
    .replace('<a:lstStyle/>', '<a:lstStyle><a:lvl2pPr><a:defRPr i="1"/></a:lvl2pPr></a:lstStyle>')
    .replace(/<a:pPr.*?<\/a:pPr>/, '<a:pPr lvl="1"><a:defRPr u="sng"/></a:pPr>')
    .replace('<a:r>', '<a:r><a:rPr b="0"/>')
    .replace('</a:p>', '<a:r><a:rPr><a:solidFill><a:schemeClr val="accent2"/></a:solidFill><a:latin typeface="+mn-lt"/></a:rPr><a:t>Theme</a:t></a:r></a:p>'))
  const source = await readPptx(await (await pkg.save()).arrayBuffer())
  const check = pres => {
    assert.equal(pres.slides[0].background, '#a5a5a5')
    assert.equal(pres.slides[1].background, '#ed7d31')
    const p = styledParagraph(pres.slides[0].shapes[0].text[0])
    assert.equal(p.align, 'center')
    assert.deepEqual(p.runs[0].rPr, { bold: false, italic: true, underline: true, size: 24, color: '#4472c4', font: 'Calibri Light' })
    assert.match(slideHtml(pres.slides[0], pres, 800), /font-size:24pt/)
  }
  check(source.pres)
  source.pres.slides[0].shapes[0].text[0].runs[0].text = 'Changed'
  const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  check(saved.pres)
  assert.match(saved.pkg.text(slide), /schemeClr val="bg1"/)
  assert.match(saved.pkg.text(slide), /schemeClr val="accent2"/)
  assert.match(saved.pkg.text(slide), /typeface="\+mn-lt"/)
  assert.doesNotMatch(saved.pkg.text(slide), /sz="2400"/)
  assert.doesNotMatch(saved.pkg.text('ppt/slides/slide2.xml'), /<p:bg>/)
  check((await readPptx(await (await writePptx(source.pres)).arrayBuffer())).pres)
})

test('Lectern selects East Asian theme faces per run and keeps source tokens', async () => {
  const { newPresentation, newTextShape, readPptx, writePptx, slideHtml } = await import('@voffice/rpptx/engine')
  const pres = newPresentation()
  const shape = newTextShape(0, 0, 900000, 500000)
  pres.slides[0].shapes.push(shape)
  shape.text = [{ defaults: { ea: { face: '+mn-ea' } }, runs: ['zh-CN', 'zh-TW', 'ja-JP', 'ko-KR'].map(lang => ({ text: '文字', rPr: { lang } })) }]
  const { pkg } = await readPptx(await (await writePptx(pres)).arrayBuffer())
  const theme = 'ppt/theme/theme1.xml', part = 'ppt/slides/slide1.xml'
  pkg.setPart(part, pkg.text(part).replace(/(<a:rPr [^>]*>)<a:ea [^>]*\/>/g, '$1'))
  const scripts = ['Hans', 'Hant', 'Jpan', 'Hang']
  pkg.setPart(theme, pkg.text(theme).replace('</a:minorFont>', scripts.map(script => `<a:font script="${script}" typeface="Face${script}"/>`).join('') + '</a:minorFont>'))
  const source = await readPptx(await (await pkg.save()).arrayBuffer())
  const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  assert.equal(saved.pkg.text(part).match(/\+mn-ea/g).length, 1)
  const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
  for (const { pres } of [source, saved, detached]) {
    assert.match(slideHtml(pres.slides[0], pres, 800), /FaceHans.*FaceHant.*FaceJpan.*FaceHang/)
  }
})

test('Lectern resolves inherited theme gradients and exports their stops without the source', async () => {
  const { newPresentation, readPptx, writePptx, slideHtml } = await import('@voffice/rpptx/engine')
  const { pkg } = await readPptx(await (await writePptx(newPresentation())).arrayBuffer())
  const theme = 'ppt/theme/theme1.xml', layout = 'ppt/slideLayouts/slideLayout1.xml'
  const gradient = '<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs><a:gs pos="100000"><a:schemeClr val="accent2"><a:alpha val="50000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="0" scaled="1"/></a:gradFill>'
  pkg.setPart(theme, pkg.text(theme).replace(/<a:bgFillStyleLst>.*?<\/a:solidFill>/, '<a:bgFillStyleLst>' + gradient))
  pkg.setPart(layout, pkg.text(layout).replace('<p:spTree>', '<p:bg><p:bgRef idx="1001"><a:schemeClr val="accent1"/></p:bgRef></p:bg><p:spTree>'))
  const source = await readPptx(await (await pkg.save()).arrayBuffer())
  const slide = source.pres.slides[0]
  assert.match(slideHtml(slide, source.pres, 800), /linear-gradient\(90deg, #4472c4ff 0%, #ed7d3180 100%\)/)
  const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  assert.doesNotMatch(saved.pkg.text(slide.part), /<p:bg>/)
  assert.deepEqual(saved.pres.slides[0].gradient, slide.gradient)
  const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
  assert.deepEqual(detached.pres.slides[0].gradient, slide.gradient)
})

test('Lectern reads background media relative to the owning part and rebinds detached slides', async () => {
  const { newPresentation, newSlide, readPptx, writePptx, slideHtml } = await import('@voffice/rpptx/engine')
  const { NS } = await import('@voffice/react-shared')
  const pres = newPresentation()
  pres.slides.push(newSlide())
  const pixel = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=', 'base64')
  for (const owner of ['ppt/slides/slide1.xml', 'ppt/slideLayouts/slideLayout1.xml', 'ppt/slideMasters/slideMaster1.xml', 'ppt/theme/theme1.xml']) {
    const { pkg } = await readPptx(await (await writePptx(pres)).arrayBuffer())
    pkg.addPart('ppt/media/pixel.png', pixel, 'image/png')
    const id = pkg.addRel(owner, NS.rel + '/image', '../media/pixel.png')
    const fill = `<a:blipFill xmlns:r="${NS.r}"><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`
    const theme = owner.includes('/theme/')
    const part = theme ? 'ppt/slideLayouts/slideLayout1.xml' : owner
    if (theme) pkg.setPart(owner, pkg.text(owner).replace(/<a:bgFillStyleLst>.*?<\/a:solidFill>/, '<a:bgFillStyleLst>' + fill))
    const bg = theme ? '<p:bgRef idx="1001"><a:schemeClr val="accent1"/></p:bgRef>' : `<p:bgPr>${fill}</p:bgPr>`
    pkg.setPart(part, pkg.text(part).replace(/<p:bg>.*?<\/p:bg>/, '').replace('<p:spTree>', `<p:bg>${bg}</p:bg><p:spTree>`))
    const source = await readPptx(await (await pkg.save()).arrayBuffer())
    assert.match(slideHtml(source.pres.slides[0], source.pres, 800), /<img src="blob:/)
    const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
    if (owner !== source.slideParts[0]) assert.doesNotMatch(saved.pkg.text(source.slideParts[0]), /<p:bg>/)
    const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
    for (const result of [saved, detached]) {
      const image = result.pres.slides[0].backgroundImage
      assert.deepEqual(Buffer.from(result.pkg.bytes(image.part)), pixel)
      if (owner !== source.slideParts[0]) assert.equal(result.pres.slides[1].backgroundImage.part, image.part)
    }
  }
})

test('Lectern inserts an image shape and reopens its media part', async () => {
  const pptx = await import('@voffice/rpptx/engine')
  const pres = pptx.newPresentation()
  const url = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
  pres.slides[0].shapes.push({ id: 'pic-test', kind: 'pic', x: 0, y: 0, w: 1000000, h: 1000000, image: { part: 'ppt/media/image.png', rId: '', url } })
  const saved = await pptx.writePptx(pres)
  const reopened = await pptx.readPptx(new Uint8Array(await saved.arrayBuffer()))
  const picture = reopened.pres.slides[0].shapes[0]
  assert.equal(picture.kind, 'pic')
  assert.ok(picture.image?.url)
  assert.match(picture.image?.part || '', /ppt\/media\//)
  const part = reopened.slideParts[0]
  reopened.pkg.setPart(part, reopened.pkg.text(part)
    .replace(/(<a:blip [^>]+)\/>/, '$1><a:alphaModFix amt="80000"/><a:lum bright="-5000"/><a:extLst/></a:blip>')
    .replace('<a:stretch>', '<a:srcRect l="12000"/><a:stretch>'))
  const original = await pptx.readPptx(await (await reopened.pkg.save()).arrayBuffer())
  const loaded = original.pres.slides[0].shapes[0]
  assert.equal(loaded.brightness, -5)
  assert.deepEqual(loaded.crop, { l: 12000, t: 0, r: 0, b: 0 })
  loaded.brightness = 20
  loaded.grayscale = true
  const edited = await pptx.readPptx(await (await pptx.writePptx(original.pres, original)).arrayBuffer())
  const xml = edited.pkg.text(part)
  assert.match(xml, /<a:alphaModFix amt="80000"\/>/)
  assert.match(xml, /<a:srcRect l="12000"\/>/)
  assert.match(xml, /<a:lum bright="20000" contrast="0"\/><a:grayscl\/><a:extLst\/>/)
  assert.deepEqual(edited.pkg.bytes(loaded.image.part), reopened.pkg.bytes(picture.image.part))
  loaded.crop = { l: 20000, t: 12345, r: 0, b: -1000 }
  const cropped = await pptx.readPptx(await (await pptx.writePptx(original.pres, original)).arrayBuffer())
  assert.deepEqual(cropped.pres.slides[0].shapes[0].crop, loaded.crop)
  assert.match(pptx.slideHtml(cropped.pres.slides[0], cropped.pres, 800), /left:-25%;top:.*?width:125%/)
  loaded.crop = undefined
  const reset = await pptx.readPptx(await (await pptx.writePptx(original.pres, original)).arrayBuffer())
  assert.doesNotMatch(reset.pkg.text(part), /srcRect/)
  assert.match(reset.pkg.text(part), /alphaModFix/)
})

test('Quire creates list definitions, extends an existing numbering part and avoids duplicate IDs', async () => {
  const word = await import('@voffice/rword/engine')
  const doc = word.newDoc()
  doc.numbering = { 1: 'bullet' }
  doc.blocks[0].pPr = { numId: 1 }
  doc.blocks[0].runs = [{ text: 'First' }]
  const reopen = async (model, pkg) => word.readDocx(new Uint8Array(await (await word.writeDocx(model, { pkg })).arrayBuffer()))
  const original = await reopen(doc)
  assert.equal(original.doc.numbering[1], 'bullet')
  original.doc.numbering[2] = 'decimal'
  original.doc.blocks.push({ ...word.emptyPara({ numId: 2 }), runs: [{ text: 'Second' }] })
  const extended = await reopen(original.doc, original.pkg)
  assert.equal(extended.doc.numbering[1], 'bullet')
  assert.equal(extended.doc.numbering[2], 'decimal')
  const repeated = await reopen(extended.doc, extended.pkg)
  assert.equal(repeated.pkg.relsOf('word/document.xml').filter(rel => rel.type.endsWith('/numbering')).length, 1)
  assert.equal(repeated.pkg.xml('word/numbering.xml').children.filter(child => child.localName === 'num').length, 2)
  assert.equal(repeated.pkg.text('word/numbering.xml'), extended.pkg.text('word/numbering.xml'))
})
