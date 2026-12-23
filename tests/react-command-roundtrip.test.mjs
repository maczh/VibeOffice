import assert from 'node:assert/strict'
import { test } from 'node:test'

test('RWord preserves real DOCX field instructions and cached results', async () => {
  const word = await import('@voffice/rword/engine')
  const doc = word.newDoc()
  doc.blocks[0].runs = [{ text: '1', raw: '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>' }]
  const blob = await word.writeDocx(doc)
  const result = await word.readDocx(new Uint8Array(await blob.arrayBuffer()))
  assert.match(result.pkg.text('word/document.xml'), /fldChar w:fldCharType="begin"/)
  assert.match(result.pkg.text('word/document.xml'), /instrText[^>]*> PAGE /)
  assert.match(result.pkg.text('word/document.xml'), /fldChar w:fldCharType="end"/)
  assert.equal(result.doc.blocks[0].runs.some(run => run.text === '1'), true)
})

test('RWord writes edited header and footer parts and section references', async () => {
  const word = await import('@voffice/rword/engine')
  const doc = word.newDoc()
  doc.headerFooter = { header: 'Header text', footer: 'Footer text', showText: true }
  const blob = await word.writeDocx(doc)
  const result = await word.readDocx(new Uint8Array(await blob.arrayBuffer()))
  const names = [...result.pkg.parts.keys()]
  assert.ok(names.includes('word/header1.xml'))
  assert.ok(names.includes('word/footer1.xml'))
  assert.match(result.pkg.text('word/header1.xml'), /Header text/)
  assert.match(result.pkg.text('word/footer1.xml'), /Footer text/)
  assert.match(result.pkg.text('word/document.xml'), /w:headerReference[^>]+r:id=/)
  assert.match(result.pkg.text('word/document.xml'), /w:footerReference[^>]+r:id=/)
  const second = await word.writeDocx(result.doc, { pkg: result.pkg, part: result.part })
  const reopened = await word.readDocx(new Uint8Array(await second.arrayBuffer()))
  assert.match(reopened.pkg.text('word/header1.xml'), /Header text/)
  assert.match(reopened.pkg.text('word/footer1.xml'), /Footer text/)
})

test('RWord preserves fractional grid and cell widths in twips across two DOCX saves', async () => {
  const word = await import('@voffice/rword/engine')
  let doc = word.newDoc(), pkg
  const table = word.createTable(2, 2)
  table.widths = [1439 / 15, 1441 / 15]
  table.rows[0].forEach((cell, i) => { cell.width = table.widths[i] })
  table.rows[1] = [{ gridSpan: 2, paras: [word.emptyPara()] }]
  doc.blocks.unshift(table)
  for (let n = 0; n < 2; n++) {
    const blob = await word.writeDocx(doc, {pkg})
    const reopened = await word.readDocx(new Uint8Array(await blob.arrayBuffer()))
    doc = reopened.doc
    pkg = reopened.pkg
    const xml = pkg.text('word/document.xml')
    assert.deepEqual(Array.from(xml.matchAll(/<w:gridCol w:w="(\d+)"/g), m => +m[1]), [1439,1441])
    assert.deepEqual(Array.from(xml.matchAll(/<w:tcW w:w="(\d+)"/g), m => +m[1]), [1439,1441,2880])
    assert.deepEqual(doc.blocks[0].widths, table.widths)
  }
})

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
  assert.deepEqual(body.placeholder.inherited, { x: 300, y: 40 })
  assert.doesNotMatch(result.pkg.text(slide), /<a:off x="300"/)
  assert.equal(body.w, 900100)
  for (const part of [layout, master]) assert.equal(result.pkg.text(part), pkg.text(part))
  const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
  assert.equal(detached.pres.slides[0].shapes[0].x, 100)
  assert.equal(detached.pres.slides[0].shapes[0].w, 900000)
})

test('Lectern merges partial placeholder transforms and keeps explicit zero overrides', async () => {
  const { newPresentation, readPptx, writePptx } = await import('@voffice/rpptx/engine')
  const { pkg } = await readPptx(await (await writePptx(newPresentation())).arrayBuffer())
  const slide = 'ppt/slides/slide1.xml'
  function add(part, transform) {
    const xml = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slot"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>${transform}</p:spPr></p:sp>`
    pkg.setPart(part, pkg.text(part).replace('</p:spTree>', xml + '</p:spTree>'))
  }
  add('ppt/slideMasters/slideMaster1.xml', '<a:xfrm rot="5400000" flipV="1"><a:off x="9" y="8"/><a:ext cx="800000" cy="500000"/></a:xfrm>')
  add('ppt/slideLayouts/slideLayout1.xml', '<a:xfrm flipH="1"><a:off x="0" y="100"/></a:xfrm>')
  add(slide, '<a:xfrm rot="0" flipV="0"/>')
  const source = await readPptx(await (await pkg.save()).arrayBuffer())
  const shape = source.pres.slides[0].shapes[0]
  assert.deepEqual([shape.x, shape.y, shape.w, shape.h, shape.rot, shape.flipV, shape.flipH], [0, 100, 800000, 500000, 0, false, true])
  shape.x = 42
  shape.flipH = false
  const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  const xml = saved.pkg.text(slide).split('<p:spPr>')[1].split('</p:spPr>')[0]
  assert.doesNotMatch(xml, /a:ext/)
  assert.match(xml, /flipH="0"/)
  const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
  for (const result of [saved, detached]) {
    const s = result.pres.slides[0].shapes[0]
    assert.deepEqual([s.x, s.y, s.w, s.h, s.rot, s.flipV, s.flipH], [42, 100, 800000, 500000, 0, false, false])
  }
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

test('Lectern cascades paragraph spacing and indents without pinning inherited values', async () => {
  const { newPresentation, newTextShape, readPptx, writePptx, slideHtml, styledParagraph } = await import('@voffice/rpptx/engine')
  const pres = newPresentation()
  pres.slides[0].shapes.push(newTextShape(0, 0, 5000000, 2000000, 'Paragraph'))
  const { pkg, slideParts: [part] } = await readPptx(await (await writePptx(pres)).arrayBuffer())
  const master = 'ppt/slideMasters/slideMaster1.xml'
  pkg.setPart(master, pkg.text(master).replace('</p:sldMaster>', '<p:txStyles><p:otherStyle><a:lvl1pPr marL="228600" marR="76200" indent="-114300"><a:lnSpc><a:spcPct val="125%"/></a:lnSpc><a:spcBef><a:spcPts val="600"/></a:spcBef></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>'))
  pkg.setPart(part, pkg.text(part).replace(/<a:pPr.*?<\/a:pPr>/, '<a:pPr algn="just" marR="0"><a:spcAft><a:spcPct val="50000"/></a:spcAft></a:pPr>'))
  const source = await readPptx(await (await pkg.save()).arrayBuffer())
  const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
  assert.doesNotMatch(saved.pkg.text(part), /marL=|<a:lnSpc>/)
  assert.match(saved.pkg.text(part), /marR="0"/)
  assert.match(detached.pkg.text(part), /<a:lnSpc><a:spcPct val="125000"/)
  for (const { pres } of [source, saved, detached]) {
    const slide = pres.slides[0], p = styledParagraph(slide.shapes[0].text[0])
    assert.deepEqual([p.marL, p.marR, p.indent, p.align], [228600, 0, -114300, 'justify'])
    assert.match(slideHtml(slide, pres, 800), /padding-left:24px;padding-right:0px;text-indent:-12px;padding-top:6pt;padding-bottom:0.5lh/)
  }
})

test('Lectern preserves custom and default tabs across styled runs and fixed line heights', async () => {
  const { newPresentation, newTextShape, readPptx, writePptx, slideHtml, tabFields } = await import('@voffice/rpptx/engine')
  const pres = newPresentation(), shape = newTextShape(0, 0, 8000000, 1000000)
  pres.slides[0].shapes.push(shape)
  const p = shape.text[0]
  p.defTabSz = 914400
  p.tabs = ['l', 'ctr', 'r', 'dec'].map((align, i) => ({ align, pos: (i + 1) * 914400 }))
  p.lnSpc = { unit: 'spcPts', value: 1200 }
  p.runs = [{ text: 'A\tB\tC\tD\t12' }, { text: '.50\tEnd', rPr: { size: 28 } }]
  const source = await readPptx(await (await writePptx(pres)).arrayBuffer())
  const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  const slide = saved.pres.slides[0], para = slide.shapes[0].text[0]
  assert.deepEqual(para.tabs, p.tabs)
  assert.equal(para.defTabSz, 914400)
  const fields = tabFields(para)
  assert.deepEqual(fields.map(f => f.style.marginLeft), ['0px', '96px', '192px', '288px', '384px', '384px', '480px'])
  assert.equal(fields[2].style.transform, 'translateX(-50%)')
  assert.equal(fields[4].style.transform, 'translateX(-100%)')
  assert.match(slideHtml(slide, saved.pres, 800), /line-height:12pt.*margin-left:384px.*line-height:0/)
})

test('Lectern separates decimal tabs from grouping marks across localized runs', async () => {
  const { tabFields } = await import('@voffice/rpptx/engine')
  for (const [lang, whole, fraction] of [['de-DE', '1.234', ',56'], ['en-US', '1,234', '.56'], ['ar-EG', '١٬٢٣٤', '٫٥٦']]) {
    const fields = tabFields({ tabs: [{ pos: 1828800, align: 'dec' }], runs: [{ text: '\t' + whole, rPr: { lang } }, { text: fraction }] })
    assert.equal(fields[1].runs.map(run => run.text).join(''), whole)
    assert.equal(fields[2].runs[0].text, fraction)
  }
})

test('Lectern preserves presentation metadata, relationships and slide identities on insert and reorder', async () => {
  const { newPresentation, newSlide, newTextShape, readPptx, writePptx } = await import('@voffice/rpptx/engine')
  const { NS } = await import('@voffice/react-shared')
  const deck = newPresentation()
  deck.slides.push(newSlide())
  const { pkg } = await readPptx(await (await writePptx(deck)).arrayBuffer())
  const main = 'ppt/presentation.xml'
  pkg.setPart(main, pkg.text(main).replace('id="256"', 'id="901"').replace('</p:presentation>', '<p:defaultTextStyle><a:defPPr algn="ctr"/></p:defaultTextStyle></p:presentation>'))
  pkg.addPart('ppt/viewProps.xml', `<p:viewPr xmlns:p="${NS.p}"/>`, 'application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml')
  const viewId = pkg.addRel(main, NS.rel + '/viewProps', 'viewProps.xml')
  const source = await readPptx(await (await pkg.save()).arrayBuffer())
  const added = newSlide()
  added.shapes.push(newTextShape(0, 0, 10000, 10000, 'Inserted'))
  source.pres.slides.splice(1, 0, added)
  const save = async () => readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  const first = await save()
  assert.equal(first.pkg.rel(main, viewId)?.target, 'viewProps.xml')
  assert.match(first.pkg.text(main), /defaultTextStyle/)
  assert.match(first.pkg.text(main), /id="901" r:id="rId2"/)
  assert.deepEqual(first.slideParts, [source.slideParts[0], 'ppt/slides/slide3.xml', source.slideParts[1]])
  assert.equal(first.pkg.related(first.slideParts[1], NS.rel + '/slideLayout').length, 1)
  assert.equal(first.pres.slides[1].shapes[0].text[0].runs[0].text, 'Inserted')
  source.pres.slides.reverse()
  const second = await save()
  assert.deepEqual(second.slideParts, first.slideParts.slice().reverse())
  assert.equal(second.pkg.related(main, NS.rel + '/slide').length, 3)
  assert.equal((await save()).pkg.text(main), second.pkg.text(main))
})

test('Lectern preserves inherited and overridden strike through two saves', async () => {
  const { newPresentation, newTextShape, readPptx, writePptx, slideHtml, displayParagraphs } = await import('@voffice/rpptx/engine')
  const pres = newPresentation()
  const shape = newTextShape(0, 0, 900000, 500000)
  shape.text = [{ defaults: { underline: true, strike: 'sngStrike' }, runs: [
    { text: 'One' }, { text: 'Two', rPr: { strike: 'dblStrike' } }, { text: 'Three', rPr: { strike: 'noStrike' } },
  ] }]
  pres.slides[0].shapes.push(shape)
  let source = await readPptx(await (await writePptx(pres)).arrayBuffer())
  for (let i = 0; i < 2; i++) {
    const slide = source.pres.slides[0]
    const [p] = displayParagraphs(slide.shapes[0].text)
    assert.deepEqual(p.runs.map(r => r.rPr.strike), ['sngStrike', 'dblStrike', 'noStrike'])
    const html = slideHtml(slide, source.pres, 800)
    assert.equal(html.match(/text-decoration:underline line-through/g)?.length, 2)
    assert.match(html, /text-decoration:underline[;"][^>]*>Three/)
    if (!i) source = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  }
})

test('Lectern keeps automatic list levels, starts and custom bullets across save', async () => {
  const { newPresentation, newTextShape, readPptx, writePptx, displayParagraphs, slideHtml } = await import('@voffice/rpptx/engine')
  const pres = newPresentation()
  const shape = newTextShape(0, 0, 900000, 500000)
  pres.slides[0].shapes.push(shape)
  const outer = { type: 'arabicPeriod', startAt: 4 }, inner = { type: 'alphaLcParenR' }
  shape.text = [outer, inner, inner, outer, inner, { type: 'romanUcPeriod', startAt: 9 }, { char: '<' },
    { type: 'arabicDbPeriod', startAt: 10 }, { type: 'arabicDbPlain' }, { type: 'thaiNumParenBoth', startAt: 23 },
    { type: 'hindiNumParenR', startAt: 12 }, { type: 'circleNumDbPlain', startAt: 20 }, { type: 'circleNumDbPlain' },
    { type: 'circleNumDbPlain', startAt: 36 },
  ].map(marker => ({
    lvl: marker === inner ? 1 : 0, bullet: true, marker, runs: [{ text: 'Item' }],
  }))
  const source = await readPptx(await (await writePptx(pres)).arrayBuffer())
  const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  const slide = saved.pres.slides[0]
  assert.deepEqual(displayParagraphs(slide.shapes[0].text).map(p => p.prefix), ['4. ', 'a) ', 'b) ', '5. ', 'a) ', 'IX. ', '< ', '１０． ', '１ ', '(๒๓) ', '१२) ', '⑳ ', '㉑ ', '㊱ '])
  assert.match(slideHtml(slide, saved.pres, 800), /&lt; <span/)
  assert.match(saved.pkg.text(slide.part), /buAutoNum type="arabicPeriod" startAt="4"/)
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

test('Lectern matches classic DrawingML hue, grayscale, inversion and linear-light corrections', async () => {
  await import('../public/common/core.js')
  const { newPresentation, readPptx, writePptx } = await import('@voffice/rpptx/engine')
  const { pkg, slideParts: [part] } = await readPptx(await (await writePptx(newPresentation())).arrayBuffer())
  const cases = [
    [['hue', 7200000]], [['hueMod', 50000]], [['hueOff', -7200000]], [['comp']], [['inv']], [['gray']],
    [['shade', 50000]], [['tint', 50000]], [['inv'], ['hueOff', 7200000], ['shade', 30000]],
  ]
  const expected = cases.map(mods => globalThis.L.color.applyMods('#336699', mods.map(([name, val]) => ({ name, val }))).toLowerCase())
  assert.deepEqual(expected.slice(0, 8), ['#339933', '#4c9933', '#669933', '#996633', '#cc9966', '#5d5d5d', '#23496f', '#bec6d4'])
  const stops = cases.map((mods, i) => {
    const xml = mods.map(([name, val]) => val == null ? `<a:${name}/>` : `<a:${name} val="${val}"/>`).join('')
    return `<a:gs pos="${i * 12500}"><a:srgbClr val="336699">${xml}</a:srgbClr></a:gs>`
  }).join('')
  pkg.setPart(part, pkg.text(part).replace('<p:spTree>', `<p:bg><p:bgPr><a:gradFill><a:gsLst>${stops}</a:gsLst><a:lin ang="0"/></a:gradFill></p:bgPr></p:bg><p:spTree>`))
  const source = await readPptx(await (await pkg.save()).arrayBuffer())
  assert.deepEqual(source.pres.slides[0].gradient.stops.map(s => s.color), expected)
  const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  assert.ok(saved.pkg.text(part).includes(stops))
  const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
  assert.deepEqual(detached.pres.slides[0].gradient.stops.map(s => s.color), expected)
})

test('Lectern resolves shape fill and outline independently and retains unedited theme XML', async () => {
  const { newPresentation, newTextShape, readPptx, writePptx } = await import('@voffice/rpptx/engine')
  const pres = newPresentation()
  const shape = newTextShape(0, 0, 900000, 500000)
  shape.fill = { color: '#123456' }
  shape.line = { color: '#654321', width: 2, dash: 'dash' }
  pres.slides[0].shapes.push(shape)
  const { pkg, slideParts: [part] } = await readPptx(await (await writePptx(pres)).arrayBuffer())
  const fill = '<a:schemeClr val="accent1"><a:inv/></a:schemeClr>'
  const outline = '<a:schemeClr val="accent2"/>'
  pkg.setPart(part, pkg.text(part).replace('<a:srgbClr val="123456"/>', fill).replace('<a:srgbClr val="654321"/>', outline))
  const source = await readPptx(await (await pkg.save()).arrayBuffer())
  const first = source.pres.slides[0].shapes[0]
  assert.deepEqual([first.fill?.color, first.line?.color], ['#bb8d3b', '#ed7d31'])
  const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
  assert.match(detached.pkg.text(part), /srgbClr val="BB8D3B".*srgbClr val="ED7D31"/)
  first.line.width = 3
  const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  assert.ok(saved.pkg.text(part).includes(fill) && saved.pkg.text(part).includes(outline))
  first.fill.color = '#112233'
  const edited = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  assert.ok(!edited.pkg.text(part).includes(fill) && edited.pkg.text(part).includes(outline))
  const result = edited.pres.slides[0].shapes[0]
  assert.deepEqual([result.fill.color, result.line.width, result.line.dash], ['#112233', 3, 'dash'])
})

test('Lectern reads HSL and scRGB stops with ordered alpha operations', async () => {
  const { newPresentation, readPptx, writePptx } = await import('@voffice/rpptx/engine')
  const { pkg, slideParts: [part] } = await readPptx(await (await writePptx(newPresentation())).arrayBuffer())
  const stops = '<a:gs pos="0"><a:hslClr hue="7200000" sat="100000" lum="50000"><a:alpha val="80000"/><a:alphaMod val="50000"/><a:alphaOff val="-10000"/></a:hslClr></a:gs>' +
    '<a:gs pos="50000"><a:scrgbClr r="50000" g="0" b="100000"><a:alpha val="80%"/><a:alphaOff val="-10%"/><a:alphaMod val="50%"/></a:scrgbClr></a:gs>' +
    '<a:gs pos="100000"><a:hslClr hue="0" sat="100%" lum="50%"><a:comp/><a:alphaOff val="50000"/></a:hslClr></a:gs>'
  pkg.setPart(part, pkg.text(part).replace('<p:spTree>', `<p:bg><p:bgPr><a:gradFill><a:gsLst>${stops}</a:gsLst><a:lin ang="0"/></a:gradFill></p:bgPr></p:bg><p:spTree>`))
  const source = await readPptx(await (await pkg.save()).arrayBuffer())
  const gradient = source.pres.slides[0].gradient
  assert.deepEqual(gradient?.stops.map(s => [s.color, s.alpha]), [['#00ff00', 30000], ['#bc00ff', 35000], ['#00ffff', 100000]])
  const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  assert.ok(saved.pkg.text(part).includes(stops))
  const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
  assert.deepEqual(detached.pres.slides[0].gradient, gradient)
})

test('Lectern applies ordered luminance and saturation transforms before exporting colors', async () => {
  const { newPresentation, readPptx, writePptx } = await import('@voffice/rpptx/engine')
  const { pkg, slideParts: [part] } = await readPptx(await (await writePptx(newPresentation())).arrayBuffer())
  const stops = [
    '<a:schemeClr val="accent1"><a:satMod val="0"/><a:lumMod val="50000"/><a:lumOff val="20000"/></a:schemeClr>',
    '<a:schemeClr val="accent1"><a:satMod val="0"/><a:lumOff val="20000"/><a:lumMod val="50000"/></a:schemeClr>',
    '<a:srgbClr val="FF0000"><a:satMod val="50%"/></a:srgbClr>',
  ].map((color, i) => `<a:gs pos="${i * 50000}">${color}</a:gs>`).join('')
  pkg.setPart(part, pkg.text(part).replace('<p:spTree>', `<p:bg><p:bgPr><a:gradFill><a:gsLst>${stops}</a:gsLst><a:lin ang="0"/></a:gradFill></p:bgPr></p:bg><p:spTree>`))
  const source = await readPptx(await (await pkg.save()).arrayBuffer())
  const gradient = source.pres.slides[0].gradient
  assert.deepEqual(gradient.stops.map(s => s.color), ['#757575', '#5c5c5c', '#bf4040'])
  const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  assert.ok(saved.pkg.text(part).includes(stops))
  const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
  assert.deepEqual(detached.pres.slides[0].gradient, gradient)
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

test('Lectern renders path gradients with off-center focus and exports resolved colors', async () => {
  const { newPresentation, readPptx, writePptx, slideHtml } = await import('@voffice/rpptx/engine')
  for (const kind of ['circle', 'rect', 'shape']) {
    const { pkg, slideParts: [part] } = await readPptx(await (await writePptx(newPresentation())).arrayBuffer())
    const path = `<a:path path="${kind}"><a:fillToRect l="25%" r="75000" t="40000" b="60000"/></a:path>`
    const fill = `<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"><a:alpha val="50000"/></a:srgbClr></a:gs></a:gsLst>${path}</a:gradFill>`
    pkg.setPart(part, pkg.text(part).replace('<p:spTree>', `<p:bg><p:bgPr>${fill}</p:bgPr></p:bg><p:spTree>`))
    const source = await readPptx(await (await pkg.save()).arrayBuffer())
    const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
    assert.ok(saved.pkg.text(part).includes(path))
    const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
    assert.deepEqual(detached.pres.slides[0].gradient, saved.pres.slides[0].gradient)
    const html = slideHtml(detached.pres.slides[0], detached.pres, 800)
    assert.match(html, kind === 'circle' ? /radial-gradient\(circle farthest-corner at 25% 40%, #4472c4ff/ : /data:image\/svg\+xml,.*4472c4/)
  }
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
    const fill = `<a:blipFill xmlns:r="${NS.r}"><a:blip r:embed="${id}"/><a:srcRect l="20%"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`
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
      assert.equal(image.crop.l, 20000)
      assert.match(slideHtml(result.pres.slides[0], result.pres, 800), /left:-25%;top:0%;width:125%/)
      if (owner !== source.slideParts[0]) assert.equal(result.pres.slides[1].backgroundImage.part, image.part)
    }
    const first = source.pres.slides[0].backgroundImage
    first.brightness = 20
    first.contrast = -10
    first.grayscale = true
    first.crop.l = 10000
    first.crop.b = 15000
    const changed = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
    const corrected = changed.pres.slides[0].backgroundImage
    assert.deepEqual(corrected.crop, first.crop)
    assert.deepEqual([corrected.brightness, corrected.contrast, corrected.grayscale], [20, -10, true])
    assert.match(slideHtml(changed.pres.slides[0], changed.pres, 800), /grayscale\(1\) brightness\(120%\) contrast\(90%\)/)
    if (owner !== source.slideParts[0]) {
      assert.equal(changed.pres.slides[1].backgroundImage.crop.l, 20000)
      assert.equal(changed.pkg.text(owner), pkg.text(owner))
    }
    first.crop = undefined
    first.grayscale = false
    first.threshold = 0.375
    first.opacity = 0.45
    const reset = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
    assert.equal(reset.pres.slides[0].backgroundImage.crop, undefined)
    assert.equal(reset.pres.slides[0].backgroundImage.threshold, 0.375)
    assert.equal(reset.pres.slides[0].backgroundImage.opacity, 0.45)
    assert.match(reset.pkg.text(source.slideParts[0]), /<a:biLevel thresh="37500"/)
    assert.match(reset.pkg.text(source.slideParts[0]), /<a:alphaModFix amt="45000"/)
    assert.equal(reset.pkg.relsOf(source.slideParts[0]).filter(rel => rel.type.endsWith('/image')).length, 1)
    assert.deepEqual(Buffer.from(reset.pkg.bytes(first.part)), pixel)
  }
})

test('Lectern sizes tiles using explicit DPI before PNG pHYs and JPEG JFIF resolution', async () => {
  const { newPresentation, readPptx, writePptx } = await import('@voffice/rpptx/engine')
  const { NS } = await import('@voffice/react-shared')
  const { crc32 } = await import('node:zlib')
  const jpeg = Buffer.from('/9j/4AAQSkZJRgABAQEAwACQAAD/2wBDAAgGBgcGBQgHBwcJCQgKDBQNDAsLDBkSEw8UHRofHh0aHBwgJC4nICIsIxwcKDcpLDAxNDQ0Hyc5PTgyPC4zNDL/wAALCAADAAQBAREA/8QAFAABAAAAAAAAAAAAAAAAAAAACP/EABQQAQAAAAAAAAAAAAAAAAAAAAD/2gAIAQEAAD8AP7//2Q==', 'base64')
  const pixel = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=', 'base64')
  const phys = Buffer.alloc(21)
  phys.writeUInt32BE(9, 0)
  phys.write('pHYs', 4)
  phys.writeUInt32BE(10000, 8)
  phys.writeUInt32BE(5000, 12)
  phys[16] = 1
  phys.writeUInt32BE(crc32(phys.subarray(4, 17)), 17)
  const png = Buffer.concat([pixel.subarray(0, 33), phys, pixel.subarray(33)])
  const withExif = (little, unit, invalid = false) => {
    const tiff = Buffer.alloc(66)
    const u16 = (at, value) => little ? tiff.writeUInt16LE(value, at) : tiff.writeUInt16BE(value, at)
    const u32 = (at, value) => little ? tiff.writeUInt32LE(value, at) : tiff.writeUInt32BE(value, at)
    tiff.write(little ? 'II' : 'MM')
    u16(2, 42); u32(4, 8); u16(8, 3)
    for (const [offset, tag, value] of [[10, 0x11a, 50], [22, 0x11b, 58]]) {
      u16(offset, tag); u16(offset + 2, 5); u32(offset + 4, 1); u32(offset + 8, invalid ? 0xffffffff : value)
    }
    u16(34, 0x128); u16(36, 3); u32(38, 1); u16(42, unit)
    u32(50, 192); u32(54, 2); u32(58, 144); u32(62, 2)
    return Buffer.concat([jpeg.subarray(0, 2), Buffer.from('ffe1004a457869660000', 'hex'), tiff, jpeg.subarray(2)])
  }
  for (const [ext, bytes, dpi, width, height] of [
    ['png', png, 0, 96 / 254, 96 / 127], ['jpeg', jpeg, 0, 2, 2], ['jpeg', jpeg, 48, 8, 6],
    ['jpeg', withExif(true, 2), 0, 4, 4], ['jpeg', withExif(false, 3), 0, 4 / 2.54, 4 / 2.54],
    ['jpeg', withExif(true, 2, true), 0, 2, 2], ['jpeg', withExif(false, 2), 48, 8, 6],
  ]) {
    const { pkg, slideParts: [part] } = await readPptx(await (await writePptx(newPresentation())).arrayBuffer())
    pkg.addPart(`ppt/media/test.${ext}`, bytes, `image/${ext}`)
    const id = pkg.addRel(part, NS.rel + '/image', `../media/test.${ext}`)
    const fill = `<a:blipFill dpi="${dpi}"><a:blip r:embed="${id}"/><a:tile/></a:blipFill>`
    pkg.setPart(part, pkg.text(part).replace('<p:spTree>', `<p:bg><p:bgPr>${fill}</p:bgPr></p:bg><p:spTree>`))
    const source = await readPptx(await (await pkg.save()).arrayBuffer())
    const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
    for (const { pres } of [source, detached]) {
      const { w, h } = pres.slides[0].backgroundImage.tile
      assert.ok(Math.abs(w - width) < 1e-6 && Math.abs(h - height) < 1e-6)
    }
  }
})

test('Lectern tiles cropped background pixels and preserves the image on detached save', async () => {
  const { newPresentation, readPptx, writePptx, slideHtml } = await import('@voffice/rpptx/engine')
  const { NS } = await import('@voffice/react-shared')
  const { pkg, slideParts: [part] } = await readPptx(await (await writePptx(newPresentation())).arrayBuffer())
  const pixel = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=', 'base64')
  pkg.addPart('ppt/media/tile.png', pixel, 'image/png')
  const id = pkg.addRel(part, NS.rel + '/image', '../media/tile.png')
  const fill = `<a:blipFill><a:blip r:embed="${id}"/><a:srcRect l="50000"/><a:tile sx="400000" sy="200000" flip="x" algn="br"/></a:blipFill>`
  pkg.setPart(part, pkg.text(part).replace('<p:spTree>', `<p:bg><p:bgPr>${fill}</p:bgPr></p:bg><p:spTree>`))
  const source = await readPptx(await (await pkg.save()).arrayBuffer())
  const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
  for (const { pres, pkg } of [source, detached]) {
    const slide = pres.slides[0], html = slideHtml(slide, pres, 800)
    assert.match(html, /patternUnits="userSpaceOnUse" x="1278" y="718" width="4" height="2"/)
    assert.match(html, /scale\(-1 1\).*x="-100%".*width="200%"/)
    assert.deepEqual(Buffer.from(pkg.bytes(slide.backgroundImage.part)), pixel)
  }
})

test('Lectern preserves theme duotones, exports RGB endpoints and removes only the selected effect', async () => {
  const { newPresentation, writePptx, readPptx, slideHtml } = await import('@voffice/rpptx/engine')
  const pres = newPresentation()
  const url = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
  pres.slides[0].shapes.push({ id: 'duo', kind: 'pic', x: 0, y: 0, w: 100000, h: 100000, image: { part: 'ppt/media/test.png', rId: '', url } })
  const { pkg, slideParts: [part] } = await readPptx(await (await writePptx(pres)).arrayBuffer())
  const duo = '<a:duotone><a:schemeClr val="accent1"/><a:srgbClr val="FFFF00"/></a:duotone>'
  pkg.setPart(part, pkg.text(part).replace(/(<a:blip [^>]+)\/>/, `$1><a:alphaModFix amt="80000"/>${duo}<a:extLst/></a:blip>`))
  const source = await readPptx(await (await pkg.save()).arrayBuffer())
  const shape = source.pres.slides[0].shapes[0]
  assert.deepEqual(shape.duotone, ['#4472c4', '#ffff00'])
  assert.match(slideHtml(source.pres.slides[0], source.pres, 800), /feColorMatrix.*filter:url\(#duo/)
  shape.brightness = 10
  const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
  assert.ok(saved.pkg.text(part).includes(duo))
  const detached = await readPptx(await (await writePptx(source.pres)).arrayBuffer())
  assert.match(detached.pkg.text(part), /<a:duotone><a:srgbClr val="4472C4"/)
  saved.pres.slides[0].shapes[0].duotone = null
  const reset = await readPptx(await (await writePptx(saved.pres, saved)).arrayBuffer())
  assert.doesNotMatch(reset.pkg.text(part), /duotone/)
  assert.equal(reset.pres.slides[0].shapes[0].opacity, 0.8)
  assert.equal(reset.pres.slides[0].shapes[0].brightness, 10)
})

test('Lectern binds a shared picture per slide without mutating history or duplicating media on save', async () => {
  const { newPresentation, newSlide, writePptx, readPptx } = await import('@voffice/rpptx/engine')
  const pres = newPresentation()
  pres.slides.push(newSlide())
  const source = await readPptx(await (await writePptx(pres)).arrayBuffer())
  const image = Object.freeze({ part: 'ppt/media/image.png', rId: '', url: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=' })
  for (const slide of source.pres.slides) slide.shapes.push({ id: 'pic', kind: 'pic', x: 0, y: 0, w: 100000, h: 100000, image })
  let firstPart
  for (let i = 0; i < 2; i++) {
    const saved = await readPptx(await (await writePptx(source.pres, source)).arrayBuffer())
    for (const slide of saved.pres.slides) {
      const picture = slide.shapes.at(-1).image
      firstPart ??= picture.part
      assert.equal(picture.part, firstPart)
      assert.ok(saved.pkg.has(picture.part))
      assert.equal(saved.pkg.relsOf(slide.part).filter(rel => rel.type.endsWith('/image')).length, 1)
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
