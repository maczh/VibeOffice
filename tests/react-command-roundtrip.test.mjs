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
