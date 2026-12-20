import { NS, escText, parseXml, serializeXml, type Package } from '@voffice/shared'
import type { Slide } from './model'

const ns = `xmlns:a="${NS.a}" xmlns:r="${NS.rel}" xmlns:p="${NS.p}"`
const owner = 'ppt/presentation.xml'
const start = '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
const end = '</p:spTree></p:cSld>'
const ct = 'application/vnd.openxmlformats-officedocument.presentationml.'

function placeholder(id: number, type: string, body: string) {
  const y = type === 'body' ? 4572000 : 457200
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${type} ${id}"/><p:cNvSpPr/><p:nvPr><p:ph type="${type}" idx="${id-1}"/></p:nvPr></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="457200" y="${y}"/><a:ext cx="5943600" cy="3657600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>${body}</p:sp>`
}

function notesMaster(pkg: Package) {
  const existing = pkg.related(owner, NS.rel + '/notesMaster')[0]
  if (existing) return existing
  const part = 'ppt/notesMasters/notesMaster1.xml'
  const master = pkg.related(owner, NS.rel + '/slideMaster')[0]
  const theme = master && pkg.related(master, NS.rel + '/theme')[0]
  const map = master && pkg.has(master) && pkg.xml(master).children.find(el => el.localName === 'clrMap')
  if (!map || !theme) throw new Error('Missing slide master or theme for speaker notes')
  pkg.addPart(part, `<p:notesMaster ${ns}>${start}${placeholder(2,'sldImg','')}${placeholder(3,'body','<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>')}${end}${serializeXml(map)}</p:notesMaster>`, ct + 'notesMaster+xml')
  pkg.addRel(part, NS.rel + '/theme', '../' + theme.slice(4))
  const rid = pkg.addRel(owner, NS.rel + '/notesMaster', 'notesMasters/notesMaster1.xml')
  const root = pkg.xml(owner), masters = root.children.find(el => el.localName === 'sldMasterIdLst')!
  const list = parseXml(`<p:notesMasterIdLst ${ns}><p:notesMasterId r:id="${rid}"/></p:notesMasterIdLst>`)
  masters.replaceWith(masters.cloneNode(true), list)
  pkg.setPart(owner, serializeXml(root))
  return part
}

export function writeNotes(pkg: Package, part: string, slide: Slide) {
  const existing = pkg.related(part, NS.rel + '/notesSlide')[0]
  if (existing ? slide.notes === slide.sourceNotes : !slide.notes) return
  const paragraphs = (slide.notes || '').split(/\r\n?|\n/).map(line => `<a:p><a:r><a:t>${escText(line)}</a:t></a:r></a:p>`).join('')
  const body = `<p:txBody ${ns}><a:bodyPr/><a:lstStyle/>${paragraphs}</p:txBody>`
  if (existing && pkg.has(existing)) {
    const root = pkg.xml(existing)
    const shape = root.getElementsByTagNameNS(NS.p,'sp').find(s => s.getElementsByTagNameNS(NS.p,'ph')[0]?.getAttribute('type') === 'body')
    if (shape) {
      const tx = shape.children.find(el => el.localName === 'txBody')
      if (tx) tx.replaceWith(parseXml(body)); else shape.appendChild(parseXml(body))
    } else {
      const ids = new Set(root.getElementsByTagNameNS(NS.p,'cNvPr').map(el => Number(el.getAttribute('id'))))
      let id = 3
      while (ids.has(id)) id++
      root.getElementsByTagNameNS(NS.p,'spTree')[0].appendChild(parseXml(`<root ${ns}>${placeholder(id,'body',body)}</root>`).children[0])
    }
    pkg.setPart(existing, serializeXml(root))
    return
  }
  const master = notesMaster(pkg)
  let i = 1
  while (pkg.has(`ppt/notesSlides/notesSlide${i}.xml`)) i++
  const note = `ppt/notesSlides/notesSlide${i}.xml`
  pkg.addPart(note, `<p:notes ${ns}>${start}${placeholder(2,'sldImg','')}${placeholder(3,'body',body)}${end}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`, ct + 'notesSlide+xml')
  pkg.addRel(part, NS.rel + '/notesSlide', '../' + note.slice(4))
  pkg.addRel(note, NS.rel + '/notesMaster', '../' + master.slice(4))
  pkg.addRel(note, NS.rel + '/slide', '../' + part.slice(4))
}
