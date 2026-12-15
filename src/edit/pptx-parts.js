// Speaker notes and added pictures in a PowerPoint file.
import {
  kids, kid, attrOf, make, parseXml, serializeXml, readPart, addRel, setContentType, resolveTarget, relsPath, freeName, relative, cleanText,
} from './xml.js';
import { A, nextId, copyPart, copyTypes, PRES } from './pptx-sync.js';

export const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}"`;
const OFFICE = 'application/vnd.openxmlformats-officedocument.';

async function linked(zip, path, type) {
  const rels = await readPart(zip, relsPath(path));
  const r = kids(rels?.documentElement, 'Relationship').find((x) => x.getAttribute('Type').endsWith(`/${type}`) && x.getAttribute('TargetMode') !== 'External');
  const to = r && resolveTarget(path, r.getAttribute('Target'));
  return to && zip.file(to) ? to : null;
}

// ---------- Speaker notes ----------
const tree = (doc) => kid(kid(doc.documentElement, 'cSld'), 'spTree');
const phOf = (sp) => kid(kid(kid(sp, 'nvSpPr'), 'nvPr'), 'ph');
const notesBox = (doc) => kids(tree(doc), 'sp').find((sp) => phOf(sp)?.getAttribute('type') === 'body');
const paraText = (p) => Array.from(p.getElementsByTagNameNS('*', '*')).map((n) => (n.localName === 't' ? n.textContent : n.localName === 'br' ? '\n' : '')).join('');

export async function readNotes(zip, slidePath) {
  const path = await linked(zip, slidePath, 'notesSlide');
  const box = path && notesBox(await readPart(zip, path));
  return box ? kids(kid(box, 'txBody'), 'p').map(paraText).join('\n') : '';
}

// Writes the notes, making the notes page when the slide has none. Paragraphs whose text is
// unchanged are left alone; changed ones keep the look of the paragraph they replace.
export async function writeNotes(zip, slidePath, text) {
  const lines = cleanText(text).replace(/\r\n?/g, '\n').split('\n');
  const path = await linked(zip, slidePath, 'notesSlide') || await newNotesPage(zip, slidePath);
  const doc = await readPart(zip, path);
  let box = notesBox(doc);
  if (!box) {
    const at = tree(doc);
    const made = parseXml(bodyBox(nextId(doc.documentElement))).documentElement;
    box = doc.importNode(made, true);
    at.insertBefore(box, kid(at, 'extLst'));
  }
  const body = kid(box, 'txBody');
  const old = kids(body, 'p');
  const texts = old.map((p) => paraText(p).split('\n'));
  const same = (p, at) => at >= 0 && at + p.length <= lines.length && p.every((l, i) => l === lines[at + i]);
  let top = 0;
  let first = 0;
  while (first < old.length && same(texts[first], top)) { top += texts[first].length; first++; }
  let end = lines.length;
  let last = old.length;
  while (last > first && end - texts[last - 1].length >= top && same(texts[last - 1], end - texts[last - 1].length)) { end -= texts[last - 1].length; last--; }
  const stay = old[last] || null;
  const made = lines.slice(top, end).map((line, i) => linePara(body, old[Math.min(first + i, last - 1)] || old[first - 1] || old[last], line));
  for (const p of old.slice(first, last)) p.remove();
  for (const p of made) body.insertBefore(p, stay);
  if (!kid(body, 'p')) body.append(linePara(body, null, ''));
  zip.file(path, serializeXml(doc));
}

function linePara(body, like, line) {
  const el = (name) => body.ownerDocument.createElementNS(A, like?.prefix || !like ? `${like?.prefix || 'a'}:${name}` : name);
  const p = el('p');
  const pPr = kid(like, 'pPr');
  if (pPr) p.append(pPr.cloneNode(true));
  const rPr = like && kids(like).map((r) => kid(r, 'rPr')).find(Boolean);
  const look = rPr?.cloneNode(true);
  kids(look).filter((c) => /^hlink/.test(c.localName)).forEach((c) => c.remove());
  if (!line) return p;
  const r = el('r');
  if (look) r.append(look);
  const t = el('t');
  t.textContent = line;
  r.append(t);
  p.append(r);
  return p;
}

const group = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
const bodyBox = (id) => `<p:sp ${NS}><p:nvSpPr><p:cNvPr id="${id}" name="Notes Placeholder ${id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>`;

async function newNotesPage(zip, slidePath) {
  const master = await linked(zip, PRES, 'notesMaster') || await newNotesMaster(zip);
  const path = freeName(zip, 'ppt/notesSlides/notesSlide1.xml');
  zip.file(path, serializeXml(parseXml(`<p:notes ${NS}><p:cSld><p:spTree>${group}<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>${bodyBox(3)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`)));
  await setContentType(zip, path, `${OFFICE}presentationml.notesSlide+xml`);
  await addRel(zip, path, 'notesMaster', relative(path, master));
  await addRel(zip, path, 'slide', relative(path, slidePath));
  await addRel(zip, slidePath, 'notesSlide', relative(slidePath, path));
  return path;
}

// Every deck with notes needs one page that says how notes look, with its own theme.
async function newNotesMaster(zip) {
  const slideMaster = await linked(zip, PRES, 'slideMaster');
  const theme = slideMaster && await linked(zip, slideMaster, 'theme');
  if (!theme) throw new Error('This presentation has no theme, so Pitview can\'t add notes to it.');
  const types = [];
  const ownTheme = await copyPart(zip, theme, types);
  await copyTypes(zip, types);
  const pres = await readPart(zip, PRES);
  const size = kid(pres.documentElement, 'notesSz');
  const w = +(size?.getAttribute('cx') || 6858000);
  const h = +(size?.getAttribute('cy') || 9144000);
  const box = (x, y, cx, cy) => `<a:xfrm><a:off x="${Math.round(w * x)}" y="${Math.round(h * y)}"/><a:ext cx="${Math.round(w * cx)}" cy="${Math.round(h * cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;
  const slideSize = kid(pres.documentElement, 'sldSz');
  const ratio = (+(slideSize?.getAttribute('cy') || 9) / +(slideSize?.getAttribute('cx') || 16)) * (w / h);
  const wide = Math.min(0.8, 0.34 / ratio);
  const levels = [1, 2, 3, 4, 5].map((n) => `<a:lvl${n}pPr marL="${(n - 1) * 457200}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl${n}pPr>`).join('');
  const path = freeName(zip, 'ppt/notesMasters/notesMaster1.xml');
  zip.file(path, serializeXml(parseXml(`<p:notesMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${group}<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr>${box((1 - wide) / 2, 0.125, wide, wide * ratio)}<a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="1"/></p:nvPr></p:nvSpPr><p:spPr>${box(0.1, 0.48, 0.8, 0.4)}</p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle/><a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US"/><a:t>Click to edit Master text styles</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:notesStyle>${levels}</p:notesStyle></p:notesMaster>`)));
  await setContentType(zip, path, `${OFFICE}presentationml.notesMaster+xml`);
  await addRel(zip, path, 'theme', relative(path, ownTheme));
  const rId = await addRel(zip, PRES, 'notesMaster', relative(PRES, path));
  const root = pres.documentElement;
  const list = make(root, 'notesMasterIdLst');
  const item = make(root, 'notesMasterId');
  item.setAttributeNS(R, 'r:id', rId);
  list.append(item);
  const after = kid(root, 'sldMasterIdLst');
  root.insertBefore(list, after ? after.nextSibling : root.firstChild);
  zip.file(PRES, serializeXml(pres));
  return path;
}

// ---------- Pictures ----------
// box is in the file's own units.
export function newPicture(root, rId, name, { x, y, w, h }) {
  const at = tree({ documentElement: root });
  const id = nextId(root);
  const made = parseXml(`<p:pic ${NS}><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${Math.round(x)}" y="${Math.round(y)}"/><a:ext cx="${Math.round(w)}" cy="${Math.round(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`).documentElement;
  made.getElementsByTagNameNS(P, 'cNvPr')[0].setAttribute('descr', name);
  const pic = root.ownerDocument.importNode(made, true);
  at.insertBefore(pic, kid(at, 'extLst'));
  return pic;
}

// Takes out pictures that were added and then undone or deleted again. `added`: their paths.
export async function dropUnused(zip, added) {
  if (!added.size) return;
  const used = new Set();
  for (const name of Object.keys(zip.files).filter((n) => /^ppt\/slides\/_rels\/[^/]+\.rels$/.test(n))) {
    const part = name.replace('_rels/', '').replace(/\.rels$/, '');
    const doc = await readPart(zip, name);
    let ids = null;
    let cut = false;
    for (const r of kids(doc.documentElement, 'Relationship')) {
      const to = r.getAttribute('TargetMode') === 'External' ? null : resolveTarget(part, r.getAttribute('Target'));
      if (!added.has(to)) continue;
      ids ||= new Set(Array.from((await readPart(zip, part)).getElementsByTagNameNS('*', 'blip')).map((b) => attrOf(b, 'embed')));
      if (ids.has(r.getAttribute('Id'))) used.add(to); else { r.remove(); cut = true; }
    }
    if (cut) zip.file(name, serializeXml(doc));
  }
  for (const a of added) if (!used.has(a)) zip.remove(a);
}
