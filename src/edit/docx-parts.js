// Headers, footers, pictures and page numbers in a Word file.
import {
  kids, kid, attrOf, make, parseXml, readPart, addRel, setContentType, resolveTarget, relsPath, freeName,
} from './xml.js';

export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const EMU = 9525;
const on = (el) => !!el && !/^(0|false|off)$/.test(attrOf(el, 'val') || '');

const sections = (doc) => Array.from(doc.getElementsByTagNameNS('*', 'sectPr')).filter((s) => s.parentNode.localName !== 'sectPrChange');

// The headers and footers Word shows, in order: [{ kind, type, path, label }].
export async function headerParts(zip, docPath, doc, settings) {
  const rels = await readPart(zip, relsPath(docPath));
  const target = new Map(kids(rels?.documentElement, 'Relationship').map((r) => [r.getAttribute('Id'), resolveTarget(docPath, r.getAttribute('Target'))]));
  const list = sections(doc);
  const even = on(kid(settings?.documentElement, 'evenAndOddHeaders'));
  const out = [];
  for (const kind of ['header', 'footer']) {
    const found = [];
    list.forEach((s, i) => {
      for (const ref of kids(s, `${kind}Reference`)) {
        const type = attrOf(ref, 'type') || 'default';
        const path = target.get(attrOf(ref, 'id'));
        if (!path || !zip.file(path) || found.some((f) => f.path === path)) continue;
        if ((type === 'first' && !on(kid(s, 'titlePg'))) || (type === 'even' && !even)) continue; // Word doesn't use it
        found.push({ kind, type, path, section: i + 1 });
      }
    });
    const many = new Set(found.map((f) => f.section)).size > 1;
    const name = kind === 'header' ? 'Header' : 'Footer';
    for (const f of found) f.label = `${name}${{ first: ' on the first page', even: ' on even pages' }[f.type] || ''}${many ? ` · section ${f.section}` : ''}`;
    if (!found.some((f) => f.type === 'default')) found.push({ kind, type: 'default', label: name, isNew: true });
    out.push(...found);
  }
  return out;
}

export function blankHeader(kind, styled) {
  const tag = kind === 'header' ? 'hdr' : 'ftr';
  return `<w:${tag} xmlns:w="${W}" xmlns:r="${R}"><w:p>${styled ? `<w:pPr><w:pStyle w:val="${kind === 'header' ? 'Header' : 'Footer'}"/></w:pPr>` : ''}</w:p></w:${tag}>`;
}

// Links a new header or footer to the document. Later sections without one of their own
// take it from the first. Returns the new part's path.
export async function addHeaderPart(zip, docPath, doc, kind) {
  const dir = docPath.slice(0, docPath.lastIndexOf('/') + 1);
  const path = freeName(zip, `${dir}${kind}1.xml`);
  zip.file(path, ''); // takes the name; the content follows
  const id = await addRel(zip, docPath, kind, path.slice(dir.length));
  await setContentType(zip, path, `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`);
  const body = kid(doc.documentElement, 'body');
  let sect = sections(doc)[0];
  if (!sect) { sect = make(body, 'sectPr'); body.append(sect); }
  const ref = make(sect, `${kind}Reference`);
  ref.setAttributeNS(sect.namespaceURI, `${sect.prefix}:type`, 'default');
  ref.setAttributeNS(R, 'r:id', id);
  sect.insertBefore(ref, sect.firstChild);
  return path;
}

// Simple fields (one element holding "PAGE") are turned into the longer form with the same
// meaning, which the page can show.
export function openFields(doc) {
  for (const f of Array.from(doc.getElementsByTagNameNS('*', 'fldSimple'))) {
    const mark = (type) => { const r = make(f, 'r'); const c = make(f, 'fldChar'); c.setAttributeNS(f.namespaceURI, `${f.prefix}:fldCharType`, type); r.append(c); return r; };
    const code = make(f, 'r');
    const instr = make(f, 'instrText');
    instr.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    instr.textContent = attrOf(f, 'instr');
    code.append(instr);
    f.before(mark('begin'), code, mark('separate'));
    for (const c of kids(f)) if (c.localName !== 'fldData') f.before(c);
    f.replaceWith(mark('end'));
  }
}

// ---------- New things in a line of text ----------
export function pageNumberRuns(like, rPr) {
  const run = (inner) => `<w:r>${inner}</w:r>`;
  const frag = parseXml(`<w:p xmlns:w="${W}">${run('<w:fldChar w:fldCharType="begin"/>')}${run('<w:instrText xml:space="preserve"> PAGE </w:instrText>')}${run('<w:fldChar w:fldCharType="separate"/>')}${run('<w:t>1</w:t>')}${run('<w:fldChar w:fldCharType="end"/>')}</w:p>`);
  return kids(frag.documentElement).map((r) => {
    const node = like.ownerDocument.importNode(r, true);
    if (rPr) node.insertBefore(rPr.cloneNode(true), node.firstChild);
    return node;
  });
}

// size: { w, h } in pixels.
export function pictureRun(like, { rId, id, name }, size) {
  const cx = Math.round(size.w * EMU);
  const cy = Math.round(size.h * EMU);
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const P = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  const doc = parseXml(`<w:r xmlns:w="${W}"><w:rPr><w:noProof/></w:rPr><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="Picture ${id}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${A}" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="${A}"><a:graphicData uri="${P}"><pic:pic xmlns:pic="${P}"><pic:nvPicPr><pic:cNvPr id="${id}" name=""/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip xmlns:r="${R}" r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`);
  doc.getElementsByTagNameNS(P, 'cNvPr')[0].setAttribute('name', name);
  return like.ownerDocument.importNode(doc.documentElement, true);
}

// The two sizes a picture already in the file carries, when it is simple enough to resize.
function sizeNodes(run) {
  const one = (name) => { const l = run.getElementsByTagNameNS('*', name); return l.length === 1 ? l[0] : null; };
  const pic = one('pic');
  const extent = one('extent');
  const xfrm = kid(kid(pic, 'spPr'), 'xfrm');
  return pic && extent && kid(xfrm, 'ext') && !+(xfrm.getAttribute('rot') || 0) && !one('wgp') ? [extent, kid(xfrm, 'ext')] : null;
}
export const canResize = (run) => !!sizeNodes(run);
export function resizePicture(run, w, h) {
  for (const el of sizeNodes(run) || []) {
    el.setAttribute('cx', String(Math.round(w * EMU)));
    el.setAttribute('cy', String(Math.round(h * EMU)));
  }
}

export const highestDrawingId = (doc) => Math.max(0, ...Array.from(doc.getElementsByTagNameNS('*', 'docPr')).map((n) => +n.getAttribute('id') || 0));
