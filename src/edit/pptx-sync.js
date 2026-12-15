// Writes text edited on a slide back into that slide's XML, and the changes to a deck's
// list of slides. Only the paragraphs that were edited are touched.
import {
  kids, kid, attrOf, make, putOrdered, cleanText, parseXml, serializeXml, readPart, resolveTarget, relsPath,
} from './xml.js';
import { readPieces, fmtAt } from './richtext.js';

export const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const FILLS = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];
const RPR = ['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'];
const PPR = ['lnSpc', 'spcBef', 'spcAft', 'buClrTx', 'buClr', 'buSzTx', 'buSzPct', 'buSzPts', 'buFontTx', 'buFont', 'buNone', 'buAutoNum', 'buChar', 'buBlip', 'tabLst', 'defRPr', 'extLst'];
const SPPR = ['xfrm', 'custGeom', 'prstGeom', ...FILLS, 'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'];

// A DrawingML element, using the prefix the slide already has for that namespace.
export function drawing(near, name, attrs = {}) {
  const prefix = near.lookupPrefix(A) || 'a';
  const el = near.ownerDocument.createElementNS(A, `${prefix}:${name}`);
  for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
  return el;
}

function solid(near, hex) {
  const f = drawing(near, 'solidFill');
  f.append(drawing(near, 'srgbClr', { val: hex }));
  return f;
}

function formatRun(rPr, d, scale) {
  for (const [k, a] of [['b', 'b'], ['i', 'i']]) if (d[k] !== undefined) rPr.setAttribute(a, d[k] ? '1' : '0');
  if (d.u !== undefined) rPr.setAttribute('u', d.u ? 'sng' : 'none');
  if (d.s !== undefined) rPr.setAttribute('strike', d.s ? 'sngStrike' : 'noStrike');
  if (d.size) rPr.setAttribute('sz', String(Math.max(100, Math.round((d.size / scale) * 10) * 10)));
  if (d.color) {
    for (const f of FILLS) for (const x of kids(rPr, f)) x.remove();
    putOrdered(rPr, solid(rPr, d.color), RPR);
  }
  if (d.font) for (const n of ['latin', 'cs']) putOrdered(rPr, drawing(rPr, n, { typeface: d.font }), RPR);
}

// Paragraphs holding anything other than plain runs (equations, for example) stay locked.
export const editablePara = (p) => kids(p).every((c) => ['pPr', 'r', 'br', 'fld', 'endParaRPr'].includes(c.localName));

export function readBases(host) {
  const bases = new Map();
  host.querySelectorAll('[data-r]').forEach((el) => bases.set(+el.dataset.r, fmtAt(el, el.closest('[data-p]'))));
  return bases;
}

// host: the text on the page; nodes: the XML nodes that data-p and data-r point at.
export function snapshotText(host, nodes) {
  const bases = readBases(host);
  const isBreak = (r) => nodes[r]?.localName === 'br';
  const sigs = new Map();
  for (const p of host.children) if (p.dataset.p !== undefined) sigs.set(+p.dataset.p, JSON.stringify(readPieces(p, bases, isBreak)));
  return { bases, sigs, isBreak };
}

export function syncText(host, txBody, nodes, snap) {
  const scale = +(host.dataset.scale || 1);
  const used = new Set();
  const placed = new Set();
  const blocks = [];
  for (const n of Array.from(host.childNodes)) {
    if (n.nodeType === 1 && n.dataset.skip !== undefined) continue;
    if (n.nodeType === 1 && /^(p|div)$/.test(n.localName)) { blocks.push(n); continue; }
    if (!n.textContent.trim()) continue;
    const p = host.ownerDocument.createElement('p');
    p.append(n.cloneNode(true));
    blocks.push(p);
  }
  const jobs = blocks.map((el) => {
    const id = el.dataset.p === undefined ? null : +el.dataset.p;
    const own = id === null ? null : nodes[id];
    const pieces = readPieces(el, snap.bases, snap.isBreak);
    const fresh = !own || used.has(id);
    if (!fresh) used.add(id);
    return { own, fresh, pieces, same: !fresh && (!editablePara(own) || snap.sigs.get(id) === JSON.stringify(pieces)) };
  });
  const before = kids(txBody, 'p');
  for (const j of jobs) if (j.same) for (const c of kids(j.own)) placed.add(c);

  const out = [];
  let last = null;
  for (const j of jobs) {
    if (j.same) { out.push(j.own); last = j.own; continue; }
    const model = j.own || last || before[0];
    let p = j.own;
    if (j.fresh) {
      p = make(txBody.firstElementChild || drawing(txBody, 'p'), 'p');
      for (const n of ['pPr', 'endParaRPr']) { const x = kid(model, n); if (x) p.append(x.cloneNode(true)); }
    }
    const end = kid(p, 'endParaRPr');
    const seq = [];
    for (const piece of j.pieces) {
      const src = piece.r === null || piece.r === undefined ? null : nodes[piece.r];
      let node;
      if (piece.kind === 'atom') node = src && placed.has(src) ? src.cloneNode(true) : src;
      else if (piece.kind === 'br') {
        node = drawing(txBody, 'br');
        const rPr = kid(src, 'rPr');
        if (rPr) node.append(rPr.cloneNode(true));
      } else {
        node = src && src.localName === 'r' && !placed.has(src) ? src : null;
        const rPr0 = src ? src.pvRPr || kid(src, 'rPr') : end;
        if (node) src.pvRPr = kid(src, 'rPr')?.cloneNode(true);
        else {
          node = drawing(txBody, 'r');
          if (rPr0) {
            const rPr = drawing(txBody, 'rPr');
            for (const a of Array.from(rPr0.attributes)) rPr.setAttributeNS(a.namespaceURI, a.name, a.value);
            for (const c of kids(rPr0)) rPr.append(c.cloneNode(true));
            node.append(rPr);
          }
          node.append(drawing(txBody, 't'));
        }
        let t = kid(node, 't');
        if (!t) { t = drawing(txBody, 't'); node.append(t); }
        if (t.textContent !== piece.text) t.textContent = cleanText(piece.text);
        if (Object.keys(piece.d).length) {
          let rPr = kid(node, 'rPr');
          if (!rPr) { rPr = drawing(txBody, 'rPr'); node.insertBefore(rPr, node.firstChild); }
          formatRun(rPr, piece.d, scale);
        }
      }
      if (!node) continue;
      placed.add(node);
      seq.push(node);
    }
    j.p = p;
    j.seq = seq;
    out.push(p);
    last = p;
  }
  for (const j of jobs) {
    if (j.same) continue;
    for (const c of kids(j.p)) if (['r', 'br', 'fld'].includes(c.localName) && !j.seq.includes(c)) c.remove();
    const end = kid(j.p, 'endParaRPr');
    for (const n of j.seq) j.p.insertBefore(n, end);
  }
  for (const p of before) if (!out.includes(p)) p.remove();
  if (!out.length) out.push(drawing(txBody, 'p'));
  for (const p of out) txBody.append(p);
  const ext = kid(txBody, 'extLst');
  if (ext) txBody.append(ext);
}

// ---------- Whole paragraphs ----------
export function setPara(p, change) {
  let pPr = kid(p, 'pPr');
  if (!pPr) { pPr = drawing(p, 'pPr'); p.insertBefore(pPr, p.firstChild); }
  if (change.align) pPr.setAttribute('algn', { left: 'l', center: 'ctr', right: 'r', justify: 'just' }[change.align]);
  if (change.level !== undefined) pPr.setAttribute('lvl', String(Math.max(0, Math.min(8, change.level))));
  if (change.list !== undefined) {
    for (const n of ['buNone', 'buAutoNum', 'buChar', 'buBlip', 'buFont', 'buFontTx']) for (const x of kids(pPr, n)) x.remove();
    if (change.list === 'none') {
      putOrdered(pPr, drawing(p, 'buNone'), PPR);
      pPr.setAttribute('marL', '0');
      pPr.setAttribute('indent', '0');
    } else {
      const lvl = +(pPr.getAttribute('lvl') || 0);
      pPr.setAttribute('marL', String(342900 * (lvl + 1)));
      pPr.setAttribute('indent', '-342900');
      putOrdered(pPr, drawing(p, 'buFont', { typeface: change.list === 'bullet' ? 'Arial' : '+mj-lt' }), PPR);
      putOrdered(pPr, change.list === 'bullet' ? drawing(p, 'buChar', { char: '•' }) : drawing(p, 'buAutoNum', { type: 'arabicPeriod' }), PPR);
    }
  }
}

export function setFill(node, hex) {
  const spPr = kid(node, 'spPr');
  if (!spPr) return false;
  for (const f of FILLS) for (const x of kids(spPr, f)) x.remove();
  putOrdered(spPr, hex ? solid(node, hex) : drawing(node, 'noFill'), SPPR);
  return true;
}

// box in EMU. Keeps rotation and flips.
export function setBox(node, { x, y, w, h }) {
  const frame = node.localName === 'graphicFrame';
  const holder = frame ? node : kid(node, 'spPr') || kid(node, 'grpSpPr');
  if (!holder) return false;
  let xfrm = kid(holder, 'xfrm');
  if (!xfrm) { xfrm = drawing(node, 'xfrm'); holder.insertBefore(xfrm, holder.firstChild); }
  const put = (name, attrs) => {
    let el = kid(xfrm, name);
    if (!el) { el = drawing(node, name); xfrm.insertBefore(el, name === 'off' ? xfrm.firstChild : kid(xfrm, 'off')?.nextSibling || null); }
    for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, String(Math.round(v)));
  };
  put('off', { x, y });
  put('ext', { cx: Math.max(0, w), cy: Math.max(0, h) });
  return true;
}

export function nextId(root) {
  return Math.max(1, ...Array.from(root.getElementsByTagNameNS('*', 'cNvPr')).map((n) => +n.getAttribute('id') || 0)) + 1;
}

export function newTextBox(root, box, text = '') {
  const spTree = kid(kid(root, 'cSld'), 'spTree');
  const id = nextId(root);
  const doc = parseXml(`<p:sp xmlns:p="${root.namespaceURI}" xmlns:a="${A}"><p:nvSpPr><p:cNvPr id="${id}" name="TextBox ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(box.x)}" y="${Math.round(box.y)}"/><a:ext cx="${Math.round(box.w)}" cy="${Math.round(box.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p>${text ? '<a:r><a:rPr lang="en-US"/><a:t/></a:r>' : ''}</a:p></p:txBody></p:sp>`);
  const sp = root.ownerDocument.importNode(doc.documentElement, true);
  if (text) sp.getElementsByTagNameNS(A, 't')[0].textContent = text;
  spTree.insertBefore(sp, kid(spTree, 'extLst'));
  return sp;
}

// Removes an object. Returns true if the slide's animations had to go with it.
export function removeShape(root, node) {
  const ids = new Set(Array.from(node.getElementsByTagNameNS('*', 'cNvPr')).map((n) => n.getAttribute('id')));
  node.remove();
  for (const tag of ['stCxn', 'endCxn']) for (const c of Array.from(root.getElementsByTagNameNS('*', tag))) if (ids.has(c.getAttribute('id'))) c.remove();
  const timing = kid(root, 'timing');
  if (timing && Array.from(timing.getElementsByTagNameNS('*', '*')).some((n) => ids.has(n.getAttribute('spid')))) { timing.remove(); return true; }
  return false;
}

// ---------- The list of slides ----------
const PRES = 'ppt/presentation.xml';
const freeName = (zip, path) => {
  const m = /^(.*?)(\d*)(\.[^./]+)$/.exec(path);
  let n = 1;
  while (zip.file(`${m[1]}${n}${m[3]}`)) n++;
  return `${m[1]}${n}${m[3]}`;
};

async function contentTypes(zip, fn) {
  const doc = await readPart(zip, '[Content_Types].xml');
  fn(doc.documentElement);
  zip.file('[Content_Types].xml', serializeXml(doc));
}
const typeOf = (root, path) => kids(root, 'Override').find((o) => o.getAttribute('PartName') === `/${path}`);

const relative = (from, to) => {
  const a = from.split('/').slice(0, -1);
  const b = to.split('/');
  while (a.length && b.length > 1 && a[0] === b[0]) { a.shift(); b.shift(); }
  return `${'../'.repeat(a.length)}${b.join('/')}`;
};

// Copies a part and the parts only it uses (charts and their data). Pictures, media,
// layouts and links are shared; notes and comments are left behind.
const SHARED = /\/(image|media|video|audio|slideLayout|slideMaster|theme|themeOverride|hyperlink|slide|font|tags)$/;
const LEFT = /\/(notesSlide|comments|commentAuthors)$/;
async function copyPart(zip, path, types, seen = new Map()) {
  if (seen.has(path)) return seen.get(path);
  const to = freeName(zip, path);
  seen.set(path, to);
  zip.file(to, await zip.file(path).async('uint8array'));
  types.push([path, to]);
  const rels = await readPart(zip, relsPath(path));
  if (rels) {
    for (const r of kids(rels.documentElement, 'Relationship')) {
      const type = r.getAttribute('Type');
      if (r.getAttribute('TargetMode') === 'External') continue;
      if (LEFT.test(type)) { r.remove(); continue; }
      const target = resolveTarget(path, r.getAttribute('Target'));
      r.setAttribute('Target', relative(to, SHARED.test(type) || !zip.file(target) ? target : await copyPart(zip, target, types, seen)));
    }
    zip.file(relsPath(to), serializeXml(rels));
  }
  return to;
}

async function listSlide(zip, path, afterPath) {
  const pres = await readPart(zip, PRES);
  const rels = await readPart(zip, relsPath(PRES));
  const used = new Set(kids(rels.documentElement).map((r) => r.getAttribute('Id')));
  let n = used.size + 1;
  while (used.has(`rId${n}`)) n++;
  rels.documentElement.append(make(rels.documentElement, 'Relationship', { Id: `rId${n}`, Type: `${R}/slide`, Target: relative(PRES, path) }));
  const lst = kid(pres.documentElement, 'sldIdLst');
  const items = kids(lst, 'sldId');
  const id = Math.max(255, ...items.map((s) => +s.getAttribute('id'))) + 1;
  const item = make(lst, 'sldId', { id });
  item.setAttributeNS(R, 'r:id', `rId${n}`);
  const after = items.find((s) => slideTarget(rels, s) === afterPath);
  lst.insertBefore(item, after ? after.nextSibling : null);
  // Decks split into sections list every slide there too.
  for (const s of sectionIds(pres)) {
    if (after && s.getAttribute('id') === after.getAttribute('id')) { const c = s.cloneNode(false); c.setAttribute('id', id); s.parentNode.insertBefore(c, s.nextSibling); }
  }
  zip.file(PRES, serializeXml(pres));
  zip.file(relsPath(PRES), serializeXml(rels));
}
const relId = (s) => { for (const a of Array.from(s.attributes)) if (a.localName === 'id' && a.namespaceURI === R) return a.value; return null; };
const slideTarget = (rels, s) => { const r = kids(rels.documentElement).find((x) => x.getAttribute('Id') === relId(s)); return r && resolveTarget(PRES, r.getAttribute('Target')); };
const sectionIds = (pres) => Array.from(pres.getElementsByTagNameNS('*', 'sectionLst')).flatMap((l) => Array.from(l.getElementsByTagNameNS('*', 'sldId')));

// Each returns the new slide's path. Slide XML must be up to date in the zip first.
export async function duplicateSlide(zip, path) {
  const types = [];
  const to = await copyPart(zip, path, types);
  await contentTypes(zip, (root) => {
    for (const [from, next] of types) {
      const t = typeOf(root, from);
      if (t && !typeOf(root, next)) root.append(make(root, 'Override', { PartName: `/${next}`, ContentType: t.getAttribute('ContentType') }));
    }
  });
  await listSlide(zip, to, path);
  return to;
}

// A blank slide with the same layout as `path`, holding that layout's empty text boxes.
export async function addSlide(zip, path, layout) {
  const to = freeName(zip, path);
  const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
  const shapes = layout.phs.filter((ph) => !['dt', 'ftr', 'sldNum', 'hdr'].includes(ph.type)).map((ph, i) => {
    const name = attrOf(ph.node.getElementsByTagNameNS('*', 'cNvPr')[0], 'name') || `Placeholder ${i + 1}`;
    const quoted = name.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
    const tag = ph.node.getElementsByTagNameNS('*', 'ph')[0];
    const attrs = ['type', 'orient', 'sz', 'idx'].map((a) => (tag.hasAttribute(a) ? ` ${a}="${tag.getAttribute(a)}"` : '')).join('');
    return `<p:sp><p:nvSpPr><p:cNvPr id="${i + 2}" name="${quoted}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph${attrs}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>`;
  }).join('');
  zip.file(to, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  zip.file(relsPath(to), `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/slideLayout" Target="${relative(to, layout.path)}"/></Relationships>`);
  await contentTypes(zip, (root) => root.append(make(root, 'Override', { PartName: `/${to}`, ContentType: 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml' })));
  await listSlide(zip, to, path);
  return to;
}

// Returns the paths of other slides whose links to this one were taken out.
export async function deleteSlide(zip, path) {
  const pres = await readPart(zip, PRES);
  const rels = await readPart(zip, relsPath(PRES));
  const item = kids(kid(pres.documentElement, 'sldIdLst'), 'sldId').find((s) => slideTarget(rels, s) === path);
  const rid = relId(item);
  for (const s of sectionIds(pres)) if (s.getAttribute('id') === item.getAttribute('id')) s.remove();
  for (const s of Array.from(pres.getElementsByTagNameNS('*', 'sld'))) if (relId(s) === rid) s.remove();
  item.remove();
  for (const r of kids(rels.documentElement)) if (r.getAttribute('Id') === rid) r.remove();
  zip.file(PRES, serializeXml(pres));
  zip.file(relsPath(PRES), serializeXml(rels));
  const gone = [path];
  for (const r of kids((await readPart(zip, relsPath(path)))?.documentElement)) {
    if (/\/notesSlide$/.test(r.getAttribute('Type'))) gone.push(resolveTarget(path, r.getAttribute('Target')));
  }
  const changed = [];
  for (const name of Object.keys(zip.files).filter((n) => /^ppt\/slides\/_rels\/[^/]+\.rels$/.test(n) && n !== relsPath(path))) {
    const doc = await readPart(zip, name);
    const part = name.replace('_rels/', '').replace(/\.rels$/, '');
    const dead = kids(doc.documentElement).filter((r) => r.getAttribute('TargetMode') !== 'External' && /\/slide$/.test(r.getAttribute('Type')) && resolveTarget(part, r.getAttribute('Target')) === path);
    if (!dead.length || !zip.file(part)) continue;
    const ids = new Set(dead.map((r) => r.getAttribute('Id')));
    dead.forEach((r) => r.remove());
    zip.file(name, serializeXml(doc));
    const sl = await readPart(zip, part);
    for (const t of ['hlinkClick', 'hlinkHover', 'hlinkMouseOver']) for (const h of Array.from(sl.getElementsByTagNameNS('*', t))) if (ids.has(relId(h))) h.remove();
    zip.file(part, serializeXml(sl));
    changed.push(part);
  }
  for (const g of gone) { zip.remove(g); zip.remove(relsPath(g)); }
  await contentTypes(zip, (root) => { for (const g of gone) typeOf(root, g)?.remove(); });
  return changed;
}

// Moves a slide one place up (-1) or down (1).
export async function moveSlide(zip, path, d) {
  const pres = await readPart(zip, PRES);
  const rels = await readPart(zip, relsPath(PRES));
  const lst = kid(pres.documentElement, 'sldIdLst');
  const items = kids(lst, 'sldId');
  const i = items.findIndex((s) => slideTarget(rels, s) === path);
  const other = items[i + d];
  if (!other) return false;
  const [a, b] = d < 0 ? [items[i], other] : [other, items[i]];
  lst.insertBefore(a, b);
  const sec = sectionIds(pres);
  const sa = sec.find((s) => s.getAttribute('id') === a.getAttribute('id'));
  const sb = sec.find((s) => s.getAttribute('id') === b.getAttribute('id'));
  // Swap the ids where they stand, so each section keeps its number of slides.
  if (sa && sb) { const t = sa.getAttribute('id'); sa.setAttribute('id', sb.getAttribute('id')); sb.setAttribute('id', t); }
  zip.file(PRES, serializeXml(pres));
  return true;
}
