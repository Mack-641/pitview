// The Word editor: the document as docx-preview draws it, made editable in place.
// Saving goes through docx-sync.js, which changes only what was edited in the file's XML.
import { parseXml, serializeXml, readPart, resolveTarget, relsPath, kids, kid, attrOf, zipBytes, addImage } from './xml.js';
import {
  splitRuns, indexBody, isLineBreak, isTextRun, signature, readBases, syncDocument, listStyles, addStyle, addList, P_ATTRS,
} from './docx-sync.js';
import { choosePicture, readPicture, fitPicture } from './picture.js';
import {
  W, headerParts, blankHeader, addHeaderPart, openFields, pageNumberRuns, pictureRun, canResize, highestDrawingId,
} from './docx-parts.js';
import { formatText, textState, saveSelection, restoreSelection, guardInput, RangeFinder } from './richtext.js';

let seq = 0;

const STRICT = 'This file uses Word\'s "strict" format, which Pitview can\'t add this to.';

export async function createWordEditor(file, ctx) {
  const [{ parseAsync, renderDocument }, { default: JSZip }] = await Promise.all([import('docx-preview'), import('jszip')]);
  const zip = await JSZip.loadAsync(file.data);
  const rootRels = await readPart(zip, '_rels/.rels');
  const main = kids(rootRels?.documentElement, 'Relationship').find((r) => /\/officeDocument$/.test(r.getAttribute('Type')));
  const docPath = main ? resolveTarget('', main.getAttribute('Target')) : 'word/document.xml';
  const xml = await readPart(zip, docPath);
  if (!xml) throw new Error('This file has no document part, so it can\'t be edited.');
  const settings = await readPart(zip, docPath.replace(/[^/]+$/, 'settings.xml'));
  const prot = kid(settings?.documentElement, 'documentProtection');
  if (prot && /^(1|true|on)$/.test(attrOf(prot, 'enforcement') || '')) {
    throw new Error('This document is protected against editing. Remove the protection in Word first.');
  }
  splitRuns(xml);
  const cleanXml = serializeXml(xml);
  const stylesRel = kids((await readPart(zip, relsPath(docPath)))?.documentElement, 'Relationship').find((r) => /\/styles$/.test(r.getAttribute('Type')));
  const stylesPath = stylesRel && resolveTarget(docPath, stylesRel.getAttribute('Target'));
  const stylesXml = stylesPath ? await readPart(zip, stylesPath) : null;
  const hasStyle = (id) => kids(stylesXml?.documentElement, 'style').some((s) => attrOf(s, 'styleId') === id);

  // Headers and footers are parts of their own, edited above and below the pages.
  const strict = xml.documentElement.namespaceURI !== W; // a rarer form of the format: nothing new is added to it
  const edges = (await headerParts(zip, docPath, xml, settings)).filter((h) => !h.isNew || !strict);
  const clean = new Map([[docPath, cleanXml]]);
  for (const h of edges) {
    if (h.isNew) { h.xml = blankHeader(h.kind, hasStyle(h.kind === 'header' ? 'Header' : 'Footer')); continue; }
    const d = await readPart(zip, h.path);
    openFields(d);
    splitRuns(d);
    h.xml = serializeXml(d);
    clean.set(h.path, h.xml);
  }

  const draw = new JSZip();
  for (const n of Object.keys(zip.files)) if (!zip.files[n].dir) draw.file(n, clean.get(n) ?? await zip.files[n].async('uint8array'));
  const cls = `docxe-${++seq}`;
  const options = {
    className: cls, inWrapper: true, breakPages: false, ignoreLastRenderedPageBreak: true, experimental: true,
    renderHeaders: false, renderFooters: false, renderFootnotes: true, renderEndnotes: true, renderComments: false,
    renderAltChunks: false, useBase64URL: true, trimXmlDeclaration: true,
  };
  const model = await parseAsync(await draw.generateAsync({ type: 'arraybuffer', compression: 'STORE' }), options);
  const ix = indexBody(parseXml(cleanXml), model.documentPart.body.children);

  let zoom = 1;
  const el = document.createElement('div');
  el.className = 'view word-view editing';
  const zoomEl = document.createElement('div');
  zoomEl.className = 'word-zoom';
  const styleHost = document.createElement('div');
  const body = document.createElement('div');
  zoomEl.append(styleHost, body);
  el.append(zoomEl);
  for (const n of await renderDocument(model, options)) (n.nodeName === 'STYLE' ? styleHost : body).append(n);
  // The pages sit in one box; each header and footer gets a sheet of its own beside it.
  const wrapper = body.querySelector(`.${cls}-wrapper`);
  const pages = document.createElement('div');
  pages.className = 'doc-pages';
  pages.append(...wrapper.childNodes);
  wrapper.append(pages);
  const { pageSize, pageMargins } = model.documentPart.body.props || {};
  for (const h of edges) {
    h.card = document.createElement('div');
    h.card.className = 'hf-card';
    const name = document.createElement('div');
    name.className = 'hf-label';
    name.textContent = h.label;
    h.card.append(name);
    try { await drawEdge(h); } catch (e) { console.warn(e); h.locked = true; name.textContent += ' · can\'t be edited here'; }
    if (h.kind === 'header') pages.before(h.card); else wrapper.append(h.card);
  }
  async function drawEdge(h) {
    if (h.isNew) {
      const sheet = pages.querySelector('section')?.cloneNode(false) || document.createElement('section');
      const id = h.kind === 'header' ? 'Header' : 'Footer';
      sheet.innerHTML = `<article><p class="pv-p-0${hasStyle(id) ? ` ${cls}_${id.toLowerCase()}` : ''}"></p></article>`;
      sheet.firstChild.dataset.hint = `Click to add a ${h.kind}`;
      h.card.append(sheet);
      h.ix = indexBody(parseXml(h.xml));
      return;
    }
    const part = model.partsMap[h.path];
    const { children } = part.rootElement;
    // Drawn as if it were a document, so that its own pictures are found.
    const fake = Object.create(model);
    const box = { left: pageMargins?.left, right: pageMargins?.right };
    fake.documentPart = { path: part.path, rels: part.rels, body: { type: 'document', children, props: { pageSize: { width: pageSize?.width }, pageMargins: box } } };
    let error = null;
    try { h.ix = indexBody(parseXml(h.xml), children); } catch (e) { error = e; }
    const drawn = (await renderDocument(fake, options)).find((n) => n.classList?.contains(`${cls}-wrapper`));
    h.card.append(...drawn.childNodes);
    if (error) throw error;
  }

  // The same clean-up the viewer does: nothing in a document may run or load anything.
  body.querySelectorAll('script, iframe, object, embed, link, meta, base').forEach((n) => n.remove());
  body.querySelectorAll('img').forEach((img) => { if (!/^(data:|blob:)/i.test(img.getAttribute('src') || '')) img.removeAttribute('src'); });
  body.querySelectorAll('*').forEach((n) => { for (const a of Array.from(n.attributes)) if (/^on/i.test(a.name)) n.removeAttribute(a.name); });
  body.querySelector(`.${cls}-wrapper`)?.classList.add('docx-wrapper');
  for (const st of styleHost.querySelectorAll('style')) {
    if (/[-]/.test(st.textContent)) st.textContent = st.textContent.replace(/[-]/g, (ch) => ({ '': '▪', '': '✓', '': '➢' })[ch] || '•');
  }
  ctx.guardLinks(body);

  const parts = [];           // each part being edited: { root, path, xml, ix, snap }
  const partOf = (n) => parts.find((x) => x.root.contains(n));
  setUp({ root: pages, path: docPath, xml: cleanXml, ix });
  for (const h of edges) if (!h.locked) setUp({ root: h.card, path: h.path, xml: h.xml, ix: h.ix, edge: h });
  // Numbers the renderer put in class names move to data-*, where editing keeps them.
  function setUp(part) {
  const { root, ix } = part;
  const snap = { runs: new Set(), paras: new Set(), rows: new Set(), tables: new Set(), sigs: new Map(), bases: null };
  const marks = { p: snap.paras, r: snap.runs, tr: snap.rows, t: snap.tables, tc: new Set() };
  root.querySelectorAll('[class*="pv-"]').forEach((n) => {
    for (const c of Array.from(n.classList)) {
      const m = /^pv-(p|r|tr|tc|t)-(\d+)$/.exec(c);
      if (!m) continue;
      n.classList.remove(c);
      n.dataset[m[1]] = m[2];
      marks[m[1]].add(+m[2]);
    }
    if (!n.getAttribute('class')) n.removeAttribute('class');
  });
  for (const run of root.querySelectorAll('[data-r]')) {
    const id = +run.dataset.r;
    const src = ix.r[id];
    if (isLineBreak(src)) continue;
    if (ix.field.has(src)) run.classList.add('pv-field');
    else if (isTextRun(src)) continue;
    run.dataset.atom = '';
    run.contentEditable = 'false';
    if (ix.field.has(src)) continue;
    const what = kids(src).find((c) => c.localName !== 'rPr');
    if (what?.localName === 'br') { run.className = 'pv-break'; run.textContent = 'Page break'; }
    else if (!run.textContent && !run.querySelector('img, svg')) { run.removeAttribute('data-atom'); snap.runs.delete(id); run.remove(); }
  }
  root.querySelectorAll('math').forEach((m) => { m.setAttribute('contenteditable', 'false'); m.dataset.skip = ''; });
  root.querySelectorAll('span[id]:empty').forEach((s) => { s.dataset.skip = ''; });
  for (const host of root.querySelectorAll('section > article')) {
    if (!host.querySelector('[data-p]')) continue;
    host.dataset.host = '';
    host.contentEditable = 'true';
    host.spellcheck = true;
    guardInput(host, { onTab: (back) => { const b = block(); if (b && inList(b)) { indent(back ? -1 : 1); return true; } return false; }, onPicture: addPicture });
    host.addEventListener('input', changed);
    host.addEventListener('focusin', () => { host.dataset.used = ''; });
  }
  root.querySelectorAll('p[data-p]').forEach((p) => { if (!p.childNodes.length) p.append(document.createElement('br')); });
  snap.bases = readBases(root);
  const breaks = (r) => isLineBreak(ix.r[r]);
  root.querySelectorAll('[data-host] [data-p]').forEach((p) => snap.sigs.set(+p.dataset.p, signature(p, snap.bases, breaks)));
  parts.push({ ...part, snap });
  }
  document.execCommand('defaultParagraphSeparator', false, 'p');

  const styles = stylesXml ? listStyles(stylesXml) : [];
  const styleClass = (id) => (id ? `${cls}_${id.replace(/[ .]+/g, '-').replace(/[&]+/g, 'and').toLowerCase()}` : '');
  const props = await ctx.readProps(zip);

  // ---------- Undo ----------
  // Typing and text formatting use the browser's own undo. Changes to whole paragraphs and
  // tables are kept here, with a fingerprint that says when typing has been undone back to them.
  const ops = [];
  const redoOps = [];
  let typed = false;          // typing happened after the last entry in ops
  let replaying = false;
  const print = () => { let h = 0; const s = body.innerHTML; for (let i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) | 0; return `${s.length}:${h}`; };
  function record(undo, redo) {
    const from = print();
    redo();
    ops.push({ undo, redo, before: typed, from, after: print() });
    typed = false;
    redoOps.length = 0;
    changed(null, true);
  }
  function changed(e, own = false) {
    if (!own && !replaying) { typed = true; redoOps.length = 0; }
    finder.clear();
    pickPicture(null);
    hints();
    ctx.changed();
  }
  function undo() {
    const last = ops[ops.length - 1];
    if (last && !typed) {
      ops.pop();
      last.undo();
      redoOps.push(last);
      typed = last.before;
    } else {
      replaying = true;
      document.execCommand('undo');
      replaying = false;
      if (last && print() === last.after) typed = false;
    }
    pickPicture(null);
    hints();
    ctx.changed();
  }
  function redo() {
    // Typing that came before the next step is put back first.
    const next = redoOps[redoOps.length - 1];
    if (next && (print() === next.from || !document.queryCommandEnabled('redo'))) { redoOps.pop(); next.redo(); ops.push(next); typed = false; next.after = print(); }
    else { replaying = true; document.execCommand('redo'); replaying = false; typed = true; }
    pickPicture(null);
    hints();
    ctx.changed();
  }

  // ---------- Paragraphs ----------
  let range = null;
  const onSelect = () => {
    const r = saveSelection(body);
    if (!r) return;
    const n = r.startContainer.nodeType === 1 ? r.startContainer : r.startContainer.parentElement;
    if (n?.closest('[data-host]')) { range = r; ctx.selection(); }
  };
  document.addEventListener('selectionchange', onSelect);
  const asBlock = (n) => (n?.nodeType === 1 ? n : n?.parentElement)?.closest('p, div[data-p]');
  const block = () => (range && asBlock(range.startContainer)) || null;
  function blocks() {
    if (!range) return [];
    const all = Array.from(body.querySelectorAll('[data-host] p')).filter((p) => range.intersectsNode(p));
    // A selection that stops at the very start of a paragraph doesn't include it.
    if (all.length > 1 && !range.collapsed) {
      const tail = document.createRange();
      tail.selectNodeContents(all[all.length - 1]);
      if (range.compareBoundaryPoints(Range.START_TO_END, tail) === 0 || (range.endOffset === 0 && asBlock(range.endContainer) === all[all.length - 1] && !textBefore(all[all.length - 1]))) all.pop();
    }
    return all.length ? all : [block()].filter(Boolean);
  }
  function textBefore(p) {
    const r = document.createRange();
    r.setStart(p, 0);
    r.setEnd(range.endContainer, range.endOffset);
    return r.toString();
  }
  // Runs fn on the selected paragraphs and records their attributes for undo.
  function onBlocks(fn) {
    const list = blocks();
    if (!list.length) return;
    const look = (p) => ({ cls: p.getAttribute('class'), css: p.getAttribute('style'), data: P_ATTRS.map((a) => p.dataset[a]) });
    const wear = (p, s) => {
      s.cls === null ? p.removeAttribute('class') : p.setAttribute('class', s.cls);
      s.css === null ? p.removeAttribute('style') : p.setAttribute('style', s.css);
      P_ATTRS.forEach((a, i) => { if (s.data[i] === undefined) delete p.dataset[a]; else p.dataset[a] = s.data[i]; });
    };
    const was = list.map(look);
    list.forEach(fn);
    const now = list.map(look);
    record(() => list.forEach((p, i) => wear(p, was[i])), () => list.forEach((p, i) => wear(p, now[i])));
  }

  const xmlStyleOf = (p) => attrOf(kid(kid(partOf(p).ix.p[+p.dataset.p], 'pPr'), 'pStyle'), 'val');
  const styleOf = (p) => p.dataset.style ?? xmlStyleOf(p) ?? '';
  function setStyle(id) {
    const st = styles.find((s) => s.id === id);
    onBlocks((p) => {
      for (const c of Array.from(p.classList)) if (c.startsWith(`${cls}_`) || /^pv-(h\d|title)$/.test(c)) p.classList.remove(c);
      if (st && !st.isDefault) p.classList.add(st.missing ? `pv-${st.id === 'Title' ? 'title' : `h${st.id.slice(-1)}`}` : styleClass(id));
      p.dataset.style = st?.isDefault ? '' : id;
    });
  }
  const hasNumClass = (p) => Array.from(p.classList).some((c) => c.startsWith(`${cls}-num-`));
  const listOf = (p) => p.dataset.list ?? (hasNumClass(p) ? 'own' : 'none');
  const inList = (p) => listOf(p) !== 'none';
  function setList(kind) {
    const on = blocks().every((p) => p.dataset.list === kind);
    onBlocks((p) => {
      for (const c of Array.from(p.classList)) if (c.startsWith(`${cls}-num-`) || c.startsWith('pv-li')) p.classList.remove(c);
      p.style.marginLeft = '';
      p.style.marginInlineStart = '';
      p.style.textIndent = '';
      p.dataset.list = on ? 'none' : kind;
      if (on) delete p.dataset.ilvl;
      else { p.dataset.ilvl = p.dataset.ilvl || '0'; p.classList.add(`pv-li-${kind}`); }
    });
  }
  function indent(d) {
    onBlocks((p) => {
      if (!inList(p)) return;
      const num = Array.from(p.classList).find((c) => c.startsWith(`${cls}-num-`));
      const at = +(p.dataset.ilvl ?? (num ? num.split('-').pop() : 0));
      const lvl = Math.max(0, Math.min(8, at + d));
      p.dataset.ilvl = String(lvl);
      if (num) { p.classList.remove(num); p.classList.add(num.replace(/\d+$/, String(lvl))); }
    });
  }

  // ---------- Table rows ----------
  function row(kind) {
    const tr = (range?.startContainer.nodeType === 1 ? range.startContainer : range?.startContainer.parentElement)?.closest('[data-tr]');
    if (!tr) { ctx.toast('Click inside a table first.'); return; }
    const parent = tr.parentNode;
    const table = tr.closest('table');
    if (Array.from(table.querySelectorAll('td')).some((td) => td.rowSpan > 1) && kind !== 'add') {
      ctx.toast('This table has cells merged across rows, so rows can\'t be removed here.');
      return;
    }
    if (kind === 'add') {
      const copy = tr.cloneNode(true);
      copy.querySelectorAll('table').forEach((t) => t.remove());
      copy.querySelectorAll('td').forEach((td) => {
        const ps = td.querySelectorAll('p');
        ps.forEach((p, i) => { if (i) p.remove(); else p.replaceChildren(document.createElement('br')); });
      });
      const next = tr.nextSibling;
      record(() => copy.remove(), () => parent.insertBefore(copy, next));
    } else if (parent.querySelectorAll(':scope > tr').length < 2) {
      const at = table.nextSibling;
      const host = table.parentNode;
      record(() => host.insertBefore(table, at), () => table.remove());
    } else {
      const next = tr.nextSibling;
      record(() => parent.insertBefore(tr, next), () => tr.remove());
    }
  }

  // ---------- Pictures and page numbers ----------
  const puts = new Map();     // things added while editing, by the number on the page
  // A place in the text that still means the same after the browser has undone and redone
  // typing around it: the way down through the elements, then letters after the last one.
  function markPlace(node, n) {
    const el = node.nodeType === 3 ? node.parentNode : node;
    const before = node.nodeType === 3 ? Array.from(el.childNodes).slice(0, Array.from(el.childNodes).indexOf(node)) : Array.from(el.childNodes).slice(0, n);
    let letters = node.nodeType === 3 ? n : 0;
    while (before.length && before[before.length - 1].nodeType === 3) letters += before.pop().data.length;
    const nth = before.filter((x) => x.nodeType === 1).length;
    const path = [];
    for (let x = el; x !== body; x = x.parentElement) path.unshift(Array.from(x.parentElement.children).indexOf(x));
    return { path, nth, letters };
  }
  function findPlace({ path, nth, letters }) {
    const el = path.reduce((x, i) => x?.children[i], body);
    if (!el) return null;
    let left = letters;
    let next = nth ? el.children[nth - 1]?.nextSibling : el.firstChild;
    while (next?.nodeType === 3 && left >= next.data.length) { left -= next.data.length; next = next.nextSibling; }
    return { el, next: next || null, split: next?.nodeType === 3 ? left : 0 };
  }
  // Puts something at the caret, inside the text run that is there, and leaves the caret after it.
  function put(thing, node, size = {}) {
    const id = String(puts.size + 1);
    puts.set(id, thing);
    const span = document.createElement('span');
    Object.assign(span.dataset, { put: id, ...size });
    span.contentEditable = 'false';
    span.append(node);
    if (thing.pageNumber) span.className = 'pv-field';
    restoreSelection(range);
    if (!range.collapsed) document.execCommand('delete');
    const at = (saveSelection(body) || range).cloneRange();
    let { startContainer: home, startOffset: n } = at;
    // Never inside something that can't be typed in, and always inside a paragraph.
    const shut = (home.nodeType === 1 ? home : home.parentElement).closest('[contenteditable="false"]');
    if (shut) { home = shut.parentNode; n = Array.from(home.childNodes).indexOf(shut) + 1; }
    if (home.nodeType === 1 && !home.closest('p, [data-p]')) {
      const p = home.childNodes[Math.min(n, home.childNodes.length - 1)]?.parentNode === home && Array.from(home.querySelectorAll('p')).find((x) => at.intersectsNode(x));
      if (!p) return;
      home = p;
      n = p.childNodes.length;
    }
    const place = markPlace(home, n);
    let tail = null;           // the text after it, when it went into the middle of some
    record(() => {
      const mine = body.querySelector(`[data-put="${id}"]`);
      const { previousSibling: a, nextSibling: b } = mine;
      mine.remove();
      if (tail && a?.nodeType === 3 && b?.nodeType === 3) { a.appendData(b.data); tail = b; b.remove(); }
    }, () => {
      const spot = findPlace(place);
      if (spot?.split) {
        // The same piece of text goes back each time: the browser's redo expects it.
        const rest = spot.next.splitText(spot.split);
        if (tail?.data === rest.data) rest.replaceWith(tail); else tail = rest;
        tail.before(span);
      } else {
        tail = null;
        spot?.el.insertBefore(span, spot.next);
      }
    });
    if (!span.isConnected) return;
    const after = document.createRange();
    after.setStartAfter(span);
    restoreSelection(after);
    range = after;
  }
  async function addPicture(chosen) {
    const at = range;
    try {
      if (strict) throw new Error(STRICT);
      if (!at) throw new Error('Click in the text where the picture should go first.');
      const f = chosen || await choosePicture();
      if (!f) return;
      const pic = await readPicture(f);
      if (!at?.startContainer.isConnected) return;
      range = at;
      const { w, h } = fitPicture(pic, Math.max(40, block()?.clientWidth || 600), 900);
      const img = document.createElement('img');
      img.src = pic.url;
      Object.assign(img.style, { width: `${w}px`, height: `${h}px` });
      put({ pic }, img, { w, h });
    } catch (e) { ctx.toast(e.message, 5000); }
  }
  const empty = (host) => !host.textContent.trim() && !host.querySelector('[data-put], [data-atom], img');
  const hints = () => { for (const p of parts) if (p.edge?.isNew) { const host = p.root.querySelector('[data-host]'); host?.classList.toggle('empty', empty(host)); } };
  hints();

  const frame = document.createElement('div');
  frame.className = 'shape-frame pic-frame';
  frame.innerHTML = ['nw', 'ne', 'se', 'sw'].map((x) => `<i data-h="${x}"></i>`).join('');
  let picked = null;
  function pickPicture(span) {
    picked = span;
    if (!span) { frame.remove(); return; }
    zoomEl.append(frame);
    placeFrame();
  }
  function placeFrame() {
    const a = zoomEl.getBoundingClientRect();
    const b = picked.querySelector('img').getBoundingClientRect();
    Object.assign(frame.style, { left: `${(b.left - a.left) / zoom}px`, top: `${(b.top - a.top) / zoom}px`, width: `${b.width / zoom}px`, height: `${b.height / zoom}px` });
    const run = picked.dataset.put ? null : partOf(picked)?.ix.r[+picked.dataset.r];
    frame.classList.toggle('fixed', !!run && (!canResize(run) || !!picked.querySelector('img').style.transform));
  }
  zoomEl.addEventListener('mousedown', (e) => {
    const handle = e.target.closest('.pic-frame i')?.dataset.h;
    if (handle) { e.preventDefault(); dragPicture(e, handle); return; }
    const span = e.target.localName === 'img' && e.target.closest('[data-host] [data-put], [data-host] [data-atom]');
    if (!span || span.querySelectorAll('img').length !== 1) { if (e.target !== frame) pickPicture(null); return; }
    e.preventDefault();
    const r = document.createRange();
    r.selectNode(span);
    restoreSelection(r);
    range = r;
    pickPicture(span);
  });
  function dragPicture(e, handle) {
    const home = partOf(picked).root;
    const key = picked.dataset.put ? `[data-put="${picked.dataset.put}"]` : `[data-host] [data-atom][data-r="${picked.dataset.r}"]`;
    let span = picked;
    const img = span.querySelector('img');
    const from = { x: e.clientX, w: img.offsetWidth, h: img.offsetHeight };
    const dir = handle.includes('e') ? 1 : -1;
    const els = () => { const i = span.querySelector('img'); return [i, ...(span.dataset.put || i.parentElement === span ? [] : [i.parentElement])]; };
    const look = () => ({ css: els().map((x) => x.getAttribute('style') || ''), w: span.dataset.w, h: span.dataset.h });
    const wear = (s) => {
      span = home.querySelector(key);
      if (!span) return;
      els().forEach((x, i) => x.setAttribute('style', s.css[i]));
      for (const k of ['w', 'h']) if (s[k] === undefined) delete span.dataset[k]; else span.dataset[k] = s[k];
    };
    const was = look();
    const onMove = (m) => {
      const w = Math.max(12, Math.min(2000, from.w + ((m.clientX - from.x) / zoom) * dir));
      const h = from.h * (w / from.w);
      for (const x of els()) Object.assign(x.style, { width: `${w}px`, height: `${h}px` });
      span.dataset.w = String(Math.round(w));
      span.dataset.h = String(Math.max(1, Math.round(h)));
      placeFrame();
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      const now = look();
      if (now.w === was.w) return;
      wear(was);
      record(() => wear(was), () => wear(now));
      pickPicture(span);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  }

  // ---------- Commands ----------
  function command(name, value) {
    onSelect(); // selectionchange arrives late, so a quick shortcut would hit the old place
    if (name === 'undo' || name === 'redo') { restoreSelection(range); (name === 'undo' ? undo : redo)(); return; }
    if (!range) { ctx.toast('Click in the text first.'); return; }
    restoreSelection(range);
    if (formatText(name, value, { root: body })) { range = saveSelection(body) || range; return; }
    if (name === 'style') setStyle(value);
    else if (name === 'align') onBlocks((p) => { p.dataset.jc = { justify: 'both' }[value] || value; p.style.textAlign = value; });
    else if (name === 'bullet' || name === 'number') setList(name);
    else if (name === 'indent') indent(1);
    else if (name === 'outdent') indent(-1);
    else if (name === 'rowAdd') row('add');
    else if (name === 'rowDelete') row('delete');
    else if (name === 'picture') addPicture();
    else if (name === 'pageNumber') strict ? ctx.toast(STRICT, 5000) : put({ pageNumber: true }, document.createTextNode('1'));
  }

  function toolbarState() {
    const p = block();
    const t = textState();
    const st = p && styles.find((s) => (styleOf(p) ? s.id === styleOf(p) : s.isDefault));
    return {
      ...t,
      size: t.px ? Math.round(t.px * 0.75 * 2) / 2 : null,
      style: st?.id ?? '',
      align: p ? ({ start: 'left', end: 'right' })[getComputedStyle(p).textAlign] || getComputedStyle(p).textAlign : 'left',
      bullet: p?.dataset.list === 'bullet', number: p?.dataset.list === 'number',
      table: !!p?.closest('td'),
    };
  }

  async function serialize() {
    const out = await JSZip.loadAsync(file.data);
    const main = parseXml(cleanXml);
    const wants = new Set(Array.from(body.querySelectorAll('[data-list]')).map((p) => p.dataset.list).filter((k) => k !== 'none'));
    const lists = {};
    for (const k of wants) lists[k] = await addList(out, docPath, k);
    const missing = styles.filter((s) => s.missing && body.querySelector(`[data-style="${CSS.escape(s.id)}"]`));
    if (missing.length && stylesPath) {
      const sd = await readPart(out, stylesPath);
      for (const s of missing) addStyle(sd, s.id);
      out.file(stylesPath, serializeXml(sd));
    }
    let lastId = Math.max(...parts.map((p) => highestDrawingId(p.ix.p[0]?.ownerDocument || main)));
    for (const part of parts) {
      const fresh = part.edge?.isNew;
      if (fresh && empty(part.root.querySelector('[data-host]'))) continue;
      const doc = part.path === docPath ? main : parseXml(part.xml);
      const path = fresh ? await addHeaderPart(out, docPath, main, part.edge.kind) : part.path;
      const before = serializeXml(doc);
      const images = new Map();
      for (const n of part.root.querySelectorAll('[data-put]')) {
        const { pic } = puts.get(n.dataset.put) || {};
        if (pic) images.set(n.dataset.put, { ...(await addImage(out, path, `${docPath.slice(0, docPath.lastIndexOf('/') + 1)}media/`, pic)), id: ++lastId, name: pic.name });
      }
      syncDocument(part.root, doc, part.snap, lists, (piece, like, rPr) => {
        const thing = puts.get(piece.id);
        if (thing?.pageNumber) return pageNumberRuns(like, rPr);
        return images.has(piece.id) ? [pictureRun(like, images.get(piece.id), piece)] : [];
      });
      if (part.path !== docPath && (fresh || serializeXml(doc) !== before)) out.file(path, serializeXml(doc));
    }
    out.file(docPath, serializeXml(main));
    return zipBytes(out);
  }

  const finder = new RangeFinder(body);
  return {
    el, kind: 'word', editing: true, props, styles,
    tools: ['style', 'font', 'size', 'text', 'color', 'align', 'list', 'row', 'insert'],
    status: 'Editing · pages are shown as one long page; they break normally when you finish',
    canPrint: false,
    getZoom: () => zoom,
    setZoom(z) { zoom = z; zoomEl.style.zoom = String(z); if (picked) placeFrame(); },
    fitZoom() { return Math.max(0.25, Math.min(3, (el.clientWidth - 48) / (body.querySelector('section')?.offsetWidth || 816))); },
    find: (q) => finder.search(q),
    get findCapped() { return finder.capped; },
    findStep: (d) => finder.step(d),
    command, toolbarState, serialize,
    focus() { pages.querySelector('[data-host]')?.focus({ preventScroll: true }); },
    destroy() { document.removeEventListener('selectionchange', onSelect); finder.clear(); for (const { pic } of puts.values()) if (pic) URL.revokeObjectURL(pic.url); },
  };
}
