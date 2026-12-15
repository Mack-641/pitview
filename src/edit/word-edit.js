// The Word editor: the document as docx-preview draws it, made editable in place.
// Saving goes through docx-sync.js, which changes only what was edited in the file's XML.
import { parseXml, serializeXml, readPart, resolveTarget, relsPath, kids, kid, attrOf, zipBytes } from './xml.js';
import {
  splitRuns, indexBody, isLineBreak, isTextRun, signature, readBases, syncDocument, listStyles, addStyle, addList, P_ATTRS,
} from './docx-sync.js';
import { formatText, textState, saveSelection, restoreSelection, guardInput, RangeFinder } from './richtext.js';

let seq = 0;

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

  const draw = new JSZip();
  for (const n of Object.keys(zip.files)) if (!zip.files[n].dir) draw.file(n, n === docPath ? cleanXml : await zip.files[n].async('uint8array'));
  const cls = `docxe-${++seq}`;
  const options = {
    className: cls, inWrapper: true, breakPages: false, ignoreLastRenderedPageBreak: true, experimental: true,
    renderHeaders: true, renderFooters: true, renderFootnotes: true, renderEndnotes: true, renderComments: false,
    renderAltChunks: false, useBase64URL: true, trimXmlDeclaration: true,
  };
  const model = await parseAsync(await draw.generateAsync({ type: 'arraybuffer', compression: 'STORE' }), options);
  const ix = indexBody(parseXml(cleanXml), model.documentPart.body.children);

  const el = document.createElement('div');
  el.className = 'view word-view editing';
  const zoomEl = document.createElement('div');
  zoomEl.className = 'word-zoom';
  const styleHost = document.createElement('div');
  const body = document.createElement('div');
  zoomEl.append(styleHost, body);
  el.append(zoomEl);
  for (const n of await renderDocument(model, options)) (n.nodeName === 'STYLE' ? styleHost : body).append(n);

  // The same clean-up the viewer does: nothing in a document may run or load anything.
  body.querySelectorAll('script, iframe, object, embed, link, meta, base').forEach((n) => n.remove());
  body.querySelectorAll('img').forEach((img) => { if (!/^(data:|blob:)/i.test(img.getAttribute('src') || '')) img.removeAttribute('src'); });
  body.querySelectorAll('*').forEach((n) => { for (const a of Array.from(n.attributes)) if (/^on/i.test(a.name)) n.removeAttribute(a.name); });
  body.querySelector(`.${cls}-wrapper`)?.classList.add('docx-wrapper');
  for (const st of styleHost.querySelectorAll('style')) {
    if (/[-]/.test(st.textContent)) st.textContent = st.textContent.replace(/[-]/g, (ch) => ({ '': '▪', '': '✓', '': '➢' })[ch] || '•');
  }
  ctx.guardLinks(body);

  // Numbers the renderer put in class names move to data-*, where editing keeps them.
  const snap = { runs: new Set(), paras: new Set(), rows: new Set(), tables: new Set(), sigs: new Map(), bases: null };
  const marks = { p: snap.paras, r: snap.runs, tr: snap.rows, t: snap.tables, tc: new Set() };
  body.querySelectorAll('[class*="pv-"]').forEach((n) => {
    for (const c of Array.from(n.classList)) {
      const m = /^pv-(p|r|tr|tc|t)-(\d+)$/.exec(c);
      if (!m) continue;
      n.classList.remove(c);
      n.dataset[m[1]] = m[2];
      marks[m[1]].add(+m[2]);
    }
    if (!n.getAttribute('class')) n.removeAttribute('class');
  });
  for (const run of body.querySelectorAll('[data-r]')) {
    const id = +run.dataset.r;
    const src = ix.r[id];
    if (isLineBreak(src)) continue;
    if (isTextRun(src)) continue;
    run.dataset.atom = '';
    run.contentEditable = 'false';
    const what = kids(src).find((c) => c.localName !== 'rPr');
    if (what?.localName === 'br') { run.className = 'pv-break'; run.textContent = 'Page break'; }
    else if (!run.textContent && !run.querySelector('img, svg')) { run.removeAttribute('data-atom'); snap.runs.delete(id); run.remove(); }
  }
  body.querySelectorAll('math').forEach((m) => { m.setAttribute('contenteditable', 'false'); m.dataset.skip = ''; });
  body.querySelectorAll('span[id]:empty').forEach((s) => { s.dataset.skip = ''; });
  for (const host of body.querySelectorAll('section > article')) {
    if (!host.querySelector('[data-p]')) continue;
    host.dataset.host = '';
    host.contentEditable = 'true';
    host.spellcheck = true;
    guardInput(host, { onTab: (back) => { const b = block(); if (b && inList(b)) { indent(back ? -1 : 1); return true; } return false; } });
    host.addEventListener('input', changed);
  }
  body.querySelectorAll('p[data-p]').forEach((p) => { if (!p.childNodes.length) p.append(document.createElement('br')); });
  snap.bases = readBases(body);
  const breaks = (r) => isLineBreak(ix.r[r]);
  body.querySelectorAll('[data-host] [data-p]').forEach((p) => snap.sigs.set(+p.dataset.p, signature(p, snap.bases, breaks)));
  document.execCommand('defaultParagraphSeparator', false, 'p');

  const stylesRel = kids((await readPart(zip, relsPath(docPath)))?.documentElement, 'Relationship').find((r) => /\/styles$/.test(r.getAttribute('Type')));
  const stylesPath = stylesRel && resolveTarget(docPath, stylesRel.getAttribute('Target'));
  const styles = stylesPath ? listStyles(await readPart(zip, stylesPath)) : [];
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
    redo();
    ops.push({ undo, redo, before: typed, after: print() });
    typed = false;
    redoOps.length = 0;
    changed(null, true);
  }
  function changed(e, own = false) {
    if (!own && !replaying) { typed = true; redoOps.length = 0; }
    finder.clear();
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
    ctx.changed();
  }
  function redo() {
    const next = redoOps.pop();
    if (next) { next.redo(); ops.push(next); typed = false; next.after = print(); }
    else { replaying = true; document.execCommand('redo'); replaying = false; typed = true; }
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

  const xmlStyleOf = (p) => attrOf(kid(kid(ix.p[+p.dataset.p], 'pPr'), 'pStyle'), 'val');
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
    const doc = parseXml(cleanXml);
    const wants = new Set(Array.from(body.querySelectorAll('[data-list]')).map((p) => p.dataset.list).filter((k) => k !== 'none'));
    const lists = {};
    for (const k of wants) lists[k] = await addList(out, docPath, k);
    const missing = styles.filter((s) => s.missing && body.querySelector(`[data-style="${CSS.escape(s.id)}"]`));
    if (missing.length && stylesPath) {
      const sd = await readPart(out, stylesPath);
      for (const s of missing) addStyle(sd, s.id);
      out.file(stylesPath, serializeXml(sd));
    }
    syncDocument(body, doc, snap, lists);
    out.file(docPath, serializeXml(doc));
    return zipBytes(out);
  }

  const finder = new RangeFinder(body);
  let zoom = 1;
  return {
    el, kind: 'word', editing: true, props, styles,
    tools: ['style', 'font', 'size', 'text', 'color', 'align', 'list', 'row'],
    status: 'Editing · pages are shown as one long page; they break normally when you finish',
    canPrint: false,
    getZoom: () => zoom,
    setZoom(z) { zoom = z; zoomEl.style.zoom = String(z); },
    fitZoom() { return Math.max(0.25, Math.min(3, (el.clientWidth - 48) / (body.querySelector('section')?.offsetWidth || 816))); },
    find: (q) => finder.search(q),
    get findCapped() { return finder.capped; },
    findStep: (d) => finder.step(d),
    command, toolbarState, serialize,
    focus() { body.querySelector('[data-host]')?.focus({ preventScroll: true }); },
    destroy() { document.removeEventListener('selectionchange', onSelect); finder.clear(); },
  };
}
