// The PowerPoint editor: one slide at a time, with thumbnails. Text is edited in place,
// objects can be moved, resized, added and removed, and slides added, copied, moved or
// deleted. The slide XML is the source of truth: each change is made there and redrawn.
import { loadPresentation, loadSlide, renderSlide, disposePresentation } from '../viewers/pptx-render.js';
import { kids, kid, serializeXml, zipBytes, addImage } from './xml.js';
import { P, readNotes, writeNotes, newPicture, dropUnused } from './pptx-parts.js';
import { choosePicture, readPicture, fitPicture, pictureIn } from './picture.js';
import {
  snapshotText, syncText, setPara, setFill, setBox, newTextBox, removeShape, nextId, duplicateSlide, addSlide, deleteSlide, moveSlide, drawing,
} from './pptx-sync.js';
import { formatText, textState, saveSelection, restoreSelection, guardInput, RangeFinder } from './richtext.js';

const THUMB_W = 140;
const EMU = 9525;
const NOTES_H = 122;           // room under the slide for its notes
const HANDLES = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];

export async function createPptEditor(file, ctx) {
  const { default: JSZip } = await import('jszip');
  const zip = await JSZip.loadAsync(file.data);
  const pres = await loadPresentation(zip);
  if (!pres.slides.length) { disposePresentation(pres); throw new Error('This presentation has no slides.'); }
  const props = await ctx.readProps(zip);
  const W = pres.width;
  const H = pres.height;

  const el = document.createElement('div');
  el.className = 'view ppt-view editing';
  el.innerHTML = '<div class="ppt-thumbs"></div><div class="ppt-main" tabindex="0"><div class="ppt-stack"><div class="slide-wrap"></div><label class="notes-box"><span>Speaker notes</span><textarea placeholder="Click to add notes for this slide"></textarea></label></div></div>';
  const thumbs = el.querySelector('.ppt-thumbs');
  const main = el.querySelector('.ppt-main');
  const wrap = el.querySelector('.slide-wrap');
  const notesEl = el.querySelector('.notes-box textarea');

  let current = 0;
  let zoom = 1;
  let base = 1;
  let nodes = [];              // XML nodes by the numbers on the page
  let page = null;             // the slide being shown
  let picked = null;           // number of the selected object
  let text = null;             // { host, snap, range } while typing
  const dirty = new Set();     // slides whose XML differs from the zip
  const slide = () => pres.slides[current];

  // ---------- Drawing ----------
  let drawing0 = Promise.resolve();
  function draw(keep = {}) {
    drawing0 = drawing0.then(() => drawNow(keep)).catch((e) => console.error(e));
    return drawing0;
  }
  async function drawNow({ select = null, tx = null, paras = null }) {
    const list = [];
    const next = await renderSlide(pres, slide(), current, { tag: (kind, node) => list.push(node) - 1 });
    nodes = list;
    page = next;
    text = null;
    wrap.replaceChildren(page);
    frame.remove();
    picked = null;
    page.querySelectorAll('[data-tx]').forEach((host) => {
      guardInput(host, { onTab: (back) => { if (!text) return false; paraCommand({ shift: back ? -1 : 1 }); return true; }, onPicture: addPicture });
    });
    size();
    thumb(current, next);
    await showNotes();
    finder.root = page;
    if (select) { const i = nodes.indexOf(select); if (i >= 0) pick(i); }
    if (tx) {
      const host = hostOf(tx);
      if (host) { editText(host); selectParas(host, paras); }
    }
    ctx.selection();
  }
  const hostOf = (txBody) => page?.querySelector(`[data-tx="${nodes.indexOf(txBody)}"]`);

  function thumb(i, big) {
    const f = thumbs.children[i]?.querySelector('.frame');
    if (!f) return;
    const small = big.cloneNode(true);
    small.style.transform = `scale(${THUMB_W / W})`;
    small.querySelectorAll('[data-prompt]').forEach((n) => n.removeAttribute('data-prompt'));
    small.querySelectorAll('[contenteditable]').forEach((n) => n.removeAttribute('contenteditable'));
    f.replaceChildren(small);
  }
  const near = new IntersectionObserver((entries) => {
    for (const e of entries) {
      const i = [...thumbs.children].indexOf(e.target);
      if (!e.isIntersecting || i < 0 || e.target.querySelector('.slide')) continue;
      renderSlide(pres, pres.slides[i], i).then((s) => { if (thumbs.children[i] === e.target && !e.target.querySelector('.slide')) thumb(i, s); }).catch(() => {});
    }
  }, { root: thumbs, rootMargin: '400px 0px' });
  function listThumbs() {
    near.disconnect();
    thumbs.replaceChildren(...pres.slides.map((s, i) => {
      const t = document.createElement('button');
      t.className = `ppt-thumb${s.hidden ? ' hidden-slide' : ''}${i === current ? ' active' : ''}`;
      t.title = `Slide ${i + 1}`;
      t.innerHTML = `<span class="num">${i + 1}</span><div class="frame" style="height:${H * (THUMB_W / W)}px"></div>`;
      t.addEventListener('click', () => goTo(i));
      return t;
    }));
    for (const t of thumbs.children) near.observe(t);
  }
  function goTo(i, keep) {
    finish();
    keepNotes();
    current = Math.max(0, Math.min(pres.slides.length - 1, i));
    Array.from(thumbs.children).forEach((t, k) => t.classList.toggle('active', k === current));
    thumbs.children[current]?.scrollIntoView({ block: 'nearest' });
    main.scrollTop = 0;
    ctx.setStatus(status());
    return draw(keep);
  }
  const scale = () => base * zoom;
  function size() {
    const s = scale();
    Object.assign(wrap.style, { width: `${W * s}px`, height: `${H * s}px` });
    notesEl.parentNode.style.width = `${Math.max(320, W * s)}px`;
    if (page) page.style.transform = `scale(${s})`;
    placeFrame();
  }
  function fit() {
    base = Math.max(0.1, Math.min((main.clientWidth - 48) / W, (main.clientHeight - 48 - NOTES_H) / H, 2));
    size();
  }
  const ro = new ResizeObserver(() => { if (main.clientWidth) fit(); });
  ro.observe(main);

  // ---------- Undo ----------
  // An entry swaps a slide's whole XML, or the list of slides, with how it was.
  const past = [];
  const future = [];
  function push(op) {
    past.push(op);
    if (past.length > 200) past.shift();
    future.length = 0;
    ctx.changed();
  }
  // Runs fn on the current slide's XML and remembers how the slide was.
  function change(fn, keep) {
    const s = slide();
    const was = s.root.cloneNode(true);
    const out = fn(s.root);
    if (out === false) return;
    dirty.add(s);
    push({ slide: s, other: was });
    draw(keep);
  }
  function swap(op) {
    if (op.slide) {
      const s = op.slide;
      [s.root, op.other] = [op.other, s.root];
      dirty.add(s);
      goTo(pres.slides.indexOf(s));
    } else {
      const now = deck();
      const at = current;
      restore(op.deck);
      op.deck = now;
      listThumbs();
      goTo(op.at);
      op.at = at;
    }
  }
  function step(from, to) {
    if (document.activeElement === notesEl) {
      const name = from === past ? 'undo' : 'redo';
      if ((name === 'redo' || notesEl.value !== notesWas) && document.queryCommandEnabled(name)) { document.execCommand(name); ctx.changed(); return; }
    }
    keepNotes();
    if (jobs) { jobs.then(() => step(from, to)); return; }
    if (text) {
      if (textChanged()) { document.execCommand(from === past ? 'undo' : 'redo'); ctx.changed(); return; }
      if (from === future && document.queryCommandEnabled('redo')) { document.execCommand('redo'); ctx.changed(); return; }
      finish();
    }
    const op = from.pop();
    if (!op) return;
    swap(op);
    to.push(op);
    ctx.changed();
  }

  // ---------- Speaker notes ----------
  let notesPath = null;        // the slide whose notes are in the box
  let notesWas = '';
  let jobs = null;             // changes to the file's parts, one after another
  function queue(fn) {
    const mine = (jobs || Promise.resolve()).then(fn).finally(() => { if (jobs === mine) jobs = null; });
    jobs = mine;
    return mine;
  }
  async function showNotes() {
    const { path } = slide();
    const now = await readNotes(zip, path).catch(() => '');
    if (path !== slide().path) return;
    if (path === notesPath && (notesEl.value !== notesWas || now === notesWas)) return; // being typed, or no change
    notesPath = path;
    notesEl.value = now;
    notesWas = notesEl.value;
  }
  // Writes what was typed in the notes box to the file.
  function keepNotes() {
    const now = notesEl.value;
    if (!notesPath || now === notesWas) return;
    const path = notesPath;
    const at = pres.slides.findIndex((s) => s.path === path);
    notesWas = now;
    queue(async () => {
      if (!zip.file(path)) return;
      const was = deck();
      try {
        await writeNotes(zip, path, now);
        pres.pkg.xmlCache.clear();
        pres.pkg.relCache.clear();
        push({ deck: was, at });
      } catch (e) { restore(was); ctx.toast(e.message, 5000); }
    });
  }
  notesEl.addEventListener('focus', () => { finish(); pick(null); });
  notesEl.addEventListener('blur', keepNotes);
  notesEl.addEventListener('input', () => ctx.changed());
  notesEl.addEventListener('keydown', (e) => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); main.focus({ preventScroll: true }); } });

  // ---------- Pictures ----------
  const added = new Set();     // paths of pictures put in the file here
  async function addPicture(chosen) {
    const s = slide();
    try {
      if (s.root.namespaceURI !== P) throw new Error('This file uses PowerPoint\'s "strict" format, which Pitview can\'t add pictures to.');
      const f = chosen || await choosePicture();
      if (!f) return;
      const pic = await readPicture(f);
      URL.revokeObjectURL(pic.url);
      await queue(async () => {
        if (!pres.slides.includes(s)) return;
        const { rId, path } = await addImage(zip, s.path, 'ppt/media/', pic);
        added.add(path);
        pres.pkg.xmlCache.clear();
        pres.pkg.relCache.clear();
        s.rels = await pres.pkg.rels(s.path);
        if (slide() !== s) await goTo(pres.slides.indexOf(s));
        const { w, h } = fitPicture(pic, W * 0.6, H * 0.6);
        const keep = {};
        finish(keep, (root) => { keep.select = newPicture(root, rId, pic.name, { x: ((W - w) / 2) * EMU, y: ((H - h) / 2) * EMU, w: w * EMU, h: h * EMU }); });
      });
    } catch (e) { ctx.toast(e.message, 5000); }
  }
  main.addEventListener('paste', (e) => {
    const pic = e.target !== notesEl && pictureIn(e.clipboardData);
    if (pic) { e.preventDefault(); addPicture(pic); }
  });

  // ---------- Slides ----------
  const deck = () => ({ files: Object.assign(Object.create(null), zip.files), slides: [...pres.slides] });
  function restore(d) {
    zip.files = d.files;
    pres.slides = d.slides;
    pres.pkg.xmlCache.clear();
    pres.pkg.relCache.clear();
  }
  function flush(target = zip) {
    for (const s of dirty) if (target.file(s.path)) target.file(s.path, serializeXml(s.root));
  }
  let busy = false;
  async function slideOp(kind) {
    if (busy) return;
    busy = true;
    finish();
    keepNotes();
    await drawing0;
    await queue(() => slideOpNow(kind)).finally(() => { busy = false; });
  }
  async function slideOpNow(kind) {
    const was = deck();
    const at = current;
    const path = slide().path;
    try {
      flush();
      was.files = Object.assign(Object.create(null), zip.files);
      if (kind === 'copy' || kind === 'add') {
        if (kind === 'add' && !slide().layout) throw new Error('This slide has no layout to base a new one on.');
        const to = kind === 'copy' ? await duplicateSlide(zip, path) : await addSlide(zip, path, slide().layout);
        const notes = kind === 'copy' && await readNotes(zip, path);
        if (notes) await writeNotes(zip, to, notes);
        pres.pkg.xmlCache.clear();
        pres.pkg.relCache.clear();
        const s = await loadSlide(pres, to);
        pres.slides = [...pres.slides.slice(0, at + 1), s, ...pres.slides.slice(at + 1)];
      } else if (kind === 'delete') {
        if (pres.slides.length < 2) throw new Error('A presentation needs at least one slide.');
        const touched = await deleteSlide(zip, path);
        pres.pkg.xmlCache.clear();
        pres.pkg.relCache.clear();
        pres.slides = pres.slides.filter((s) => s.path !== path);
        for (const t of touched) { const i = pres.slides.findIndex((s) => s.path === t); if (i >= 0) pres.slides[i] = await loadSlide(pres, t); }
      } else {
        const d = kind === 'up' ? -1 : 1;
        if (!await moveSlide(zip, path, d)) return;
        const list = [...pres.slides];
        list.splice(at + d, 0, ...list.splice(at, 1));
        pres.slides = list;
      }
      push({ deck: was, at });
      listThumbs();
      await goTo({ copy: at + 1, add: at + 1, delete: Math.min(at, pres.slides.length - 1), up: at - 1, down: at + 1 }[kind]);
    } catch (e) {
      restore(was);
      ctx.toast(e.message, 5000);
    }
  }

  // ---------- Selecting and moving objects ----------
  const frame = document.createElement('div');
  frame.className = 'shape-frame';
  frame.innerHTML = HANDLES.map((h) => `<i data-h="${h}"></i>`).join('');
  // "AlternateContent" holds two versions of one object, so it can only be deleted.
  const fixed = (node) => node.localName === 'AlternateContent';
  function boxOf(id) {
    const parts = Array.from(page.querySelectorAll(`.el[data-s="${id}"]`));
    if (!parts.length) return null;
    const b = parts.map((p) => ({ x: parseFloat(p.style.left), y: parseFloat(p.style.top), w: parseFloat(p.style.width), h: parseFloat(p.style.height) }));
    const x = Math.min(...b.map((q) => q.x));
    const y = Math.min(...b.map((q) => q.y));
    const node = nodes[id];
    if (node.localName === 'grpSp') {
      const xf = kid(kid(node, 'grpSpPr'), 'xfrm');
      const off = kid(xf, 'off');
      const ext = kid(xf, 'ext');
      if (off && ext) return { x: off.getAttribute('x') / EMU, y: off.getAttribute('y') / EMU, w: ext.getAttribute('cx') / EMU, h: ext.getAttribute('cy') / EMU, rot: '' };
    }
    return { x, y, w: Math.max(...b.map((q) => q.x + q.w)) - x, h: Math.max(...b.map((q) => q.y + q.h)) - y, rot: parts.length === 1 ? parts[0].style.transform : '' };
  }
  function pick(id) {
    picked = id;
    if (id === null) frame.remove(); else { wrap.append(frame); placeFrame(); }
    ctx.selection();
  }
  function placeFrame(b = picked === null || !page ? null : boxOf(picked)) {
    if (!b) return;
    const s = scale();
    Object.assign(frame.style, { left: `${b.x * s}px`, top: `${b.y * s}px`, width: `${b.w * s}px`, height: `${b.h * s}px`, transform: b.rot || '' });
    frame.classList.toggle('fixed', fixed(nodes[picked]));
    frame.classList.toggle('turned', !!b.rot);
  }

  wrap.addEventListener('mousedown', (e) => {
    if (e.button !== 0 || !page) return;
    const handle = e.target.closest('.shape-frame i')?.dataset.h;
    if (handle) { drag(e, handle); return; }
    if (e.target === frame) { finish(); if (picked !== null) drag(e, null); return; }
    if (text?.host.contains(e.target)) return;
    const host = e.target.closest('[data-tx]');
    const shape = e.target.closest('.el[data-s]');
    finish();
    if (!shape) { pick(null); main.focus({ preventScroll: true }); return; }
    const id = +shape.dataset.s;
    // Clicking on words starts typing there; clicking elsewhere on an object selects it.
    const onWords = host && (e.target.closest('[data-p]') || host.dataset.prompt || e.detail > 1);
    if (onWords) { pick(id); editText(host); if (host.dataset.prompt) e.preventDefault(); return; }
    e.preventDefault();
    main.focus({ preventScroll: true });
    pick(id);
    drag(e, null);
  });
  wrap.addEventListener('dblclick', (e) => {
    if (text || picked === null) return;
    const host = page.querySelector(`.el[data-s="${picked}"] [data-tx]`);
    if (host && e.target.closest('.shape-frame, .el')) editText(host);
  });

  function drag(e, handle) {
    const node = nodes[picked];
    const from = boxOf(picked);
    if (!from || fixed(node)) return;
    e.preventDefault();
    const s = scale();
    const at = { x: e.clientX, y: e.clientY };
    let box = null;
    const onMove = (m) => {
      const dx = (m.clientX - at.x) / s;
      const dy = (m.clientY - at.y) / s;
      if (!box && Math.hypot(dx, dy) * s < 4) return;
      box = { ...from };
      if (!handle) { box.x += dx; box.y += dy; }
      else {
        if (handle.includes('e')) box.w = Math.max(8, from.w + dx);
        if (handle.includes('s')) box.h = Math.max(8, from.h + dy);
        if (handle.includes('w')) { box.w = Math.max(8, from.w - dx); box.x = from.x + from.w - box.w; }
        if (handle.includes('n')) { box.h = Math.max(8, from.h - dy); box.y = from.y + from.h - box.h; }
        // Corners keep the proportions of pictures; hold Shift to do the same for anything.
        if (handle.length === 2 && (node.localName === 'pic') !== m.shiftKey && from.w && from.h) {
          const k = Math.max(box.w / from.w, box.h / from.h);
          if (handle.includes('w')) box.x = from.x + from.w - from.w * k;
          if (handle.includes('n')) box.y = from.y + from.h - from.h * k;
          box.w = from.w * k;
          box.h = from.h * k;
        }
      }
      placeFrame(box);
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      if (box) resize(node, box);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  }
  function resize(node, b) {
    change(() => setBox(node, { x: b.x * EMU, y: b.y * EMU, w: b.w * EMU, h: b.h * EMU }), { select: node });
  }

  // ---------- Typing ----------
  function editText(host) {
    if (!nodes[+host.dataset.tx]) return;
    host.contentEditable = 'true';
    host.spellcheck = true;
    host.querySelectorAll('[data-p]').forEach((p) => {
      if (!kids(nodes[+p.dataset.p]).every((c) => ['pPr', 'r', 'br', 'fld', 'endParaRPr'].includes(c.localName))) p.contentEditable = 'false';
    });
    if (host.dataset.prompt) { host.dataset.hint = host.dataset.prompt; delete host.dataset.prompt; }
    document.execCommand('defaultParagraphSeparator', false, 'p');
    text = { host, snap: snapshotText(host, nodes), range: null, start: JSON.stringify(host.innerHTML) };
    host.addEventListener('input', onInput);
    host.focus({ preventScroll: true });
    if (host.dataset.hint) {
      const r = document.createRange();
      r.selectNodeContents(host.querySelector('p') || host);
      r.collapse(false);
      restoreSelection(r);
    }
    frame.classList.add('typing');
    ctx.selection();
  }
  const textChanged = () => text && JSON.stringify(text.host.innerHTML) !== text.start;
  function onInput() {
    // A new line in a list shows its bullet straight away.
    const ps = Array.from(text.host.querySelectorAll('p[data-p]'));
    ps.forEach((p, i) => {
      const bul = ps[i - 1]?.dataset.p === p.dataset.p && ps[i - 1].querySelector('.bul');
      if (bul && !p.querySelector('.bul')) p.prepend(bul.cloneNode(true));
    });
    finder.clear();
    ctx.changed();
  }
  const onSelect = () => {
    if (!text) return;
    const r = saveSelection(text.host);
    if (r) { text.range = r; ctx.selection(); }
  };
  document.addEventListener('selectionchange', onSelect);

  // Ends typing and writes the text to the slide. `keep` says what to show afterwards.
  function finish(keep = null, extra = null) {
    if (!text) { if (extra) change(extra, keep); return; }
    const { host, snap } = text;
    const changed = textChanged();
    const list = nodes;
    const node = picked === null ? null : nodes[picked];
    text = null;
    host.removeEventListener('input', onInput);
    host.contentEditable = 'false';
    frame.classList.remove('typing');
    if (document.activeElement === host) main.focus({ preventScroll: true });
    if (!changed && !extra) { if (host.dataset.hint) host.dataset.prompt = host.dataset.hint; return; }
    const txBody = list[+host.dataset.tx];
    change((root) => {
      if (changed) syncText(host, txBody, list, snap);
      extra?.(root, txBody);
    }, keep || { select: node });
  }

  function selectParas(host, at) {
    const ps = host.querySelectorAll('p');
    if (!at || !ps.length) return;
    const r = document.createRange();
    r.setStart(ps[Math.min(at[0], ps.length - 1)], 0);
    const end = ps[Math.min(at[1], ps.length - 1)];
    r.setEnd(end, end.childNodes.length);
    if (at[2]) r.collapse(false);
    restoreSelection(r);
  }
  // Changes whole paragraphs: the selected ones while typing, or all of an object's.
  function paraCommand(want) {
    const apply = (txBody, from, to) => {
      kids(txBody, 'p').slice(from, to + 1).forEach((p) => {
        const lvl = +(kid(p, 'pPr')?.getAttribute('lvl') || 0);
        setPara(p, want.shift ? { level: lvl + want.shift } : want);
      });
    };
    if (text) {
      const ps = Array.from(text.host.querySelectorAll('p'));
      const r = text.range;
      const hit = r ? ps.map((p, i) => (r.intersectsNode(p) ? i : -1)).filter((i) => i >= 0) : [];
      const from = hit[0] ?? 0;
      const to = hit[hit.length - 1] ?? ps.length - 1;
      const collapsed = !r || r.collapsed;
      const txBody = nodes[+text.host.dataset.tx];
      finish({ select: picked === null ? null : nodes[picked], tx: txBody, paras: [from, to, collapsed] }, () => apply(txBody, from, to));
      return;
    }
    const bodies = pickedBodies();
    if (bodies.length) change(() => bodies.forEach((b) => apply(b, 0, 1e6)), { select: nodes[picked] });
  }
  function pickedBodies() {
    if (picked === null) { ctx.toast('Click some text or an object on the slide first.'); return []; }
    if (fixed(nodes[picked])) { ctx.toast('Pitview can\'t change this kind of object.'); return []; }
    return Array.from(nodes[picked].getElementsByTagNameNS('*', 'txBody'));
  }

  // ---------- Commands ----------
  function command(name, value) {
    onSelect(); // selectionchange arrives late, so a quick shortcut would hit the old place
    if (name === 'undo') { step(past, future); return; }
    if (name === 'redo') { step(future, past); return; }
    if (['bold', 'italic', 'underline', 'strike', 'color', 'size', 'font'].includes(name)) {
      const whole = !text;
      if (whole) {
        const body = pickedBodies()[0];
        const host = body && hostOf(body);
        if (!host) return;
        editText(host);
        const r = document.createRange();
        r.selectNodeContents(host);
        text.range = r;
      }
      restoreSelection(text.range);
      formatText(name, value, { root: text.host, unit: 'px', pxScale: +(text.host.dataset.scale || 1) });
      text.range = saveSelection(text.host) || text.range;
      ctx.changed();
      if (whole) finish();
      return;
    }
    if (name === 'align') paraCommand({ align: value });
    else if (name === 'bullet' || name === 'number') paraCommand({ list: state()[name] ? 'none' : name });
    else if (name === 'indent') paraCommand({ shift: 1 });
    else if (name === 'outdent') paraCommand({ shift: -1 });
    else if (name === 'fill') {
      if (picked === null || nodes[picked].localName !== 'sp') { ctx.toast('Select a shape or text box first.'); return; }
      const node = nodes[picked];
      finish({ select: node }, () => setFill(node, value));
    } else if (name === 'textBox') {
      let box = null;
      const keep = {};
      finish(keep, (root) => {
        box = newTextBox(root, { x: W * EMU * 0.3, y: H * EMU * 0.42, w: W * EMU * 0.4, h: 369332 });
        keep.select = box;
        keep.tx = kid(box, 'txBody');
        keep.paras = [0, 0, true];
      });
    } else if (name === 'picture') addPicture();
    else if (name === 'objectDelete') deletePicked();
    else if (name === 'objectCopy') copyPicked();
    else if (name.startsWith('slide')) slideOp({ slideAdd: 'add', slideCopy: 'copy', slideDelete: 'delete', slideUp: 'up', slideDown: 'down' }[name]);
  }
  function deletePicked() {
    if (picked === null) { ctx.toast('Click an object on the slide first.'); return; }
    const node = nodes[picked];
    finish();
    change((root) => { if (removeShape(root, node)) ctx.toast('The animations on this slide used that object, so they were removed too. Undo brings both back.', 6000); });
  }
  function copyPicked() {
    const node = picked === null ? null : nodes[picked];
    if (!node) { ctx.toast('Click an object on the slide first.'); return; }
    const b = boxOf(picked);
    const plain = ['sp', 'pic', 'cxnSp'].includes(node.localName) || (node.localName === 'graphicFrame' && node.getElementsByTagNameNS('*', 'tbl').length);
    if (!plain) { ctx.toast('Pitview can\'t copy this kind of object.'); return; }
    const keep = {};
    finish(keep, (root) => {
      const copy = node.cloneNode(true);
      copy.getElementsByTagNameNS('*', 'cNvPr')[0].setAttribute('id', String(nextId(root)));
      node.parentNode.insertBefore(copy, node.nextSibling);
      setBox(copy, { x: (b.x + 16) * EMU, y: (b.y + 16) * EMU, w: b.w * EMU, h: b.h * EMU });
      keep.select = copy;
    });
  }

  function state() {
    const t = text ? textState() : {};
    const host = text?.host || (picked === null ? null : page?.querySelector(`.el[data-s="${picked}"] [data-tx]`));
    let p = null;
    if (text?.range) { const n = text.range.startContainer; p = (n.nodeType === 1 ? n : n.parentElement)?.closest('[data-p]'); }
    p ||= host?.querySelector('[data-p]');
    const run = p?.querySelector('[data-r]') || p?.querySelector('span:not(.bul)');
    const cs = !text && run ? getComputedStyle(run) : null;
    const k = +(host?.dataset.scale || 1);
    const px = t.px || (cs ? parseFloat(cs.fontSize) : 0);
    const bul = p?.querySelector('.bul')?.textContent;
    return {
      ...t,
      ...(cs ? { bold: +cs.fontWeight >= 600, italic: cs.fontStyle === 'italic', underline: /underline/.test(cs.textDecorationLine), font: cs.fontFamily.split(',')[0].replace(/"/g, '') } : {}),
      size: px ? Math.round((px * 0.75) / k * 2) / 2 : null,
      align: p?.style.textAlign || 'left',
      bullet: !!bul && !/^\(?\w+[.)]/.test(bul), number: !!bul && /^\(?\w+[.)]/.test(bul),
    };
  }

  main.addEventListener('keydown', (e) => {
    if (e.target === notesEl) return;
    if (text) {
      if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); const id = picked; finish(); if (id !== null && picked === null) pick(id); main.focus({ preventScroll: true }); }
      return;
    }
    const arrow = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0] }[e.key];
    if (picked !== null) {
      if (e.key === 'Delete' || e.key === 'Backspace') deletePicked();
      else if (e.key === 'Escape') pick(null);
      else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'd') copyPicked();
      else if (e.key === 'Enter' || e.key === 'F2') { const h = page.querySelector(`.el[data-s="${picked}"] [data-tx]`); if (h && !fixed(nodes[picked])) { editText(h); selectParas(h, [0, 1e6, false]); } }
      else if (arrow && !e.altKey && !fixed(nodes[picked])) {
        const b = boxOf(picked);
        const d = e.ctrlKey ? 1 : 8;
        resize(nodes[picked], { ...b, x: b.x + arrow[0] * d, y: b.y + arrow[1] * d });
      } else return;
      e.preventDefault();
      return;
    }
    if (e.key === 'PageDown' || e.key === 'ArrowDown' || e.key === 'ArrowRight') goTo(current + 1);
    else if (e.key === 'PageUp' || e.key === 'ArrowUp' || e.key === 'ArrowLeft') goTo(current - 1);
    else return;
    e.preventDefault();
  });

  // ---------- Find ----------
  const finder = new RangeFinder(wrap, 'p[data-p]');
  let hits = [];
  let at = -1;
  let query = '';
  function find(q) {
    finish();
    query = q;
    hits = [];
    at = -1;
    finder.clear();
    const needle = q.toLowerCase();
    if (!needle) return 0;
    pres.slides.forEach((s, i) => {
      let n = 0;
      for (const p of Array.from(s.root.getElementsByTagNameNS('*', 'p'))) {
        const t = Array.from(p.getElementsByTagNameNS('*', 't')).map((x) => x.textContent).join('').toLowerCase();
        for (let k = t.indexOf(needle); k >= 0; k = t.indexOf(needle, k + needle.length)) hits.push({ slide: i, n: n++ });
      }
    });
    return hits.length;
  }
  function findStep(d) {
    if (!hits.length) return -1;
    at = (at + d + hits.length) % hits.length;
    const want = at;
    (hits[at].slide === current ? drawing0 : goTo(hits[at].slide)).then(() => {
      if (want !== at || !finder.search(query)) return;
      finder.i = Math.min(hits[at].n, finder.ranges.length - 1);
      finder.step(0);
    });
    return at;
  }

  async function serialize() {
    const keepTyping = text ? { tx: nodes[+text.host.dataset.tx], select: picked === null ? null : nodes[picked], paras: caretPara() } : null;
    if (textChanged()) finish(keepTyping);
    keepNotes();
    while (jobs) await jobs;
    await drawing0;
    const { default: Zip } = await import('jszip');
    const out = new Zip();
    for (const [n, f] of Object.entries(zip.files)) if (!f.dir) out.file(n, await f.async('uint8array'), { createFolders: false });
    flush(out);
    await dropUnused(out, added);
    return zipBytes(out);
  }
  function caretPara() {
    const ps = Array.from(text.host.querySelectorAll('p'));
    const i = text.range ? ps.findIndex((p) => p.contains(text.range.startContainer)) : -1;
    return [Math.max(0, i), Math.max(0, i), true];
  }

  const status = () => `Editing · slide ${current + 1} of ${pres.slides.length}`;
  listThumbs();
  await draw();
  return {
    el, kind: 'ppt', editing: true, props,
    tools: ['slides', 'object', 'font', 'size', 'text', 'color', 'fill', 'align', 'list'],
    get status() { return status(); },
    canPrint: false,
    getZoom: () => zoom,
    setZoom(z) { zoom = z; size(); },
    fitZoom: () => 1,
    afterShow: fit,
    find, findStep, findCapped: false,
    command, toolbarState: state, serialize,
    get slide() { return current; },
    goTo,
    focus: () => main.focus({ preventScroll: true }),
    destroy() { document.removeEventListener('selectionchange', onSelect); near.disconnect(); ro.disconnect(); finder.clear(); disposePresentation(pres); },
  };
}

export { drawing };
