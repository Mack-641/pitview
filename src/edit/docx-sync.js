// Writes edits made on the page back into a Word document's XML.
//
// The file's own XML stays the source of truth. Each paragraph, run and table row drawn on
// the page is numbered to match the XML it came from. Saving changes only the paragraphs
// that were edited, in place, so anything Pitview doesn't understand stays as it was.
import {
  kids, kid, attrOf, make, setNs, insertAfter, putOrdered, drop, cleanText, parseXml, serializeXml, readPart, addRel, setContentType, resolveTarget, relsPath,
} from './xml.js';
import { readPieces, fmtAt } from './richtext.js';
import { resizePicture } from './docx-parts.js';

const PPR = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'];
const RPR = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath', 'rPrChange'];

// ---------- Numbering the XML ----------
// Run content that is drawn as one thing each gets its own run, so a run is either text or
// a single object. Word treats the split runs exactly the same.
export function splitRuns(doc) {
  for (const r of Array.from(doc.getElementsByTagNameNS('*', 'r'))) {
    if (!isWord(r) || r.parentNode.localName === 'del') continue;
    const parts = kids(r).filter((c) => c.localName !== 'rPr');
    if (parts.length < 2) continue;
    const rPr = kid(r, 'rPr');
    let after = r;
    let prev = parts[0];
    for (const part of parts.slice(1)) {
      if (part.localName === 't' && prev.localName === 't') {
        prev.textContent += part.textContent;
        keepSpace(prev);
        part.remove();
        continue;
      }
      const next = r.cloneNode(false);
      if (rPr) next.append(rPr.cloneNode(true));
      next.append(part);
      prev = part;
      after = insertAfter(after.parentNode, next, after);
    }
  }
}

const isWord = (el) => /wordprocessingml/.test(el.namespaceURI || '');
const keepSpace = (t) => t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');

const contentRoot = (doc) => kid(doc.documentElement, 'body') || doc.documentElement; // headers have no body

// Walks the document the way docx-preview does and lists its parts in order. Given the
// renderer's model too, it tags each item so the page shows the same numbers.
export function indexBody(doc, model = null) {
  const ix = { p: [], r: [], t: [], tr: [], tc: [] };
  const tag = (m, kind, id) => { if (m) m.className = `${m.className || ''} pv-${kind}-${id}`.trim(); };
  const same = (m, n) => { if (m && m.length !== n) throw new Error('This document has a layout Pitview can\'t edit yet.'); };

  const run = (el, m) => { ix.r.push(el); tag(m, 'r', ix.r.length - 1); };
  // Items a paragraph-like element draws, with content controls flattened.
  const inlineItems = (el) => kids(el).flatMap((c) => {
    if (c.localName === 'sdt') return inlineItems(kid(c, 'sdtContent'));
    return ['r', 'hyperlink', 'smartTag', 'bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'oMath', 'oMathPara', 'ins', 'del'].includes(c.localName) ? [c] : [];
  });
  const inline = (el, m) => {
    const items = inlineItems(el);
    same(m, items.length);
    items.forEach((c, i) => {
      const mm = m?.[i];
      if (c.localName === 'r') run(c, mm);
      else if (c.localName === 'ins') inline(c, mm?.children);
      else if (c.localName === 'hyperlink' || c.localName === 'smartTag') {
        const inner = kids(c).filter((x) => x.localName === 'r' || (c.localName === 'smartTag' && x.localName === 'smartTag'));
        same(mm?.children, inner.length);
        inner.forEach((x, k) => { if (x.localName === 'r') run(x, mm?.children[k]); });
      }
    });
  };
  const para = (el, m) => { ix.p.push(el); tag(m, 'p', ix.p.length - 1); inline(el, m?.children); };
  const table = (el, m) => {
    ix.t.push(el);
    tag(m, 't', ix.t.length - 1);
    const rows = kids(el, 'tr');
    same(m?.children, rows.length);
    rows.forEach((tr, i) => {
      ix.tr.push(tr);
      const mr = m?.children[i];
      tag(mr, 'tr', ix.tr.length - 1);
      const cells = kids(tr, 'tc');
      same(mr?.children, cells.length);
      cells.forEach((tc, k) => {
        ix.tc.push(tc);
        const mc = mr?.children[k];
        tag(mc, 'tc', ix.tc.length - 1);
        const items = kids(tc).filter((c) => c.localName === 'p' || c.localName === 'tbl');
        same(mc?.children, items.length);
        items.forEach((c, n) => (c.localName === 'p' ? para : table)(c, mc?.children[n]));
      });
    });
  };
  const bodyItems = (el) => kids(el).flatMap((c) => {
    if (c.localName === 'sdt') return bodyItems(kid(c, 'sdtContent'));
    return ['p', 'tbl', 'altChunk'].includes(c.localName) ? [c] : [];
  });
  const items = bodyItems(contentRoot(doc));
  same(model, items.length);
  items.forEach((c, i) => {
    if (c.localName === 'p') para(c, model?.[i]);
    else if (c.localName === 'tbl') table(c, model?.[i]);
  });
  ix.field = fieldsOf(ix.r);
  return ix;
}

// Page numbers, dates and the like: a code that Word works out, with its last result. Maps
// each run of a result to { runs, result }, so the whole thing is kept or removed together.
const WORKED_OUT = /^\s*(PAGE|NUMPAGES|SECTION|SECTIONPAGES|DATE|TIME|CREATEDATE|SAVEDATE|PRINTDATE|FILENAME|AUTHOR|TITLE)\b/i;
function fieldsOf(runs) {
  const map = new Map();
  const open = [];
  for (const r of runs) {
    const c = contentOf(r);
    const type = c?.localName === 'fldChar' ? attrOf(c, 'fldCharType') : null;
    if (type === 'begin') open.push({ runs: [], result: [], code: '', shown: false, home: r.parentNode });
    for (const f of open) {
      f.runs.push(r);
      if (r.parentNode !== f.home) f.split = true;
    }
    const f = open[open.length - 1];
    if (!f) continue;
    if (type === 'separate') f.shown = true;
    else if (type === 'end') {
      open.pop();
      if (!open.length && !f.split && WORKED_OUT.test(f.code)) for (const x of f.result) map.set(x, f);
    } else if (c?.localName === 'instrText') f.code += c.textContent;
    else if (f.shown) f.result.push(r);
  }
  return map;
}

const contentOf = (r) => kids(r).find((c) => c.localName !== 'rPr') || null;
export const isLineBreak = (r) => { const c = contentOf(r); return c?.localName === 'br' && !/page|column/.test(attrOf(c, 'type') || ''); };
export const isTextRun = (r) => { const c = contentOf(r); return !c || c.localName === 't'; };

// ---------- Formatting ----------
const toggle = (like, name, on) => { const el = make(like, name); if (!on) setNs(el, 'val', '0'); return el; };

function formatRun(r, d) {
  if (!Object.keys(d).length) return;
  let rPr = kid(r, 'rPr');
  if (!rPr) { rPr = make(r, 'rPr'); r.insertBefore(rPr, r.firstChild); }
  const put = (el) => putOrdered(rPr, el, RPR);
  if (d.b !== undefined) { put(toggle(r, 'b', d.b)); put(toggle(r, 'bCs', d.b)); }
  if (d.i !== undefined) { put(toggle(r, 'i', d.i)); put(toggle(r, 'iCs', d.i)); }
  if (d.s !== undefined) put(toggle(r, 'strike', d.s));
  if (d.u !== undefined) put(setNs(make(r, 'u'), 'val', d.u ? 'single' : 'none'));
  if (d.color) put(setNs(make(r, 'color'), 'val', d.color));
  if (d.size) for (const n of ['sz', 'szCs']) put(setNs(make(r, n), 'val', Math.round(d.size * 2)));
  if (d.font) {
    const f = make(r, 'rFonts');
    for (const a of ['ascii', 'hAnsi', 'cs', 'eastAsia']) setNs(f, a, d.font);
    put(f);
  }
}

function setText(r, text) {
  for (const c of kids(r)) if (c.localName !== 'rPr') c.remove();
  cleanText(text).split('\t').forEach((part, i) => {
    if (i) r.append(make(r, 'tab'));
    if (part) {
      const t = make(r, 't');
      t.textContent = part;
      keepSpace(t);
      r.append(t);
    }
  });
}

// ---------- Paragraph settings kept as data-* on the page ----------
export const P_ATTRS = ['style', 'jc', 'list', 'ilvl', 'ind'];

function formatPara(p, el, lists) {
  const { style, jc, list, ilvl } = el.dataset;
  if (![style, jc, list, ilvl].some((v) => v !== undefined)) return;
  let pPr = kid(p, 'pPr');
  if (!pPr) { pPr = make(p, 'pPr'); p.insertBefore(pPr, p.firstChild); }
  const put = (node) => putOrdered(pPr, node, PPR);
  if (style !== undefined) {
    if (style) put(setNs(make(p, 'pStyle'), 'val', style)); else drop(pPr, 'pStyle');
  }
  if (jc !== undefined) put(setNs(make(p, 'jc'), 'val', jc));
  if (list !== undefined || ilvl !== undefined) {
    const old = kid(pPr, 'numPr');
    const numId = list === 'none' ? '0' : list ? lists[list] : attrOf(kid(old, 'numId'), 'val');
    if (numId !== null && numId !== undefined) {
      const n = make(p, 'numPr');
      n.append(setNs(make(p, 'ilvl'), 'val', ilvl ?? attrOf(kid(old, 'ilvl'), 'val') ?? '0'), setNs(make(p, 'numId'), 'val', numId));
      put(n);
      if (list) drop(pPr, 'ind'); // the list's own indent applies
    }
  }
}

// ---------- Page → XML ----------
export const blockId = (el) => (el.dataset?.p === undefined ? null : +el.dataset.p);

export function signature(el, bases, breaks) {
  return JSON.stringify([P_ATTRS.map((a) => el.dataset[a]), readPieces(el, bases, breaks)]);
}

// Formatting each run was drawn with, to compare against later.
export function readBases(root) {
  const bases = new Map();
  root.querySelectorAll('[data-r]').forEach((el) => {
    let deep = el;
    while (deep.firstChild?.nodeType === 1) deep = deep.firstChild;
    bases.set(+el.dataset.r, fmtAt(deep, el.closest('[data-p]')));
  });
  return bases;
}

// root: the page; doc: a fresh copy of the XML; snap: { bases, sigs, runs, paras } taken
// when editing began; lists: numbering ids for new bullet and number lists; build: makes the
// runs for something added while editing.
export function syncDocument(root, doc, snap, lists = {}, build = () => []) {
  const ix = indexBody(doc);
  const breaks = (r) => isLineBreak(ix.r[r]);
  const hosts = Array.from(root.querySelectorAll('[data-host]'));

  // 1. Table rows: remove the ones deleted on the page, add the new ones.
  const rowOf = new Map();
  const seenRows = new Set();
  const seenTables = new Set(Array.from(root.querySelectorAll('[data-t]')).map((t) => +t.dataset.t));
  root.querySelectorAll('[data-tr]').forEach((row) => {
    const id = +row.dataset.tr;
    if (!seenRows.has(id)) { seenRows.add(id); rowOf.set(row, ix.tr[id]); return; }
    const copy = ix.tr[id].cloneNode(true);
    for (const x of Array.from(copy.getElementsByTagNameNS('*', 'vMerge'))) if (attrOf(x, 'val') === 'restart') x.remove();
    for (const tc of kids(copy, 'tc')) {
      const ps = kids(tc, 'p');
      const keep = ps[0];
      for (const c of kids(tc)) if (c.localName !== 'tcPr' && c !== keep) c.remove();
      if (keep) for (const c of kids(keep)) if (c.localName !== 'pPr') c.remove();
      if (keep) drop(kid(keep, 'pPr') || keep, 'sectPr');
    }
    const prev = rowOf.get(row.previousElementSibling) || ix.tr[id];
    insertAfter(prev.parentNode, copy, prev);
    rowOf.set(row, copy);
  });
  snap.rows.forEach((id) => {
    const tr = ix.tr[id];
    if (seenRows.has(id)) return;
    const tbl = tr.parentNode;
    tr.remove();
    if (tbl && !kid(tbl, 'tr')) tbl.remove();
  });
  snap.tables.forEach((id) => { if (!seenTables.has(id)) ix.t[id].remove(); });

  // 2. Match every paragraph on the page with one in the XML, creating those that are new.
  const list = [];              // { el, x, id, fresh }
  const used = new Set();
  const inDoc = (node) => doc.documentElement.contains(node);
  const runId = new Map(ix.r.map((r, i) => [r, i]));
  const known = new Set(ix.p);
  const walkBlocks = (dom, xmlTc, start = null) => {
    let cursor = start;
    for (const el of Array.from(dom.childNodes)) {
      if (el.nodeType === 3 ? !el.data.trim() : el.localName === 'colgroup') continue;
      if (el.nodeType === 1 && el.localName === 'table') {
        for (const row of el.querySelectorAll(':scope > tr, :scope > tbody > tr')) {
          const xr = rowOf.get(row);
          if (!xr) continue;
          const tcs = kids(xr, 'tc');
          Array.from(row.children).filter((c) => c.dataset.tc !== undefined).forEach((td, i) => { if (tcs[i]) walkBlocks(td, tcs[i]); });
        }
        if (el.dataset.t !== undefined && inDoc(ix.t[+el.dataset.t])) cursor = ix.t[+el.dataset.t];
        continue;
      }
      let block = el;
      if (el.nodeType === 3 || !/^(p|div)$/.test(el.localName)) {
        if (el.nodeType === 1 && el.dataset.skip !== undefined) continue;
        // Loose text can appear if the browser removed the paragraph around it.
        block = document.createElement('p');
        block.append(el.cloneNode(true));
        if (!block.textContent.trim()) continue;
      }
      const id = blockId(block);
      const own = id === null ? null : ix.p[id];
      let x;
      let fresh = false;
      if (own && !used.has(id) && inDoc(own) && (!xmlTc || own.parentNode === xmlTc || xmlTc.contains(own))) {
        x = own;
        used.add(id);
      } else {
        const blank = xmlTc && !cursor ? kids(xmlTc, 'p').find((p) => !known.has(p)) : null;
        if (blank) x = blank; // the paragraph of a newly added row
        else {
          const model = own || (cursor?.localName === 'p' ? cursor : null);
          x = make(doc.documentElement, 'p');
          const pPr = model && kid(model, 'pPr');
          if (pPr) {
            const copy = pPr.cloneNode(true);
            drop(copy, 'sectPr');
            x.append(copy);
          }
          const body = contentRoot(doc);
          if (cursor) insertAfter(cursor.parentNode, x, cursor);
          else if (xmlTc) insertAfter(xmlTc, x, kid(xmlTc, 'tcPr'));
          else body.insertBefore(x, body.firstChild);
          // A section ends at its last paragraph, so its settings move to the new one.
          const sect = cursor?.localName === 'p' && kid(kid(cursor, 'pPr'), 'sectPr');
          if (sect) {
            if (!kid(x, 'pPr')) x.insertBefore(make(x, 'pPr'), x.firstChild);
            putOrdered(kid(x, 'pPr'), sect, PPR);
          }
        }
        fresh = true;
      }
      list.push({ el: block, x, id, fresh });
      cursor = x;
    }
    return cursor;
  };
  let last = null;
  for (const host of hosts) last = walkBlocks(host, null, last);

  for (const b of list) {
    b.same = !b.fresh && snap.sigs.get(b.id) === signature(b.el, snap.bases, breaks);
    b.pieces = b.same ? null : readPieces(b.el, snap.bases, breaks);
  }
  const top = (node, p) => { let n = node; while (n.parentNode !== p) n = n.parentNode; return n; };
  const paraOf = (node) => { let n = node?.parentNode; while (n && n.localName !== 'p') n = n.parentNode; return n; };

  // 3. A paragraph split in two: the second half takes everything after the split,
  // including the things that aren't drawn (bookmarks, field codes).
  list.forEach((b, i) => {
    if (!b.fresh || !b.pieces) return;
    const from = list.slice(0, i).reverse().find((a) => a.id === b.id && inDoc(a.x));
    const first = b.pieces.find((p) => p.r !== null && p.kind !== 'new');
    if (!from || !first) return;
    const node = ix.r[first.r];
    if (!node || paraOf(node) !== from.x) return;
    const shared = from.pieces?.some((p) => p.r === first.r);
    let at = top(node, from.x);
    if (at !== node && (shared || node.previousElementSibling)) {
      // The split is inside a link: both halves stay links.
      const shell = at.cloneNode(false);
      for (let n = shared ? node.nextSibling : node; n;) { const nx = n.nextSibling; shell.append(n); n = nx; }
      insertAfter(from.x, shell, at);
      if (!shell.firstChild) shell.remove();
      at = at.nextSibling;
    } else if (shared) at = at.nextSibling;
    for (let n = at; n;) { const nx = n.nextSibling; b.x.append(n); n = nx; }
  });

  // 4. Paragraphs gone from the page: joined to another one, or deleted.
  const runHome = new Map();
  for (const b of list) for (const p of b.pieces || []) if (p.r !== null && p.kind !== 'new' && !runHome.has(p.r)) runHome.set(p.r, b);
  for (const id of snap.paras) {
    const x = ix.p[id];
    if (used.has(id) || !inDoc(x)) continue;
    const mine = Array.from(x.getElementsByTagNameNS('*', 'r')).map((r) => runId.get(r)).filter((r) => r !== undefined);
    const home = mine.map((r) => runHome.get(r)).find(Boolean);
    if (home && home.x !== x) {
      for (const c of kids(x)) if (c.localName !== 'pPr') home.x.append(c);
      if (kid(kid(x, 'pPr'), 'sectPr')) continue;
      x.remove();
      continue;
    }
    let depth = 0;
    for (const f of Array.from(x.getElementsByTagNameNS('*', 'fldChar'))) {
      const t = attrOf(f, 'fldCharType');
      depth += t === 'begin' ? 1 : t === 'end' ? -1 : 0;
    }
    // Keep (emptied) a paragraph that ends a section or holds one end of a field.
    if (depth || kid(kid(x, 'pPr'), 'sectPr')) {
      for (const r of mine) if (snap.runs.has(r)) ix.r[r].remove();
    } else x.remove();
  }

  // 5. Text and formatting of each edited paragraph.
  const placed = new Set();
  for (const b of list) {
    if (b.same) {
      for (const r of Array.from(b.x.getElementsByTagNameNS('*', 'r'))) placed.add(r);
      continue;
    }
    let cur = null;        // the last run written
    const shells = new Map();
    const place = (node, like) => {
      const wrap = like && paraOf(like) ? top(like, paraOf(like)) : null;
      if (cur && cur.parentNode !== b.x && like && cur.parentNode === like.parentNode) return insertAfter(cur.parentNode, node, cur);
      const anchor = cur ? top(cur, b.x) : kid(b.x, 'pPr');
      if (wrap && wrap !== like && wrap.localName === 'hyperlink' && paraOf(like) !== b.x) {
        let shell = shells.get(wrap);
        if (!shell) { shell = wrap.cloneNode(false); shells.set(wrap, shell); insertAfter(b.x, shell, anchor); }
        shell.append(node);
        return node;
      }
      return insertAfter(b.x, node, anchor);
    };
    for (const piece of b.pieces) {
      const src = piece.r === null ? null : ix.r[piece.r];
      let node;
      if (piece.kind === 'new') {
        for (const made of build(piece, b.x, src && kid(src, 'rPr'))) { place(made, src); placed.add(made); cur = made; }
        continue;
      }
      if (piece.kind === 'atom') {
        if (!src || placed.has(src)) continue;
        node = src;
        if (paraOf(src) !== b.x) place(node, src);
        if (piece.w) resizePicture(src, piece.w, piece.h);
      } else {
        const reuse = src && !placed.has(src) && isTextRun(src) && piece.kind === 'text';
        if (reuse) {
          node = src;
          if (paraOf(src) !== b.x) place(node, src);
        } else {
          node = make(b.x, 'r');
          const rPr = src ? kid(src, 'rPr') : kid(kid(b.x, 'pPr'), 'rPr');
          if (rPr) {
            const copy = (src?.pvRPr || rPr).cloneNode(true);
            for (const n of ['ins', 'del', 'moveFrom', 'moveTo', 'rPrChange']) drop(copy, n);
            node.append(copy);
          }
          place(node, src);
        }
        if (reuse) src.pvRPr = kid(src, 'rPr')?.cloneNode(true) || make(src, 'rPr');
        if (piece.kind === 'br') node.append(make(node, 'br'));
        else if (!reuse || Object.keys(piece.d).length || contentText(node) !== piece.text) setText(node, piece.text);
        formatRun(node, piece.d);
      }
      placed.add(node);
      cur = node;
    }
    formatPara(b.x, b.el, lists);
  }
  // Runs that were drawn but are no longer anywhere on the page were deleted.
  for (const id of snap.runs) {
    const r = ix.r[id];
    if (placed.has(r) || !inDoc(r)) continue;
    const field = ix.field.get(r);
    if (field && !field.result.some((x) => placed.has(x))) for (const x of field.runs) x.remove();
    const wrap = r.parentNode;
    if (!wrap) continue;
    r.remove();
    if (wrap.localName === 'hyperlink' && !kid(wrap, 'r')) wrap.remove();
  }

  // 6. Word needs a paragraph at the end of every cell and in every content control.
  for (const tc of Array.from(doc.getElementsByTagNameNS('*', 'tc'))) {
    if (!isWord(tc)) continue;
    // Bookmarks and the like may follow the last paragraph; those cells are fine as they are.
    const last = kids(tc).filter((c) => ['p', 'tbl', 'sdt', 'altChunk'].includes(c.localName)).pop();
    if (!last || last.localName === 'tbl') tc.append(make(tc, 'p'));
  }
  for (const c of Array.from(doc.getElementsByTagNameNS('*', 'sdtContent'))) {
    if (!kids(c).length && ['body', 'tc'].includes(c.parentNode.parentNode?.localName)) c.append(make(c, 'p'));
  }
  return doc;
}

function contentText(r) {
  return kids(r, 't').map((t) => t.textContent).join('');
}

// ---------- Styles and lists the document may not have yet ----------
const HEADINGS = {
  Heading1: ['heading 1', 32, '2F5496', 240, 0], Heading2: ['heading 2', 26, '2F5496', 40, 1], Heading3: ['heading 3', 24, '1F3763', 40, 2], Title: ['Title', 56, '', 0, null],
};

// Paragraph styles for the toolbar: [{ id, name }], with the common ones always offered.
export function listStyles(stylesDoc) {
  const out = [];
  for (const s of kids(stylesDoc?.documentElement, 'style')) {
    if (attrOf(s, 'type') !== 'paragraph') continue;
    const id = attrOf(s, 'styleId');
    const name = attrOf(kid(s, 'name'), 'val') || id;
    const isDefault = attrOf(s, 'default') === '1' || attrOf(s, 'default') === 'true';
    if (kid(s, 'semiHidden') && !isDefault) continue;
    out.push({ id, name, isDefault });
  }
  const pretty = (n) => (/^heading (\d)$/i.test(n) ? `Heading ${n.slice(-1)}` : n);
  for (const s of out) s.label = pretty(s.name);
  for (const [id, [name]] of Object.entries(HEADINGS)) {
    if (!out.some((s) => s.name.toLowerCase() === name.toLowerCase())) out.push({ id, name, label: pretty(name), missing: true });
  }
  const rank = (s) => (s.isDefault ? 0 : /^title$/i.test(s.name) ? 1 : /^heading \d$/i.test(s.name) ? 2 + +s.name.slice(-1) : /^subtitle$/i.test(s.name) ? 12 : 20);
  return out.sort((a, b) => rank(a) - rank(b) || a.label.localeCompare(b.label)).slice(0, 60);
}

export function addStyle(stylesDoc, id) {
  const root = stylesDoc.documentElement;
  if (kids(root, 'style').some((s) => attrOf(s, 'styleId') === id)) return;
  const [name, size, color, before, level] = HEADINGS[id];
  const normal = kids(root, 'style').find((s) => attrOf(s, 'type') === 'paragraph' && attrOf(s, 'default') === '1');
  const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const frag = parseXml(`<w:style xmlns:w="${ns}" w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/>${normal ? `<w:basedOn w:val="${attrOf(normal, 'styleId')}"/><w:next w:val="${attrOf(normal, 'styleId')}"/>` : ''}<w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="${before}" w:after="${level === null ? 120 : 0}"/>${level === null ? '' : `<w:outlineLvl w:val="${level}"/>`}</w:pPr><w:rPr><w:b/>${color ? `<w:color w:val="${color}"/>` : ''}<w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr></w:style>`);
  root.append(root.ownerDocument.importNode(frag.documentElement, true));
}

// Makes sure the document has the bullet or number list asked for; returns its numId.
export async function addList(zip, docPath, kind) {
  const rels = await readPart(zip, relsPath(docPath));
  const rel = kids(rels?.documentElement, 'Relationship').find((r) => /\/numbering$/.test(r.getAttribute('Type')));
  let path = rel && resolveTarget(docPath, rel.getAttribute('Target'));
  const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  let doc = path && await readPart(zip, path);
  if (!doc) {
    path = `${docPath.slice(0, docPath.lastIndexOf('/') + 1)}numbering.xml`;
    doc = parseXml(`<w:numbering xmlns:w="${ns}"/>`);
    await addRel(zip, docPath, 'numbering', 'numbering.xml');
    await setContentType(zip, path, 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml');
  }
  const root = doc.documentElement;
  const next = (name, attr) => Math.max(0, ...kids(root, name).map((n) => +attrOf(n, attr) || 0)) + 1;
  const absId = next('abstractNum', 'abstractNumId');
  const numId = next('num', 'numId');
  const bullets = ['•', '◦', '▪'];
  const formats = ['decimal', 'lowerLetter', 'lowerRoman'];
  let lvls = '';
  for (let i = 0; i < 9; i++) {
    lvls += `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${kind === 'bullet' ? 'bullet' : formats[i % 3]}"/><w:lvlText w:val="${kind === 'bullet' ? bullets[i % 3] : `%${i + 1}.`}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
  }
  const abs = parseXml(`<w:abstractNum xmlns:w="${ns}" w:abstractNumId="${absId}"><w:multiLevelType w:val="hybridMultilevel"/>${lvls}</w:abstractNum>`).documentElement;
  const num = parseXml(`<w:num xmlns:w="${ns}" w:numId="${numId}"><w:abstractNumId w:val="${absId}"/></w:num>`).documentElement;
  root.insertBefore(doc.importNode(abs, true), kid(root, 'num') || kid(root, 'numIdMacAtCleanup'));
  root.insertBefore(doc.importNode(num, true), kid(root, 'numIdMacAtCleanup'));
  zip.file(path, serializeXml(doc));
  return String(numId);
}
