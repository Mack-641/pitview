// Shared by the Word and PowerPoint editors. Text is edited in the page with the browser's
// own editing. Every run of text carries data-r (the XML run it came from), so afterwards
// we can read a paragraph back as pieces: which run, what text, and what formatting changed.

import { pictureIn } from './picture.js';

const NONE = {};

function inlineFmt(el) {
  const out = {};
  const tag = el.localName;
  if (tag === 'b' || tag === 'strong') out.b = true;
  if (tag === 'i' || tag === 'em') out.i = true;
  if (tag === 'u') out.u = true;
  if (tag === 's' || tag === 'strike') out.s = true;
  if (tag === 'font' && el.getAttribute('color')) out.color = toHex(el.getAttribute('color'));
  const st = el.style;
  if (!st) return out;
  const w = st.fontWeight;
  if (w) out.b = w === 'bold' || w === 'bolder' || Number(w) >= 600;
  if (st.fontStyle) out.i = st.fontStyle !== 'normal';
  const deco = `${st.textDecorationLine || ''} ${st.textDecoration || ''}`;
  if (/underline/.test(deco)) out.u = true;
  if (/line-through/.test(deco)) out.s = true;
  const size = toPt(st.fontSize);
  if (size) out.size = size;
  const color = toHex(st.color);
  if (color) out.color = color;
  if (st.fontFamily) out.font = firstFont(st.fontFamily);
  return out;
}

export function toPt(v) {
  const m = /^([\d.]+)(pt|px)$/.exec(v || '');
  return m ? Math.round(m[1] * (m[2] === 'px' ? 0.75 : 1) * 100) / 100 : undefined;
}

export function toHex(v) {
  if (!v) return undefined;
  let m = /^#([0-9a-f]{6})$/i.exec(v);
  if (m) return m[1].toUpperCase();
  m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(v);
  if (m) return (m[1] + m[1] + m[2] + m[2] + m[3] + m[3]).toUpperCase();
  m = /^rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(v);
  return m ? [m[1], m[2], m[3]].map((n) => (+n).toString(16).padStart(2, '0')).join('').toUpperCase() : undefined;
}

export function firstFont(v) {
  return v.split(',')[0].trim().replace(/^["']|["']$/g, '') || undefined;
}

// Inline formatting in force at a node, nearest element first, up to its paragraph.
export function fmtAt(node, stop) {
  const out = {};
  for (let el = node.nodeType === 1 ? node : node.parentNode; el && el !== stop; el = el.parentNode) {
    const f = inlineFmt(el);
    for (const k of Object.keys(f)) {
      if (out[k] === undefined) out[k] = f[k];
      else if ((k === 'u' || k === 's') && f[k]) out[k] = true;
    }
  }
  return out;
}

// What changed between the formatting a run started with and what it has now.
export function diffFmt(base = NONE, now = NONE, knownRun = true) {
  const d = {};
  for (const k of ['b', 'i', 'u', 's']) {
    const was = base[k];
    const is = now[k];
    if (is === was) continue;
    if (is === undefined && !knownRun) continue;
    if (!is && was === undefined && is === undefined) continue;
    d[k] = !!is;
  }
  if (now.size && now.size !== base.size) d.size = now.size;
  if (now.color && now.color !== base.color) d.color = now.color;
  if (now.font && now.font !== base.font) d.font = now.font;
  return d;
}

const runOf = (node, p) => {
  for (let el = node.nodeType === 1 ? node : node.parentNode; el && el !== p; el = el.parentNode) {
    if (el.dataset?.r !== undefined) return +el.dataset.r;
  }
  return null;
};

// Reads a paragraph as [{ r, kind: 'text'|'br'|'atom', text, d }]. `bases` maps a run id to
// the formatting it was drawn with; `isBreak(r)` says whether a run is a line break itself.
export function readPieces(p, bases, isBreak = () => false) {
  const pieces = [];
  let lastRun = null;
  const push = (piece) => {
    const prev = pieces[pieces.length - 1];
    if (piece.kind === 'text' && prev?.kind === 'text' && prev.r === piece.r && JSON.stringify(prev.d) === JSON.stringify(piece.d)) prev.text += piece.text;
    else pieces.push(piece);
  };
  const walk = (node) => {
    for (const n of Array.from(node.childNodes)) {
      if (n.nodeType === 3) {
        const text = n.data.replace(/[​﻿]/g, '');
        if (!text) continue;
        const own = runOf(n, p);
        const r = own ?? lastRun;
        push({ r, kind: 'text', text, d: diffFmt(bases.get(r), fmtAt(n, p), own !== null) });
        if (own !== null) lastRun = own;
      } else if (n.nodeType === 1) {
        if (n.dataset.skip !== undefined) continue;
        if (n.dataset.put !== undefined) {     // added while editing: a picture or page number
          push({ r: lastRun, kind: 'new', id: n.dataset.put, w: +n.dataset.w || 0, h: +n.dataset.h || 0 });
        } else if (n.dataset.atom !== undefined) {
          lastRun = +n.dataset.r;
          push(n.dataset.w ? { r: lastRun, kind: 'atom', w: +n.dataset.w, h: +n.dataset.h } : { r: lastRun, kind: 'atom' });
        } else if (n.localName === 'br') {
          const own = runOf(n, p);
          if (own !== null && isBreak(own)) push({ r: own, kind: 'atom' });
          else push({ r: own ?? lastRun, kind: 'br', filler: true, d: {} });
        } else walk(n);
      }
    }
  };
  walk(p);
  // The browser keeps one extra <br> at the end of a line so it has a height.
  if (pieces.length && pieces[pieces.length - 1].filler) pieces.pop();
  // Text typed before any run takes the formatting of the first run after it.
  const first = pieces.find((x) => x.r !== null && x.r !== undefined)?.r ?? null;
  for (const x of pieces) if (x.r === null || x.r === undefined) x.r = first;
  return pieces;
}

// ---------- Commands ----------
export function saveSelection(root) {
  const s = window.getSelection();
  if (!s.rangeCount) return null;
  const r = s.getRangeAt(0);
  return root.contains(r.commonAncestorContainer) ? r.cloneRange() : null;
}

export function restoreSelection(range) {
  if (!range) return;
  const host = (range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement)?.closest('[contenteditable="true"]');
  if (host && !host.contains(document.activeElement)) host.focus({ preventScroll: true });
  const s = window.getSelection();
  s.removeAllRanges();
  s.addRange(range);
}

const EXEC = { bold: 'bold', italic: 'italic', underline: 'underline', strike: 'strikeThrough' };

// Formats the selected text. `pxScale` is page pixels per point-pixel (PowerPoint shrinks text to fit).
export function formatText(name, value, { pxScale = 1, unit = 'pt', root } = {}) {
  document.execCommand('styleWithCSS', false, true);
  if (EXEC[name]) document.execCommand(EXEC[name]);
  else if (name === 'color') document.execCommand('foreColor', false, value);
  else if (name === 'font') document.execCommand('fontName', false, value);
  else if (name === 'size') {
    // execCommand only knows sizes 1 to 7, so mark the text with 7 and then set the real size.
    document.execCommand('fontSize', false, '7');
    const size = unit === 'px' ? `${(value * 4 / 3) * pxScale}px` : `${value}pt`;
    root.querySelectorAll('[style*="xxx-large"], [style*="-webkit-xxx-large"], font[size="7"]').forEach((el) => { el.removeAttribute('size'); el.style.fontSize = size; });
  } else return false;
  return true;
}

// The formatting at the caret, for the toolbar.
export function textState() {
  const s = window.getSelection();
  if (!s.rangeCount) return {};
  const n = s.getRangeAt(0).startContainer;
  const el = n.nodeType === 1 ? n : n.parentElement;
  if (!el?.isConnected) return {};
  const cs = getComputedStyle(el);
  const q = (c) => { try { return document.queryCommandState(c); } catch { return false; } };
  return { bold: q('bold'), italic: q('italic'), underline: q('underline'), strike: q('strikeThrough'), font: firstFont(cs.fontFamily), px: parseFloat(cs.fontSize), color: toHex(cs.color), el };
}

// Pasting and dropping bring in plain text only, so no outside markup reaches the page.
export function guardInput(host, { onTab, onPicture } = {}) {
  host.addEventListener('paste', (e) => {
    e.preventDefault();
    e.stopPropagation();
    const pic = onPicture && !e.clipboardData?.types.includes('text/plain') && pictureIn(e.clipboardData);
    if (pic) { onPicture(pic); return; }
    const lines = (e.clipboardData?.getData('text/plain') || '').replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n');
    lines.forEach((line, i) => {
      if (i) document.execCommand('insertParagraph');
      if (line) document.execCommand('insertText', false, line);
    });
  });
  for (const t of ['dragstart', 'drop']) host.addEventListener(t, (e) => { if (t === 'dragstart' || !e.dataTransfer?.types?.includes('Files')) e.preventDefault(); });
  host.addEventListener('keydown', (e) => {
    if (e.key === 'Tab' && !e.ctrlKey && !e.altKey) {
      e.preventDefault();
      if (!onTab?.(e.shiftKey)) document.execCommand('insertText', false, '\t');
    }
  });
}

// ---------- Find without touching the text ----------
// The normal find wraps matches in <mark>, which would end up in the document being edited.
export class RangeFinder {
  constructor(root, blocks = 'p') { this.root = root; this.blocks = blocks; this.ranges = []; this.i = -1; this.capped = false; }

  search(q) {
    this.ranges = [];
    this.i = -1;
    this.capped = false;
    const needle = q.toLowerCase();
    if (needle) {
      for (const block of this.root.querySelectorAll(this.blocks)) {
        const nodes = [];
        let text = '';
        const tw = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
        for (let n = tw.nextNode(); n; n = tw.nextNode()) { nodes.push([text.length, n]); text += n.data; }
        const hay = text.toLowerCase();
        if (hay.length !== text.length) continue;
        const at = (pos, end) => {
          let k = nodes.length - 1;
          while (k > 0 && (end ? nodes[k][0] >= pos : nodes[k][0] > pos)) k--;
          return [nodes[k][1], pos - nodes[k][0]];
        };
        for (let p = hay.indexOf(needle); p >= 0; p = hay.indexOf(needle, p + needle.length)) {
          if (this.ranges.length >= 5000) { this.capped = true; break; }
          const r = document.createRange();
          r.setStart(...at(p, false));
          r.setEnd(...at(p + needle.length, true));
          this.ranges.push(r);
        }
      }
    }
    this.paint();
    return this.ranges.length;
  }

  paint() {
    if (!globalThis.CSS?.highlights) return;
    CSS.highlights.delete('pv-find');
    CSS.highlights.delete('pv-find-now');
    if (!this.ranges.length) return;
    CSS.highlights.set('pv-find', new Highlight(...this.ranges));
    if (this.i >= 0) {
      const h = new Highlight(this.ranges[this.i]);
      h.priority = 1;
      CSS.highlights.set('pv-find-now', h);
    }
  }

  step(d) {
    if (!this.ranges.length) return -1;
    this.i = (this.i + d + this.ranges.length) % this.ranges.length;
    this.paint();
    const n = this.ranges[this.i].startContainer;
    (n.nodeType === 1 ? n : n.parentElement)?.scrollIntoView({ block: 'center' });
    return this.i;
  }

  clear() { this.ranges = []; this.paint(); }
}
