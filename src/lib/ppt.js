// PowerPoint 97-2003 (.ppt) reader. It reads the binary records ([MS-PPT] and the Office
// drawing format [MS-ODRAW]) and returns a plain model of slides, shapes, text and pictures
// that ppt-render.js draws. Files can be hostile, so every length is checked against its
// parent record and the work per file is capped.
import { readCfb } from './cfb.js';

export class PptError extends Error {
  constructor(code, message) { super(message); this.code = code; }
}

const MAX_SLIDES = 2000;
const MAX_SHAPES = 3000;     // per slide, groups included
const MAX_DEPTH = 24;        // nested containers
const MAX_TEXT = 200000;     // characters in one text block
const MAX_PERSIST = 200000;

const T = {
  Document: 0x03e8, DocumentAtom: 0x03e9, Slide: 0x03ee, SlideAtom: 0x03ef, Notes: 0x03f0,
  Environment: 0x03f2, SlidePersistAtom: 0x03f3, MainMaster: 0x03f8, SSSlideInfoAtom: 0x03f9,
  PPDrawingGroup: 0x040b, PPDrawing: 0x040c, ColorSchemeAtom: 0x07f0, FontCollection: 0x07d5,
  OutlineTextRefAtom: 0x0f9e, TextHeaderAtom: 0x0f9f, TextCharsAtom: 0x0fa0, StyleTextPropAtom: 0x0fa1,
  TextBytesAtom: 0x0fa8, FontEntityAtom: 0x0fb7, SlideListWithText: 0x0ff0, UserEditAtom: 0x0ff5,
  CurrentUserAtom: 0x0ff6, PersistDirectoryAtom: 0x1772, PlaceholderAtom: 0x0bc3, CryptSession: 0x2f14,
  DggContainer: 0xf000, BStoreContainer: 0xf001, DgContainer: 0xf002, SpgrContainer: 0xf003,
  SpContainer: 0xf004, FSGR: 0xf009, FSP: 0xf00a, OPT: 0xf00b, ClientTextbox: 0xf00d,
  ChildAnchor: 0xf00f, ClientAnchor: 0xf010, ClientData: 0xf011, FBSE: 0xf007, TertiaryOPT: 0xf122,
};

// ---------- Records ----------
class Stream {
  constructor(bytes) {
    this.b = bytes;
    this.dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }
  // A record header at off, or null when it does not fit inside [off, limit).
  rec(off, limit = this.b.length) {
    if (off < 0 || off + 8 > limit) return null;
    const vi = this.dv.getUint16(off, true);
    const len = this.dv.getUint32(off + 4, true);
    if (len > limit - off - 8) return null;
    return { ver: vi & 0xf, inst: vi >> 4, type: this.dv.getUint16(off + 2, true), len, start: off + 8, end: off + 8 + len, off };
  }
  *kids(r) {
    let o = r.start;
    while (o + 8 <= r.end) {
      const k = this.rec(o, r.end);
      if (!k) return;
      yield k;
      o = k.end;
    }
  }
  kid(r, type) {
    for (const k of this.kids(r)) if (k.type === type) return k;
    return null;
  }
  u8(o) { return o < this.b.length ? this.b[o] : 0; }
  u16(o) { return o + 2 <= this.b.length ? this.dv.getUint16(o, true) : 0; }
  i16(o) { return o + 2 <= this.b.length ? this.dv.getInt16(o, true) : 0; }
  u32(o) { return o + 4 <= this.b.length ? this.dv.getUint32(o, true) : 0; }
  i32(o) { return o + 4 <= this.b.length ? this.dv.getInt32(o, true) : 0; }
}

// ---------- Entry ----------
export function readPpt(input) {
  let cfb;
  try { cfb = readCfb(input); } catch { throw new PptError('not-ppt', 'This file is damaged or is not a PowerPoint file.'); }
  if (cfb.has('EncryptedPackage') || cfb.has('EncryptedSummary')) throw new PptError('encrypted', 'This presentation is protected with a password.');
  if (!cfb.has('PowerPoint Document')) {
    if (cfb.has('PP40') || cfb.has('Header')) throw new PptError('old-ppt', 'This presentation was saved by PowerPoint 95 or older, which LiteOffice can\'t read.');
    throw new PptError('not-ppt', 'This file is not a PowerPoint presentation.');
  }
  const s = new Stream(cfb.read('PowerPoint Document'));
  const persist = readPersist(s, cfb);
  const at = (id) => {
    const off = persist?.get(id);
    return off === undefined ? null : s.rec(off);
  };

  let docRec = persist?.docRef !== undefined ? at(persist.docRef) : null;
  if (!docRec || docRec.type !== T.Document) docRec = scanTop(s, T.Document)[0] || null;
  if (!docRec) throw new PptError('corrupt', 'This presentation is damaged: its main record is missing.');

  const docAtom = s.kid(docRec, T.DocumentAtom);
  let width = 960, height = 540;
  if (docAtom && docAtom.len >= 8) {
    const w = s.i32(docAtom.start) / 6, h = s.i32(docAtom.start + 4) / 6;
    if (w >= 50 && h >= 50 && w <= 20000 && h <= 20000) { width = w; height = h; }
  }
  const fonts = readFonts(s, docRec);
  const blips = readBlipStore(s, docRec, cfb);

  // SlideListWithText: instance 0 = slides, 1 = masters, 2 = notes.
  const lists = { 0: [], 1: [], 2: [] };
  for (const k of s.kids(docRec)) {
    if (k.type !== T.SlideListWithText || !(k.inst in lists)) continue;
    let cur = null;
    for (const a of s.kids(k)) {
      if (a.type === T.SlidePersistAtom && a.len >= 16) {
        cur = { persistId: s.u32(a.start), slideId: s.u32(a.start + 12), texts: [] };
        lists[k.inst].push(cur);
        if (lists[k.inst].length > MAX_SLIDES) break;
      } else if (cur && a.type === T.TextHeaderAtom) {
        cur.texts.push({ textType: s.u32(a.start), text: '', style: null });
      } else if (cur && cur.texts.length) {
        const t = cur.texts[cur.texts.length - 1];
        if (a.type === T.TextCharsAtom || a.type === T.TextBytesAtom) t.text = readText(s, a);
        else if (a.type === T.StyleTextPropAtom) t.style = a;
      }
    }
  }

  const ctxBase = { s, fonts, blips };
  const masters = new Map();
  for (const m of lists[1]) masters.set(m.slideId, m);
  const notesById = new Map();
  for (const n of lists[2]) notesById.set(n.slideId, n);

  let slideEntries = lists[0].map((e) => ({ ...e, rec: at(e.persistId) }));
  if (!slideEntries.length || slideEntries.every((e) => !e.rec || e.rec.type !== T.Slide)) {
    slideEntries = scanTop(s, T.Slide).slice(0, MAX_SLIDES).map((rec) => ({ rec, texts: [] }));
  }

  const masterCache = new Map();
  const readMaster = (id, depth = 0) => {
    if (masterCache.has(id)) return masterCache.get(id);
    masterCache.set(id, null);
    const m = masters.get(id);
    const rec = m ? at(m.persistId) : null;
    let out = null;
    if (rec && (rec.type === T.MainMaster || rec.type === T.Slide)) {
      const scheme = readScheme(s, rec);
      const ctx = { ...ctxBase, scheme: scheme || DEFAULT_SCHEME, texts: m.texts };
      out = { scheme: ctx.scheme, shapes: readDrawing(s, rec, ctx), background: null };
      out.background = out.shapes.background;
      // A title master points at the main master for its own master objects.
      const atom = s.kid(rec, T.SlideAtom);
      if (rec.type === T.Slide && atom && depth < 2) {
        const parent = readMaster(s.u32(atom.start + 12), depth + 1);
        if (parent) { out.parent = parent; if (!scheme) out.scheme = parent.scheme; }
      }
    }
    masterCache.set(id, out);
    return out;
  };

  const slides = [];
  for (const e of slideEntries) {
    const rec = e.rec;
    if (!rec || rec.type !== T.Slide) continue;
    const atom = s.kid(rec, T.SlideAtom);
    const masterId = atom && atom.len >= 20 ? s.u32(atom.start + 12) : 0;
    const notesId = atom && atom.len >= 20 ? s.u32(atom.start + 16) : 0;
    const flags = atom && atom.len >= 22 ? s.u16(atom.start + 20) : 7;
    const master = readMaster(masterId);
    const scheme = (flags & 2) === 0 ? readScheme(s, rec) || master?.scheme || DEFAULT_SCHEME : master?.scheme || readScheme(s, rec) || DEFAULT_SCHEME;
    const info = s.kid(rec, T.SSSlideInfoAtom);
    const hidden = info && info.len >= 12 ? (s.u16(info.start + 10) & 4) !== 0 : false;
    const ctx = { ...ctxBase, scheme, texts: e.texts };
    const shapes = readDrawing(s, rec, ctx);
    let background = (flags & 4) === 0 ? shapes.background : null;
    if (!background && master) background = master.background || master.parent?.background || null;
    if (!background) background = { color: scheme[0] };
    const masterShapes = [];
    if (flags & 1) {
      for (const m of [master?.parent, master]) {
        if (!m) continue;
        for (const sh of m.shapes) if (!sh.placeholder) masterShapes.push(sh);
      }
    }
    const note = notesById.get(notesId);
    let notes = '';
    if (note) {
      const nrec = at(note.persistId);
      if (nrec && nrec.type === T.Notes) notes = notesText(readDrawing(s, nrec, { ...ctxBase, scheme, texts: note.texts }));
    }
    slides.push({ hidden, background, shapes: [...masterShapes, ...shapes], notes, text: shapes.map(shapeText).filter(Boolean).join(' ') });
    if (slides.length >= MAX_SLIDES) break;
  }
  return { width, height, slides, blips };
}

function scanTop(s, type) {
  const out = [];
  let o = 0;
  let n = 0;
  while (o + 8 <= s.b.length && n++ < 100000) {
    const r = s.rec(o);
    if (!r) break;
    if (r.type === type) out.push(r);
    o = r.end;
  }
  return out;
}

// CurrentUser → UserEditAtom chain → persist directory (persist id → stream offset).
function readPersist(s, cfb) {
  if (!cfb.has('Current User')) return null;
  const cu = cfb.read('Current User');
  if (cu.length < 20) return null;
  const cdv = new DataView(cu.buffer, cu.byteOffset, cu.byteLength);
  const token = cdv.getUint32(12, true);
  if (token === 0xf3d1c4df) throw new PptError('encrypted', 'This presentation is protected with a password.');
  let edit = cdv.getUint32(16, true);
  const edits = [];
  const seen = new Set();
  while (edit && !seen.has(edit) && edits.length < 1000) {
    seen.add(edit);
    const r = s.rec(edit);
    if (!r || r.type !== T.UserEditAtom || r.len < 28) break;
    edits.push(r);
    edit = s.u32(r.start + 8);
  }
  if (!edits.length) return null;
  const map = new Map();
  // Oldest edit first, so newer entries win.
  for (const e of edits.slice().reverse()) {
    const pd = s.rec(s.u32(e.start + 12));
    if (!pd || pd.type !== T.PersistDirectoryAtom) continue;
    let o = pd.start;
    while (o + 4 <= pd.end && map.size < MAX_PERSIST) {
      const v = s.u32(o);
      const first = v & 0xfffff;
      const count = v >>> 20;
      o += 4;
      for (let i = 0; i < count && o + 4 <= pd.end; i++, o += 4) map.set(first + i, s.u32(o));
    }
  }
  if (edits[0].len >= 28 && s.u32(edits[0].start + 24) === 0) { /* no crypt */ }
  const map2 = map;
  map2.docRef = s.u32(edits[0].start + 16);
  // An encryption record in the directory means the streams are scrambled.
  const cryptRef = edits[0].len >= 32 ? s.u32(edits[0].start + 28) : 0;
  if (cryptRef && map.has(cryptRef) && s.rec(map.get(cryptRef))?.type === T.CryptSession) throw new PptError('encrypted', 'This presentation is protected with a password.');
  return map2;
}

function readText(s, a) {
  const out = [];
  if (a.type === T.TextCharsAtom) {
    const n = Math.min(a.len >> 1, MAX_TEXT);
    for (let i = 0; i < n; i++) out.push(s.u16(a.start + i * 2));
  } else {
    const n = Math.min(a.len, MAX_TEXT);
    for (let i = 0; i < n; i++) out.push(s.u8(a.start + i));
  }
  let t = '';
  for (let i = 0; i < out.length; i += 4096) t += String.fromCharCode(...out.slice(i, i + 4096));
  return t;
}

function readFonts(s, doc) {
  const env = s.kid(doc, T.Environment);
  const coll = env && s.kid(env, T.FontCollection);
  const fonts = [];
  if (!coll) return fonts;
  for (const f of s.kids(coll)) {
    if (f.type !== T.FontEntityAtom || f.len < 64) continue;
    let name = '';
    for (let i = 0; i < 32; i++) {
      const c = s.u16(f.start + i * 2);
      if (!c) break;
      name += String.fromCharCode(c);
    }
    fonts[f.inst] = name.replace(/[^\w .&+-]/g, '');
    if (fonts.length > 1000) break;
  }
  return fonts;
}

// Pictures: the FBSE entries in the drawing group, pointing into the "Pictures" stream.
function readBlipStore(s, doc, cfb) {
  const blips = [];
  const grp = s.kid(doc, T.PPDrawingGroup);
  const dgg = grp && s.kid(grp, T.DggContainer);
  const store = dgg && s.kid(dgg, T.BStoreContainer);
  if (!store) return blips;
  let pics = null;
  for (const e of s.kids(store)) {
    if (blips.length >= 5000) break;
    if (e.type !== T.FBSE || e.len < 36) { blips.push(null); continue; }
    const size = s.u32(e.start + 20);
    const fo = s.u32(e.start + 28);
    const cbName = s.u8(e.start + 33);
    let blip = null;
    if (e.len > 36 + cbName + 8) {
      // The picture is stored inside the entry itself.
      blip = blipData(s, s.rec(e.start + 36 + cbName, e.end));
    } else if (size) {
      if (!pics) pics = cfb.has('Pictures') ? new Stream(cfb.read('Pictures')) : false;
      if (pics) blip = blipData(pics, pics.rec(fo));
    }
    blips.push(blip);
  }
  return blips;
}

const BLIP_TYPES = {
  0xf01a: ['emf', 2, 0x3d4], 0xf01b: ['wmf', 2, 0x216], 0xf01c: ['pict', 2, 0x542],
  0xf01d: ['jpeg', 1, 0x46a], 0xf02a: ['jpeg', 1, 0x6e2], 0xf01e: ['png', 1, 0x6e0],
  0xf01f: ['dib', 1, 0x7a8], 0xf029: ['tiff', 1, 0x6e4],
};
function blipData(s, r) {
  if (!r) return null;
  const t = BLIP_TYPES[r.type];
  if (!t) return null;
  const [format, kind, baseInst] = t;
  const uids = r.inst === baseInst ? 1 : 2;
  if (kind === 2) return { format };
  const off = r.start + 16 * uids + 1;
  if (off >= r.end) return null;
  return { format, bytes: s.b.subarray(off, r.end) };
}

// ---------- Colours ----------
const DEFAULT_SCHEME = ['#ffffff', '#000000', '#808080', '#000000', '#bbe0e3', '#333399', '#009999', '#99cc00'];

function readScheme(s, rec) {
  for (const k of s.kids(rec)) {
    if (k.type === T.ColorSchemeAtom && k.inst === 1 && k.len >= 32) {
      const out = [];
      for (let i = 0; i < 8; i++) out.push(rgbHex(s.u8(k.start + i * 4), s.u8(k.start + i * 4 + 1), s.u8(k.start + i * 4 + 2)));
      return out;
    }
  }
  return null;
}
function rgbHex(r, g, b) {
  return `#${[r, g, b].map((v) => v.toString(16).padStart(2, '0')).join('')}`;
}
// OfficeArtCOLORREF: r, g, b and a flags byte (0x08 = colour scheme index in r).
function artColor(v, scheme) {
  if (v === undefined) return null;
  const r = v & 0xff, g = (v >>> 8) & 0xff, b = (v >>> 16) & 0xff, f = v >>> 24;
  if (f & 0x08) return scheme[r] || null;
  if (f & 0x10) return null; // system colour, which depends on the shape; let the default stand
  return rgbHex(r, g, b);
}
// ColorIndexStruct in text styles: r, g, b, index (0xFE = RGB, 0–7 = scheme).
function textColor(s, o, scheme) {
  const idx = s.u8(o + 3);
  if (idx === 0xfe) return rgbHex(s.u8(o), s.u8(o + 1), s.u8(o + 2));
  if (idx < 8) return scheme[idx];
  return null;
}

// ---------- Drawings ----------
function readDrawing(s, rec, ctx) {
  const out = [];
  out.background = null;
  const pp = s.kid(rec, T.PPDrawing);
  const dg = pp && s.kid(pp, T.DgContainer);
  if (!dg) return out;
  const state = { count: 0 };
  for (const k of s.kids(dg)) {
    if (k.type === T.SpgrContainer) readGroup(s, k, ctx, out, IDENT, 0, state);
    else if (k.type === T.SpContainer) {
      const sh = readShape(s, k, ctx, IDENT);
      if (sh?.isBackground) out.background = sh.fill ? { color: sh.fill } : null;
    }
  }
  return out;
}

const IDENT = { sx: 1 / 6, sy: 1 / 6, tx: 0, ty: 0 };

function readGroup(s, gr, ctx, out, t, depth, state) {
  if (depth > MAX_DEPTH) return;
  let first = true;
  let inner = t;
  for (const k of s.kids(gr)) {
    if (state.count >= MAX_SHAPES) return;
    if (k.type === T.SpContainer) {
      if (first) {
        // The group's own shape: its anchor in the parent and its child coordinate system.
        first = false;
        const fsgr = s.kid(k, T.FSGR);
        const anchor = anchorOf(s, k, t);
        if (fsgr && fsgr.len >= 16 && anchor) {
          const l = s.i32(fsgr.start), tp = s.i32(fsgr.start + 4), r = s.i32(fsgr.start + 8), b = s.i32(fsgr.start + 12);
          const cw = r - l, ch = b - tp;
          if (cw && ch) {
            const sx = anchor.w / cw, sy = anchor.h / ch;
            inner = { sx, sy, tx: anchor.x - l * sx, ty: anchor.y - tp * sy };
          }
        }
        continue;
      }
      state.count++;
      const sh = readShape(s, k, ctx, inner);
      if (!sh) continue;
      if (sh.isBackground) { out.background = sh.fill ? { color: sh.fill } : null; continue; }
      out.push(sh);
    } else if (k.type === T.SpgrContainer) {
      readGroup(s, k, ctx, out, inner, depth + 1, state);
    }
  }
}

// The anchor of a shape: a client anchor (slide units) at the top level, a child anchor
// (group units) inside a group.
function anchorOf(s, sp, t) {
  const child = s.kid(sp, T.ChildAnchor);
  if (child && child.len >= 16 && t !== IDENT) {
    const l = s.i32(child.start), tp = s.i32(child.start + 4), r = s.i32(child.start + 8), b = s.i32(child.start + 12);
    return box(t, l, tp, r, b);
  }
  const a = s.kid(sp, T.ClientAnchor);
  if (!a) return null;
  let top, left, right, bottom;
  if (a.len >= 16) { top = s.i32(a.start); left = s.i32(a.start + 4); right = s.i32(a.start + 8); bottom = s.i32(a.start + 12); }
  else if (a.len >= 8) { top = s.i16(a.start); left = s.i16(a.start + 2); right = s.i16(a.start + 4); bottom = s.i16(a.start + 6); }
  else return null;
  return box(IDENT, left, top, right, bottom);
}
function box(t, l, tp, r, b) {
  const x1 = t.tx + t.sx * l, y1 = t.ty + t.sy * tp, x2 = t.tx + t.sx * r, y2 = t.ty + t.sy * b;
  const out = { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1) };
  if (![out.x, out.y, out.w, out.h].every(Number.isFinite) || out.w > 100000 || out.h > 100000) return null;
  return out;
}

function readOpt(s, sp) {
  const props = new Map();
  const complex = new Map();
  for (const k of s.kids(sp)) {
    if (k.type !== T.OPT && k.type !== T.TertiaryOPT) continue;
    const n = Math.min(k.inst, Math.floor(k.len / 6));
    let data = k.start + n * 6;
    for (let i = 0; i < n; i++) {
      const id = s.u16(k.start + i * 6);
      const v = s.u32(k.start + i * 6 + 2);
      const pid = id & 0x3fff;
      if (id & 0x8000) {
        if (data + v <= k.end) complex.set(pid, { start: data, len: v });
        data += v;
      } else props.set(pid, v);
    }
  }
  return { props, complex };
}

function readShape(s, sp, ctx, t) {
  const fsp = s.kid(sp, T.FSP);
  if (!fsp || fsp.len < 8) return null;
  const type = fsp.inst;
  const flags = s.u32(fsp.start + 4);
  if (flags & 0x2) { /* child */ }
  if (flags & 0x8) return null; // deleted
  const { props, complex } = readOpt(s, sp);
  const bool = (pid, bit, def) => {
    const v = props.get(pid);
    if (v === undefined) return def;
    return (v & (1 << (bit + 16))) ? (v & (1 << bit)) !== 0 : def;
  };
  const scheme = ctx.scheme;
  // Office's defaults are filled and outlined, but pictures, text boxes and placeholders
  // are saved without those flags when they have neither.
  const plain = type === 75 || type === 202 || type === 0 || !!s.kid(s.kid(sp, T.ClientData) || sp, T.PlaceholderAtom);
  const filled = bool(0x1bf, 4, !plain);
  const fillType = props.get(0x180) || 0;
  let fill = null;
  if (filled) {
    fill = artColor(props.get(0x181), scheme) || '#ffffff';
    if (fillType === 2 || fillType === 3) { /* picture fills: shown as their colour */ }
  }
  const opacity = props.has(0x182) ? Math.max(0, Math.min(1, props.get(0x182) / 65536)) : 1;

  if (flags & 0x400) return { isBackground: true, fill };

  const anchor = anchorOf(s, sp, t);
  if (!anchor) return null;
  const lined = bool(0x1ff, 3, !plain);
  const line = lined ? {
    color: artColor(props.get(0x1c0), scheme) || '#000000',
    width: Math.max(0.5, Math.min(200, (props.get(0x1cb) ?? 9525) / 9525)),
    dash: props.get(0x1ce) || 0,
  } : null;
  const rot = props.has(0x4) ? ((props.get(0x4) | 0) / 65536) : 0;

  // Placeholder and text.
  let placeholder = null;
  let textRef = -1;
  const cd = s.kid(sp, T.ClientData);
  if (cd) {
    for (const k of s.kids(cd)) {
      if (k.type === T.PlaceholderAtom && k.len >= 8) placeholder = { pos: s.u32(k.start), type: s.u8(k.start + 4) };
      else if (k.type === T.OutlineTextRefAtom && k.len >= 4) textRef = s.i32(k.start);
    }
  }
  let textBlock = null;
  const tb = s.kid(sp, T.ClientTextbox);
  if (tb) {
    let cur = null;
    for (const k of s.kids(tb)) {
      if (k.type === T.TextHeaderAtom) cur = { textType: s.u32(k.start), text: '', style: null };
      else if (k.type === T.OutlineTextRefAtom && k.len >= 4) textRef = s.i32(k.start);
      else if (k.type === T.TextCharsAtom || k.type === T.TextBytesAtom) { cur = cur || { textType: 4, text: '', style: null }; cur.text = readText(s, k); }
      else if (k.type === T.StyleTextPropAtom && cur) cur.style = k;
    }
    if (cur && cur.text) textBlock = cur;
  }
  if (!textBlock && textRef >= 0 && ctx.texts?.[textRef]) textBlock = ctx.texts[textRef];

  const shape = {
    type, x: anchor.x, y: anchor.y, w: anchor.w, h: anchor.h, rot,
    flipH: (flags & 0x40) !== 0, flipV: (flags & 0x80) !== 0,
    fill, opacity, line, placeholder,
  };
  if (props.has(0x104)) {
    const idx = props.get(0x104) - 1;
    shape.picture = ctx.blips[idx] || { format: 'missing' };
  }
  if (type === 0 || type === 0xfff) shape.path = customPath(s, props, complex);
  if (type === 2 && props.has(0x147)) shape.adjust = props.get(0x147);

  if (textBlock) {
    const ins = (pid, def) => (props.has(pid) ? props.get(pid) : def) / 9525;
    shape.text = {
      textType: textBlock.textType,
      paras: readParagraphs(s, textBlock, ctx),
      anchor: props.get(0x87) || 0,
      insets: [ins(0x82, 45720), ins(0x83, 91440), ins(0x84, 45720), ins(0x81, 91440)],
      wrap: (props.get(0x85) ?? 0) !== 2,
    };
  }
  // Placeholders with nothing in them are prompts ("Click to add title") — not drawn.
  if (placeholder && !shape.text && !shape.picture && !filled) return null;
  return shape;
}

// Custom geometry: vertices plus segment commands, in the geo rectangle's units.
function customPath(s, props, complex) {
  const verts = complex.get(0x145);
  const segs = complex.get(0x146);
  if (!verts || verts.len < 6) return null;
  const left = props.get(0x140) | 0, top = props.get(0x141) | 0;
  const right = props.get(0x142) | 0 || 21600, bottom = props.get(0x143) | 0 || 21600;
  const arr = (c) => {
    const n = s.u16(c.start);
    let size = s.u16(c.start + 4);
    if (size === 0xfff0) size = 4;
    const items = [];
    for (let i = 0; i < n && 6 + (i + 1) * size <= c.len && i < 20000; i++) items.push(c.start + 6 + i * size);
    return { items, size };
  };
  const v = arr(verts);
  if (v.size !== 4 && v.size !== 8) return null;
  const pt = (o) => (v.size === 4 ? [s.i16(o), s.i16(o + 2)] : [s.i32(o), s.i32(o + 4)]);
  const points = v.items.map(pt);
  // Coordinates that point at formulas (guides) are not supported: draw a plain box.
  if (points.some(([x, y]) => (v.size === 8 ? (x | y) < 0 && Math.min(x, y) < -0x1000000 : Math.min(x, y) < -32000))) return null;
  const gw = right - left || 1, gh = bottom - top || 1;
  const norm = ([x, y]) => [(x - left) / gw, (y - top) / gh];
  const cmds = [];
  let pi = 0;
  if (!segs) {
    points.forEach((p, i) => cmds.push([i ? 'L' : 'M', norm(p)]));
    return cmds.length > 1 ? { cmds } : null;
  }
  const sg = arr(segs);
  for (const o of sg.items) {
    const w = s.u16(o);
    const kind = w >> 13;
    const count = w & 0x1fff;
    if (kind === 0) { for (let i = 0; i < Math.max(1, count) && pi < points.length; i++) cmds.push(['L', norm(points[pi++])]); }
    else if (kind === 1) { for (let i = 0; i < Math.max(1, count) && pi + 2 < points.length + 0; i++) { cmds.push(['C', norm(points[pi]), norm(points[pi + 1]), norm(points[pi + 2])]); pi += 3; } }
    else if (kind === 2) { if (pi < points.length) cmds.push(['M', norm(points[pi++])]); }
    else if (kind === 3) cmds.push(['Z']);
    else if (kind === 4) { /* end of a sub-path */ }
    else if (kind === 5) {
      const esc = (w >> 8) & 0x1f;
      if (esc === 0xa || esc === 0xb || esc === 0) continue; // no fill / no stroke / extension
      return null; // arcs and other escapes: draw the bounding shape instead
    }
    if (cmds.length > 20000) break;
  }
  return cmds.length > 1 ? { cmds } : null;
}

// ---------- Text ----------
const PF = {
  hasBullet: 0x1, bulletHasFont: 0x2, bulletHasColor: 0x4, bulletHasSize: 0x8, bulletFont: 0x10,
  bulletColor: 0x20, bulletSize: 0x40, bulletChar: 0x80, leftMargin: 0x100, indent: 0x400,
  align: 0x800, lineSpacing: 0x1000, spaceBefore: 0x2000, spaceAfter: 0x4000, defaultTabSize: 0x8000,
  fontAlign: 0x10000, charWrap: 0x20000, wordWrap: 0x40000, overflow: 0x80000, tabStops: 0x100000,
  textDirection: 0x200000,
};
const CF_STYLE = 0x1 | 0x2 | 0x4 | 0x10 | 0x20 | 0x80 | 0x200 | 0x3c00;

function readParagraphs(s, block, ctx) {
  const text = block.text.slice(0, MAX_TEXT);
  const total = text.length + 1;
  const pRuns = [];
  const cRuns = [];
  const st = block.style;
  if (st) {
    let o = st.start;
    const end = st.end;
    try {
      let covered = 0;
      while (covered < total && o + 10 <= end && pRuns.length < 10000) {
        const count = s.u32(o); const level = s.u16(o + 4); const masks = s.u32(o + 6);
        o += 10;
        const p = { count, level: Math.min(level, 4) };
        const need = (n) => { if (o + n > end) throw new Error('short'); };
        if (masks & (PF.hasBullet | PF.bulletHasFont | PF.bulletHasColor | PF.bulletHasSize)) { need(2); p.bulletFlags = s.u16(o); o += 2; }
        if (masks & PF.bulletChar) { need(2); p.bulletChar = s.u16(o); o += 2; }
        if (masks & PF.bulletFont) { need(2); p.bulletFont = s.u16(o); o += 2; }
        if (masks & PF.bulletSize) { need(2); p.bulletSize = s.i16(o); o += 2; }
        if (masks & PF.bulletColor) { need(4); p.bulletColor = textColor(s, o, ctx.scheme); o += 4; }
        if (masks & PF.align) { need(2); p.align = s.u16(o); o += 2; }
        if (masks & PF.lineSpacing) { need(2); p.lineSpacing = s.i16(o); o += 2; }
        if (masks & PF.spaceBefore) { need(2); p.spaceBefore = s.i16(o); o += 2; }
        if (masks & PF.spaceAfter) { need(2); p.spaceAfter = s.i16(o); o += 2; }
        if (masks & PF.leftMargin) { need(2); p.leftMargin = s.u16(o); o += 2; }
        if (masks & PF.indent) { need(2); p.indent = s.u16(o); o += 2; }
        if (masks & PF.defaultTabSize) { need(2); o += 2; }
        if (masks & PF.tabStops) { need(2); const n = s.u16(o); o += 2 + n * 4; }
        if (masks & PF.fontAlign) { need(2); o += 2; }
        if (masks & (PF.charWrap | PF.wordWrap | PF.overflow)) { need(2); o += 2; }
        if (masks & PF.textDirection) { need(2); o += 2; }
        if (o > end) throw new Error('short');
        if (count === 0) break;
        pRuns.push(p);
        covered += count;
      }
      covered = 0;
      while (covered < total && o + 8 <= end && cRuns.length < 20000) {
        const count = s.u32(o); const masks = s.u32(o + 4);
        o += 8;
        const c = { count };
        const need = (n) => { if (o + n > end) throw new Error('short'); };
        if (masks & CF_STYLE) {
          need(2);
          const f = s.u16(o); o += 2;
          if (masks & 0x1) c.bold = (f & 1) !== 0;
          if (masks & 0x2) c.italic = (f & 2) !== 0;
          if (masks & 0x4) c.underline = (f & 4) !== 0;
        }
        if (masks & 0x10000) { need(2); c.font = ctx.fonts[s.u16(o)] || null; o += 2; }
        if (masks & 0x200000) { need(2); o += 2; }
        if (masks & 0x400000) { need(2); o += 2; }
        if (masks & 0x800000) { need(2); o += 2; }
        if (masks & 0x20000) { need(2); c.size = s.u16(o); o += 2; }
        if (masks & 0x40000) { need(4); c.color = textColor(s, o, ctx.scheme); o += 4; }
        if (masks & 0x80000) { need(2); c.position = s.i16(o); o += 2; }
        if (masks & 0x100000) { need(4); o += 4; }
        if (count === 0) break;
        cRuns.push(c);
        covered += count;
      }
    } catch { /* keep the runs read so far */ }
  }

  const paras = [];
  const lines = text.split('\r');
  let pos = 0;
  let pi = 0, pLeft = pRuns[0]?.count ?? Infinity;
  let ci = 0, cLeft = cRuns[0]?.count ?? Infinity;
  for (const line of lines) {
    while (pLeft <= 0 && pi < pRuns.length - 1) { pi++; pLeft = pRuns[pi].count; }
    const p = pRuns[pi] || {};
    const para = {
      level: p.level || 0,
      align: ['left', 'center', 'right', 'justify'][p.align] || null,
      lineSpacing: p.lineSpacing, spaceBefore: p.spaceBefore, spaceAfter: p.spaceAfter,
      leftMargin: p.leftMargin, indent: p.indent,
      bullet: p.bulletFlags !== undefined ? (p.bulletFlags & 1) !== 0 : null,
      bulletChar: p.bulletChar ? String.fromCharCode(p.bulletChar) : null,
      bulletColor: p.bulletFlags & 4 ? p.bulletColor : null,
      bulletSize: p.bulletFlags & 8 ? p.bulletSize : null,
      runs: [],
    };
    // Character runs within this paragraph (the paragraph mark counts as one character).
    let i = 0;
    const len = line.length;
    while (i < len) {
      while (cLeft <= 0 && ci < cRuns.length - 1) { ci++; cLeft = cRuns[ci].count; }
      const c = cRuns[ci] || {};
      const take = Math.max(1, Math.min(len - i, cLeft));
      para.runs.push({ ...c, text: line.slice(i, i + take).replace(/\x0b/g, '\n'), count: undefined });
      i += take;
      cLeft -= take;
    }
    // Remember the style of an empty paragraph's mark, for its height.
    if (!len) {
      while (cLeft <= 0 && ci < cRuns.length - 1) { ci++; cLeft = cRuns[ci].count; }
      para.markSize = cRuns[ci]?.size;
    }
    cLeft -= 1;
    pLeft -= len + 1;
    pos += len + 1;
    paras.push(para);
    if (paras.length > 5000) break;
  }
  return paras;
}

function shapeText(sh) {
  return sh.text ? sh.text.paras.map((p) => p.runs.map((r) => r.text).join('')).join(' ') : '';
}

function notesText(shapes) {
  for (const sh of shapes) {
    if (sh.text && (sh.text.textType === 2 || sh.placeholder?.type === 0x0c)) {
      return sh.text.paras.map((p) => p.runs.map((r) => r.text).join('')).join('\n').trim();
    }
  }
  return '';
}
