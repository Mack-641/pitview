// Draws slides read by lib/ppt.js (PowerPoint 97-2003). Same interface as pptx-render.js,
// so the PowerPoint viewer works the same for both formats.
import { readPpt } from '../lib/ppt.js';

const SVG_NS = 'http://www.w3.org/2000/svg';

export async function loadPresentation(bytes) {
  const model = readPpt(bytes);
  return { ...model, urls: new Map(), legacy: true };
}

export async function slideNotes(pres, slide) {
  return slide.notes || '';
}

export function slideText(slide) {
  return slide.text || '';
}

export function disposePresentation(pres) {
  for (const url of pres?.urls?.values() || []) if (url) URL.revokeObjectURL(url);
  pres?.urls?.clear();
}

export async function renderSlide(pres, slide) {
  const el = document.createElement('div');
  el.className = 'slide';
  el.style.width = `${pres.width}px`;
  el.style.height = `${pres.height}px`;
  el.style.background = slide.background?.color || '#fff';
  for (const sh of slide.shapes) {
    try { drawShape(el, sh, pres); } catch (err) { console.error(err); }
  }
  return el;
}

function svg(name, attrs = {}) {
  const e = document.createElementNS(SVG_NS, name);
  for (const [k, v] of Object.entries(attrs)) if (v !== null && v !== undefined) e.setAttribute(k, String(v));
  return e;
}

function drawShape(container, sh, pres) {
  const el = document.createElement('div');
  el.className = 'el';
  Object.assign(el.style, { left: `${sh.x}px`, top: `${sh.y}px`, width: `${sh.w}px`, height: `${sh.h}px` });
  const tf = [];
  if (sh.rot) tf.push(`rotate(${sh.rot}deg)`);
  if (tf.length) el.style.transform = tf.join(' ');
  container.append(el);

  if (sh.picture) {
    drawPicture(el, sh, pres);
  } else {
    const g = geometry(sh);
    const d = g?.d;
    if (d && (sh.fill || sh.line)) {
      const s = svg('svg', { width: Math.max(1, sh.w), height: Math.max(1, sh.h), class: 'shape-svg' });
      s.style.cssText = 'position:absolute;left:0;top:0;overflow:visible';
      const flip = !g.isLine && (sh.flipH || sh.flipV) ? `translate(${sh.flipH ? sh.w : 0},${sh.flipV ? sh.h : 0}) scale(${sh.flipH ? -1 : 1},${sh.flipV ? -1 : 1})` : null;
      const p = svg('path', {
        d,
        fill: g.isLine ? 'none' : sh.fill || 'none',
        'fill-opacity': sh.opacity < 1 ? sh.opacity : null,
        stroke: sh.line ? sh.line.color : 'none',
        'stroke-width': sh.line ? sh.line.width : null,
        'stroke-dasharray': sh.line?.dash ? dashOf(sh.line.dash, sh.line.width) : null,
        transform: flip,
        'vector-effect': 'non-scaling-stroke',
      });
      s.append(p);
      el.append(s);
    }
  }
  if (sh.text) drawText(el, sh);
}

function dashOf(kind, w) {
  const u = Math.max(1, w);
  switch (kind) {
    case 1: case 6: return `${3 * u} ${u}`;
    case 2: case 5: return `${u} ${u}`;
    case 3: case 7: return `${4 * u} ${u} ${u} ${u}`;
    case 4: case 8: return `${8 * u} ${3 * u}`;
    default: return `${4 * u} ${2 * u}`;
  }
}

// Shape outlines in pixels. Custom geometry is scaled from its unit square.
function geometry(sh) {
  const d = outline(sh);
  if (!d) return null;
  return typeof d === 'string' ? { d } : d;
}
function outline(sh) {
  const { w, h } = sh;
  const poly = (pts) => `M${pts.map(([x, y]) => `${x * w},${y * h}`).join('L')}Z`;
  const adj = (def) => (sh.adjust !== undefined ? sh.adjust : def) / 21600;
  if (sh.path) {
    let d = '';
    for (const c of sh.path.cmds) {
      if (c[0] === 'Z') d += 'Z';
      else d += c[0] + c.slice(1).map(([x, y]) => `${x * w},${y * h}`).join(' ');
    }
    return d;
  }
  switch (sh.type) {
    case 20: case 32: {
      const x1 = sh.flipH ? w : 0, x2 = sh.flipH ? 0 : w, y1 = sh.flipV ? h : 0, y2 = sh.flipV ? 0 : h;
      return { d: `M${x1},${y1}L${x2},${y2}`, isLine: true };
    }
    case 2: {
      const r = Math.min(w, h) * Math.min(0.5, adj(3600));
      return `M${r},0H${w - r}A${r},${r} 0 0 1 ${w},${r}V${h - r}A${r},${r} 0 0 1 ${w - r},${h}H${r}A${r},${r} 0 0 1 0,${h - r}V${r}A${r},${r} 0 0 1 ${r},0Z`;
    }
    case 3: return `M0,${h / 2}A${w / 2},${h / 2} 0 1 0 ${w},${h / 2}A${w / 2},${h / 2} 0 1 0 0,${h / 2}Z`;
    case 4: return poly([[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]]);
    case 5: return poly([[adj(10800), 0], [1, 1], [0, 1]]);
    case 6: return poly([[0, 0], [1, 1], [0, 1]]);
    case 7: { const a = adj(5400); return poly([[a, 0], [1, 0], [1 - a, 1], [0, 1]]); }
    case 8: { const a = adj(5400); return poly([[0, 0], [1, 0], [1 - a, 1], [a, 1]]); }
    case 9: { const a = adj(5400); return poly([[a, 0], [1 - a, 0], [1, 0.5], [1 - a, 1], [a, 1], [0, 0.5]]); }
    case 10: { const a = adj(6326); return poly([[a, 0], [1 - a, 0], [1, a], [1, 1 - a], [1 - a, 1], [a, 1], [0, 1 - a], [0, a]]); }
    case 13: return poly([[0, 0.25], [0.75, 0.25], [0.75, 0], [1, 0.5], [0.75, 1], [0.75, 0.75], [0, 0.75]]);
    case 66: return poly([[1, 0.25], [0.25, 0.25], [0.25, 0], [0, 0.5], [0.25, 1], [0.25, 0.75], [1, 0.75]]);
    case 67: return poly([[0.25, 0], [0.75, 0], [0.75, 0.75], [1, 0.75], [0.5, 1], [0, 0.75], [0.25, 0.75]]);
    case 68: return poly([[0.5, 0], [1, 0.25], [0.75, 0.25], [0.75, 1], [0.25, 1], [0.25, 0.25], [0, 0.25]]);
    case 15: { const a = adj(16200); return poly([[0, 0], [a, 0], [1, 0.5], [a, 1], [0, 1]]); }
    case 55: { const a = adj(16200); const b = 1 - a; return poly([[0, 0], [a, 0], [1, 0.5], [a, 1], [0, 1], [b, 0.5]]); }
    case 56: return poly([[0.5, 0], [1, 0.38], [0.81, 1], [0.19, 1], [0, 0.38]]);
    default: return `M0,0H${w}V${h}H0Z`;
  }
}

function drawPicture(el, sh, pres) {
  el.style.overflow = 'hidden';
  const url = pictureUrl(pres, sh.picture);
  if (!url) {
    const d = document.createElement('div');
    d.className = 'unsupported';
    const f = sh.picture.format;
    d.textContent = f === 'missing' ? 'Picture that LiteOffice couldn\'t find' : `Picture (${f.toUpperCase()} format isn't shown)`;
    el.append(d);
    return;
  }
  const img = document.createElement('img');
  img.alt = '';
  img.draggable = false;
  img.src = url;
  if (sh.flipH || sh.flipV) img.style.transform = `scale(${sh.flipH ? -1 : 1},${sh.flipV ? -1 : 1})`;
  el.append(img);
  if (sh.line) el.style.outline = `${sh.line.width}px solid ${sh.line.color}`;
}

function pictureUrl(pres, pic) {
  if (!pic?.bytes) return null;
  if (pres.urls.has(pic)) return pres.urls.get(pic);
  let url = null;
  if (pic.format === 'jpeg' || pic.format === 'png') {
    url = URL.createObjectURL(new Blob([pic.bytes], { type: `image/${pic.format}` }));
  } else if (pic.format === 'dib') {
    const bmp = dibToBmp(pic.bytes);
    if (bmp) url = URL.createObjectURL(new Blob([bmp], { type: 'image/bmp' }));
  }
  pres.urls.set(pic, url);
  return url;
}

// A DIB is a BMP without its 14-byte file header.
function dibToBmp(dib) {
  if (dib.length < 40) return null;
  const dv = new DataView(dib.buffer, dib.byteOffset, dib.byteLength);
  const headerSize = dv.getUint32(0, true);
  if (headerSize < 12 || headerSize > dib.length) return null;
  let colours = 0;
  if (headerSize >= 40) {
    const bits = dv.getUint16(14, true);
    const used = dv.getUint32(32, true);
    const compression = dv.getUint32(16, true);
    if (bits <= 8) colours = (used || 1 << bits) * 4;
    if (compression === 3 && headerSize === 40) colours += 12;
  }
  const off = 14 + headerSize + colours;
  const out = new Uint8Array(14 + dib.length);
  const odv = new DataView(out.buffer);
  out[0] = 0x42; out[1] = 0x4d;
  odv.setUint32(2, out.length, true);
  odv.setUint32(10, Math.min(off, out.length), true);
  out.set(dib, 14);
  return out;
}

// ---------- Text ----------
const TITLE_TYPES = new Set([0, 6]);
const BODY_TYPES = new Set([1, 5, 7, 8]);
const BODY_SIZES = [32, 28, 24, 20, 20];
const BULLET_TYPES = new Set([1, 7, 8]);

function defaultSize(textType, level) {
  if (TITLE_TYPES.has(textType)) return 44;
  if (BODY_TYPES.has(textType)) return BODY_SIZES[level] || 20;
  if (textType === 2) return 12;
  return 18;
}

function fontStack(name) {
  const safe = (name || '').replace(/["\\]/g, '');
  return safe ? `"${safe}", Calibri, Arial, sans-serif` : null;
}

function drawText(el, sh) {
  const t = sh.text;
  const box = document.createElement('div');
  box.className = 'txt';
  const [top, right, bottom, left] = t.insets.map((v) => Math.max(0, Math.min(v, 500)));
  box.style.padding = `${top}px ${right}px ${bottom}px ${left}px`;
  const a = t.anchor % 3;
  box.style.justifyContent = a === 1 ? 'center' : a === 2 ? 'flex-end' : 'flex-start';
  if (!t.wrap) box.style.whiteSpace = 'pre';
  if (TITLE_TYPES.has(t.textType)) box.style.color = '#000';
  for (const p of t.paras) box.append(paragraph(p, t.textType));
  el.append(box);
}

function spacing(v, sizePt) {
  if (v === undefined || v === null) return null;
  if (v >= 0) return `${(v / 100) * sizePt * 1.2}pt`;
  return `${-v / 6}px`;
}

function paragraph(p, textType) {
  const el = document.createElement('p');
  const firstSize = p.runs.find((r) => r.size)?.size || p.markSize || defaultSize(textType, p.level);
  el.style.fontSize = `${firstSize}pt`;
  if (p.align) el.style.textAlign = p.align;
  if (p.lineSpacing !== undefined && p.lineSpacing !== null) {
    el.style.lineHeight = p.lineSpacing >= 0 ? String(Math.max(0.5, p.lineSpacing / 100) * 1.2) : `${-p.lineSpacing / 6}px`;
  } else el.style.lineHeight = '1.2';
  const before = spacing(p.spaceBefore, firstSize);
  const after = spacing(p.spaceAfter, firstSize);
  if (before) el.style.marginTop = before;
  if (after) el.style.marginBottom = after;

  const bullet = p.bullet === null ? BULLET_TYPES.has(textType) : p.bullet;
  const indent = p.indent !== undefined ? p.indent / 6 : p.level * 36;
  const left = p.leftMargin !== undefined ? p.leftMargin / 6 : indent + (bullet ? 27 : 0);
  const hasText = p.runs.some((r) => r.text.trim());
  if (bullet && hasText) {
    el.style.paddingLeft = `${left}px`;
    const b = document.createElement('span');
    b.className = 'bul';
    b.textContent = p.bulletChar && p.bulletChar.trim() ? mapBullet(p.bulletChar) : '\u2022';
    Object.assign(b.style, { marginLeft: `${indent - left}px`, width: `${Math.max(0, left - indent)}px` });
    const run0 = p.runs[0] || {};
    if (p.bulletColor || run0.color) b.style.color = p.bulletColor || run0.color;
    if (p.bulletSize && p.bulletSize > 0) b.style.fontSize = `${p.bulletSize}%`;
    el.append(b);
  } else if (left) {
    el.style.paddingLeft = `${left}px`;
  }

  if (!p.runs.length) el.append(document.createElement('br'));
  for (const r of p.runs) {
    const span = document.createElement('span');
    span.textContent = r.text;
    if (r.size && r.size !== firstSize) span.style.fontSize = `${r.size}pt`;
    if (r.color) span.style.color = r.color;
    if (r.bold) span.style.fontWeight = '700';
    if (r.italic) span.style.fontStyle = 'italic';
    if (r.underline) span.style.textDecoration = 'underline';
    const f = fontStack(r.font);
    if (f) span.style.fontFamily = f;
    if (r.position) span.style.verticalAlign = r.position > 0 ? 'super' : 'sub';
    if (r.text.includes('\n')) span.style.whiteSpace = 'pre-wrap';
    el.append(span);
  }
  return el;
}

// Symbol-font bullets saved as private-use characters.
const BULLETS = { '\uf0b7': '\u2022', '\uf0a7': '\u25aa', '\uf0d8': '\u27a2', '\uf0fc': '\u2713', '\uf076': '\u2756', '\uf06e': '\u25a0', '\uf0a8': '\u25a1', '\uf06c': '\u25cf', '\uf0e8': '\u2794' };
function mapBullet(c) {
  if (BULLETS[c]) return BULLETS[c];
  const code = c.charCodeAt(0);
  if (code >= 0xf000 && code <= 0xf0ff) return '\u2022';
  if (code < 0x20) return '\u2022';
  return c;
}
