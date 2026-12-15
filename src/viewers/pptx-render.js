// A compact PowerPoint (.pptx) renderer. It reads the slide XML with JSZip and draws each
// slide with HTML and SVG: text boxes, shapes, pictures, tables, backgrounds, groups and
// the master and layout artwork behind them, and charts. SmartArt and video show a placeholder.

import { parseChart, chartSvg } from '../lib/chart.js';

const EMU_PER_PX = 9525;
const px = (emu) => (Number(emu) || 0) / EMU_PER_PX;
const ptToPx = (pt) => (pt * 4) / 3;

// ---------- XML helpers (namespace prefixes vary, so match on local names) ----------
const kids = (el, name) => (el ? Array.from(el.children).filter((c) => c.localName === name) : []);
const kid = (el, name) => (el ? Array.from(el.children).find((c) => c.localName === name) || null : null);
const path = (el, ...names) => names.reduce((e, n) => kid(e, n), el);
const attr = (el, name) => (el ? el.getAttribute(name) : null);
function relAttr(el, local) {
  if (!el) return null;
  for (const a of Array.from(el.attributes)) if (a.localName === local && /relationships/.test(a.namespaceURI || '') ) return a.value;
  return el.getAttribute(`r:${local}`);
}
const num = (v, d = 0) => (v === null || v === undefined || v === '' ? d : Number(v));

// ---------- Package access ----------
class Package {
  constructor(zip) {
    this.zip = zip;
    this.xmlCache = new Map();
    this.relCache = new Map();
    this.urlCache = new Map();
  }

  async xml(partPath) {
    if (!this.xmlCache.has(partPath)) {
      const f = this.zip.file(partPath);
      this.xmlCache.set(partPath, f ? f.async('string').then((s) => new DOMParser().parseFromString(s, 'application/xml')) : Promise.resolve(null));
    }
    return this.xmlCache.get(partPath);
  }

  async rels(partPath) {
    if (!this.relCache.has(partPath)) {
      const dir = partPath.slice(0, partPath.lastIndexOf('/') + 1);
      const relPath = `${dir}_rels/${partPath.slice(dir.length)}.rels`;
      this.relCache.set(partPath, this.xml(relPath).then((doc) => {
        const map = new Map();
        if (!doc) return map;
        for (const r of Array.from(doc.getElementsByTagNameNS('*', 'Relationship'))) {
          const external = attr(r, 'TargetMode') === 'External';
          const target = attr(r, 'Target') || '';
          map.set(attr(r, 'Id'), { type: (attr(r, 'Type') || '').split('/').pop(), target: external ? target : resolvePath(dir, target), external });
        }
        return map;
      }));
    }
    return this.relCache.get(partPath);
  }

  // Images become blob: URLs so the page never loads anything from outside.
  async mediaUrl(partPath) {
    if (!this.urlCache.has(partPath)) {
      const f = this.zip.file(partPath);
      const ext = partPath.split('.').pop().toLowerCase();
      const mime = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff' }[ext];
      this.urlCache.set(partPath, f && mime ? f.async('blob').then((b) => URL.createObjectURL(new Blob([b], { type: mime }))) : Promise.resolve(null));
    }
    return this.urlCache.get(partPath);
  }

  dispose() {
    for (const p of this.urlCache.values()) p.then((u) => u && URL.revokeObjectURL(u));
  }
}

function resolvePath(dir, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = (dir + target).split('/');
  const out = [];
  for (const p of parts) {
    if (p === '..') out.pop();
    else if (p !== '.' && p !== '') out.push(p);
  }
  return out.join('/');
}

// ---------- Colours ----------
const PRESET = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080', orange: 'FFA500', darkBlue: '00008B', darkRed: '8B0000', lightGray: 'D3D3D3', darkGray: 'A9A9A9' };

function hexToRgb(hex) {
  return [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
}
function rgbToHsl([r, g, b]) {
  r /= 255; g /= 255; b /= 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h = 0, s = 0;
  const l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    h /= 6;
  }
  return [h, s, l];
}
function hslToRgb([h, s, l]) {
  if (s === 0) return [l, l, l].map((v) => Math.round(v * 255));
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const f = (t) => {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  return [f(h + 1 / 3), f(h), f(h - 1 / 3)].map((v) => Math.round(v * 255));
}

const COLOR_TAGS = ['srgbClr', 'schemeClr', 'sysClr', 'prstClr', 'scrgbClr', 'hslClr'];

// Returns a CSS colour for the first colour element inside `parent`.
function colorOf(parent, ctx) {
  const c = parent && Array.from(parent.children).find((e) => COLOR_TAGS.includes(e.localName));
  return c ? resolveColor(c, ctx) : null;
}

function resolveColor(c, ctx) {
  let hex = null;
  switch (c.localName) {
    case 'srgbClr': hex = attr(c, 'val'); break;
    case 'sysClr': hex = attr(c, 'lastClr') || (attr(c, 'val') === 'window' ? 'FFFFFF' : '000000'); break;
    case 'prstClr': hex = PRESET[attr(c, 'val')] || '000000'; break;
    case 'scrgbClr': hex = ['r', 'g', 'b'].map((k) => Math.round(num(attr(c, k)) / 100000 * 255).toString(16).padStart(2, '0')).join(''); break;
    case 'schemeClr': {
      let key = attr(c, 'val');
      if (key === 'phClr') { if (ctx.phColor) return applyMods(ctx.phColor.hex, c, ctx.phColor.alpha); key = 'tx1'; }
      key = ctx.clrMap[key] || key;
      hex = ctx.theme.colors[key] || '000000';
      break;
    }
    default: hex = '000000';
  }
  if (!/^[0-9a-f]{6}$/i.test(hex || '')) hex = '000000';
  return applyMods(hex, c, 1);
}

function applyMods(hex, c, alpha0) {
  let rgb = hexToRgb(hex);
  let alpha = alpha0;
  for (const m of Array.from(c.children)) {
    const v = num(attr(m, 'val')) / 100000;
    switch (m.localName) {
      case 'lumMod': { const h = rgbToHsl(rgb); h[2] = Math.min(1, h[2] * v); rgb = hslToRgb(h); break; }
      case 'lumOff': { const h = rgbToHsl(rgb); h[2] = Math.max(0, Math.min(1, h[2] + v)); rgb = hslToRgb(h); break; }
      case 'satMod': { const h = rgbToHsl(rgb); h[1] = Math.min(1, h[1] * v); rgb = hslToRgb(h); break; }
      case 'tint': rgb = rgb.map((x) => Math.round(x + (255 - x) * (1 - v))); break;
      case 'shade': rgb = rgb.map((x) => Math.round(x * v)); break;
      case 'alpha': alpha = v; break;
      default: break;
    }
  }
  const out = rgb.map((x) => Math.max(0, Math.min(255, x)).toString(16).padStart(2, '0')).join('');
  return { hex: out, alpha, css: alpha >= 1 ? `#${out}` : `rgba(${rgb.join(',')},${alpha.toFixed(3)})` };
}

// ---------- Theme, masters and layouts ----------
async function loadTheme(pkg, themePath) {
  const doc = await pkg.xml(themePath);
  const colors = { dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72' };
  const fonts = { major: 'Calibri Light', minor: 'Calibri' };
  if (doc) {
    const scheme = doc.getElementsByTagNameNS('*', 'clrScheme')[0];
    for (const el of scheme ? Array.from(scheme.children) : []) {
      const v = el.firstElementChild;
      if (!v) continue;
      colors[el.localName] = v.localName === 'sysClr' ? attr(v, 'lastClr') || colors[el.localName] : attr(v, 'val') || colors[el.localName];
    }
    const fs = doc.getElementsByTagNameNS('*', 'fontScheme')[0];
    const face = (n) => attr(path(kid(fs, n), 'latin'), 'typeface');
    if (fs) { fonts.major = face('majorFont') || fonts.major; fonts.minor = face('minorFont') || fonts.minor; }
  }
  return { colors, fonts };
}

function placeholderOf(node) {
  const nv = kid(node, 'nvSpPr') || kid(node, 'nvPicPr') || kid(node, 'nvGraphicFramePr') || kid(node, 'nvGrpSpPr') || kid(node, 'nvCxnSpPr');
  const ph = path(nv, 'nvPr', 'ph');
  return ph ? { type: attr(ph, 'type') || 'body', idx: attr(ph, 'idx') } : null;
}

function indexPlaceholders(spTree) {
  const list = [];
  for (const n of spTree ? Array.from(spTree.children) : []) {
    const ph = placeholderOf(n);
    if (ph) list.push({ ...ph, node: n });
  }
  return list;
}

const TITLE_TYPES = new Set(['title', 'ctrTitle']);
function findPlaceholder(list, ph, byTypeOnly = false) {
  if (!ph || !list) return null;
  if (!byTypeOnly && ph.idx != null) {
    const hit = list.find((p) => p.idx === ph.idx);
    if (hit) return hit;
  }
  const exact = list.find((p) => p.type === ph.type);
  if (exact) return exact;
  if (TITLE_TYPES.has(ph.type)) return list.find((p) => TITLE_TYPES.has(p.type)) || null;
  if (['body', 'subTitle', 'obj', 'chart', 'tbl', 'clipArt', 'dgm', 'media', 'pic'].includes(ph.type)) return list.find((p) => p.type === 'body') || null;
  return null;
}

async function loadMaster(pkg, masterPath, cache) {
  if (cache.has(masterPath)) return cache.get(masterPath);
  const p = (async () => {
    const doc = await pkg.xml(masterPath);
    const rels = await pkg.rels(masterPath);
    const themeRel = [...rels.values()].find((r) => r.type === 'theme');
    const theme = await loadTheme(pkg, themeRel?.target);
    const root = doc?.documentElement;
    const clrMapEl = kid(root, 'clrMap');
    const clrMap = {};
    for (const a of clrMapEl ? Array.from(clrMapEl.attributes) : []) clrMap[a.localName] = a.value;
    const spTree = path(root, 'cSld', 'spTree');
    const tx = kid(root, 'txStyles');
    return { path: masterPath, root, rels, theme, clrMap, spTree, phs: indexPlaceholders(spTree), txStyles: { title: kid(tx, 'titleStyle'), body: kid(tx, 'bodyStyle'), other: kid(tx, 'otherStyle') } };
  })();
  cache.set(masterPath, p);
  return p;
}

async function loadLayout(pkg, layoutPath, cache, masterCache) {
  if (cache.has(layoutPath)) return cache.get(layoutPath);
  const p = (async () => {
    const doc = await pkg.xml(layoutPath);
    const rels = await pkg.rels(layoutPath);
    const masterRel = [...rels.values()].find((r) => r.type === 'slideMaster');
    const master = await loadMaster(pkg, masterRel?.target, masterCache);
    const root = doc?.documentElement;
    const spTree = path(root, 'cSld', 'spTree');
    return { path: layoutPath, root, rels, master, spTree, phs: indexPlaceholders(spTree) };
  })();
  cache.set(layoutPath, p);
  return p;
}

// ---------- Presentation ----------
export async function loadPresentation(zip) {
  const pkg = new Package(zip);
  const presPath = 'ppt/presentation.xml';
  const pres = (await pkg.xml(presPath))?.documentElement;
  if (!pres) throw new Error('This file has no slides part, so it may not be a PowerPoint file.');
  const sz = kid(pres, 'sldSz');
  const width = px(attr(sz, 'cx') || 12192000);
  const height = px(attr(sz, 'cy') || 6858000);
  const presRels = await pkg.rels(presPath);
  const defaultTextStyle = kid(pres, 'defaultTextStyle');
  const slidePaths = kids(kid(pres, 'sldIdLst'), 'sldId').map((s) => presRels.get(relAttr(s, 'id'))?.target).filter(Boolean);

  const pres0 = { pkg, width, height, slides: [], defaultTextStyle, layoutCache: new Map(), masterCache: new Map() };
  for (const slidePath of slidePaths) {
    const slide = await loadSlide(pres0, slidePath);
    if (slide) pres0.slides.push(slide);
  }
  return pres0;
}

export async function loadSlide(pres, slidePath) {
  const { pkg } = pres;
  const doc = await pkg.xml(slidePath);
  const root = doc?.documentElement;
  if (!root) return null;
  const rels = await pkg.rels(slidePath);
  const layoutRel = [...rels.values()].find((r) => r.type === 'slideLayout');
  const layout = layoutRel ? await loadLayout(pkg, layoutRel.target, pres.layoutCache, pres.masterCache) : null;
  const notesRel = [...rels.values()].find((r) => r.type === 'notesSlide');
  return { path: slidePath, root, rels, layout, hidden: attr(root, 'show') === '0', notesPath: notesRel?.target || null };
}

export async function slideNotes(pres, slide) {
  if (!slide.notesPath) return '';
  const doc = await pres.pkg.xml(slide.notesPath);
  const spTree = path(doc?.documentElement, 'cSld', 'spTree');
  for (const sp of kids(spTree, 'sp')) {
    if (placeholderOf(sp)?.type !== 'body') continue;
    return kids(kid(sp, 'txBody'), 'p').map((p) => Array.from(p.getElementsByTagNameNS('*', 't')).map((t) => t.textContent).join('')).join('\n').trim();
  }
  return '';
}

export function slideText(slide) {
  return Array.from(slide.root.getElementsByTagNameNS('*', 't')).map((t) => t.textContent).join(' ');
}

// ---------- Rendering ----------
// `tag(kind, node)`, when given, numbers the slide's own objects, text boxes, paragraphs and
// runs, so the editor can tell which XML each thing on the page came from.
export async function renderSlide(pres, slide, index, { tag = null } = {}) {
  const { layout } = slide;
  const master = layout?.master;
  const ctx = {
    pres,
    theme: master?.theme || { colors: {}, fonts: { major: 'Calibri Light', minor: 'Calibri' } },
    clrMap: { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2', ...(master?.clrMap || {}) },
    slideNumber: index + 1,
    layout,
    master,
  };
  const el = document.createElement('div');
  el.className = 'slide';
  el.style.width = `${pres.width}px`;
  el.style.height = `${pres.height}px`;

  await paintBackground(el, slide, ctx);

  const showMaster = attr(layout?.root, 'showMasterSp') !== '0' && attr(slide.root, 'showMasterSp') !== '0';
  if (master && showMaster) await renderTree(el, master.spTree, { ...ctx, part: master, level: 'master' }, IDENTITY, true);
  if (layout && attr(slide.root, 'showMasterSp') !== '0') await renderTree(el, layout.spTree, { ...ctx, part: layout, level: 'layout' }, IDENTITY, true);
  await renderTree(el, path(slide.root, 'cSld', 'spTree'), { ...ctx, part: slide, level: 'slide', tag }, IDENTITY, false);
  return el;
}

async function paintBackground(el, slide, ctx) {
  for (const part of [slide, slide.layout, slide.layout?.master]) {
    const bg = path(part?.root, 'cSld', 'bg');
    if (!bg) continue;
    const bgPr = kid(bg, 'bgPr');
    if (bgPr) {
      const fill = await fillOf(bgPr, { ...ctx, part });
      if (fill) { applyCssFill(el, fill); return; }
    }
    const ref = kid(bg, 'bgRef');
    if (ref) {
      const c = colorOf(ref, ctx);
      if (c) { el.style.background = c.css; return; }
    }
  }
  el.style.background = `#${ctx.theme.colors[ctx.clrMap.bg1] || 'FFFFFF'}`;
}

function applyCssFill(el, fill) {
  if (fill.type === 'solid') el.style.background = fill.color;
  else if (fill.type === 'gradient') el.style.background = fill.css;
  else if (fill.type === 'image' && fill.url) {
    el.style.backgroundImage = `url("${fill.url}")`;
    el.style.backgroundSize = 'cover';
    el.style.backgroundPosition = 'center';
  }
}

// Reads a fill from an element that may hold noFill / solidFill / gradFill / blipFill / pattFill.
async function fillOf(spPr, ctx) {
  if (!spPr) return null;
  if (kid(spPr, 'noFill')) return { type: 'none' };
  const solid = kid(spPr, 'solidFill');
  if (solid) { const c = colorOf(solid, ctx); return c ? { type: 'solid', color: c.css } : null; }
  const grad = kid(spPr, 'gradFill');
  if (grad) {
    const stops = kids(kid(grad, 'gsLst'), 'gs').map((gs) => ({ pos: num(attr(gs, 'pos')) / 1000, color: colorOf(gs, ctx)?.css || '#000' })).sort((a, b) => a.pos - b.pos);
    if (!stops.length) return null;
    const lin = kid(grad, 'lin');
    const ang = lin ? num(attr(lin, 'ang')) / 60000 : 90;
    const isPath = !!kid(grad, 'path');
    const list = stops.map((s) => `${s.color} ${s.pos}%`).join(', ');
    return { type: 'gradient', stops, angle: ang, radial: isPath, css: isPath ? `radial-gradient(circle, ${list})` : `linear-gradient(${ang + 90}deg, ${list})` };
  }
  const blip = kid(spPr, 'blipFill');
  if (blip) {
    const url = await blipUrl(kid(blip, 'blip'), ctx);
    return { type: 'image', url };
  }
  const patt = kid(spPr, 'pattFill');
  if (patt) { const c = colorOf(kid(patt, 'fgClr'), ctx); return c ? { type: 'solid', color: c.css } : null; }
  if (kid(spPr, 'grpFill') && ctx.groupFill) return ctx.groupFill;
  return null;
}

async function blipUrl(blip, ctx) {
  const id = relAttr(blip, 'embed');
  if (!id) return null;
  const rel = ctx.part.rels.get(id);
  if (!rel || rel.external) return null;
  return ctx.pres.pkg.mediaUrl(rel.target);
}

function lineOf(spPr, style, ctx) {
  const ln = kid(spPr, 'ln');
  if (ln && kid(ln, 'noFill')) return null;
  let color = ln ? colorOf(kid(ln, 'solidFill'), ctx)?.css : null;
  let width = ln && attr(ln, 'w') ? Math.max(0.75, px(attr(ln, 'w'))) : null;
  if (!color) {
    const ref = kid(style, 'lnRef');
    if (ref && num(attr(ref, 'idx')) > 0) {
      color = colorOf(ref, ctx)?.css;
      width = width || [0, 0.75, 1.5, 2.25][Math.min(3, num(attr(ref, 'idx')))] * 4 / 3;
    }
  }
  if (!color) return null;
  const dash = attr(kid(ln, 'prstDash'), 'val');
  const w = width || 1;
  return {
    color,
    width: w,
    dash: dash && dash !== 'solid' ? (/dot/i.test(dash) ? `${w},${w * 2}` : `${w * 4},${w * 3}`) : null,
    head: attr(kid(ln, 'headEnd'), 'type'),
    tail: attr(kid(ln, 'tailEnd'), 'type'),
  };
}

// 2D transform from a group's child space into slide space.
const IDENTITY = { sx: 1, sy: 1, tx: 0, ty: 0 };
function apply(t, x, y) { return [t.tx + t.sx * x, t.ty + t.sy * y]; }

function xfrmOf(node) {
  const spPr = kid(node, 'spPr') || kid(node, 'grpSpPr');
  return kid(spPr, 'xfrm') || kid(node, 'xfrm');
}

function boxOf(xfrm, t) {
  if (!xfrm) return null;
  const off = kid(xfrm, 'off');
  const ext = kid(xfrm, 'ext');
  if (!off || !ext) return null;
  const [x, y] = apply(t, px(attr(off, 'x')), px(attr(off, 'y')));
  return {
    x, y,
    w: px(attr(ext, 'cx')) * t.sx,
    h: px(attr(ext, 'cy')) * t.sy,
    rot: num(attr(xfrm, 'rot')) / 60000,
    flipH: attr(xfrm, 'flipH') === '1',
    flipV: attr(xfrm, 'flipV') === '1',
  };
}

// Placeholders without their own position take it from the layout, then the master.
function inherited(node, ctx) {
  const ph = placeholderOf(node);
  if (!ph) return { ph: null, chain: [] };
  const chain = [];
  if (ctx.level === 'slide') {
    const l = findPlaceholder(ctx.layout?.phs, ph);
    if (l) chain.push({ node: l.node, part: ctx.layout });
    const m = findPlaceholder(ctx.master?.phs, l ? { type: l.type, idx: l.idx } : ph, true);
    if (m) chain.push({ node: m.node, part: ctx.master });
  } else if (ctx.level === 'layout') {
    const m = findPlaceholder(ctx.master?.phs, ph, true);
    if (m) chain.push({ node: m.node, part: ctx.master });
  }
  return { ph, chain };
}

async function renderTree(container, spTree, ctx, t, skipPlaceholders) {
  if (!spTree) return;
  const ctx0 = ctx;
  for (let node of Array.from(spTree.children)) {
    if (ctx0.tag && ctx0.topId === undefined) ctx = { ...ctx0, topId: ctx0.tag('s', node) };
    if (node.localName === 'AlternateContent') {
      ctx = { ...ctx, tag: null }; // two versions of one object: it can be deleted but not changed
      node = (kid(node, 'Fallback') || kid(node, 'Choice'))?.firstElementChild;
      if (!node) continue;
    }
    if (skipPlaceholders && placeholderOf(node)) continue;
    try {
      switch (node.localName) {
        case 'sp': await renderShape(container, node, ctx, t); break;
        case 'cxnSp': await renderShape(container, node, ctx, t); break;
        case 'pic': await renderPicture(container, node, ctx, t); break;
        case 'graphicFrame': await renderGraphicFrame(container, node, ctx, t); break;
        case 'grpSp': await renderGroup(container, node, ctx, t); break;
        default: break;
      }
    } catch (err) {
      console.warn('Skipped a slide element:', err);
    }
  }
}

async function renderGroup(container, node, ctx, t) {
  const xfrm = kid(kid(node, 'grpSpPr'), 'xfrm');
  let inner = t;
  if (xfrm) {
    const off = kid(xfrm, 'off'), ext = kid(xfrm, 'ext'), chOff = kid(xfrm, 'chOff'), chExt = kid(xfrm, 'chExt');
    const cx = px(attr(chExt, 'cx')) || 1, cy = px(attr(chExt, 'cy')) || 1;
    const sx = px(attr(ext, 'cx')) / cx || 1, sy = px(attr(ext, 'cy')) / cy || 1;
    const local = { sx, sy, tx: px(attr(off, 'x')) - px(attr(chOff, 'x')) * sx, ty: px(attr(off, 'y')) - px(attr(chOff, 'y')) * sy };
    inner = { sx: t.sx * local.sx, sy: t.sy * local.sy, tx: t.tx + t.sx * local.tx, ty: t.ty + t.sy * local.ty };
  }
  const groupFill = await fillOf(kid(node, 'grpSpPr'), ctx);
  await renderTree(container, node, { ...ctx, groupFill: groupFill || ctx.groupFill }, inner, false);
}

function placeElement(container, box, cls = 'el', topId = undefined) {
  const el = document.createElement('div');
  if (topId !== undefined) el.dataset.s = topId;
  el.className = cls;
  el.style.left = `${box.x}px`;
  el.style.top = `${box.y}px`;
  el.style.width = `${Math.max(0, box.w)}px`;
  el.style.height = `${Math.max(0, box.h)}px`;
  if (box.rot) el.style.transform = `rotate(${box.rot}deg)`;
  container.append(el);
  return el;
}

let svgSeq = 0;
const SVG_NS = 'http://www.w3.org/2000/svg';
function svgEl(name, attrs = {}) {
  const e = document.createElementNS(SVG_NS, name);
  for (const [k, v] of Object.entries(attrs)) if (v !== null && v !== undefined) e.setAttribute(k, String(v));
  return e;
}

// The text area inside common preset shapes, as insets {l, t, r, b} from the shape box
// (from the DrawingML preset definitions). Other shapes use the whole box.
function presetTextInsets(prst, w, h, avLst) {
  const adj = (name, def) => {
    const gd = kids(avLst, 'gd').find((g) => attr(g, 'name') === name);
    const m = /val\s+(-?\d+)/.exec(attr(gd, 'fmla') || '');
    return m ? Number(m[1]) : def;
  };
  const ss = Math.min(w, h);
  switch (prst) {
    case 'ellipse': case 'flowChartConnector': {
      const k = (1 - Math.SQRT1_2) / 2; // inscribed rectangle of the ellipse
      return { l: w * k, r: w * k, t: h * k, b: h * k };
    }
    case 'roundRect': {
      const i = (ss * Math.min(adj('adj', 16667), 50000) / 100000) * 0.29289;
      return { l: i, r: i, t: i, b: i };
    }
    case 'chevron': {
      const x1 = Math.min(w, ss * adj('adj', 50000) / 100000);
      const x2 = w - x1;
      return x2 > x1 ? { l: x1, r: x1, t: 0, b: 0 } : { l: 0, r: 0, t: 0, b: 0 };
    }
    case 'homePlate': {
      const x1 = Math.min(w, ss * adj('adj', 50000) / 100000);
      return { l: 0, r: x1 / 2, t: 0, b: 0 };
    }
    case 'diamond': return { l: w / 4, r: w / 4, t: h / 4, b: h / 4 };
    case 'triangle': return { l: w / 4, r: w / 4, t: h / 2, b: 0 };
    default: return null;
  }
}

// Preset shapes as SVG path data in a w×h box. Anything unknown falls back to a rectangle.
function presetPath(prst, w, h, avLst) {
  const adj = (name, def) => {
    const gd = kids(avLst, 'gd').find((g) => attr(g, 'name') === name);
    const m = /val\s+(-?\d+)/.exec(attr(gd, 'fmla') || '');
    return m ? Number(m[1]) : def;
  };
  const ss = Math.min(w, h);
  const poly = (pts) => `M${pts.map(([x, y]) => `${x},${y}`).join(' L')} Z`;
  switch (prst) {
    case 'ellipse': case 'flowChartConnector':
      return `M0,${h / 2} A${w / 2},${h / 2} 0 1 0 ${w},${h / 2} A${w / 2},${h / 2} 0 1 0 0,${h / 2} Z`;
    case 'roundRect': case 'flowChartAlternateProcess': {
      const r = Math.min(ss * adj('adj', 16667) / 100000, w / 2, h / 2);
      return `M${r},0 H${w - r} A${r},${r} 0 0 1 ${w},${r} V${h - r} A${r},${r} 0 0 1 ${w - r},${h} H${r} A${r},${r} 0 0 1 0,${h - r} V${r} A${r},${r} 0 0 1 ${r},0 Z`;
    }
    case 'triangle': { const a = w * adj('adj', 50000) / 100000; return poly([[a, 0], [w, h], [0, h]]); }
    case 'rtTriangle': return poly([[0, 0], [w, h], [0, h]]);
    case 'diamond': case 'flowChartDecision': return poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]);
    case 'parallelogram': case 'flowChartInputOutput': { const a = ss * adj('adj', 25000) / 100000; return poly([[a, 0], [w, 0], [w - a, h], [0, h]]); }
    case 'trapezoid': { const a = ss * adj('adj', 25000) / 100000; return poly([[a, 0], [w - a, 0], [w, h], [0, h]]); }
    case 'pentagon': case 'homePlate': { const a = Math.min(w, ss * adj('adj', 50000) / 100000); return poly([[0, 0], [w - a, 0], [w, h / 2], [w - a, h], [0, h]]); }
    case 'chevron': { const a = Math.min(w, ss * adj('adj', 50000) / 100000); return poly([[0, 0], [w - a, 0], [w, h / 2], [w - a, h], [0, h], [a, h / 2]]); }
    case 'hexagon': { const a = ss * adj('adj', 25000) / 100000; return poly([[a, 0], [w - a, 0], [w, h / 2], [w - a, h], [a, h], [0, h / 2]]); }
    case 'octagon': { const a = ss * adj('adj', 29289) / 100000; return poly([[a, 0], [w - a, 0], [w, a], [w, h - a], [w - a, h], [a, h], [0, h - a], [0, a]]); }
    case 'rightArrow': { const a1 = h * adj('adj1', 50000) / 100000, a2 = Math.min(w, ss * adj('adj2', 50000) / 100000); const t = (h - a1) / 2; return poly([[0, t], [w - a2, t], [w - a2, 0], [w, h / 2], [w - a2, h], [w - a2, h - t], [0, h - t]]); }
    case 'leftArrow': { const a1 = h * adj('adj1', 50000) / 100000, a2 = Math.min(w, ss * adj('adj2', 50000) / 100000); const t = (h - a1) / 2; return poly([[w, t], [a2, t], [a2, 0], [0, h / 2], [a2, h], [a2, h - t], [w, h - t]]); }
    case 'upArrow': { const a1 = w * adj('adj1', 50000) / 100000, a2 = Math.min(h, ss * adj('adj2', 50000) / 100000); const t = (w - a1) / 2; return poly([[t, h], [t, a2], [0, a2], [w / 2, 0], [w, a2], [w - t, a2], [w - t, h]]); }
    case 'downArrow': { const a1 = w * adj('adj1', 50000) / 100000, a2 = Math.min(h, ss * adj('adj2', 50000) / 100000); const t = (w - a1) / 2; return poly([[t, 0], [t, h - a2], [0, h - a2], [w / 2, h], [w, h - a2], [w - t, h - a2], [w - t, 0]]); }
    case 'star5': {
      const pts = [];
      for (let i = 0; i < 10; i++) {
        const r = i % 2 ? 0.38 : 0.5;
        const a = -Math.PI / 2 + (i * Math.PI) / 5;
        pts.push([w / 2 + Math.cos(a) * w * r, h / 2 + Math.sin(a) * h * r * 1.05]);
      }
      return poly(pts);
    }
    case 'plus': case 'flowChartSummingJunction': { const a = ss * adj('adj', 25000) / 100000; return poly([[a, 0], [w - a, 0], [w - a, a], [w, a], [w, h - a], [w - a, h - a], [w - a, h], [a, h], [a, h - a], [0, h - a], [0, a], [a, a]]); }
    case 'snip1Rect': { const a = ss * adj('adj', 16667) / 100000; return poly([[0, 0], [w - a, 0], [w, a], [w, h], [0, h]]); }
    case 'round1Rect': { const r = ss * adj('adj', 16667) / 100000; return `M0,0 H${w - r} A${r},${r} 0 0 1 ${w},${r} V${h} H0 Z`; }
    case 'round2SameRect': { const r = ss * adj('adj1', 16667) / 100000; return `M${r},0 H${w - r} A${r},${r} 0 0 1 ${w},${r} V${h} H0 V${r} A${r},${r} 0 0 1 ${r},0 Z`; }
    case 'flowChartTerminator': { const r = Math.min(h / 2, w / 2); return `M${r},0 H${w - r} A${r},${r} 0 0 1 ${w - r},${h} H${r} A${r},${r} 0 0 1 ${r},0 Z`; }
    case 'donut': { const a = ss * adj('adj', 25000) / 100000; return `M0,${h / 2} A${w / 2},${h / 2} 0 1 0 ${w},${h / 2} A${w / 2},${h / 2} 0 1 0 0,${h / 2} Z M${a},${h / 2} A${w / 2 - a},${h / 2 - a} 0 1 1 ${w - a},${h / 2} A${w / 2 - a},${h / 2 - a} 0 1 1 ${a},${h / 2} Z`; }
    case 'line': case 'straightConnector1': case 'bentConnector2': case 'bentConnector3': case 'curvedConnector3':
      return null;
    default:
      return `M0,0 H${w} V${h} H0 Z`;
  }
}

function customPath(custGeom, w, h) {
  let d = '';
  for (const p of kids(kid(custGeom, 'pathLst'), 'path')) {
    const pw = num(attr(p, 'w')) || 1, ph = num(attr(p, 'h')) || 1;
    const X = (v) => (num(v) / pw) * w;
    const Y = (v) => (num(v) / ph) * h;
    let cx = 0, cy = 0;
    for (const cmd of Array.from(p.children)) {
      const pts = kids(cmd, 'pt').map((pt) => [X(attr(pt, 'x')), Y(attr(pt, 'y'))]);
      switch (cmd.localName) {
        case 'moveTo': d += `M${pts[0]} `; [cx, cy] = pts[0]; break;
        case 'lnTo': d += `L${pts[0]} `; [cx, cy] = pts[0]; break;
        case 'cubicBezTo': d += `C${pts.join(' ')} `; [cx, cy] = pts[2]; break;
        case 'quadBezTo': d += `Q${pts.join(' ')} `; [cx, cy] = pts[1]; break;
        case 'arcTo': {
          const wR = (num(attr(cmd, 'wR')) / pw) * w, hR = (num(attr(cmd, 'hR')) / ph) * h;
          const st = num(attr(cmd, 'stAng')) / 60000 * Math.PI / 180, sw = num(attr(cmd, 'swAng')) / 60000 * Math.PI / 180;
          const ox = cx - wR * Math.cos(st), oy = cy - hR * Math.sin(st);
          const ex = ox + wR * Math.cos(st + sw), ey = oy + hR * Math.sin(st + sw);
          d += `A${wR},${hR} 0 ${Math.abs(sw) > Math.PI ? 1 : 0} ${sw > 0 ? 1 : 0} ${ex},${ey} `;
          cx = ex; cy = ey;
          break;
        }
        case 'close': d += 'Z '; break;
        default: break;
      }
    }
  }
  return d.trim() || null;
}

async function renderShape(container, node, ctx, t) {
  const { chain } = inherited(node, ctx);
  const spPr = kid(node, 'spPr');
  const style = kid(node, 'style');
  let xfrm = kid(spPr, 'xfrm');
  for (const c of chain) if (!xfrm) xfrm = kid(kid(c.node, 'spPr'), 'xfrm');
  const box = boxOf(xfrm, t);
  if (!box) return;
  const el = placeElement(container, box, 'el', ctx.topId);

  // Geometry, fill and outline drawn as SVG.
  const geom = kid(spPr, 'prstGeom');
  const prst = geom ? attr(geom, 'prst') : kid(spPr, 'custGeom') ? 'cust' : 'rect';
  let fill = await fillOf(spPr, ctx);
  if (!fill && style) {
    const ref = kid(style, 'fillRef');
    if (ref && num(attr(ref, 'idx')) > 0) { const c = colorOf(ref, ctx); if (c) fill = { type: 'solid', color: c.css }; }
  }
  if (!fill) for (const c of chain) { fill = await fillOf(kid(c.node, 'spPr'), { ...ctx, part: c.part }); if (fill) break; }
  const line = lineOf(spPr, style, ctx);
  const isLine = node.localName === 'cxnSp' || ['line', 'straightConnector1', 'bentConnector2', 'bentConnector3', 'curvedConnector3'].includes(prst);
  const d = prst === 'cust' ? customPath(kid(spPr, 'custGeom'), box.w, box.h) : presetPath(prst, box.w, box.h, kid(geom, 'avLst'));

  if (isLine || (fill && fill.type !== 'none') || line) {
    const pad = (line?.width || 0) + 6;
    const svg = svgEl('svg', { width: box.w + pad * 2, height: box.h + pad * 2, viewBox: `${-pad} ${-pad} ${box.w + pad * 2} ${box.h + pad * 2}` });
    svg.style.position = 'absolute';
    svg.style.left = `${-pad}px`;
    svg.style.top = `${-pad}px`;
    svg.style.overflow = 'visible';
    const flip = [];
    if (box.flipH) flip.push(`translate(${box.w},0) scale(-1,1)`);
    if (box.flipV) flip.push(`translate(0,${box.h}) scale(1,-1)`);
    const g = svgEl('g', { transform: flip.join(' ') || null });
    const defs = svgEl('defs');
    svg.append(defs, g);
    const id = `s${++svgSeq}`;
    if (isLine) {
      if (line) {
        const ln = svgEl('line', { x1: 0, y1: 0, x2: box.w, y2: box.h, stroke: line.color, 'stroke-width': line.width, 'stroke-dasharray': line.dash, 'stroke-linecap': 'round' });
        addArrows(defs, ln, line, id);
        g.append(ln);
      }
    } else if (d) {
      let fillAttr = 'none';
      if (fill?.type === 'solid') fillAttr = fill.color;
      else if (fill?.type === 'gradient') {
        const grad = fill.radial ? svgEl('radialGradient', { id: `${id}g` }) : svgEl('linearGradient', { id: `${id}g`, gradientTransform: `rotate(${fill.angle} .5 .5)` });
        fill.stops.forEach((s) => grad.append(svgEl('stop', { offset: `${s.pos}%`, 'stop-color': s.color })));
        defs.append(grad);
        fillAttr = `url(#${id}g)`;
      } else if (fill?.type === 'image' && fill.url) {
        const clip = svgEl('clipPath', { id: `${id}c` });
        clip.append(svgEl('path', { d }));
        defs.append(clip);
        const img = svgEl('image', { href: fill.url, x: 0, y: 0, width: box.w, height: box.h, preserveAspectRatio: 'none', 'clip-path': `url(#${id}c)` });
        g.append(img);
      }
      g.append(svgEl('path', { d, fill: fillAttr, stroke: line?.color || 'none', 'stroke-width': line?.width || 0, 'stroke-dasharray': line?.dash, 'fill-rule': 'evenodd' }));
    }
    el.append(svg);
  }

  const txBody = kid(node, 'txBody');
  if (txBody) await renderText(el, txBody, node, chain, ctx, box);
}

function addArrows(defs, lineEl, line, id) {
  const mk = (name, kind) => {
    if (!kind || kind === 'none') return null;
    const m = svgEl('marker', { id: `${id}${name}`, viewBox: '0 0 10 10', refX: 8, refY: 5, markerWidth: 4, markerHeight: 4, orient: 'auto-start-reverse' });
    m.append(kind === 'oval' ? svgEl('circle', { cx: 5, cy: 5, r: 4, fill: line.color }) : svgEl('path', { d: 'M0,0 L10,5 L0,10 Z', fill: line.color }));
    defs.append(m);
    return `url(#${id}${name})`;
  };
  const start = mk('h', line.head);
  const end = mk('t', line.tail);
  if (start) lineEl.setAttribute('marker-start', start);
  if (end) lineEl.setAttribute('marker-end', end);
}

async function renderPicture(container, node, ctx, t) {
  const { chain } = inherited(node, ctx);
  let xfrm = kid(kid(node, 'spPr'), 'xfrm');
  for (const c of chain) if (!xfrm) xfrm = kid(kid(c.node, 'spPr'), 'xfrm');
  const box = boxOf(xfrm, t);
  if (!box) return;
  const el = placeElement(container, box, 'el', ctx.topId);
  el.style.overflow = 'hidden';
  const blipFill = kid(node, 'blipFill');
  const blip = kid(blipFill, 'blip');
  const url = await blipUrl(blip, ctx);
  const geom = attr(kid(kid(node, 'spPr'), 'prstGeom'), 'prst');
  if (geom === 'ellipse') el.style.borderRadius = '50%';
  else if (geom === 'roundRect') el.style.borderRadius = `${Math.min(box.w, box.h) * 0.1667}px`;
  if (!url) {
    const rel = ctx.part.rels.get(relAttr(blip, 'embed'));
    const ext = rel?.target?.split('.').pop()?.toUpperCase() || 'this';
    el.append(placeholderBox(`Picture (${ext} format isn't shown)`));
    return;
  }
  const img = document.createElement('img');
  img.alt = '';
  img.draggable = false;
  img.src = url;
  const src = kid(blipFill, 'srcRect');
  if (src) {
    const l = num(attr(src, 'l')) / 100000, r = num(attr(src, 'r')) / 100000, tp = num(attr(src, 't')) / 100000, b = num(attr(src, 'b')) / 100000;
    const fw = 1 - l - r || 1, fh = 1 - tp - b || 1;
    Object.assign(img.style, { position: 'absolute', width: `${box.w / fw}px`, height: `${box.h / fh}px`, left: `${(-l * box.w) / fw}px`, top: `${(-tp * box.h) / fh}px`, maxWidth: 'none' });
  }
  if (box.flipH || box.flipV) img.style.transform = `scale(${box.flipH ? -1 : 1},${box.flipV ? -1 : 1})`;
  el.append(img);
  const line = lineOf(kid(node, 'spPr'), kid(node, 'style'), ctx);
  if (line) el.style.outline = `${line.width}px solid ${line.color}`;
}

function placeholderBox(label) {
  const d = document.createElement('div');
  d.className = 'unsupported';
  d.textContent = label;
  return d;
}

async function renderGraphicFrame(container, node, ctx, t) {
  const box = boxOf(kid(node, 'xfrm'), t);
  if (!box) return;
  const data = path(node, 'graphic', 'graphicData');
  const uri = attr(data, 'uri') || '';
  const el = placeElement(container, box, 'el', ctx.topId);
  if (uri.endsWith('/table')) {
    await renderTable(el, kid(data, 'tbl'), ctx);
  } else if (uri.endsWith('/chart')) {
    await renderChart(el, data, box, ctx);
  } else if (uri.endsWith('/diagram')) {
    el.append(placeholderBox('SmartArt (not shown in this version)'));
  } else {
    el.append(placeholderBox('Embedded object'));
  }
}

// Charts are drawn from the values cached in the chart part (PowerPoint always saves them).
async function renderChart(el, data, box, ctx) {
  const chartEl = kids(data, 'chart')[0];
  const rel = chartEl ? ctx.part?.rels?.get(relAttr(chartEl, 'id')) : null;
  let svg = null;
  try {
    const doc = rel && !rel.external ? await ctx.pres.pkg.xml(rel.target) : null;
    const model = doc ? parseChart(doc, { theme: ctx.theme.colors }) : null;
    if (model) svg = chartSvg(model, box.w, box.h, { background: 'none' });
  } catch { svg = null; }
  if (svg) {
    el.classList.add('chart');
    el.innerHTML = svg;
  } else {
    el.append(placeholderBox('Chart that Pitview couldn\'t read'));
  }
}

async function renderTable(el, tbl, ctx) {
  const tblPr = kid(tbl, 'tblPr');
  const firstRow = attr(tblPr, 'firstRow') === '1';
  const bandRow = attr(tblPr, 'bandRow') === '1';
  const accent = `#${ctx.theme.colors.accent1 || '4472C4'}`;
  const table = document.createElement('table');
  const colgroup = document.createElement('colgroup');
  for (const gc of kids(kid(tbl, 'tblGrid'), 'gridCol')) {
    const col = document.createElement('col');
    col.style.width = `${px(attr(gc, 'w'))}px`;
    colgroup.append(col);
  }
  table.append(colgroup);
  const rows = kids(tbl, 'tr');
  for (let ri = 0; ri < rows.length; ri++) {
    const tr = document.createElement('tr');
    tr.style.height = `${px(attr(rows[ri], 'h'))}px`;
    for (const tc of kids(rows[ri], 'tc')) {
      if (attr(tc, 'hMerge') === '1' || attr(tc, 'vMerge') === '1') continue;
      const td = document.createElement('td');
      if (attr(tc, 'gridSpan')) td.colSpan = num(attr(tc, 'gridSpan'));
      if (attr(tc, 'rowSpan')) td.rowSpan = num(attr(tc, 'rowSpan'));
      const tcPr = kid(tc, 'tcPr');
      const fill = await fillOf(tcPr, ctx);
      const header = firstRow && ri === 0;
      if (fill?.type === 'solid') td.style.background = fill.color;
      else if (!fill && header) td.style.background = accent;
      else if (!fill && bandRow) td.style.background = (ri - (firstRow ? 1 : 0)) % 2 === 0 ? `color-mix(in srgb, ${accent} 22%, white)` : `color-mix(in srgb, ${accent} 10%, white)`;
      for (const [side, tag] of [['left', 'lnL'], ['right', 'lnR'], ['top', 'lnT'], ['bottom', 'lnB']]) {
        const ln = kid(tcPr, tag);
        if (ln && !kid(ln, 'noFill')) {
          const c = colorOf(kid(ln, 'solidFill'), ctx);
          if (c) td.style[`border${side[0].toUpperCase()}${side.slice(1)}`] = `${Math.max(1, px(attr(ln, 'w') || 12700))}px solid ${c.css}`;
        } else if (!tcPr || !ln) {
          td.style[`border${side[0].toUpperCase()}${side.slice(1)}`] = '1px solid #fff';
        }
      }
      td.style.padding = `${px(attr(tcPr, 'marT') ?? 45720)}px ${px(attr(tcPr, 'marR') ?? 91440)}px ${px(attr(tcPr, 'marB') ?? 45720)}px ${px(attr(tcPr, 'marL') ?? 91440)}px`;
      const anchor = attr(tcPr, 'anchor');
      td.style.verticalAlign = anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : 'top';
      const holder = document.createElement('div');
      td.append(holder);
      const txBody = kid(tc, 'txBody');
      if (txBody && ctx.tag) { holder.className = 'cell-txt'; holder.dataset.tx = ctx.tag('tx', txBody); }
      if (txBody) await renderParagraphs(holder, txBody, [], { ...ctx, defaultColor: header && !fill ? '#FFFFFF' : null, defaultBold: header }, 18 * 4 / 3, 'other');
      tr.append(td);
    }
    table.append(tr);
  }
  el.append(table);
}

// ---------- Text ----------
function txStyleKind(ph) {
  if (!ph) return 'other';
  if (TITLE_TYPES.has(ph.type)) return 'title';
  if (['dt', 'ftr', 'sldNum', 'hdr'].includes(ph.type)) return 'other';
  return 'body';
}

async function renderText(el, txBody, node, chain, ctx, box) {
  const ph = placeholderOf(node);
  const bodyPrs = [kid(txBody, 'bodyPr'), ...chain.map((c) => path(c.node, 'txBody', 'bodyPr'))];
  const bp = (name) => { for (const b of bodyPrs) { const v = attr(b, name); if (v != null) return v; } return null; };
  const hasText = Array.from(txBody.getElementsByTagNameNS('*', 't')).some((n) => n.textContent.length);
  if (!hasText && !ctx.tag) return;

  const txt = document.createElement('div');
  txt.className = 'txt';
  if (ctx.tag) {
    txt.dataset.tx = ctx.tag('tx', txBody);
    if (ph && !hasText) txt.dataset.prompt = TITLE_TYPES.has(ph.type) ? 'Click to add a title' : 'Click to add text';
  }
  const geom = kid(kid(node, 'spPr'), 'prstGeom');
  const inset = geom && box ? presetTextInsets(attr(geom, 'prst'), box.w, box.h, kid(geom, 'avLst')) : null;
  if (inset) txt.style.inset = `${inset.t}px ${inset.r}px ${inset.b}px ${inset.l}px`;
  const ins = (name, def) => px(bp(name) ?? def);
  txt.style.padding = `${ins('tIns', 45720)}px ${ins('rIns', 91440)}px ${ins('bIns', 45720)}px ${ins('lIns', 91440)}px`;
  const anchor = bp('anchor') || (ph && TITLE_TYPES.has(ph.type) ? 'ctr' : 't');
  txt.style.justifyContent = anchor === 'ctr' ? 'center' : anchor === 'b' ? 'flex-end' : 'flex-start';
  if (bp('wrap') === 'none') txt.style.whiteSpace = 'nowrap';
  const vert = bp('vert');
  if (vert === 'vert' || vert === 'eaVert') txt.style.writingMode = 'vertical-rl';
  else if (vert === 'vert270') { txt.style.writingMode = 'vertical-rl'; txt.style.transform = 'rotate(180deg)'; }

  let fontScale = 1;
  let spacingScale = 1;
  for (const b of bodyPrs) {
    const fit = kid(b, 'normAutofit');
    if (fit) {
      fontScale = num(attr(fit, 'fontScale'), 100000) / 100000;
      spacingScale = 1 - num(attr(fit, 'lnSpcReduction'), 0) / 100000;
      break;
    }
  }
  if (box.flipV) txt.style.transform = 'rotate(180deg)';
  if (ctx.tag) txt.dataset.scale = String(fontScale);

  const lstStyles = [kid(txBody, 'lstStyle'), ...chain.map((c) => path(c.node, 'txBody', 'lstStyle'))];
  const kind = txStyleKind(ph);
  // The style shapes' own font reference (for text on coloured shapes).
  const fontRef = kid(kid(node, 'style'), 'fontRef');
  const refColor = fontRef ? colorOf(fontRef, ctx)?.css : null;
  await renderParagraphs(txt, txBody, lstStyles, { ...ctx, fontScale, spacingScale, refColor }, 18 * 4 / 3, kind);
  el.append(txt);
}

function levelEls(lstStyles, lvl, ctx, kind) {
  const name = `lvl${lvl + 1}pPr`;
  const out = lstStyles.map((s) => kid(s, name));
  const master = ctx.master;
  if (master) out.push(kid(master.txStyles[kind], name));
  out.push(kid(ctx.pres.defaultTextStyle, name));
  return out.filter(Boolean);
}

const firstAttr = (els, name) => { for (const e of els) { const v = attr(e, name); if (v != null) return v; } return null; };
const firstKid = (els, name) => { for (const e of els) { const v = kid(e, name); if (v) return v; } return null; };

const AUTO_NUM = {
  arabicPeriod: (n) => `${n}.`, arabicParenR: (n) => `${n})`, arabicParenBoth: (n) => `(${n})`, arabicPlain: (n) => `${n}`,
  alphaLcPeriod: (n) => `${alpha(n)}.`, alphaUcPeriod: (n) => `${alpha(n).toUpperCase()}.`, alphaLcParenR: (n) => `${alpha(n)})`, alphaUcParenR: (n) => `${alpha(n).toUpperCase()})`,
  romanLcPeriod: (n) => `${roman(n).toLowerCase()}.`, romanUcPeriod: (n) => `${roman(n)}.`,
};
function alpha(n) { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(97 + ((n - 1) % 26)) + s; return s; }
function roman(n) {
  const map = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
  let s = '';
  for (const [v, r] of map) while (n >= v) { s += r; n -= v; }
  return s;
}

function fontFamily(face, ctx) {
  let f = face;
  if (f === '+mj-lt') f = ctx.theme.fonts.major;
  else if (f === '+mn-lt' || !f) f = ctx.theme.fonts.minor;
  f = String(f || '').replace(/["\\;{}]/g, '');
  return `"${f}", Calibri, "Segoe UI", Arial, sans-serif`;
}

async function renderParagraphs(target, txBody, lstStyles, ctx, defaultSizePx, kind) {
  const counters = [];
  const scale = ctx.fontScale || 1;
  const lineScale = ctx.spacingScale || 1;
  for (const p of kids(txBody, 'p')) {
    const pPr = kid(p, 'pPr');
    const lvl = num(attr(pPr, 'lvl'));
    const levels = levelEls(lstStyles, lvl, ctx, kind);
    const pChain = [pPr, ...levels].filter(Boolean);
    const defR = pChain.map((e) => kid(e, 'defRPr')).filter(Boolean);
    // Colour precedence: the run, the shape's own list style, the shape style, then masters.
    const ownR = [kid(pPr, 'defRPr'), kid(kid(lstStyles[0], `lvl${lvl + 1}pPr`), 'defRPr')].filter(Boolean);
    const colorOfRun = (rPr) => resolveRunColor([rPr, ...ownR], defR, ctx);
    const para = document.createElement('p');
    if (ctx.tag) para.dataset.p = ctx.tag('p', p);

    const algn = firstAttr(pChain, 'algn');
    para.style.textAlign = { ctr: 'center', r: 'right', just: 'justify', dist: 'justify' }[algn] || 'left';
    const marL = px(firstAttr(pChain, 'marL') || 0);
    const indent = px(firstAttr(pChain, 'indent') || 0);
    para.style.paddingLeft = `${marL}px`;
    para.style.textIndent = `${indent}px`;

    const runs = Array.from(p.children).filter((c) => ['r', 'br', 'fld'].includes(c.localName));
    const endRPr = kid(p, 'endParaRPr');
    const firstRPr = kid(runs.find((r) => r.localName !== 'br'), 'rPr') || endRPr;
    const sizeOf = (rPr) => {
      const sz = attr(rPr, 'sz') || firstAttr(defR, 'sz');
      return (sz ? ptToPx(num(sz) / 100) : defaultSizePx) * scale;
    };
    const baseSize = sizeOf(firstRPr);

    const spacing = (tag) => {
      const el = firstKid(pChain, tag);
      if (!el) return null;
      const pct = kid(el, 'spcPct');
      const pts = kid(el, 'spcPts');
      if (pct) return { pct: num(attr(pct, 'val')) / 100000 };
      if (pts) return { px: ptToPx(num(attr(pts, 'val')) / 100) };
      return null;
    };
    const ln = spacing('lnSpc');
    para.style.lineHeight = ln?.pct ? String(Math.max(0.6, ln.pct * 1.2 * lineScale)) : ln?.px ? `${ln.px}px` : String(1.2 * lineScale);
    const bef = spacing('spcBef');
    const aft = spacing('spcAft');
    if (bef) para.style.marginTop = `${bef.px ?? bef.pct * baseSize}px`;
    if (aft) para.style.marginBottom = `${aft.px ?? aft.pct * baseSize}px`;

    // Bullets: the first level that says anything about bullets decides.
    const bulletOwner = pChain.find((e) => kid(e, 'buNone') || kid(e, 'buChar') || kid(e, 'buAutoNum') || kid(e, 'buBlip'));
    const hasRuns = runs.some((r) => r.localName !== 'br' && (kid(r, 't')?.textContent || '').length);
    counters.length = lvl + 1;
    if (bulletOwner && hasRuns && !kid(bulletOwner, 'buNone')) {
      const bu = document.createElement('span');
      bu.className = 'bul';
      if (ctx.tag) { bu.dataset.skip = ''; bu.contentEditable = 'false'; }
      const buChar = kid(bulletOwner, 'buChar');
      const auto = kid(bulletOwner, 'buAutoNum');
      if (buChar) bu.textContent = attr(buChar, 'char') || '•';
      else if (auto) {
        counters[lvl] = (counters[lvl] ?? num(attr(auto, 'startAt'), 1) - 1) + 1;
        bu.textContent = (AUTO_NUM[attr(auto, 'type')] || AUTO_NUM.arabicPeriod)(counters[lvl]);
      } else bu.textContent = '•';
      const buFont = attr(firstKid(pChain, 'buFont'), 'typeface');
      if (buFont && buChar) bu.style.fontFamily = fontFamily(buFont, ctx);
      const buClr = firstKid(pChain, 'buClr');
      const bc = buClr ? colorOf(buClr, ctx) : null;
      const buSz = firstKid(pChain, 'buSzPct');
      bu.style.fontSize = `${baseSize * (buSz ? num(attr(buSz, 'val')) / 100000 : 1)}px`;
      bu.style.color = bc?.css || colorOfRun(firstRPr) || '';
      bu.style.minWidth = `${Math.max(0, -indent)}px`;
      bu.style.textIndent = '0';
      para.append(bu);
    } else if (!bulletOwner || !hasRuns) {
      counters[lvl] = undefined;
    }

    if (!runs.length || !hasRuns) {
      // Keep empty paragraphs the right height.
      const span = document.createElement('span');
      span.textContent = '\u200b';
      span.style.fontSize = `${sizeOf(endRPr)}px`;
      para.append(span);
    }
    for (const r of runs) {
      if (r.localName === 'br') {
        const br = document.createElement('br');
        if (ctx.tag) br.dataset.r = ctx.tag('r', r);
        para.append(br);
        continue;
      }
      const rPr = kid(r, 'rPr');
      let text = kid(r, 't')?.textContent ?? '';
      if (r.localName === 'fld' && attr(r, 'type') === 'slidenum') text = String(ctx.slideNumber);
      const span = document.createElement('span');
      if (ctx.tag) {
        span.dataset.r = ctx.tag('r', r);
        if (r.localName === 'fld') { span.dataset.atom = ''; span.contentEditable = 'false'; }
      }
      const rChain = [rPr, ...defR].filter(Boolean);
      span.style.fontSize = `${sizeOf(rPr)}px`;
      const b = firstAttr(rChain, 'b');
      if (b === '1' || (b == null && ctx.defaultBold)) span.style.fontWeight = '700';
      if (firstAttr(rChain, 'i') === '1') span.style.fontStyle = 'italic';
      const u = firstAttr(rChain, 'u');
      const strike = firstAttr(rChain, 'strike');
      const deco = [u && u !== 'none' ? 'underline' : '', strike && strike !== 'noStrike' ? 'line-through' : ''].filter(Boolean).join(' ');
      if (deco) span.style.textDecoration = deco;
      if (firstAttr(rChain, 'cap') === 'all') span.style.textTransform = 'uppercase';
      else if (firstAttr(rChain, 'cap') === 'small') span.style.fontVariant = 'small-caps';
      const baseline = num(firstAttr(rChain, 'baseline'));
      if (baseline) { span.style.verticalAlign = baseline > 0 ? 'super' : 'sub'; span.style.fontSize = `${sizeOf(rPr) * 0.7}px`; }
      const spc = firstAttr(rChain, 'spc');
      if (spc) span.style.letterSpacing = `${ptToPx(num(spc) / 100)}px`;
      const face = attr(firstKid(rChain, 'latin'), 'typeface') || (kind === 'title' ? '+mj-lt' : '+mn-lt');
      span.style.fontFamily = fontFamily(face, ctx);
      const link = kid(rPr, 'hlinkClick');
      const linkTarget = link ? ctx.part?.rels?.get(relAttr(link, 'id')) : null;
      span.style.color = (linkTarget && !kid(rPr, 'solidFill') ? `#${ctx.theme.colors.hlink}` : colorOfRun(rPr)) || '';
      if (linkTarget?.external && /^(https?:|mailto:)/i.test(linkTarget.target)) {
        span.dataset.href = linkTarget.target;
        span.style.textDecoration = 'underline';
        span.style.cursor = 'pointer';
      }
      const highlight = kid(rPr, 'highlight');
      if (highlight) span.style.background = colorOf(highlight, ctx)?.css || '';
      span.textContent = text;
      para.append(span);
    }
    target.append(para);
  }
}

function runFill(list, ctx) {
  for (const e of list) {
    if (!e) continue;
    const fill = kid(e, 'solidFill');
    if (fill) return colorOf(fill, ctx)?.css || null;
    const grad = kid(e, 'gradFill');
    if (grad) return colorOf(kid(kid(grad, 'gsLst'), 'gs'), ctx)?.css || null;
  }
  return null;
}

function resolveRunColor(own, inherited, ctx) {
  const direct = runFill(own, ctx);
  if (direct) return direct;
  if (ctx.defaultColor) return ctx.defaultColor;
  if (ctx.refColor) return ctx.refColor;
  const fromStyles = runFill(inherited, ctx);
  if (fromStyles) return fromStyles;
  return `#${ctx.theme.colors[ctx.clrMap.tx1] || '000000'}`;
}

export function disposePresentation(pres) {
  pres?.pkg?.dispose();
}
