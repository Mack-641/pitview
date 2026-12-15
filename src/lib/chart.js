// Draws Office charts (DrawingML chart parts, chartN.xml) as SVG.
//
// Office files keep a copy of every value a chart shows (the "cache"), so a chart can be
// drawn without recalculating anything. Supported: column and bar (clustered, stacked,
// 100%), line, area, pie, doughnut, scatter, and combinations of bar, line and area on one
// pair of axes. Other kinds (radar, stock, surface, bubble, the 2016 chart types) get a
// labelled placeholder.
import { formatValue } from './numfmt.js';

const MAX_POINTS = 5000;      // per series
const MAX_SERIES = 60;
const FONT = 'Segoe UI, system-ui, -apple-system, sans-serif';
const TEXT = '#595959';
const GRID = '#D9D9D9';
const DEFAULT_ACCENTS = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];

// ---------- XML helpers (work with the browser DOM and with xmldom in tests) ----------
const elems = (el) => (el ? Array.prototype.filter.call(el.childNodes, (n) => n.nodeType === 1) : []);
const kids = (el, name) => elems(el).filter((c) => c.localName === name);
const kid = (el, name) => elems(el).find((c) => c.localName === name) || null;
const at = (el, ...names) => names.reduce((e, n) => kid(e, n), el);
const val = (el, d = null) => (el && el.getAttribute('val') !== null && el.getAttribute('val') !== '' ? el.getAttribute('val') : d);
const textOf = (el) => (el ? el.textContent : '');
function allText(el) {
  // Text of an <a:p>-style rich text body, paragraphs joined with spaces.
  if (!el) return '';
  const out = [];
  const walk = (n) => { for (const c of elems(n)) { if (c.localName === 't') out.push(c.textContent); else walk(c); } };
  for (const p of elems(el).filter((c) => c.localName === 'p')) { walk(p); out.push(' '); }
  if (!out.length) walk(el);
  return out.join('').replace(/\s+/g, ' ').trim();
}

const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const fmtNum = (n) => (Math.abs(n) < 1e-9 ? '0' : String(+n.toFixed(2)));

// ---------- Colours ----------
function hexToRgb(h) { const n = parseInt(h, 16); return [(n >> 16) & 255, (n >> 8) & 255, n & 255]; }
function rgbToHex(rgb) { return rgb.map((v) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, '0')).join('').toUpperCase(); }
function rgbToHsl([r, g, b]) {
  r /= 255; g /= 255; b /= 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h / 6, s, l];
}
function hslToRgb([h, s, l]) {
  if (!s) return [l * 255, l * 255, l * 255];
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
  return [f(h + 1 / 3) * 255, f(h) * 255, f(h - 1 / 3) * 255];
}
function adjust(hex, mods) {
  let [h, s, l] = rgbToHsl(hexToRgb(hex));
  let rgb = null;
  for (const m of mods) {
    const v = Number(val(m)) / 100000;
    if (!Number.isFinite(v)) continue;
    if (m.localName === 'lumMod') l *= v;
    else if (m.localName === 'lumOff') l += v;
    else if (m.localName === 'shade') { rgb = hslToRgb([h, s, l]).map((c) => c * v); [h, s, l] = rgbToHsl(rgb); }
    else if (m.localName === 'tint') { rgb = hslToRgb([h, s, l]).map((c) => c + (255 - c) * (1 - v)); [h, s, l] = rgbToHsl(rgb); }
  }
  return rgbToHex(hslToRgb([h, s, Math.max(0, Math.min(1, l))]));
}

const SCHEME_ALIAS = { tx1: 'dk1', tx2: 'dk2', bg1: 'lt1', bg2: 'lt2' };
function colorFrom(fill, theme) {
  if (!fill) return null;
  const c = elems(fill)[0];
  if (!c) return null;
  let hex = null;
  if (c.localName === 'srgbClr') hex = val(c);
  else if (c.localName === 'schemeClr') hex = theme[SCHEME_ALIAS[val(c)] || val(c)];
  else if (c.localName === 'sysClr') hex = c.getAttribute('lastClr') || (val(c) === 'window' ? 'FFFFFF' : '000000');
  else if (c.localName === 'prstClr') hex = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '00FF00', blue: '0000FF', yellow: 'FFFF00', gray: '808080' }[val(c)];
  if (!hex || !/^[0-9A-F]{6}$/i.test(hex)) return null;
  hex = adjust(hex, elems(c));
  const alpha = kid(c, 'alpha');
  return { hex: `#${hex}`, opacity: alpha ? Math.max(0, Math.min(1, Number(val(alpha)) / 100000)) : 1 };
}

// Fill and line colour of an spPr element: { fill, line, noFill, noLine }.
function shapeStyle(spPr, theme) {
  const out = { fill: null, line: null, noFill: false, noLine: false, lineWidth: null };
  if (!spPr) return out;
  const solid = kid(spPr, 'solidFill');
  if (solid) out.fill = colorFrom(solid, theme);
  else if (kid(spPr, 'gradFill')) {
    const gs = at(spPr, 'gradFill', 'gsLst');
    const first = kid(gs, 'gs');
    if (first) out.fill = colorFrom(first, theme);
  } else if (kid(spPr, 'noFill')) out.noFill = true;
  const ln = kid(spPr, 'ln');
  if (ln) {
    if (kid(ln, 'noFill')) out.noLine = true;
    else if (kid(ln, 'solidFill')) out.line = colorFrom(kid(ln, 'solidFill'), theme);
    const w = Number(ln.getAttribute('w'));
    if (w > 0) out.lineWidth = Math.max(0.5, Math.min(8, w / 12700 * 4 / 3));
  }
  return out;
}

// Colour of point i in a pie or vary-colour chart, from the file's theme accents.
function pointColor(model, i) {
  const t = {};
  (model.accents || DEFAULT_ACCENTS).forEach((a, k) => { t[`accent${k + 1}`] = a; });
  return accentColor(t, i);
}

function accentColor(theme, i) {
  const accents = [1, 2, 3, 4, 5, 6].map((k) => theme[`accent${k}`] || DEFAULT_ACCENTS[k - 1]);
  const base = accents[i % 6];
  const round = Math.floor(i / 6);
  if (!round) return { hex: `#${base}`, opacity: 1 };
  // Office repeats the six accents darker, then lighter.
  const [h, s, l] = rgbToHsl(hexToRgb(base));
  const nl = round % 2 ? l * 0.6 : Math.min(0.9, l + (1 - l) * 0.4);
  return { hex: `#${rgbToHex(hslToRgb([h, s, nl]))}`, opacity: 1 };
}

// ---------- Data ----------
// Parses "Sheet 1!$A$1:$B$4" or "'My sheet'!A1:A4" into a sheet name and 0-based box.
export function parseRef(f) {
  const m = /^(?:(?:'((?:[^']|'')+)'|([^!'()]+))!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/.exec(String(f || '').trim().replace(/^\(|\)$/g, ''));
  if (!m) return null;
  const col = (s) => { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
  return {
    sheet: m[1] ? m[1].replace(/''/g, "'") : (m[2] || null),
    r1: +m[4] - 1, c1: col(m[3]), r2: +(m[6] || m[4]) - 1, c2: col(m[5] || m[3]),
  };
}

// Reads a cache (<c:strCache> / <c:numCache> / literal) into an array indexed by point.
function readCache(cache) {
  if (!cache) return null;
  const count = Math.min(MAX_POINTS, Number(val(kid(cache, 'ptCount'), 0)) || 0);
  const pts = kids(cache, 'pt');
  const n = Math.min(MAX_POINTS, Math.max(count, pts.length));
  const out = new Array(n).fill(null);
  for (const p of pts) {
    const i = Number(p.getAttribute('idx'));
    if (Number.isInteger(i) && i >= 0 && i < n) out[i] = textOf(kid(p, 'v'));
  }
  return { values: out, format: textOf(kid(cache, 'formatCode')) || null };
}

// A data source (c:cat, c:val, c:xVal, c:yVal, c:tx): cached values, or the cells it refers
// to when the file saved no cache.
function readSource(el, resolveRef) {
  if (!el) return null;
  for (const name of ['numRef', 'strRef']) {
    const ref = kid(el, name);
    if (!ref) continue;
    const cache = readCache(kid(ref, name === 'numRef' ? 'numCache' : 'strCache'));
    if (cache && cache.values.length) return cache;
    const f = textOf(kid(ref, 'f'));
    if (resolveRef && f) {
      const cells = resolveRef(f);
      if (cells) return { values: cells.slice(0, MAX_POINTS).map((v) => (v === null || v === undefined ? null : String(v))), format: null };
    }
    return cache;
  }
  const multi = kid(el, 'multiLvlStrRef');
  if (multi) {
    // Several label rows: join each point's labels with a space, innermost last.
    const lvls = kids(kid(multi, 'multiLvlStrCache'), 'lvl').map(readCache).filter(Boolean);
    if (lvls.length) {
      const n = Math.max(...lvls.map((l) => l.values.length));
      const values = [];
      for (let i = 0; i < n; i++) {
        values.push(lvls.slice().reverse().map((l) => l.values[i]).filter((v) => v !== null && v !== undefined && v !== '').join(' '));
      }
      return { values, format: null };
    }
  }
  const lit = kid(el, 'numLit') || kid(el, 'strLit');
  if (lit) return readCache(lit);
  const v = kid(el, 'v');
  if (v) return { values: [textOf(v)], format: null };
  return null;
}

const toNum = (s) => {
  if (s === null || s === undefined || s === '') return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
};

const SUPPORTED = new Set(['barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'areaChart', 'area3DChart', 'pieChart', 'pie3DChart', 'ofPieChart', 'doughnutChart', 'scatterChart']);
const KIND_NAME = { radarChart: 'Radar', stockChart: 'Stock', surfaceChart: 'Surface', surface3DChart: 'Surface', bubbleChart: 'Bubble' };

// Turns a chartSpace document (or element) into a plain model for chartSvg().
// opts: { theme: { accent1: 'RRGGBB', dk1, lt1, ... }, resolveRef(formula) => values[] }
export function parseChart(docOrEl, opts = {}) {
  const theme = opts.theme || {};
  const root = docOrEl?.documentElement || docOrEl;
  const chart = kid(root, 'chart');
  if (!chart) return { unsupported: 'Chart' };
  const plot = kid(chart, 'plotArea');
  const groups = [];
  let unsupported = null;
  for (const g of elems(plot)) {
    if (!/Chart$/.test(g.localName)) continue;
    if (!SUPPORTED.has(g.localName)) { unsupported = KIND_NAME[g.localName] || 'This kind of'; continue; }
    groups.push(g);
  }
  if (!groups.length) return { unsupported: `${unsupported || 'This kind of'} chart` };

  let seriesIndex = 0;
  const model = { accents: [1, 2, 3, 4, 5, 6].map((k) => (/^[0-9A-F]{6}$/i.test(theme[`accent${k}`] || '') ? theme[`accent${k}`] : DEFAULT_ACCENTS[k - 1])), groups: [], title: null, legend: null, valFormat: null, catFormat: null, horizontal: false, valMin: null, valMax: null, gridlines: true, catAxisDeleted: false, valAxisDeleted: false };
  for (const g of groups) {
    const type = g.localName.replace(/3D/, '').replace('ofPie', 'pie').replace(/Chart$/, '');
    const grouping = val(kid(g, 'grouping'), type === 'bar' ? 'clustered' : 'standard');
    const group = {
      type, grouping,
      horizontal: type === 'bar' && val(kid(g, 'barDir')) === 'bar',
      varyColors: val(kid(g, 'varyColors')) === '1',
      gap: Number(val(kid(g, 'gapWidth'), 150)),
      overlap: Number(val(kid(g, 'overlap'), grouping === 'clustered' ? 0 : 100)),
      hole: type === 'doughnut' ? Math.max(10, Math.min(90, Number(val(kid(g, 'holeSize'), 50)))) : 0,
      firstAngle: Number(val(kid(g, 'firstSliceAng'), 0)) || 0,
      scatterStyle: val(kid(g, 'scatterStyle'), 'lineMarker'),
      groupMarker: type === 'line' ? val(kid(g, 'marker'), '1') === '1' : true,
      labels: labelsOf(kid(g, 'dLbls')),
      series: [],
    };
    if (group.horizontal) model.horizontal = true;
    for (const s of kids(g, 'ser').slice(0, MAX_SERIES)) {
      const i = seriesIndex++;
      const name = readSource(kid(s, 'tx'), opts.resolveRef)?.values?.[0] || `Series ${i + 1}`;
      const style = shapeStyle(kid(s, 'spPr'), theme);
      const cat = readSource(kid(s, 'cat') || kid(s, 'xVal'), opts.resolveRef);
      const v = readSource(kid(s, 'val') || kid(s, 'yVal'), opts.resolveRef);
      const order = Number(val(kid(s, 'order'), i));
      const fallback = accentColor(theme, Number(val(kid(s, 'idx'), i)));
      const pointColors = new Map();
      for (const d of kids(s, 'dPt')) {
        const idx = Number(val(kid(d, 'idx')));
        const st = shapeStyle(kid(d, 'spPr'), theme);
        if (Number.isInteger(idx) && st.fill) pointColors.set(idx, st.fill);
      }
      const marker = kid(s, 'marker');
      const symbol = val(kid(marker, 'symbol'));
      group.series.push({
        name: String(name),
        order,
        cats: cat ? cat.values.map((x) => (x === null ? '' : x)) : null,
        catFormat: cat?.format || null,
        values: v ? v.values.map(toNum) : [],
        format: v?.format || null,
        color: type === 'line' || type === 'scatter' ? (style.line || style.fill || fallback) : (style.fill || fallback),
        noFill: style.noFill,
        lineColor: style.line,
        noLine: style.noLine,
        lineWidth: style.lineWidth,
        marker: symbol ? symbol !== 'none' : (type === 'scatter' ? group.scatterStyle !== 'line' && group.scatterStyle !== 'smooth' : group.groupMarker),
        smooth: val(kid(s, 'smooth')) === '1',
        pointColors,
        labels: labelsOf(kid(s, 'dLbls')) || group.labels,
      });
    }
    group.series.sort((a, b) => a.order - b.order);
    model.groups.push(group);
  }

  // Axes: number format and fixed min/max of the value axis, and whether axes are shown.
  for (const ax of [...kids(plot, 'valAx')]) {
    const numFmt = kid(ax, 'numFmt');
    if (numFmt && numFmt.getAttribute('sourceLinked') !== '1') model.valFormat = numFmt.getAttribute('formatCode');
    const sc = kid(ax, 'scaling');
    const mn = toNum(val(kid(sc, 'min')));
    const mx = toNum(val(kid(sc, 'max')));
    if (mn !== null && model.valMin === null) model.valMin = mn;
    if (mx !== null && model.valMax === null) model.valMax = mx;
    if (val(kid(ax, 'delete')) === '1') model.valAxisDeleted = true;
    model.gridlines = !!kid(ax, 'majorGridlines');
    break;
  }
  const catAx = kid(plot, 'catAx') || kid(plot, 'dateAx');
  if (catAx) {
    if (val(kid(catAx, 'delete')) === '1') model.catAxisDeleted = true;
    const numFmt = kid(catAx, 'numFmt');
    if (numFmt) model.catFormat = numFmt.getAttribute('formatCode');
  }

  // Title: explicit text, or the series name when a one-series chart shows an automatic title.
  const title = kid(chart, 'title');
  const autoDeleted = val(kid(chart, 'autoTitleDeleted')) === '1';
  if (title) {
    const rich = at(title, 'tx', 'rich');
    const ref = at(title, 'tx', 'strRef');
    model.title = rich ? allText(rich) : ref ? (readSource(kid(title, 'tx'), opts.resolveRef)?.values?.[0] || '') : '';
    if (!model.title) {
      const all = model.groups.flatMap((g) => g.series);
      model.title = all.length === 1 ? all[0].name : 'Chart Title';
    }
  } else if (!autoDeleted) {
    const all = model.groups.flatMap((g) => g.series);
    if (all.length === 1 && opts.autoTitle !== false) model.title = all[0].name;
  }

  const legend = kid(chart, 'legend');
  if (legend) model.legend = val(kid(legend, 'legendPos'), 'r');
  return model;
}

function labelsOf(dLbls) {
  if (!dLbls || val(kid(dLbls, 'delete')) === '1') return null;
  const on = (n) => val(kid(dLbls, n)) === '1';
  const l = { value: on('showVal'), percent: on('showPercent'), category: on('showCatName'), series: on('showSerName') };
  return l.value || l.percent || l.category || l.series ? l : null;
}

// ---------- Scales ----------
function niceStep(range, target) {
  const raw = range / Math.max(1, target);
  const mag = 10 ** Math.floor(Math.log10(raw || 1));
  const n = raw / mag;
  return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10) * mag;
}

export function niceScale(min, max, fixedMin = null, fixedMax = null, target = 6) {
  if (!Number.isFinite(min) || !Number.isFinite(max)) { min = 0; max = 1; }
  // Office starts the axis at zero unless the data sit far from it.
  if (fixedMin === null) {
    if (min > 0 && (max - min) / max > 1 / 6) min = 0;
    if (max < 0 && (min - max) / min > 1 / 6) max = 0;
  }
  if (fixedMin !== null) min = fixedMin;
  if (fixedMax !== null) max = fixedMax;
  if (max === min) { max += Math.abs(max) || 1; if (fixedMin === null && min > 0) min = 0; }
  const step = niceStep(max - min, target);
  const lo = fixedMin !== null ? fixedMin : Math.floor(min / step + 1e-9) * step;
  const hi = fixedMax !== null ? fixedMax : Math.ceil(max / step - 1e-9) * step;
  const ticks = [];
  for (let t = lo, k = 0; t <= hi + step / 1e6 && k < 50; t += step, k++) ticks.push(+t.toPrecision(12));
  return { min: lo, max: hi === lo ? lo + step : hi, ticks, step };
}

// ---------- Drawing ----------
function measure(text, size) { return String(text).length * size * 0.55; }
function clip(text, size, width) {
  const s = String(text);
  const max = Math.max(1, Math.floor(width / (size * 0.55)));
  return s.length > max ? `${s.slice(0, Math.max(1, max - 1))}…` : s;
}
const label = (x, y, text, { size = 11, anchor = 'middle', color = TEXT, weight = 400, baseline = 'middle', rotate = 0 } = {}) =>
  `<text x="${fmtNum(x)}" y="${fmtNum(y)}" font-size="${size}" fill="${color}" font-weight="${weight}" text-anchor="${anchor}" dominant-baseline="${baseline}"${rotate ? ` transform="rotate(${rotate} ${fmtNum(x)} ${fmtNum(y)})"` : ''}>${esc(text)}</text>`;
const fillAttr = (c, opacity = 1) => `fill="${c.hex}"${c.opacity * opacity < 1 ? ` fill-opacity="${fmtNum(c.opacity * opacity)}"` : ''}`;

function formatVal(v, fmt, step = null) {
  if (v === null || v === undefined) return '';
  if (fmt && !/^general$/i.test(fmt)) {
    try { return formatValue(v, fmt); } catch { /* fall through */ }
  }
  if (step !== null && step < 1) {
    const d = Math.min(6, Math.max(0, -Math.floor(Math.log10(step) + 1e-9)));
    return v.toFixed(d);
  }
  return formatValue(Math.round(v * 1e9) / 1e9, 'General');
}

// The SVG for a chart model, sized w × h px.
export function chartSvg(model, w, h, { background = '#FFFFFF' } = {}) {
  w = Math.max(60, Math.min(4000, w || 480));
  h = Math.max(40, Math.min(4000, h || 288));
  const head = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${fmtNum(w)} ${fmtNum(h)}" width="${fmtNum(w)}" height="${fmtNum(h)}" font-family="${FONT}" role="img"`;
  const bg = background ? `<rect width="100%" height="100%" fill="${background}"/>` : '';
  if (!model || model.unsupported) {
    const what = model?.unsupported || 'Chart';
    return `${head} aria-label="${esc(what)}">${bg}<rect x="0.5" y="0.5" width="${fmtNum(w - 1)}" height="${fmtNum(h - 1)}" fill="none" stroke="${GRID}" stroke-dasharray="4 3"/>${label(w / 2, h / 2, clip(`${what} (not shown in this version)`, 12, w - 16), { size: 12 })}</svg>`;
  }
  const parts = [];
  const pad = 10;
  let top = pad;
  let bottom = h - pad;
  let left = pad;
  let right = w - pad;
  const titleSize = Math.max(11, Math.min(18, Math.round(h / 18)));
  if (model.title) {
    parts.push(label(w / 2, top + titleSize / 2 + 2, clip(model.title, titleSize, w - 2 * pad), { size: titleSize, color: '#404040' }));
    top += titleSize + 10;
  }

  const pie = model.groups.find((g) => g.type === 'pie' || g.type === 'doughnut');
  const axisGroups = model.groups.filter((g) => g !== pie && g.type !== 'pie' && g.type !== 'doughnut');

  // Legend entries: one per series, or one per category for pies and vary-colour charts.
  let entries = [];
  if (pie) {
    const s = pie.series[0];
    if (s) entries = (s.cats || s.values.map((_, i) => String(i + 1))).map((c, i) => ({ name: c, color: s.pointColors.get(i) || pointColor(model, i), shape: 'rect' }));
  } else {
    for (const g of axisGroups) {
      for (const s of g.series) entries.push({ name: s.name, color: s.color, shape: g.type === 'line' || g.type === 'scatter' ? 'line' : 'rect' });
    }
  }
  if (model.legend && entries.length) {
    const size = 11;
    const pos = model.legend;
    if (pos === 'r' || pos === 'l' || pos === 'tr') {
      const lw = Math.min(w * 0.35, Math.max(...entries.map((e) => measure(e.name, size))) + 22);
      const maxRows = Math.max(1, Math.floor((bottom - top) / 16));
      const shown = entries.slice(0, maxRows);
      const x = pos === 'l' ? left : right - lw;
      let y = (top + bottom) / 2 - (shown.length * 16) / 2 + 8;
      for (const e of shown) {
        parts.push(legendMark(x, y, e), label(x + 16, y, clip(e.name, size, lw - 18), { size, anchor: 'start' }));
        y += 16;
      }
      if (pos === 'l') left += lw + 6; else right -= lw + 6;
    } else {
      // Top or bottom: entries in rows.
      const rows = [];
      let row = [];
      let rw = 0;
      for (const e of entries) {
        const ew = Math.min(w - 2 * pad, measure(e.name, size) + 26);
        if (row.length && rw + ew > w - 2 * pad) { rows.push({ row, rw }); row = []; rw = 0; }
        row.push({ e, ew });
        rw += ew;
      }
      if (row.length) rows.push({ row, rw });
      const shownRows = rows.slice(0, Math.max(1, Math.floor((bottom - top) / 3 / 16)));
      let y = pos === 't' ? top + 8 : bottom - shownRows.length * 16 + 8;
      for (const { row: r, rw: total } of shownRows) {
        let x = (w - total) / 2;
        for (const { e, ew } of r) {
          parts.push(legendMark(x, y, e), label(x + 16, y, clip(e.name, size, ew - 24), { size, anchor: 'start' }));
          x += ew;
        }
        y += 16;
      }
      if (pos === 't') top += shownRows.length * 16 + 4; else bottom -= shownRows.length * 16 + 4;
    }
  }

  if (pie) parts.push(drawPie(model, pie, left, top, right, bottom));
  if (axisGroups.length) parts.push(drawAxes(model, axisGroups, left, top, right, bottom));
  return `${head} aria-label="${esc(model.title || 'Chart')}">${bg}${parts.join('')}</svg>`;
}

function legendMark(x, y, e) {
  if (e.shape === 'line') return `<line x1="${fmtNum(x)}" y1="${fmtNum(y)}" x2="${fmtNum(x + 12)}" y2="${fmtNum(y)}" stroke="${e.color.hex}" stroke-width="2"/>`;
  return `<rect x="${fmtNum(x + 1)}" y="${fmtNum(y - 4)}" width="8" height="8" ${fillAttr(e.color)}/>`;
}

function drawPie(model, g, left, top, right, bottom) {
  const s = g.series[0];
  if (!s) return '';
  const values = s.values.map((v) => (v && v > 0 ? v : 0));
  const total = values.reduce((a, b) => a + b, 0);
  const cx = (left + right) / 2;
  const cy = (top + bottom) / 2;
  const r = Math.max(5, Math.min(right - left, bottom - top) / 2 - 6);
  const inner = (r * g.hole) / 100;
  const out = [];
  if (!total) return label(cx, cy, 'No data');
  let a = ((g.firstAngle - 90) * Math.PI) / 180;
  const pt = (rad, ang) => [cx + rad * Math.cos(ang), cy + rad * Math.sin(ang)];
  values.forEach((v, i) => {
    if (!v) return;
    const sweep = (v / total) * Math.PI * 2;
    const color = s.pointColors.get(i) || pointColor(model, i);
    const b = a + sweep;
    const large = sweep > Math.PI ? 1 : 0;
    let d;
    if (sweep >= Math.PI * 2 - 1e-6) {
      d = `M${fmtNum(cx - r)} ${fmtNum(cy)}a${fmtNum(r)} ${fmtNum(r)} 0 1 0 ${fmtNum(2 * r)} 0a${fmtNum(r)} ${fmtNum(r)} 0 1 0 ${fmtNum(-2 * r)} 0`;
      if (inner) d += `M${fmtNum(cx - inner)} ${fmtNum(cy)}a${fmtNum(inner)} ${fmtNum(inner)} 0 1 1 ${fmtNum(2 * inner)} 0a${fmtNum(inner)} ${fmtNum(inner)} 0 1 1 ${fmtNum(-2 * inner)} 0`;
    } else {
      const [x1, y1] = pt(r, a);
      const [x2, y2] = pt(r, b);
      if (inner) {
        const [x3, y3] = pt(inner, b);
        const [x4, y4] = pt(inner, a);
        d = `M${fmtNum(x1)} ${fmtNum(y1)}A${fmtNum(r)} ${fmtNum(r)} 0 ${large} 1 ${fmtNum(x2)} ${fmtNum(y2)}L${fmtNum(x3)} ${fmtNum(y3)}A${fmtNum(inner)} ${fmtNum(inner)} 0 ${large} 0 ${fmtNum(x4)} ${fmtNum(y4)}Z`;
      } else {
        d = `M${fmtNum(cx)} ${fmtNum(cy)}L${fmtNum(x1)} ${fmtNum(y1)}A${fmtNum(r)} ${fmtNum(r)} 0 ${large} 1 ${fmtNum(x2)} ${fmtNum(y2)}Z`;
      }
    }
    out.push(`<path d="${d}" ${fillAttr(color)} fill-rule="evenodd" stroke="#FFFFFF" stroke-width="1"/>`);
    if (s.labels) {
      const mid = a + sweep / 2;
      const [lx, ly] = pt(inner ? (r + inner) / 2 : r * 0.65, mid);
      const bits = [];
      if (s.labels.category && s.cats) bits.push(s.cats[i]);
      if (s.labels.value) bits.push(formatVal(s.values[i], s.format));
      if (s.labels.percent) bits.push(`${Math.round((v / total) * 100)}%`);
      if (bits.length) out.push(label(lx, ly, bits.join(' '), { size: 11, color: '#FFFFFF' }));
    }
    a = b;
  });
  return out.join('');
}

function drawAxes(model, groups, left, top, right, bottom) {
  const out = [];
  const horizontal = model.horizontal;
  const scatter = groups.every((g) => g.type === 'scatter');
  const series = groups.flatMap((g) => g.series);
  const nCats = Math.max(1, ...series.map((s) => Math.max(s.values.length, s.cats?.length || 0)));
  const cats = (series.find((s) => s.cats && s.cats.length)?.cats || []).slice();
  while (cats.length < nCats) cats.push(String(cats.length + 1));
  const catFormat = model.catFormat || series.find((s) => s.catFormat)?.catFormat || null;
  const catText = (i) => {
    const c = cats[i];
    const n = toNum(c);
    return n !== null && catFormat ? formatVal(n, catFormat) : (c ?? '');
  };

  // Value range, with stacking.
  let lo = Infinity;
  let hi = -Infinity;
  for (const g of groups) {
    if (g.grouping === 'percentStacked') { lo = Math.min(lo, 0); hi = Math.max(hi, 1); continue; }
    if (g.grouping === 'stacked') {
      for (let i = 0; i < nCats; i++) {
        let pos = 0;
        let neg = 0;
        for (const s of g.series) { const v = s.values[i]; if (v > 0) pos += v; else if (v < 0) neg += v; }
        hi = Math.max(hi, pos);
        lo = Math.min(lo, neg);
      }
    } else {
      for (const s of g.series) for (const v of s.values) if (v !== null) { lo = Math.min(lo, v); hi = Math.max(hi, v); }
    }
  }
  if (lo === Infinity) { lo = 0; hi = 1; }
  const percent = groups.some((g) => g.grouping === 'percentStacked');
  const valScale = niceScale(lo, hi, model.valMin, model.valMax, Math.max(3, Math.round((horizontal ? right - left : bottom - top) / 50)));
  const valFormat = model.valFormat || (percent ? '0%' : series.find((s) => s.format)?.format || null);

  // X scale for scatter charts.
  let xScale = null;
  if (scatter) {
    let xlo = Infinity;
    let xhi = -Infinity;
    for (const s of series) (s.cats || []).forEach((c) => { const n = toNum(c); if (n !== null) { xlo = Math.min(xlo, n); xhi = Math.max(xhi, n); } });
    if (xlo === Infinity) { xlo = 1; xhi = nCats; }
    xScale = niceScale(xlo, xhi, null, null, Math.max(3, Math.round((right - left) / 70)));
  }

  // Room for the axis labels.
  const size = 11;
  const valLabels = valScale.ticks.map((t) => formatVal(t, valFormat, valScale.step));
  const valW = model.valAxisDeleted ? 0 : Math.max(...valLabels.map((l) => measure(l, size))) + 8;
  const catLabelW = Math.max(...cats.slice(0, 200).map((_, i) => measure(catText(i), size)));
  let pl = left;
  let pr = right - 4;
  let pt = top + 4;
  let pb = bottom;
  let rotate = false;
  if (horizontal) {
    pl += model.catAxisDeleted ? 0 : Math.min((right - left) * 0.35, catLabelW + 8);
    pb -= model.valAxisDeleted ? 0 : 18;
  } else {
    pl += valW;
    const slot = (pr - pl) / nCats;
    if (!scatter && catLabelW > slot - 4 && nCats > 1) rotate = true;
    pb -= model.catAxisDeleted ? 0 : rotate ? Math.min((bottom - top) * 0.35, catLabelW * 0.71 + 10) : 18;
  }
  if (pr - pl < 20 || pb - pt < 20) return '';

  const vPos = (v) => (horizontal
    ? pl + ((v - valScale.min) / (valScale.max - valScale.min)) * (pr - pl)
    : pb - ((v - valScale.min) / (valScale.max - valScale.min)) * (pb - pt));
  const clampV = (v) => Math.max(valScale.min, Math.min(valScale.max, v));

  // Gridlines and value labels.
  valScale.ticks.forEach((t, k) => {
    const p = vPos(t);
    if (model.gridlines) out.push(horizontal
      ? `<line x1="${fmtNum(p)}" y1="${fmtNum(pt)}" x2="${fmtNum(p)}" y2="${fmtNum(pb)}" stroke="${GRID}" stroke-width="1"/>`
      : `<line x1="${fmtNum(pl)}" y1="${fmtNum(p)}" x2="${fmtNum(pr)}" y2="${fmtNum(p)}" stroke="${GRID}" stroke-width="1"/>`);
    if (!model.valAxisDeleted) out.push(horizontal ? label(p, pb + 10, valLabels[k], { size }) : label(pl - 5, p, valLabels[k], { size, anchor: 'end' }));
  });

  // Category positions.
  const band = (horizontal ? pb - pt : pr - pl) / nCats;
  const catCenter = (i) => (horizontal ? pt + band * (i + 0.5) : pl + band * (i + 0.5));
  const xPos = (x) => pl + ((x - xScale.min) / (xScale.max - xScale.min)) * (pr - pl);
  if (scatter) {
    xScale.ticks.forEach((t) => {
      const p = xPos(t);
      if (!model.catAxisDeleted) out.push(label(p, pb + 10, formatVal(t, catFormat, xScale.step), { size }));
    });
  } else if (!model.catAxisDeleted) {
    const every = Math.max(1, Math.ceil(nCats / Math.max(1, Math.floor((horizontal ? pb - pt : (pr - pl) * (rotate ? 1.6 : 1)) / (horizontal ? 14 : rotate ? 14 : 40)))));
    for (let i = 0; i < nCats; i += every) {
      const c = catCenter(i);
      const t = catText(i);
      if (horizontal) out.push(label(pl - 5, c, clip(t, size, pl - left - 6), { size, anchor: 'end' }));
      else if (rotate) out.push(label(c, pb + 6, clip(t, size, (bottom - top) * 0.5), { size, anchor: 'end', baseline: 'middle', rotate: -45 }));
      else out.push(label(c, pb + 10, clip(t, size, band * every), { size }));
    }
  }

  // The zero line (category axis).
  const zero = vPos(clampV(0));
  out.push(horizontal
    ? `<line x1="${fmtNum(zero)}" y1="${fmtNum(pt)}" x2="${fmtNum(zero)}" y2="${fmtNum(pb)}" stroke="#BFBFBF"/>`
    : `<line x1="${fmtNum(pl)}" y1="${fmtNum(zero)}" x2="${fmtNum(pr)}" y2="${fmtNum(zero)}" stroke="#BFBFBF"/>`);

  // Bars first, then areas, then lines and scatter on top.
  const order = { area: 0, bar: 1, line: 2, scatter: 3 };
  const barGroups = groups.filter((g) => g.type === 'bar');
  for (const g of [...groups].sort((a, b) => order[a.type] - order[b.type])) {
    const totals = g.grouping === 'percentStacked' ? Array.from({ length: nCats }, (_, i) => g.series.reduce((sum, s) => sum + Math.abs(s.values[i] || 0), 0)) : null;
    const norm = (v, i) => (totals ? (totals[i] ? v / totals[i] : 0) : v);
    if (g.type === 'bar') {
      const stacked = g.grouping === 'stacked' || g.grouping === 'percentStacked';
      const slots = stacked ? 1 : g.series.length;
      const gapFrac = Math.max(0, Math.min(5, g.gap / 100));
      const inner = band / (1 + gapFrac);
      const overlap = stacked ? 1 : Math.max(-1, Math.min(1, g.overlap / 100));
      const barW = slots > 1 ? inner / (slots - (slots - 1) * overlap) : inner;
      const groupIndex = barGroups.indexOf(g);
      const pos = new Array(nCats).fill(0);
      const neg = new Array(nCats).fill(0);
      g.series.forEach((s, k) => {
        for (let i = 0; i < nCats; i++) {
          const raw = s.values[i];
          if (raw === null || raw === undefined) continue;
          const v = norm(raw, i);
          let a0 = 0;
          let a1 = v;
          if (stacked) {
            if (v >= 0) { a0 = pos[i]; a1 = pos[i] + v; pos[i] = a1; } else { a0 = neg[i]; a1 = neg[i] + v; neg[i] = a1; }
          }
          const start = catCenter(i) - inner / 2 + (slots > 1 ? k * barW * (1 - overlap) : 0) + groupIndex * 0;
          const p0 = vPos(clampV(a0));
          const p1 = vPos(clampV(a1));
          const color = (g.varyColors && g.series.length === 1 ? s.pointColors.get(i) || pointColor(model, i) : s.pointColors.get(i) || s.color);
          if (s.noFill) continue;
          const stroke = s.lineColor && !s.noLine ? ` stroke="${s.lineColor.hex}"` : '';
          out.push(horizontal
            ? `<rect x="${fmtNum(Math.min(p0, p1))}" y="${fmtNum(start)}" width="${fmtNum(Math.abs(p1 - p0))}" height="${fmtNum(barW)}" ${fillAttr(color)}${stroke}/>`
            : `<rect x="${fmtNum(start)}" y="${fmtNum(Math.min(p0, p1))}" width="${fmtNum(barW)}" height="${fmtNum(Math.abs(p1 - p0))}" ${fillAttr(color)}${stroke}/>`);
          if (s.labels?.value) {
            const text = formatVal(raw, s.format);
            const mid = start + barW / 2;
            out.push(horizontal
              ? label(Math.max(p0, p1) + (stacked ? -4 : 4), mid, text, { size: 10, anchor: stacked ? 'end' : 'start', color: stacked ? '#FFFFFF' : TEXT })
              : label(mid, Math.min(p0, p1) + (stacked ? 8 : -7), text, { size: 10, color: stacked ? '#FFFFFF' : TEXT }));
          }
        }
      });
    } else if (g.type === 'area') {
      const base = new Array(nCats).fill(0);
      for (const s of g.series) {
        const top = [];
        const bot = [];
        for (let i = 0; i < nCats; i++) {
          const v = norm(s.values[i] || 0, i);
          const b0 = g.grouping === 'standard' ? 0 : base[i];
          const b1 = b0 + v;
          if (g.grouping !== 'standard') base[i] = b1;
          top.push(`${fmtNum(catCenter(i))},${fmtNum(vPos(clampV(b1)))}`);
          bot.unshift(`${fmtNum(catCenter(i))},${fmtNum(vPos(clampV(b0)))}`);
        }
        out.push(`<polygon points="${top.concat(bot).join(' ')}" ${fillAttr(s.color, g.grouping === 'standard' && g.series.length > 1 ? 0.85 : 1)}/>`);
      }
    } else {
      const stacked = g.type === 'line' && g.grouping !== 'standard';
      const base = new Array(nCats).fill(0);
      for (const s of g.series) {
        const pts = [];
        const n = g.type === 'scatter' ? s.values.length : nCats;
        for (let i = 0; i < n; i++) {
          let v = s.values[i];
          if (v === null || v === undefined) { pts.push(null); continue; }
          v = norm(v, i);
          if (stacked) { base[i] += v; v = base[i]; }
          const x = g.type === 'scatter' ? xPos(toNum(s.cats?.[i]) ?? i + 1) : catCenter(i);
          pts.push([x, vPos(clampV(v))]);
        }
        const color = s.color;
        const width = s.lineWidth || 2.25;
        const showLine = !s.noLine && !(g.type === 'scatter' && g.scatterStyle === 'marker' && !s.lineColor);
        if (showLine) {
          let d = '';
          let pen = false;
          for (const p of pts) {
            if (!p) { pen = false; continue; }
            d += `${pen ? 'L' : 'M'}${fmtNum(p[0])} ${fmtNum(p[1])}`;
            pen = true;
          }
          if (d) out.push(`<path d="${d}" fill="none" stroke="${color.hex}" stroke-width="${fmtNum(width)}" stroke-linejoin="round" stroke-linecap="round"/>`);
        }
        if (s.marker) for (const p of pts) if (p) out.push(`<circle cx="${fmtNum(p[0])}" cy="${fmtNum(p[1])}" r="3" ${fillAttr(color)}/>`);
        if (s.labels?.value) pts.forEach((p, i) => { if (p) out.push(label(p[0], p[1] - 9, formatVal(s.values[i], s.format), { size: 10 })); });
      }
    }
  }
  return out.join('');
}
