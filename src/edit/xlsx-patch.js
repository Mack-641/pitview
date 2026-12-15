// Writes edited cells back into an Excel workbook. Only the edited cells, the formula
// results that changed and any new cell styles are touched; charts, pictures, pivot
// tables, conditional formatting and everything else in the file stay exactly as saved.
import {
  kids, kid, make, cleanText, serializeXml, readPart, putOrdered, setContentType, resolveTarget, relsPath, zipBytes,
} from './xml.js';
import { parseRef } from '../lib/chart.js';

const colName = (n) => { let s = ''; for (let c = n + 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s; return s; };
const colNum = (s) => { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
export const refOf = (r, c) => `${colName(c)}${r + 1}`;
const colOf = (ref) => colNum(/^[A-Z]+/.exec(ref)[0]);
const keepSpace = (t) => t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');

// sheets: [{ part, cells: [{ r, c, value?, formula?, result?, resultOnly?, style? }] }]
//   value: number | string | boolean | null (clear). Absent when only the style changed.
//   formula + result: a formula and its value. resultOnly: keep the formula, new result.
export async function patchWorkbook(zip, sheets) {
  const rootRels = await readPart(zip, '_rels/.rels');
  const main = kids(rootRels?.documentElement, 'Relationship').find((r) => /\/officeDocument$/.test(r.getAttribute('Type')));
  const wbPath = main ? resolveTarget('', main.getAttribute('Target')) : 'xl/workbook.xml';
  const wbRels = await readPart(zip, relsPath(wbPath));
  const relOf = (type) => kids(wbRels.documentElement, 'Relationship').find((r) => r.getAttribute('Type').endsWith(`/${type}`));
  const stylesRel = relOf('styles');
  const stylesPath = stylesRel ? resolveTarget(wbPath, stylesRel.getAttribute('Target')) : null;
  let styles = null;
  let formulasMoved = false;

  for (const { part, cells } of sheets) {
    if (!cells.length) continue;
    const doc = await readPart(zip, part);
    const root = doc.documentElement;
    const data = kid(root, 'sheetData');
    unshare(data, new Set(cells.filter((e) => !e.resultOnly && ('value' in e || e.formula !== undefined)).map((e) => refOf(e.r, e.c))));
    const rows = new Map();
    let nextRow = 0;
    for (const row of kids(data, 'row')) {
      const at = row.hasAttribute('r') ? +row.getAttribute('r') - 1 : nextRow;
      rows.set(at, row);
      nextRow = at + 1;
    }
    const rowOrder = [...rows.keys()].sort((a, b) => a - b);
    const cellMaps = new Map();
    const cellsOf = (row) => {
      if (!cellMaps.has(row)) {
        const m = new Map();
        let next = 0;
        for (const c of kids(row, 'c')) { const at = c.hasAttribute('r') ? colOf(c.getAttribute('r')) : next; m.set(at, c); next = at + 1; }
        cellMaps.set(row, m);
      }
      return cellMaps.get(row);
    };
    const texts = [];
    for (const e of [...cells].sort((a, b) => a.r - b.r || a.c - b.c)) {
      let row = rows.get(e.r);
      if (!row) {
        row = make(data, 'row', { r: e.r + 1 });
        const at = rowOrder.findIndex((n) => n > e.r);
        data.insertBefore(row, at < 0 ? null : rows.get(rowOrder[at]));
        rowOrder.splice(at < 0 ? rowOrder.length : at, 0, e.r);
        rows.set(e.r, row);
      }
      const map = cellsOf(row);
      let c = map.get(e.c);
      if (!c) {
        c = make(data, 'c', { r: refOf(e.r, e.c) });
        const next = [...map.keys()].filter((k) => k > e.c).sort((a, b) => a - b)[0];
        row.insertBefore(c, next === undefined ? kid(row, 'extLst') : map.get(next));
        map.set(e.c, c);
        const style = (row.getAttribute('customFormat') === '1' && row.getAttribute('s')) || colStyle(root, e.c);
        if (style) c.setAttribute('s', style);
        row.removeAttribute('spans');
      }
      if (e.style && stylesPath) {
        styles ||= await readPart(zip, stylesPath);
        c.setAttribute('s', addXf(styles, +(c.getAttribute('s') || 0), e.style));
      }
      if (e.resultOnly) writeValue(c, e.result, true);
      else if ('value' in e || e.formula !== undefined) {
        if (kid(c, 'f') || e.formula !== undefined) formulasMoved = true;
        for (const k of kids(c)) if (k.localName !== 'extLst') k.remove();
        for (const a of ['t', 'cm', 'vm', 'ph']) c.removeAttribute(a);
        if (e.formula !== undefined) {
          const f = make(c, 'f');
          f.textContent = cleanText(e.formula);
          c.insertBefore(f, c.firstChild);
          writeValue(c, e.result, true);
        } else writeValue(c, e.value, false);
        if (typeof e.value === 'string') texts.push(e);
      }
    }
    fixDimension(root, rows, cellsOf);
    zip.file(part, serializeXml(doc));
    if (texts.length) await renameTableColumns(zip, part, texts);
  }
  if (styles) zip.file(stylesPath, serializeXml(styles));

  // Charts keep a copy of their numbers. Where those cells changed, the copy goes, and
  // Excel (and Pitview) read the cells instead.
  const touched = sheets.flatMap(({ name, cells }) => cells.filter((e) => e.resultOnly || 'value' in e || e.formula !== undefined).map((e) => ({ name, r: e.r, c: e.c })));
  for (const path of Object.keys(zip.files).filter((n) => /^xl\/charts\/[^/]+\.xml$/.test(n))) {
    const doc = await readPart(zip, path);
    if (dropStaleCaches(doc, touched)) zip.file(path, serializeXml(doc));
  }

  // Ask Excel to work every formula out again when it opens the file.
  const wb = await readPart(zip, wbPath);
  const wroot = wb.documentElement;
  let calc = kid(wroot, 'calcPr');
  if (!calc) {
    calc = make(wroot, 'calcPr');
    const after = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'];
    wroot.insertBefore(calc, kids(wroot).find((k) => after.includes(k.localName)) || null);
  }
  calc.setAttribute('fullCalcOnLoad', '1');
  zip.file(wbPath, serializeXml(wb));

  // The calculation order list names every formula cell, so it must go if formulas changed.
  const chain = relOf('calcChain');
  if (formulasMoved && chain) {
    const path = resolveTarget(wbPath, chain.getAttribute('Target'));
    chain.remove();
    zip.file(relsPath(wbPath), serializeXml(wbRels));
    zip.remove(path);
    await setContentType(zip, path, null);
  }
  return zipBytes(zip);
}

function colStyle(root, c) {
  for (const col of kids(kid(root, 'cols'), 'col')) {
    if (c + 1 >= +col.getAttribute('min') && c + 1 <= +col.getAttribute('max')) return col.getAttribute('style');
  }
  return null;
}

// touched: [{ name, r, c }]. Returns true when the chart changed.
export function dropStaleCaches(doc, touched) {
  let hit = false;
  for (const tag of ['numRef', 'strRef']) {
    for (const el of Array.from(doc.getElementsByTagNameNS('*', tag))) {
      const g = parseRef(kid(el, 'f')?.textContent);
      if (!g || !touched.some((t) => t.name === g.sheet && t.r >= g.r1 && t.r <= g.r2 && t.c >= g.c1 && t.c <= g.c2)) continue;
      for (const c of [...kids(el, 'numCache'), ...kids(el, 'strCache')]) { c.remove(); hit = true; }
    }
  }
  return hit;
}

// "Shared" formulas are stored once and reused by their neighbours. If the cell that holds
// the original is edited, each neighbour needs its own copy of the formula first.
function unshare(data, edited) {
  const masters = new Map();
  for (const f of Array.from(data.getElementsByTagNameNS('*', 'f'))) {
    if (f.getAttribute('t') !== 'shared') continue;
    const si = f.getAttribute('si');
    const ref = f.parentNode.getAttribute('r');
    if (f.textContent) masters.set(si, { f, ref, text: f.textContent, hit: edited.has(ref), users: [] });
    else masters.get(si)?.users.push({ f, ref });
  }
  for (const m of masters.values()) {
    if (!m.hit) continue;
    const from = splitRef(m.ref);
    for (const u of m.users) {
      const to = splitRef(u.ref);
      u.f.textContent = shiftFormula(m.text, to.r - from.r, to.c - from.c);
      for (const a of ['t', 'si', 'ref']) u.f.removeAttribute(a);
    }
  }
}
const splitRef = (ref) => ({ r: +/\d+$/.exec(ref)[0] - 1, c: colOf(ref) });

// Moves the relative references in a formula, as copying a cell does.
export function shiftFormula(text, dr, dc) {
  const re = /("(?:[^"]|"")*")|('(?:[^']|'')+'!)|(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![\w(.])|(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})(?![\w(])|(\$?)(\d+):(\$?)(\d+)|([A-Za-z_\\][\w.]*)/g;
  const col = (abs, s) => { if (abs) return `$${s}`; const n = colNum(s) + dc; return n < 0 || n > 16383 ? null : colName(n); };
  const row = (abs, s) => { if (abs) return `$${s}`; const n = +s + dr; return n < 1 || n > 1048576 ? null : String(n); };
  const join = (a, b, sep = '') => (a === null || b === null ? '#REF!' : a + sep + b);
  return text.replace(re, (m, quoted, sheet, ca, c, ra, r, c1a, c1, c2a, c2, r1a, r1, r2a, r2) => {
    if (c && r) return join(col(ca, c), row(ra, r));
    if (c1) return join(col(c1a, c1), col(c2a, c2), ':');
    if (r1) return join(row(r1a, r1), row(r2a, r2), ':');
    return m;
  });
}

function writeValue(c, v, isFormula) {
  for (const k of kids(c)) if (k.localName === 'v' || k.localName === 'is') k.remove();
  c.removeAttribute('t');
  if (v === null || v === undefined) return;
  const add = (name, text) => { const el = make(c, name); el.textContent = text; c.insertBefore(el, kid(c, 'extLst')); };
  if (typeof v === 'number') add('v', String(v));
  else if (typeof v === 'boolean') { c.setAttribute('t', 'b'); add('v', v ? '1' : '0'); }
  else if (v.code) { c.setAttribute('t', 'e'); add('v', v.code); }
  else if (isFormula) { c.setAttribute('t', 'str'); add('v', cleanText(v)); }
  else {
    c.setAttribute('t', 'inlineStr');
    const is = make(c, 'is');
    const t = make(c, 't');
    t.textContent = cleanText(v);
    keepSpace(t);
    is.append(t);
    c.insertBefore(is, kid(c, 'extLst'));
  }
}

function fixDimension(root, rows, cellsOf) {
  const dim = kid(root, 'dimension');
  if (!dim) return;
  let r1 = Infinity; let r2 = 0; let c1 = Infinity; let c2 = 0;
  for (const [r, row] of rows) {
    let any = false;
    for (const c of cellsOf(row).keys()) { c1 = Math.min(c1, c); c2 = Math.max(c2, c); any = true; }
    if (any) { r1 = Math.min(r1, r); r2 = Math.max(r2, r); }
  }
  if (r1 === Infinity) return;
  const a = refOf(r1, c1);
  const b = refOf(r2, c2);
  dim.setAttribute('ref', a === b ? a : `${a}:${b}`);
}

async function tablesOf(zip, part) {
  const out = [];
  const rels = await readPart(zip, relsPath(part));
  for (const rel of kids(rels?.documentElement, 'Relationship')) {
    if (!/\/table$/.test(rel.getAttribute('Type'))) continue;
    const path = resolveTarget(part, rel.getAttribute('Target'));
    const doc = await readPart(zip, path);
    const root = doc?.documentElement;
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(root?.getAttribute('ref') || '');
    if (m && root.getAttribute('headerRowCount') !== '0') out.push({ path, doc, root, r: +m[2] - 1, c1: colNum(m[1]), c2: colNum(m[3]) });
  }
  return out;
}

// A table's column names must match its header cells, or Excel reports the file as damaged.
async function renameTableColumns(zip, part, cells) {
  for (const t of await tablesOf(zip, part)) {
    const cols = kids(kid(t.root, 'tableColumns'), 'tableColumn');
    let hit = false;
    for (const e of cells) {
      const col = e.r === t.r && e.c >= t.c1 ? cols[e.c - t.c1] : null;
      if (!col) continue;
      col.setAttribute('name', cleanText(e.value).replace(/\r?\n/g, '_x000a_'));
      hit = true;
    }
    if (hit) zip.file(t.path, serializeXml(t.doc));
  }
}

// Header cells of tables must hold unique, non-empty text: [{ r, c1, c2 }] per table.
export async function tableHeaders(zip, part) {
  return (await tablesOf(zip, part)).map(({ r, c1, c2 }) => ({ r, c1, c2 }));
}

// ---------- Styles ----------
const FONT = ['b', 'i', 'strike', 'condense', 'extend', 'outline', 'shadow', 'u', 'vertAlign', 'sz', 'color', 'name', 'family', 'charset', 'scheme'];
const BUILTIN = { General: 0, '0%': 9, '0.00%': 10, '#,##0': 3, '#,##0.00': 4 };

// A copy of cell format `base` with changes applied; returns its index.
// change: { bold, italic, underline, strike, color, size, font, fill, align, numFmt }
const made = new WeakMap();
export function addXf(doc, base, change) {
  const root = doc.documentElement;
  if (!made.has(doc)) made.set(doc, new Map());
  const cache = made.get(doc);
  const key = `${base}|${JSON.stringify(change)}`;
  if (cache.has(key)) return cache.get(key);
  const xfs = kid(root, 'cellXfs');
  const xf = (kids(xfs, 'xf')[base] || kids(xfs, 'xf')[0]).cloneNode(true);
  const append = (list, el) => { list.append(el); const n = kids(list).length; list.setAttribute('count', n); return n - 1; };

  if (['bold', 'italic', 'underline', 'strike', 'color', 'size', 'font'].some((k) => change[k] !== undefined)) {
    const fonts = kid(root, 'fonts');
    const font = (kids(fonts, 'font')[+(xf.getAttribute('fontId') || 0)] || make(root, 'font')).cloneNode(true);
    const set = (name, attrs) => putOrdered(font, make(root, name, attrs), FONT);
    for (const [k, tag] of [['bold', 'b'], ['italic', 'i'], ['underline', 'u'], ['strike', 'strike']]) {
      if (change[k] === undefined) continue;
      for (const x of kids(font, tag)) x.remove();
      if (change[k]) set(tag, {});
    }
    if (change.color) set('color', { rgb: `FF${change.color}` });
    if (change.size) set('sz', { val: change.size });
    if (change.font) {
      set('name', { val: change.font });
      for (const n of ['scheme', 'family']) for (const x of kids(font, n)) x.remove();
    }
    xf.setAttribute('fontId', append(fonts, font));
    xf.setAttribute('applyFont', '1');
  }
  if (change.fill !== undefined) {
    if (change.fill) {
      const fill = make(root, 'fill');
      const p = make(root, 'patternFill', { patternType: 'solid' });
      p.append(make(root, 'fgColor', { rgb: `FF${change.fill}` }), make(root, 'bgColor', { indexed: '64' }));
      fill.append(p);
      xf.setAttribute('fillId', append(kid(root, 'fills'), fill));
    } else xf.setAttribute('fillId', '0');
    xf.setAttribute('applyFill', '1');
  }
  if (change.align || change.wrap) {
    let a = kid(xf, 'alignment');
    if (!a) { a = make(root, 'alignment'); xf.insertBefore(a, xf.firstChild); }
    if (change.align) a.setAttribute('horizontal', change.align);
    if (change.wrap) a.setAttribute('wrapText', '1');
    xf.setAttribute('applyAlignment', '1');
  }
  if (change.numFmt) {
    let id = BUILTIN[change.numFmt];
    if (id === undefined) {
      let list = kid(root, 'numFmts');
      if (!list) { list = make(root, 'numFmts'); root.insertBefore(list, root.firstChild); }
      const same = kids(list).find((n) => n.getAttribute('formatCode') === change.numFmt);
      if (same) id = same.getAttribute('numFmtId');
      else {
        id = Math.max(163, ...kids(list).map((n) => +n.getAttribute('numFmtId'))) + 1;
        append(list, make(root, 'numFmt', { numFmtId: id, formatCode: change.numFmt }));
      }
    }
    xf.setAttribute('numFmtId', id);
    xf.setAttribute('applyNumberFormat', '1');
  }
  const n = append(xfs, xf);
  cache.set(key, n);
  return n;
}
