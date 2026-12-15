// Editing for the spreadsheet grid. viewers/excel.js draws the cells; this keeps the edits,
// works out formula results, handles typing, paste, formatting and undo, and writes the
// file. `grid` is the small set of hooks excel.js hands over.
import { formatValue } from '../lib/numfmt.js';
import { parseCsv, decodeText } from '../lib/csv.js';
import { parseRef } from '../lib/chart.js';
import { mergeAt } from '../lib/gridwin.js';
import {
  parseFormula, formulaForFile, evaluate, refsOf, readsUnknown, CellError, FormulaSyntax, Unsupported,
} from '../lib/formula.js';
import { patchWorkbook, tableHeaders, shiftFormula, refOf, dropStaleCaches } from './xlsx-patch.js';

const WIDE = 16384;
const keyOf = (r, c) => r * WIDE + c;
const idOf = (s, r, c) => `${s}:${keyOf(r, c)}`;
const PASTE_CAP = 200000;
const FORMAT_CAP = 100000;

// ---------- Typed text → value ----------
const EPOCH = Date.UTC(1899, 11, 30);
const order = (() => {
  try {
    return new Intl.DateTimeFormat(navigator.language).formatToParts(new Date(2020, 10, 25)).filter((p) => ['day', 'month', 'year'].includes(p.type)).map((p) => p.type[0]).join('');
  } catch { return 'ymd'; }
})();

function readDate(t) {
  let m = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(t);
  let y; let mo; let d;
  if (m) [y, mo, d] = [+m[1], +m[2], +m[3]];
  else {
    m = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/.exec(t);
    if (!m) return null;
    [d, mo, y] = order === 'mdy' ? [+m[2], +m[1], +m[3]] : [+m[1], +m[2], +m[3]];
  }
  const time = Date.UTC(y, mo - 1, d);
  const back = new Date(time);
  if (y < 1900 || back.getUTCMonth() !== mo - 1 || back.getUTCDate() !== d) return null;
  return (time - EPOCH) / 86400000;
}

// What typing `text` into a cell means: { value, numFmt? }. Follows Excel's own rules,
// except that numbers too long for Excel to hold exactly stay as text.
export function readTyped(text, { asText = false } = {}) {
  if (text === '') return { value: null };
  if (asText) return { value: text };
  if (text.startsWith("'")) return { value: text.slice(1) };
  const t = text.trim();
  if (/^(true|false)$/i.test(t)) return { value: /^true$/i.test(t) };
  const m = /^([-+]?)(\d+|\d{1,3}(?:,\d{3})+)?(\.\d*)?([eE][-+]?\d+)?(%?)$/.exec(t);
  if (m && (m[2] || (m[3] && m[3].length > 1))) {
    const digits = (m[2] || '').replace(/,/g, '');
    if (`${digits}${m[3] || ''}`.replace(/\D/g, '').replace(/^0+/, '').length > 15) return { value: text };
    const n = Number(`${m[1]}${digits || 0}${m[3] || ''}${m[4] || ''}`);
    if (Number.isFinite(n)) {
      if (m[5]) return { value: Number((n / 100).toPrecision(15)), numFmt: m[3] ? '0.00%' : '0%' };
      if (m[2]?.includes(',')) return { value: n, numFmt: m[3] ? '#,##0.00' : '#,##0' };
      return { value: n };
    }
  }
  const date = readDate(t);
  if (date !== null) return { value: date, numFmt: 'yyyy-mm-dd' };
  const h = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(t);
  if (h && +h[1] < 24 && +h[2] < 60 && +(h[3] || 0) < 60) {
    return { value: (+h[1] * 3600 + +h[2] * 60 + +(h[3] || 0)) / 86400, numFmt: h[3] ? 'h:mm:ss' : 'h:mm' };
  }
  return { value: text };
}

export function isDateFmt(fmt) {
  const f = String(fmt || '').replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '');
  return /[ymdhs]/i.test(f) && !/[0#?]/.test(f.replace(/s\.0+/i, '')) && !/general/i.test(f);
}

// The text to show when a cell is opened for editing.
export function editText(value, formula, fmt) {
  if (formula) return `=${formula.replace(/_xlfn\.(_xlws\.)?/g, '')}`;
  if (value === null || value === undefined) return '';
  if (value instanceof CellError) return value.code;
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'number') {
    if (isDateFmt(fmt) && value >= 0 && value < 2958466) {
      const day = Math.floor(value);
      const part = value - day;
      const time = part > 1e-9 ? formatValue(part, 'h:mm:ss') : '';
      if (!day && time) return time;
      if (!time) return formatValue(value, 'yyyy-mm-dd');
    }
    if (/%/.test(fmt || '')) return `${Number((value * 100).toPrecision(15))}%`;
    return String(value);
  }
  // A leading apostrophe keeps text that looks like a number or formula as text.
  if (value.startsWith('=') || value.startsWith("'") || (fmt !== '@' && typeof readTyped(value).value !== 'string')) return `'${value}`;
  return value;
}

const sameValue = (a, b) => a === b
  || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= Math.abs(a) * 1e-12)
  || (a instanceof CellError && b instanceof CellError && a.code === b.code)
  || ((a ?? null) === null && (b ?? null) === null);

export async function createExcelEditor(grid, ctx) {
  const { isCsv, sheets, hidden, zip, file, csv } = grid;
  const all = [...sheets, ...hidden];
  const edits = all.map(() => new Map());      // per sheet: key → { r, c, value?, formula?, style? }
  const results = new Map();                   // formula results worked out since opening
  const limits = [];                           // per sheet: { locked, arrays, headers }
  let names = [];
  let base1904 = 0;
  const csvRows = isCsv ? new Map(sheets[0].model.data.map((row, i) => [row, i])) : null;

  // ---------- What the file says can't be changed ----------
  if (!isCsv) {
    const wbXml = (await zip.file('xl/workbook.xml')?.async('string')) || '';
    names = Array.from(wbXml.matchAll(/<(?:\w+:)?definedName\b[^>]*\bname="([^"]+)"/g), (m) => m[1]);
    if (/<(?:\w+:)?workbookPr\b[^>]*\bdate1904="(1|true)"/.test(wbXml)) base1904 = 1462;
    for (const s of sheets) {
      const xml = (s.part && await zip.file(s.part)?.async('string')) || '';
      const arrays = [];
      for (const m of xml.matchAll(/<(?:\w+:)?f\b([^>]*)>/g)) {
        if (!/\bt="(array|dataTable)"/.test(m[1])) continue;
        const ref = parseRef(/\bref="([^"]+)"/.exec(m[1])?.[1]);
        if (ref && (ref.r1 !== ref.r2 || ref.c1 !== ref.c2)) arrays.push(ref);
      }
      limits.push({
        missing: !xml,
        locked: /<(?:\w+:)?sheetProtection\b[^>]*\bsheet="(1|true)"/.test(xml),
        arrays,
        headers: s.part ? await tableHeaders(zip, s.part) : [],
      });
    }
  }

  // ---------- Reading cells ----------
  // ExcelJS repeats a merged cell's value in every cell it covers; the file has it once.
  const covered = (cell) => !!cell?.isMerged && cell.master !== cell;
  const sourceCell = (s, r, c) => { const cell = all[s].ws?.findRow(r + 1)?.findCell(c + 1); return covered(cell) ? undefined : cell; };
  function sourceValue(cell) {
    let v = cell?.value;
    if (v && typeof v === 'object' && !(v instanceof Date)) {
      if ('formula' in v || 'sharedFormula' in v) v = v.result;
      else if (Array.isArray(v.richText)) v = v.richText.map((x) => x.text).join('');
      else if ('hyperlink' in v) v = v.text?.richText ? v.text.richText.map((x) => x.text).join('') : v.text;
    }
    if (v instanceof Date) return (v.getTime() - EPOCH) / 86400000 - base1904;
    if (v && typeof v === 'object') return v.error ? new CellError(v.error) : null;
    return v === undefined ? null : v;
  }
  function valueAt(s, r, c) {
    const e = edits[s].get(keyOf(r, c));
    if (e && 'value' in e) return e.value;
    const id = idOf(s, r, c);
    if (results.has(id)) return results.get(id);
    if (e?.formula !== undefined) return null;
    return sourceValue(sourceCell(s, r, c));
  }
  function formulaAt(s, r, c) {
    const e = edits[s].get(keyOf(r, c));
    if (e?.formula !== undefined) return e.formula;
    if (e && 'value' in e) return null;
    const cell = sourceCell(s, r, c);
    const v = cell?.value;
    return v && typeof v === 'object' && ('formula' in v || 'sharedFormula' in v) ? cell.formula || null : null;
  }
  function styleAt(s, r, c) {
    const ws = all[s].ws;
    const row = ws.findRow(r + 1);
    const cell = row?.findCell(c + 1);
    const filled = (x) => (x && Object.keys(x).length ? x : null);
    const st = cell?.style || filled(row?.style) || filled(ws.getColumn(c + 1).style) || {};
    const ch = edits[s].get(keyOf(r, c))?.style;
    return ch ? restyle(st, ch) : st;
  }
  function restyle(st, ch) {
    const out = { ...st, font: { ...st.font }, alignment: { ...st.alignment } };
    if (ch.bold !== undefined) out.font.bold = ch.bold;
    if (ch.italic !== undefined) out.font.italic = ch.italic;
    if (ch.underline !== undefined) out.font.underline = ch.underline;
    if (ch.strike !== undefined) out.font.strike = ch.strike;
    if (ch.size) out.font.size = ch.size;
    if (ch.font) out.font.name = ch.font;
    if (ch.color) out.font.color = { argb: `FF${ch.color}` };
    if (ch.fill !== undefined) out.fill = ch.fill ? { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${ch.fill}` } } : undefined;
    if (ch.align) out.alignment.horizontal = ch.align;
    if (ch.wrap) out.alignment.wrapText = true;
    if (ch.numFmt) out.numFmt = ch.numFmt;
    return out;
  }
  const fmtAt = (s, r, c) => styleAt(s, r, c).numFmt || 'General';

  // Brings the drawn cell in line with the edits.
  function redrawCell(s, r, c) {
    const m = all[s].model;
    if (!m) return;                            // not shown yet: built from the source later
    const v = valueAt(s, r, c);
    const formula = formulaAt(s, r, c);
    const st = styleAt(s, r, c);
    const empty = v === null && !formula;
    const kind = formula && v === null ? 'f' : typeof v === 'number' ? 'n' : typeof v === 'boolean' ? 'b' : 's';
    let text = '';
    if (kind === 'f') text = `=${formula}`;
    else if (v instanceof CellError) text = v.code;
    else if (v !== null) {
      const shown = typeof v === 'number' && isDateFmt(st.numFmt) ? v + base1904 : v;
      try { text = formatValue(shown, st.numFmt); } catch { text = String(v); }
    }
    const css = grid.cellStyle(st, all[s].color, kind);
    const row = m.data[r] || (m.data[r] = []);
    const old = row[c];
    if (empty && !css.css) row[c] = undefined;
    else {
      row[c] = { text, formula, link: edits[s].has(keyOf(r, c)) && 'value' in edits[s].get(keyOf(r, c)) ? null : old?.link, kind, css: css.css, wrap: css.wrap };
      if (typeof v === 'number') row[c].v = v;
    }
    if (!empty) { m.rows = Math.max(m.rows, r + 1); m.cols = Math.max(m.cols, c + 1); }
  }
  // A sheet drawn for the first time needs the edits already made by formulas elsewhere.
  function onModel(s) {
    if (isCsv) return;
    for (const e of edits[s].values()) redrawCell(s, e.r, e.c);
    for (const id of results.keys()) {
      const [si, k] = id.split(':').map(Number);
      if (si === s) redrawCell(s, Math.floor(k / WIDE), k % WIDE);
    }
  }

  // ---------- Formulas ----------
  // graph: which formulas read which cells. Small ranges are indexed cell by cell, long
  // ones are kept as ranges.
  let graph = null;
  const sheetByName = new Map(all.map((s, i) => [String(s.name).toLowerCase(), i]));
  function addFormula(s, r, c, text) {
    const id = idOf(s, r, c);
    const f = { id, s, r, c, ast: null, keys: [] };
    try { f.ast = parseFormula(text); } catch (e) { if (!(e instanceof Unsupported)) throw e; }
    graph.formulas.set(id, f);
    if (!f.ast || readsUnknown(f.ast)) graph.blind = true;
    if (!f.ast) return;
    for (const g of refsOf(f.ast)) {
      const si = g.sheet === null ? s : sheetByName.get(g.sheet.toLowerCase());
      if (si === undefined) continue;
      if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) <= 64) {
        for (let y = g.r1; y <= g.r2; y++) for (let x = g.c1; x <= g.c2; x++) link(graph.cells, idOf(si, y, x), f, null);
      } else link(graph.ranges, `${si}:${g.r1}:${g.r2}:${g.c1}:${g.c2}`, f, { s: si, ...g });
    }
  }
  function link(map, key, f, range) {
    let entry = map.get(key);
    if (!entry) { entry = { range, users: new Set() }; map.set(key, entry); }
    entry.users.add(f.id);
    f.keys.push([map, key]);
  }
  function removeFormula(id) {
    const f = graph.formulas.get(id);
    if (!f) return;
    for (const [map, key] of f.keys) { const e = map.get(key); e?.users.delete(id); if (e && !e.users.size) map.delete(key); }
    graph.formulas.delete(id);
  }
  function buildGraph() {
    graph = { formulas: new Map(), cells: new Map(), ranges: new Map(), blind: false };
    all.forEach((sh, s) => sh.ws?.eachRow({ includeEmpty: false }, (row, r) => row.eachCell({ includeEmpty: false }, (cell, c) => {
      if (covered(cell)) return;
      const v = cell.value;
      if (v && typeof v === 'object' && ('formula' in v || 'sharedFormula' in v) && cell.formula) addFormula(s, r - 1, c - 1, cell.formula);
    })));
  }
  function usersOf(s, r, c) {
    const out = new Set(graph.cells.get(idOf(s, r, c))?.users);
    for (const { range: g, users } of graph.ranges.values()) {
      if (g.s === s && r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) for (const u of users) out.add(u);
    }
    return out;
  }
  let warned = false;
  // Works out every formula that depends on the changed cells; returns the cells it changed.
  function recalc(changed) {
    const waiting = new Map();                 // formula id → how many of its inputs are still to do
    const edges = new Map();
    const queue = [];
    const add = (id) => { if (!waiting.has(id)) { waiting.set(id, 0); queue.push(id); } };
    for (const { s, r, c } of changed) {
      if (graph.formulas.has(idOf(s, r, c))) add(idOf(s, r, c));
      for (const u of usersOf(s, r, c)) add(u);
    }
    for (let i = 0; i < queue.length; i++) {
      const f = graph.formulas.get(queue[i]);
      const users = usersOf(f.s, f.r, f.c);
      edges.set(f.id, users);
      for (const u of users) { add(u); waiting.set(u, waiting.get(u) + 1); }
    }
    const ready = queue.filter((id) => !waiting.get(id));
    const stale = new Set(queue);
    const done = [];
    const size = new Map();
    const bounds = (si) => {
      if (!size.has(si)) {
        let rows = all[si].ws?.rowCount || 0;
        for (const e of edits[si].values()) rows = Math.max(rows, e.r + 1);
        size.set(si, { rows });
      }
      return size.get(si);
    };
    for (let i = 0; i < ready.length; i++) {
      const f = graph.formulas.get(ready[i]);
      let ok = false;
      if (f.ast) {
        try {
          const v = evaluate(f.ast, {
            sheet: f.s, r: f.r, c: f.c, bounds: (n) => bounds(toIndex(n)),
            get: (n, r, c) => {
              const si = toIndex(n);
              const id = idOf(si, r, c);
              if (id !== f.id && graph.formulas.has(id) && stale.has(id)) throw new Unsupported('input');
              return valueAt(si, r, c);
            },
          });
          results.set(f.id, v);
          ok = true;
          done.push(f);
        } catch (e) { if (!(e instanceof Unsupported)) throw e; }
      }
      if (ok) stale.delete(f.id);
      for (const u of edges.get(f.id)) { const n = waiting.get(u) - 1; waiting.set(u, n); if (n === 0) ready.push(u); }
    }
    if ((stale.size || graph.blind) && !warned) {
      warned = true;
      ctx.toast('Some formulas here use features Pitview can\'t work out. They keep their last result and update when the file opens in Excel.', 6000);
    }
    return done;
  }
  function toIndex(n) {
    if (typeof n === 'number') return n;
    const i = sheetByName.get(String(n).toLowerCase());
    if (i === undefined) throw new Unsupported('sheet');
    return i;
  }

  // ---------- Changing cells, with undo ----------
  const past = [];
  const future = [];
  function run(op) {
    op.redo();
    past.push(op);
    if (past.length > 500) past.shift();
    future.length = 0;
    ctx.edited?.();
    after();
  }
  function after() { grid.refresh(); ctx.changed(); ctx.selection(); }
  function undo() { const op = past.pop(); if (op) { op.undo(); future.push(op); after(); } }
  function redo() { const op = future.pop(); if (op) { op.redo(); past.push(op); after(); } }

  // list: [{ s, r, c, next }] where next is the cell's whole new edit record, or null for none.
  function change(list) {
    if (!list.length) return;
    const was = list.map(({ s, r, c }) => edits[s].get(keyOf(r, c)) || null);
    const put = (states) => {
      if (!graph) buildGraph();
      const moved = [];
      list.forEach(({ s, r, c }, i) => {
        const prev = edits[s].get(keyOf(r, c));
        const next = states[i];
        if (next) edits[s].set(keyOf(r, c), next); else edits[s].delete(keyOf(r, c));
        const contentChanged = prev?.formula !== next?.formula || ('value' in (prev || {})) !== ('value' in (next || {})) || prev?.value !== next?.value;
        if (!contentChanged) return;
        const id = idOf(s, r, c);
        removeFormula(id);
        results.delete(id);
        const f = formulaAt(s, r, c);
        if (f) addFormula(s, r, c, f);
        moved.push({ s, r, c });
      });
      const worked = moved.length ? recalc(moved) : [];
      for (const { s, r, c } of [...list, ...worked]) redrawCell(s, r, c);
      if (moved.length) grid.chartsTouched([...moved, ...worked].map((x) => ({ name: all[x.s].name, r: x.r, c: x.c })));
    };
    run({ undo: () => put(was), redo: () => put(list.map((x) => x.next)) });
  }

  function changeCsv(list) {
    const m = sheets[0].model;
    const was = list.map(({ r, c }) => m.data[r]?.[c]);
    const before = { len: m.data.length, cols: m.cols, widths: list.map(({ r }) => m.data[r]?.length ?? 0) };
    run({
      redo() {
        for (const { r, c, text } of list) {
          while (m.data.length <= r) m.data.push(['']);
          const row = m.data[r];
          while (row.length <= c) row.push('');
          row[c] = text;
          m.cols = Math.max(m.cols, c + 1);
        }
        m.rows = m.data.length;
      },
      undo() {
        list.forEach(({ r, c }, i) => { if (was[i] !== undefined) m.data[r][c] = was[i]; });
        list.forEach(({ r }, i) => { if (m.data[r].length > before.widths[i]) m.data[r].length = Math.max(before.widths[i], 1); });
        m.data.length = before.len;
        m.rows = before.len;
        m.cols = before.cols;
      },
    });
  }
  // ---------- Whole rows and columns ----------
  const STRUCTURE = { rowsAbove: ['row', 'before'], rowsBelow: ['row', 'after'], rowsDelete: ['row', 'del'], colsLeft: ['col', 'before'], colsRight: ['col', 'after'], colsDelete: ['col', 'del'] };
  function structure(axis, how) {
    const s = grid.active();
    const m = grid.model();
    const g = grid.range();
    const [a, b] = axis === 'row' ? [g.r1, g.r2] : [g.c1, g.c2];
    const n = b - a + 1;
    const place = { sheet: s, sel: { ...g }, whole: grid.whole(), reveal: true };
    if (how === 'del') {
      // Hidden rows and columns in the selection stay, so nothing goes that can't be seen.
      const hidden = axis === 'row' ? m.hiddenRows : m.hidden;
      const runs = [];
      for (let i = a; i <= b; i++) {
        if (hidden.has(i)) continue;
        const last = runs[runs.length - 1];
        if (last && last.at + last.n === i) last.n++; else runs.push({ axis, at: i, n: 1, del: true });
      }
      const kept = n - runs.reduce((t, r) => t + r.n, 0);
      if (kept) ctx.toast(`${kept} hidden ${axis === 'row' ? 'row' : 'column'}${kept === 1 ? ' was' : 's were'} kept.`, 5000);
      if (axis === 'row') { place.sel.r1 = a; place.sel.r2 = a; } else { place.sel.c1 = a; place.sel.c2 = a; }
      if (isCsv) { csvStructure(runs.reverse()); grid.goPlace(place); } else workbookStructure(s, runs.reverse(), place);
      return;
    }
    const at = how === 'before' ? a : b + 1;
    if (n > 10000) { ctx.toast('That is more than 10,000 at once. Select fewer and try again.'); return; }
    if (axis === 'row') { place.sel.r1 = at; place.sel.r2 = at + n - 1; } else { place.sel.c1 = at; place.sel.c2 = at + n - 1; }
    const op = { axis, at, n, del: false };
    if (isCsv) { csvStructure([op]); grid.goPlace(place); } else workbookStructure(s, [op], place);
  }
  function workbookStructure(s, ops, place) {
    const why = limits[s]?.missing ? 'Pitview can\'t edit this sheet.' : limits[s]?.locked ? 'This sheet is protected. Unprotect it in Excel to change it.' : null;
    if (why) ctx.toast(why, 5000); else if (ops.length) ctx.structure(all[s].name, ops, place);
  }
  function csvStructure(ops) {
    const m = sheets[0].model;
    const settle = () => {
      m.rows = m.data.length;
      m.cols = Math.min(m.data.reduce((w, row) => Math.max(w, row.length), 0), grid.maxCols);
      m.heights = [];
      m.visibleCols = null;
      m.colX = null;
    };
    const was = { data: [...m.data], widths: [...m.widths] };
    // Rows whose cells change are copied, so undo can put the old ones back.
    let now = [...m.data];
    const widths = [...m.widths];
    for (const op of ops) {
      if (op.axis === 'row') {
        if (op.del) now.splice(op.at, op.n);
        else if (op.at <= now.length) now.splice(op.at, 0, ...Array.from({ length: op.n }, () => new Array(Math.max(1, m.cols)).fill('')));
      } else {
        now = now.map((row) => {
          if (row.length <= op.at) return row;
          const next = [...row];
          if (op.del) next.splice(op.at, op.n); else next.splice(op.at, 0, ...new Array(op.n).fill(''));
          if (!next.length) next.push('');
          csvRows.set(next, csvRows.get(row)); // keeps the row's own quoting style
          return next;
        });
        if (op.del) widths.splice(op.at, op.n); else widths.splice(op.at, 0, ...new Array(op.n).fill(64));
      }
    }
    const put = (data, w) => { m.data.length = 0; for (const row of data) m.data.push(row); m.widths = [...w]; settle(); };
    run({ redo: () => put(now, widths), undo: () => put(was.data, was.widths) });
  }

  // Why a cell can't be changed, in words, or null when it can.
  function blocked(s, r, c, next = {}) {
    if (isCsv) return null;
    const l = limits[s];
    if (!l || l.missing) return 'Pitview can\'t edit this sheet.';
    if (l.locked) return 'This sheet is protected. Unprotect it in Excel to change it.';
    if (l.arrays.some((g) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2)) return 'This cell is part of an array formula, which Pitview can\'t change.';
    if ('value' in next || next.formula !== undefined) {
      const h = l.headers.find((g) => g.r === r && c >= g.c1 && c <= g.c2);
      if (h) {
        if (next.formula !== undefined || next.value === null || String(next.value).trim() === '') return 'A table\'s column heading can\'t be empty or a formula.';
        for (let x = h.c1; x <= h.c2; x++) {
          if (x !== c && String(valueAt(s, r, x) ?? '').toLowerCase() === String(next.value).toLowerCase()) return 'Each column heading in a table has to be different.';
        }
      }
    }
    return null;
  }
  const isHeader = (s, r, c) => limits[s]?.headers.some((g) => g.r === r && c >= g.c1 && c <= g.c2);

  // The new edit record for typing `text` into a cell. Throws with a message if it can't be.
  function typedRecord(s, r, c, text) {
    const prev = edits[s].get(keyOf(r, c));
    const fmt = fmtAt(s, r, c);
    const next = { r, c };
    if (prev?.style) next.style = prev.style;
    if (/^=./.test(text) && fmt !== '@') {
      next.formula = formulaForFile(text, { sheets: all.map((x) => x.name), names }).text;
    } else {
      const got = readTyped(text, { asText: fmt === '@' });
      next.value = isHeader(s, r, c) && got.value !== null ? text : got.value;
      if (got.numFmt && typeof next.value === 'number') {
        if (isDateFmt(got.numFmt)) { if (got.value >= 1) next.value -= base1904; if (!isDateFmt(fmt)) next.style = { ...next.style, numFmt: got.numFmt }; }
        else if (fmt === 'General') next.style = { ...next.style, numFmt: got.numFmt };
      }
      if (typeof next.value === 'string' && next.value.includes('\n')) next.style = { ...next.style, wrap: true };
    }
    const why = blocked(s, r, c, next);
    if (why) throw new Error(why);
    return next;
  }

  // ---------- Typing in a cell ----------
  const bar = grid.bar;
  const box = document.createElement('textarea');
  box.className = 'cell-editor';
  box.spellcheck = false;
  box.rows = 1;
  let live = null;                             // { s, r, c, was, mode: 'type'|'edit', ref }

  function target() {
    const { r, c } = grid.activeCell();
    const g = mergeAt(grid.model().merges, r, c);
    return g ? { r: g.r1, c: g.c1 } : { r, c };
  }
  const textOf = (s, r, c) => (isCsv ? sheets[0].model.data[r]?.[c] ?? '' : editText(valueAt(s, r, c) === null ? null : typeof valueAt(s, r, c) === 'number' && isDateFmt(fmtAt(s, r, c)) ? valueAt(s, r, c) + base1904 : valueAt(s, r, c), formulaAt(s, r, c), fmtAt(s, r, c)));

  function begin(mode, from = 'cell') {
    if (live) return true;
    const s = grid.active();
    const { r, c } = target();
    const why = blocked(s, r, c);
    if (why) { ctx.toast(why); return false; }
    const was = textOf(s, r, c);
    live = { s, r, c, was, mode, ref: null };
    const start = mode === 'type' ? '' : was;
    box.value = start;
    if (from === 'cell') bar.value = start;
    grid.place(box, r, c);
    grow();
    if (from === 'cell') { box.focus({ preventScroll: true }); box.setSelectionRange(start.length, start.length); }
    return true;
  }
  function grow() {
    box.style.width = `${live.w || (live.w = parseFloat(box.style.width))}px`;
    box.style.height = 'auto';
    box.style.width = `${Math.max(live.w, Math.min(600, box.scrollWidth + 4))}px`;
    box.style.height = `${Math.max(22, box.scrollHeight)}px`;
  }
  function end() {
    live = null;
    box.remove();
    grid.showBar();
  }
  function cancel() { if (live) { end(); grid.focus(); } }
  // Returns false (and keeps the editor open) when the text can't be accepted.
  function commit() {
    if (!live) return true;
    const { s, r, c, was } = live;
    const text = (document.activeElement === bar ? bar : box).value.replace(/\r\n?/g, '\n');
    if (text === was) { end(); return true; }
    if (isCsv) { end(); changeCsv([{ r, c, text }]); return true; }
    let next;
    try { next = typedRecord(s, r, c, text); } catch (e) { ctx.toast(e.message, 5000); return false; }
    end();
    change([{ s, r, c, next }]);
    return true;
  }

  for (const input of [box, bar]) {
    input.addEventListener('input', () => {
      if (!live) return;
      live.ref = null;
      (input === box ? bar : box).value = input.value;
      grow();
    });
    input.addEventListener('keydown', (e) => {
      if (!live) return;
      e.stopPropagation();
      const formula = input.value.startsWith('=');
      const arrows = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key];
      if (e.key === 'Enter' && e.altKey) { e.preventDefault(); input.setRangeText('\n', input.selectionStart, input.selectionEnd, 'end'); input.dispatchEvent(new Event('input')); }
      else if (e.key === 'Enter' || e.key === 'Tab') {
        e.preventDefault();
        const step = e.shiftKey ? -1 : 1;
        if (commit()) { grid.focus(); grid.move(e.key === 'Enter' ? step : 0, e.key === 'Tab' ? step : 0); }
      } else if (e.key === 'Escape') { e.preventDefault(); cancel(); }
      else if (e.key === 'F2') { e.preventDefault(); live.mode = 'edit'; }
      else if (arrows && live.mode === 'type' && input === box && !formula && !e.ctrlKey && !e.shiftKey) {
        e.preventDefault();
        if (commit()) { grid.focus(); grid.move(...arrows); }
      } else if (e.ctrlKey && e.key.toLowerCase() === 's') { e.preventDefault(); if (commit()) { grid.focus(); ctx.save(e.shiftKey); } }
    });
    input.addEventListener('paste', (e) => e.stopPropagation());
    input.addEventListener('copy', (e) => e.stopPropagation());
    input.addEventListener('mousedown', (e) => e.stopPropagation());
  }
  bar.addEventListener('focus', () => { if (!live && !begin('edit', 'bar')) bar.blur(); });

  // While a formula is being typed, clicking a cell puts its reference in.
  function pickRef(r, c, shift) {
    if (!live) return false;
    const input = document.activeElement === bar ? bar : box;
    if (!input.value.startsWith('=')) return false;
    const prefix = grid.active() === live.s ? '' : `${/^[A-Za-z_]\w*$/.test(all[grid.active()].name) ? all[grid.active()].name : `'${all[grid.active()].name.replace(/'/g, "''")}'`}!`;
    const at = live.ref ? live.ref.at : input.selectionStart;
    if (!live.ref && !/[=(,;+\-*/&<>^:]\s*$/.test(input.value.slice(0, at))) return false;
    const first = shift && live.ref ? live.ref.first : { r, c };
    const text = prefix + refOf(Math.min(first.r, r), Math.min(first.c, c)) + (first.r !== r || first.c !== c ? `:${refOf(Math.max(first.r, r), Math.max(first.c, c))}` : '');
    input.setRangeText(text, at, live.ref ? live.ref.end : input.selectionEnd, 'end');
    const ref = { at, end: at + text.length, first };
    input.dispatchEvent(new Event('input'));
    live.ref = ref;
    return true;
  }

  // ---------- Whole-range actions ----------
  function eachCell(fn, cap) {
    const g = grid.range();
    const m = grid.model();
    // Whole rows and columns only reach the used part of the sheet.
    let n = 0;
    for (let r = g.r1; r <= g.r2; r++) {
      if (m.hiddenRows.has(r)) continue;
      for (const c of m.visibleCols) {
        if (c < g.c1 || c > g.c2) continue;
        if (++n > cap) { ctx.toast(`That is more than ${cap.toLocaleString()} cells. Select fewer cells and try again.`); return false; }
        const mg = mergeAt(m.merges, r, c);
        if (mg && (mg.r1 !== r || mg.c1 !== c)) continue;
        fn(r, c);
      }
    }
    return true;
  }
  function clear() {
    const s = grid.active();
    const list = [];
    let why = null;
    if (!eachCell((r, c) => {
      if (isCsv) { if (sheets[0].model.data[r]?.[c]) list.push({ r, c, text: '' }); return; }
      if (valueAt(s, r, c) === null && !formulaAt(s, r, c)) return;
      const next = { r, c, value: null };
      why ||= blocked(s, r, c, next);
      const st = edits[s].get(keyOf(r, c))?.style;
      if (st) next.style = st;
      list.push({ s, r, c, next });
    }, PASTE_CAP)) return;
    if (why) { ctx.toast(why, 5000); return; }
    if (list.length) (isCsv ? changeCsv : change)(list);
  }
  function format(ch) {
    if (isCsv) { ctx.toast('CSV files hold text only, so they can\'t keep formatting.'); return; }
    const s = grid.active();
    const list = [];
    let why = null;
    if (!eachCell((r, c) => {
      why ||= blocked(s, r, c);
      const prev = edits[s].get(keyOf(r, c));
      list.push({ s, r, c, next: { ...prev, r, c, style: { ...prev?.style, ...ch } } });
    }, FORMAT_CAP)) return;
    if (why) ctx.toast(why, 5000); else change(list);
  }

  let clip = null;                             // the last cells copied here, so formulas move with them
  function remember(text) {
    const g = grid.range();
    const s = grid.active();
    const rows = [];
    if (!isCsv) {
      for (let r = g.r1; r <= g.r2 && rows.length < 5000; r++) {
        const row = [];
        for (let c = g.c1; c <= g.c2; c++) row.push(formulaAt(s, r, c));
        rows.push(row);
      }
    }
    clip = { text: text.replace(/\r\n?/g, '\n'), r: g.r1, c: g.c1, rows, plain: grid.model().visibleCols.filter((c) => c >= g.c1 && c <= g.c2).length === g.c2 - g.c1 + 1 };
  }
  function paste(text) {
    const same = clip && clip.plain && clip.text === text.replace(/\r\n?/g, '\n') ? clip : null;
    const rows = parseCsv(text, '\t').rows;
    if (!rows.length) return;
    const s = grid.active();
    const g = grid.range();
    const one = rows.length === 1 && rows[0].length === 1;
    const list = [];
    const at = (r, c, src, y, x) => {
      if (c >= grid.maxCols || r > 1048575) return;
      if (isCsv) { list.push({ r, c, text: src }); return; }
      const f = same?.rows[y]?.[x];
      const next = f ? { r, c, formula: shiftFormula(f, r - same.r - y, c - same.c - x) } : typedRecord(s, r, c, src);
      const st = edits[s].get(keyOf(r, c))?.style;
      if (f && st) next.style = st;
      const why = blocked(s, r, c, next);
      if (why) throw new Error(why);
      list.push({ s, r, c, next });
    };
    try {
      if (one) { if (!eachCell((r, c) => at(r, c, rows[0][0], 0, 0), PASTE_CAP)) return; }
      else {
        if (rows.length * rows[0].length > PASTE_CAP) throw new Error('That is too much to paste at once.');
        rows.forEach((row, y) => row.forEach((v, x) => at(g.r1 + y, g.c1 + x, v, y, x)));
      }
    } catch (e) { ctx.toast(e.message, 5000); return; }
    (isCsv ? changeCsv : change)(list);
    if (!one) grid.selectRange(g.r1, g.c1, g.r1 + rows.length - 1, g.c1 + Math.max(...rows.map((x) => x.length)) - 1);
  }
  // Copies the top row (or left column) of the selection across the rest of it.
  function fill(down) {
    const g = grid.range();
    const s = grid.active();
    const list = [];
    try {
      if (!eachCell((r, c) => {
        const [r0, c0] = down ? [g.r1, c] : [r, g.c1];
        if (r === r0 && c === c0) return;
        if (isCsv) { list.push({ r, c, text: sheets[0].model.data[r0]?.[c0] ?? '' }); return; }
        const f = formulaAt(s, r0, c0);
        const next = f ? { r, c, formula: shiftFormula(f, r - r0, c - c0) } : { r, c, value: valueAt(s, r0, c0) };
        if (next.value instanceof CellError) next.value = next.value.code;
        const st = { ...edits[s].get(keyOf(r, c))?.style };
        const fmt = fmtAt(s, r0, c0);
        if (fmt !== fmtAt(s, r, c)) st.numFmt = fmt;
        if (Object.keys(st).length) next.style = st;
        const why = blocked(s, r, c, next);
        if (why) throw new Error(why);
        list.push({ s, r, c, next });
      }, PASTE_CAP)) return;
    } catch (e) { ctx.toast(e.message, 5000); return; }
    if (list.length) (isCsv ? changeCsv : change)(list);
  }

  // ---------- Toolbar ----------
  function state() {
    if (isCsv) return {};
    const { r, c } = target();
    const st = styleAt(grid.active(), r, c);
    const f = st.font || {};
    return {
      bold: !!f.bold, italic: !!f.italic, underline: !!f.underline, strike: !!f.strike, font: f.name || 'Calibri', size: f.size || 11,
      align: ({ center: 'center', right: 'right', left: 'left' })[st.alignment?.horizontal] || '', numFmt: st.numFmt || 'General',
    };
  }
  function command(name, value) {
    if (name === 'undo' || name === 'redo') { if (live) cancel(); else (name === 'undo' ? undo : redo)(); return; }
    if (!commit()) return;
    if (['bold', 'italic', 'underline', 'strike'].includes(name)) format({ [name]: !state()[name] });
    else if (['color', 'size', 'font', 'fill', 'align', 'numFmt'].includes(name)) format({ [name]: value });
    else if (STRUCTURE[name]) structure(...STRUCTURE[name]);
  }

  // Keys pressed on the grid itself. Returns true when handled.
  function key(e) {
    const mod = e.ctrlKey || e.metaKey;
    if (mod && !e.altKey) {
      // With whole rows or columns selected, Ctrl and + or - add or delete them, as in Excel.
      const whole = grid.whole();
      if (whole && /^[-+]$/.test(e.key)) {
        e.stopPropagation();
        command({ row: ['rowsDelete', 'rowsAbove'], col: ['colsDelete', 'colsLeft'] }[whole][e.key === '-' ? 0 : 1]);
        return true;
      }
      if (e.key.toLowerCase() === 'd') { fill(true); return true; }
      if (e.key.toLowerCase() === 'r') { fill(false); return true; }
      return false;
    }
    if (e.key === 'F2') { begin('edit'); return true; }
    if (e.key === 'Delete') { clear(); return true; }
    if (e.key === 'Backspace') { begin('type'); return true; }
    // Letters go into the editor that this opens, so the key press itself must carry on.
    if ((e.key.length === 1 || e.key === 'Process') && !e.altKey) { if (!begin('type')) return true; return 'through'; }
    return false;
  }

  // ---------- Saving ----------
  async function serialize() {
    if (!commit()) throw new Error('Finish or cancel (Esc) the cell you are typing in, then save again.');
    if (isCsv) return csvBytes(sheets[0].model.data, csv, { buffer: file.data, index: csvRows });
    const { default: JSZip } = await import('jszip');
    const out = await JSZip.loadAsync(file.data);
    const parts = [];
    all.forEach((sh, s) => {
      if (!sh.part) return;
      const cells = [];
      for (const e of edits[s].values()) cells.push(e.formula !== undefined ? { ...e, result: results.get(idOf(s, e.r, e.c)) ?? null } : e);
      for (const [id, v] of results) {
        const [si, k] = id.split(':').map(Number);
        const e = si === s && edits[s].get(k);
        if (si !== s || (e && ('value' in e || e.formula !== undefined))) continue;
        const r = Math.floor(k / WIDE);
        const c = k % WIDE;
        if (!sameValue(v, sourceValue(sourceCell(s, r, c)))) cells.push({ ...e, r, c, result: v, resultOnly: true });
      }
      // A restyled formula cell appears once, with both changes.
      const seen = new Map();
      for (const x of cells) seen.set(keyOf(x.r, x.c), { ...seen.get(keyOf(x.r, x.c)), ...x });
      if (seen.size) parts.push({ name: sh.name, part: sh.part, cells: [...seen.values()] });
    });
    if (!parts.length) return new Uint8Array(file.data); // nothing changed
    return patchWorkbook(out, parts);
  }

  // Works out formulas that read rows or columns which were just added or deleted.
  function recalcCells(list) {
    if (!graph) buildGraph();
    const at = list.map((x) => ({ s: all.findIndex((sh) => sh.name === x.name), r: x.r, c: x.c })).filter((x) => x.s >= 0);
    // Only the formulas themselves are out of date, so keep to those and what reads them.
    warned = true;
    for (const { s, r, c } of recalc(at)) redrawCell(s, r, c);
    warned = false;
  }

  return {
    recalcCells,
    canUndo: () => past.length > 0,
    canRedo: () => future.length > 0,
    clearRedo: () => { future.length = 0; },
    command, state, key, begin, commit, cancel, clear, paste, remember, pickRef, serialize, onModel, textOf,
    get live() { return live; },
    dropStaleCaches,
    tools: isCsv ? ['rowsCols'] : ['rowsCols', 'font', 'size', 'text', 'color', 'fill', 'align3', 'numFmt'],
  };
}

// ---------- CSV ----------
// `source` ({ buffer, index }) is the file as opened and a map from its rows to their
// places, so rows nobody changed are written back exactly as they were.
export function csvBytes(rows, { delimiter, newline, bom, endsWithNewline, encoding }, source = null) {
  const special = new RegExp(`["\\r\\n${delimiter === '|' ? '\\|' : delimiter}]`);
  let was = [];
  let raw = () => '';
  if (source) {
    const original = decodeText(source.buffer);
    const ends = [];
    was = parseCsv(original, delimiter, undefined, undefined, ends).rows;
    raw = (i) => original.slice(i ? ends[i - 1] : 0, ends[i]);
  }
  let untouched = rows.length === was.length;
  const lines = rows.map((row, n) => {
    const at = source?.index.get(row);
    const old = was[at];
    const same = old && old.length === row.length && old.every((v, k) => v === row[k]);
    if (!same || at !== n) untouched = false;
    if (same) return raw(at);
    const quoteAll = old?.length > 0 && old.map((v) => `"${v.replace(/"/g, '""')}"`).join(delimiter) === raw(at).replace(/[\r\n]+$/, '');
    return row.map((v) => (quoteAll || special.test(v) ? `"${v.replace(/"/g, '""')}"` : v)).join(delimiter) + newline;
  });
  if (source && untouched) return new Uint8Array(source.buffer);
  let text = lines.map((l, n) => (n < lines.length - 1 && !/[\r\n]$/.test(l) ? l + newline : l)).join('');
  if (!endsWithNewline) text = text.replace(/(\r\n|\r|\n)$/, ''); else if (text && !/[\r\n]$/.test(text)) text += newline;
  if (encoding === 'utf-16le' || encoding === 'utf-16be') {
    const out = new Uint8Array(text.length * 2 + 2);
    const view = new DataView(out.buffer);
    const le = encoding === 'utf-16le';
    view.setUint16(0, 0xfeff, le);
    for (let i = 0; i < text.length; i++) view.setUint16(2 + i * 2, text.charCodeAt(i), le);
    return out;
  }
  // Files in an old Windows encoding become UTF-8 with a marker, so Excel reads every letter.
  return new TextEncoder().encode((bom || encoding === 'ansi' ? '﻿' : '') + text);
}

export function csvShape(buffer, text, delimiter) {
  const b = new Uint8Array(buffer, 0, Math.min(3, buffer.byteLength));
  const bom = b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf;
  let encoding = b[0] === 0xff && b[1] === 0xfe ? 'utf-16le' : b[0] === 0xfe && b[1] === 0xff ? 'utf-16be' : 'utf-8';
  if (encoding === 'utf-8') { try { new TextDecoder('utf-8', { fatal: true }).decode(buffer); } catch { encoding = 'ansi'; } }
  return { delimiter, bom, encoding, newline: /\r\n/.test(text) ? '\r\n' : /\n/.test(text) ? '\n' : /\r/.test(text) ? '\r' : '\r\n', endsWithNewline: /[\r\n]$/.test(text) };
}

export { FormulaSyntax };
