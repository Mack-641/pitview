// Works out formulas that a file saved without a result. Some tools (openpyxl, many report
// exporters) write the formula and leave the calculating to Excel, so there is nothing to
// show until someone works it out.
//
// The whole workbook is handed in, so a formula can read other sheets, and formulas that
// read other unsaved formulas are done in the right order. Results already saved in the
// file are trusted and never worked out again.
import { parseFormula, evaluate, refsOf, CellError, Unsupported } from './formula.js';

// Shown in a cell whose formula has no saved result and can't be worked out here. It is
// not one of Excel's own error values, so it can't be mistaken for a result.
export const UNCALC = '#?';

export const WIDE = 16384;
export const keyOf = (r, c) => r * WIDE + c;

const FORMULA = 6;                 // ExcelJS ValueType.Formula
const EPOCH = Date.UTC(1899, 11, 30);
const BUDGET_MS = 2000;            // opening a file never waits longer than this
const SMALL = 4096;                // ranges up to this size are searched cell by cell
const NEW = 0;
const OPEN = 1;
const DONE = 2;

class Need extends Error { constructor(f) { super('need'); this.f = f; } }

// The value a cell has in the file, the way the formula calculator wants it.
function fileValue(cell, base1904) {
  if (!cell || (cell.isMerged && cell.master !== cell)) return null;
  let v = cell.value;
  if (v && typeof v === 'object' && !(v instanceof Date)) {
    if ('formula' in v || 'sharedFormula' in v) v = v.result;
    else if (Array.isArray(v.richText)) v = v.richText.map((x) => x.text).join('');
    else if ('hyperlink' in v) v = v.text?.richText ? v.text.richText.map((x) => x.text).join('') : v.text;
  }
  if (v instanceof Date) return (v.getTime() - EPOCH) / 86400000 - base1904;
  if (v && typeof v === 'object') return v.error ? new CellError(v.error) : null;
  return v === undefined ? null : v;
}

// sheets: [{ name, ws }] for every sheet in the workbook, hidden ones included.
// Returns one Map per sheet: keyOf(r, c) → number | string | boolean | CellError, holding
// only the formulas that had no saved result and could be worked out.
export function calcMissing(sheets, { base1904 = 0, budget = BUDGET_MS } = {}) {
  const out = sheets.map(() => new Map());
  const pending = sheets.map(() => new Map());
  const list = [];
  sheets.forEach((sh, s) => sh.ws?.eachRow({ includeEmpty: false }, (row, r) => row.eachCell({ includeEmpty: false }, (cell, c) => {
    if (cell.type !== FORMULA || cell.result !== undefined || c > WIDE) return;
    const text = cell.formula;
    if (!text) return;
    const f = { s, r: r - 1, c: c - 1, text, ast: null, state: NEW };
    pending[s].set(keyOf(f.r, f.c), f);
    list.push(f);
  })));
  if (!list.length) return out;

  const byName = new Map(sheets.map((sh, i) => [String(sh.name).toLowerCase(), i]));
  const toIndex = (n) => {
    if (typeof n === 'number') return n;
    const i = byName.get(String(n).toLowerCase());
    if (i === undefined) throw new Unsupported('sheet');
    return i;
  };
  const bounds = (n) => ({ rows: sheets[toIndex(n)].ws?.rowCount || 0 });
  const get = (n, r, c) => {
    const s = toIndex(n);
    const f = pending[s].get(keyOf(r, c));
    if (!f) return fileValue(sheets[s].ws?.findRow(r + 1)?.findCell(c + 1), base1904);
    if (f.state !== DONE) throw new Need(f);
    if (!out[s].has(keyOf(r, c))) throw new Unsupported('input');
    return out[s].get(keyOf(r, c));
  };

  // The unsaved formulas a formula reads, so they can be worked out before it.
  function inputs(f) {
    const found = [];
    for (const g of refsOf(f.ast)) {
      const s = g.sheet === null ? f.s : byName.get(g.sheet.toLowerCase());
      if (s === undefined || !pending[s].size) continue;
      const r2 = Math.min(g.r2, (sheets[s].ws?.rowCount || 0) - 1);
      const c2 = Math.min(g.c2, WIDE - 1);
      if ((r2 - g.r1 + 1) * (c2 - g.c1 + 1) <= Math.min(SMALL, pending[s].size)) {
        for (let y = g.r1; y <= r2; y++) for (let x = g.c1; x <= c2; x++) { const p = pending[s].get(keyOf(y, x)); if (p?.state === NEW) found.push(p); }
      } else {
        for (const p of pending[s].values()) if (p.state === NEW && p.r >= g.r1 && p.r <= r2 && p.c >= g.c1 && p.c <= c2) found.push(p);
      }
    }
    return found;
  }

  const started = Date.now();
  let steps = 0;
  const late = () => (++steps & 127) === 0 && Date.now() - started > budget;

  // An explicit stack, not recursion: a column of a million chained formulas is fine.
  for (const root of list) {
    if (root.state !== NEW) continue;
    const stack = [root];
    while (stack.length) {
      if (late()) return out;                  // the rest keep showing as not worked out
      const f = stack[stack.length - 1];
      if (f.state === DONE) { stack.pop(); continue; }
      try {
        if (f.state === NEW) {
          f.state = OPEN;
          f.ast = parseFormula(f.text);
          const first = inputs(f);
          if (first.length) { for (const p of first) stack.push(p); continue; }
        }
        out[f.s].set(keyOf(f.r, f.c), evaluate(f.ast, { sheet: f.s, r: f.r, c: f.c, get, bounds }));
      } catch (e) {
        // An input found only while calculating (OFFSET, INDIRECT) goes first, then this is
        // tried again. One that is already under way means the formulas read each other.
        if (e instanceof Need && e.f.state === NEW) { stack.push(e.f); continue; }
        if (!(e instanceof Need) && !(e instanceof Unsupported)) throw e;
      }
      f.state = DONE;
      f.ast = null;
      stack.pop();
    }
  }
  return out;
}
