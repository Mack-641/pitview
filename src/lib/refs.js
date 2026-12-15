// Finds the cell references inside a formula and rewrites them. Used when a formula is
// copied (relative references move) and when rows or columns are added or removed (every
// reference past that point moves). Text, names, table references and numbers are skipped.
export const MAX_ROW = 1048575;
export const MAX_COL = 16383;

export const colName = (n) => { let s = ''; for (let c = n + 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s; return s; };
export const colNum = (s) => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };

const W = '\\u0080-\\uffff';
const QUAL = `('(?:[^']|'')+'!|(?:\\[[^\\]]+\\])?[A-Za-z_${W}][\\w.${W}]*(?::[A-Za-z_${W}][\\w.${W}]*)?!)?`;
const AREA = '(\\$?)([A-Za-z]{1,3})(\\$?)(\\d{1,7})(?::(\\$?)([A-Za-z]{1,3})(\\$?)(\\d{1,7}))?(?![\\w.(\\[!])';
const COLS = '(\\$?)([A-Za-z]{1,3}):(\\$?)([A-Za-z]{1,3})(?![\\w.(\\[!])';
const ROWS = '(\\$?)(\\d{1,7}):(\\$?)(\\d{1,7})(?![\\w.])';
const SKIP = [
  '"(?:[^"]|"")*"',                                                  // text
  '#[A-Z][A-Z0-9/_]*[!?]?',                                          // errors, such as #REF!
];
const REST = [
  "'(?:[^']|'')*'!?",                                                // a sheet name before a name
  "\\[(?:[^\\[\\]']|'[\\s\\S]|\\[(?:[^\\[\\]']|'[\\s\\S])*\\])*\\]", // table columns
  '\\d+\\.?\\d*(?:[eE][-+]?\\d+)?|\\.\\d+(?:[eE][-+]?\\d+)?',        // numbers
  `[A-Za-z_\\\\${W}][\\w.?\\\\${W}]*`,                               // names and functions
];
const TOKEN = new RegExp(`${SKIP.join('|')}|${QUAL}(?:${AREA}|${COLS}|${ROWS})|${REST.join('|')}`, 'g');

const sheetOf = (q) => (q ? q.slice(0, -1).replace(/^'|'$/g, '').replace(/''/g, "'") : null);

// fn gets { sheet, r1, c1, r2, c2, abs: [c1, r1, c2, r2], kind } (kind: cell, area, cols or
// rows) and returns null to leave the reference alone, '#REF!', or { r1, c1, r2, c2 }.
export function mapRefs(text, fn) {
  return text.replace(TOKEN, (m, q, a1, c1, a2, r1, a3, c2, a4, r2, b1, d1, b2, d2, e1, s1, e2, s2) => {
    let ref;
    if (c1 !== undefined) {
      ref = { kind: c2 === undefined ? 'cell' : 'area', c1: colNum(c1), r1: +r1 - 1, c2: colNum(c2 ?? c1), r2: +(r2 ?? r1) - 1, abs: [a1, a2, a3 ?? '', a4 ?? ''] };
    } else if (d1 !== undefined) ref = { kind: 'cols', c1: colNum(d1), c2: colNum(d2), r1: 0, r2: MAX_ROW, abs: [b1, '', b2, ''] };
    else if (s1 !== undefined) ref = { kind: 'rows', r1: +s1 - 1, r2: +s2 - 1, c1: 0, c2: MAX_COL, abs: ['', e1, '', e2] };
    else return m;
    if (Math.min(ref.r1, ref.r2, ref.c1, ref.c2) < 0 || Math.max(ref.c1, ref.c2) > MAX_COL || Math.max(ref.r1, ref.r2) > MAX_ROW) return m;
    ref.sheet = sheetOf(q);
    const to = fn(ref);
    if (!to) return m;
    if (to === '#REF!') return (q || '') + to;
    const [p1, p2, p3, p4] = ref.abs;
    const C = (p, n) => p + colName(n);
    const R = (p, n) => p + (n + 1);
    const body = ref.kind === 'cell' ? C(p1, to.c1) + R(p2, to.r1)
      : ref.kind === 'area' ? `${C(p1, to.c1)}${R(p2, to.r1)}:${C(p3, to.c2)}${R(p4, to.r2)}`
        : ref.kind === 'cols' ? `${C(p1, to.c1)}:${C(p3, to.c2)}` : `${R(p2, to.r1)}:${R(p4, to.r2)}`;
    return (q || '') + body;
  });
}

// Moves the relative references in a formula, as copying a cell does.
export function shiftFormula(text, dr, dc) {
  return mapRefs(text, (g) => {
    const move = (n, d, abs) => (abs ? n : n + d);
    const rows = g.kind !== 'cols';
    const cols = g.kind !== 'rows';
    const one = g.kind === 'cell';
    const out = {
      c1: cols ? move(g.c1, dc, g.abs[0]) : g.c1,
      r1: rows ? move(g.r1, dr, g.abs[1]) : g.r1,
      c2: cols ? move(g.c2, dc, g.abs[one ? 0 : 2]) : g.c2,
      r2: rows ? move(g.r2, dr, g.abs[one ? 1 : 3]) : g.r2,
    };
    return Math.min(out.r1, out.r2, out.c1, out.c2) < 0 || Math.max(out.r1, out.r2) > MAX_ROW || Math.max(out.c1, out.c2) > MAX_COL ? '#REF!' : out;
  });
}

// ---------- Rows or columns added or removed ----------
// op: { axis: 'row' | 'col', at, n, del }. `at` is the first row or column added or removed.
const last = (op) => (op.axis === 'row' ? MAX_ROW : MAX_COL);

// Where one row or column goes; null when it was removed or pushed off the sheet.
export function movePoint(x, op) {
  if (x < op.at) return x;
  if (!op.del) return x + op.n > last(op) ? null : x + op.n;
  return x < op.at + op.n ? null : x - op.n;
}

// Where a run of them goes: it grows or shrinks when the change is inside it.
export function moveSpan(a, b, op) {
  const end = last(op);
  if (!op.del) {
    const x = a >= op.at ? a + op.n : a;
    if (a === 0 && b === end) return [a, b];
    return x > end ? null : [x, Math.min(end, b >= op.at ? b + op.n : b)];
  }
  const stop = op.at + op.n;
  const x = a < op.at ? a : a < stop ? op.at : a - op.n;
  const y = b === end ? end : b < op.at ? b : b < stop ? op.at - 1 : b - op.n;
  return x > y ? null : [x, y];
}

export function moveArea(g, op) {
  const s = op.axis === 'row' ? moveSpan(g.r1, g.r2, op) : moveSpan(g.c1, g.c2, op);
  if (!s) return null;
  return op.axis === 'row' ? { ...g, r1: s[0], r2: s[1] } : { ...g, c1: s[0], c2: s[1] };
}

// Rewrites a formula after `op` on the sheet called `name`. `own` is the sheet the formula
// is on, or null where every reference has to name its sheet.
export function moveRefs(text, op, name, own) {
  const want = name.toLowerCase();
  return mapRefs(text, (g) => {
    const sheet = g.sheet ?? own;
    if (sheet === null || sheet.toLowerCase() !== want) return null;
    if (g.kind === (op.axis === 'row' ? 'cols' : 'rows')) return null;
    // A range may be written backwards (B9:A1); keep each end where it was written.
    const flipR = g.r1 > g.r2;
    const flipC = g.c1 > g.c2;
    const to = moveArea({ r1: Math.min(g.r1, g.r2), r2: Math.max(g.r1, g.r2), c1: Math.min(g.c1, g.c2), c2: Math.max(g.c1, g.c2) }, op);
    if (!to) return '#REF!';
    return { r1: flipR ? to.r2 : to.r1, r2: flipR ? to.r1 : to.r2, c1: flipC ? to.c2 : to.c1, c2: flipC ? to.c1 : to.c2 };
  });
}

// True when a formula points at the sheet `name`, and 'span' when it does so through a
// range of sheets (Jan:Dec!A1), which can't be moved safely.
export function mentions(text, name, own = null, order = []) {
  const want = name.toLowerCase();
  let hit = false;
  mapRefs(text, (g) => {
    const sheet = (g.sheet ?? own)?.toLowerCase();
    if (sheet === want) hit ||= true;
    else if (sheet?.includes(':') && !sheet.includes('[')) {
      const [a, b] = sheet.split(':').map((s) => order.findIndex((o) => o.toLowerCase() === s));
      const i = order.findIndex((o) => o.toLowerCase() === want);
      if (i >= Math.min(a, b) && i <= Math.max(a, b)) hit = 'span';
    }
    return null;
  });
  return hit;
}
