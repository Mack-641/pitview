// Pure helpers for the spreadsheet grid's windowed rendering. Only the rows near the
// viewport are in the page; these work out row positions and which merged ranges touch
// the rows being drawn. No DOM here, so the logic is unit-tested in Node.

export const ROW_H = 20;          // default row height in CSS px (Excel's 15 pt)
export const FIND_CAP = 5000;     // find stops after this many matches
export const COPY_CAP = 200000;   // cells copied with Ctrl+C at most

// Prefix sums of row heights: P[r] is the top of row r, P[n] the total height.
export function buildPrefix(n, heightOf) {
  const P = new Float64Array(n + 1);
  for (let r = 0; r < n; r++) P[r + 1] = P[r] + heightOf(r);
  return P;
}

// The row at offset y (measured from P[from]), clamped to [from, n-1].
export function rowAt(P, y, from = 0) {
  const n = P.length - 1;
  if (n <= from) return from;
  const target = P[from] + Math.max(0, y);
  let lo = from;
  let hi = n - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (P[mid] <= target) lo = mid;
    else hi = mid - 1;
  }
  return lo;
}

// Index of the first value >= x in a sorted array.
function lowerBound(arr, x) {
  let lo = 0;
  let hi = arr.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (arr[mid] < x) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

export const cellKey = (r, c) => r * 1024 + c;

// For the rows [a, b), works out where each merged range that touches them starts
// (its anchor: first shown row and column inside the window) and which cells it covers.
// Ranges partly above the window are cut at the window's top. `budget` caps the work so
// overlapping hostile ranges can't stall drawing.
export function windowMerges(merges, a, b, visibleCols, hiddenRows, budget = 2_000_000) {
  const spans = new Map();
  const covered = new Set();
  for (const g of merges) {
    if (g.r2 < a || g.r1 >= b) continue;
    const top = Math.max(g.r1, a);
    const bottom = Math.min(g.r2, b - 1);
    let anchor = top;
    while (anchor <= bottom && hiddenRows.has(anchor)) anchor++;
    if (anchor > bottom) continue;
    const i0 = lowerBound(visibleCols, g.c1);
    const i1 = lowerBound(visibleCols, g.c2 + 1);
    if (i1 <= i0) continue;
    const ac = visibleCols[i0];
    const key = cellKey(anchor, ac);
    if (spans.has(key) || covered.has(key)) continue;
    let rs = 0;
    for (let r = anchor; r <= bottom; r++) if (!hiddenRows.has(r)) rs++;
    spans.set(key, { rs, cs: i1 - i0, r: g.r1, c: g.c1 });
    for (let r = anchor; r <= bottom && budget > 0; r++) {
      if (hiddenRows.has(r)) continue;
      for (let i = i0; i < i1; i++) {
        if (r === anchor && i === i0) continue;
        covered.add(cellKey(r, visibleCols[i]));
        if (--budget <= 0) break;
      }
    }
    if (budget <= 0) break;
  }
  return { spans, covered };
}

// The merged range containing (r, c), if any.
export function mergeAt(merges, r, c) {
  for (const g of merges) if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) return g;
  return null;
}

// Searches sheets for text. `order` lists sheet indexes to search (current sheet first);
// getSheet(i) returns { data, cellOf(row, c) }. Stops at `cap` matches.
export function findCells(order, getSheet, query, cap = FIND_CAP) {
  const hits = [];
  if (!query) return { hits, capped: false };
  const needle = query.toLocaleLowerCase();
  for (const s of order) {
    const sheet = getSheet(s);
    const { data } = sheet;
    for (let r = 0; r < data.length; r++) {
      const row = data[r];
      if (!row) continue;
      for (let c = 0; c < row.length; c++) {
        const cell = sheet.cellOf(row, c);
        if (!cell) continue;
        if (cell.text.toLocaleLowerCase().includes(needle) || cell.formula?.toLocaleLowerCase().includes(needle)) {
          hits.push({ s, r, c });
          if (hits.length >= cap) return { hits, capped: true };
        }
      }
    }
  }
  return { hits, capped: false };
}

// Tab-separated text for a rectangle of cells, as Excel puts on the clipboard.
export function rangeToTsv(get, r1, c1, r2, c2, cols, cap = COPY_CAP) {
  const lines = [];
  let count = 0;
  let capped = false;
  for (let r = r1; r <= r2; r++) {
    const out = [];
    for (const c of cols) {
      if (c < c1 || c > c2) continue;
      const cell = get(r, c);
      let t = cell ? (cell.kind === 'f' ? '' : cell.text) : '';
      if (/[\t\n\r"]/.test(t)) t = `"${t.replace(/"/g, '""')}"`;
      out.push(t);
      count++;
    }
    lines.push(out.join('\t'));
    if (count >= cap) { capped = r < r2; break; }
  }
  return { text: lines.join('\r\n'), capped };
}
