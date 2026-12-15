// Makes hostile merged-cell ranges harmless before ExcelJS reads a workbook.
//
// ExcelJS creates a cell object for every cell inside a merged range when it loads a
// sheet, so one <mergeCell ref="A1:XFD1048576"/> asks for 17 billion cells and hangs the
// app. Real workbooks merge small areas (titles, headers), so we clamp each range to the
// sheet's used area and to a size budget, and drop ranges past the limits.

export const MERGE_LIMITS = {
  maxMerges: 10000,       // ranges kept per sheet
  maxArea: 100000,        // cells in one range
  totalArea: 1000000,     // cells in all ranges of one sheet
  maxCols: 702,           // the viewer shows up to column ZZ
};

export function colIndex(letters) {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n; // 1-based
}

export function colName(n) {
  let s = '';
  for (let c = n; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
  return s;
}

const REF = /^([A-Z]{1,3})(\d{1,7})(?::([A-Z]{1,3})(\d{1,7}))?$/;

function usedArea(xml) {
  const dim = /<dimension\s+ref="([^"]+)"/.exec(xml.slice(0, 4000));
  let rows = 0;
  let cols = 0;
  if (dim) {
    const m = REF.exec(dim[1]);
    if (m) {
      rows = +(m[4] || m[2]);
      cols = colIndex(m[3] || m[1]);
    }
  }
  // The last <row r="N"> also tells us how far the data goes.
  const lastRow = xml.lastIndexOf('<row ');
  if (lastRow >= 0) {
    const r = /\br="(\d+)"/.exec(xml.slice(lastRow, lastRow + 200));
    if (r) rows = Math.max(rows, +r[1]);
  }
  return { rows: Math.max(rows, 1), cols: Math.max(cols, 1) };
}

// Returns { xml, clamped, dropped } for one worksheet's XML. Ranges are clamped to the
// used area and the size budget; ranges that overlap another (which Excel itself calls
// damage, and ExcelJS refuses) are dropped, keeping the smaller ones first.
export function clampMerges(xml, limits = MERGE_LIMITS) {
  if (!xml.includes('<mergeCell')) return { xml, clamped: 0, dropped: 0 };
  const area = usedArea(xml);
  const maxRow = area.rows;
  const maxCol = Math.min(limits.maxCols, Math.max(area.cols, 1));
  const TAG = /<mergeCell\b[^>]*?\bref="([^"]*)"[^>]*?\/>/g;

  // Pass 1: work out each range's clamped rectangle.
  const items = [];
  for (const m of xml.matchAll(TAG)) {
    const ref = REF.exec(m[1]);
    if (!ref) { items.push(null); continue; }
    let r1 = +ref[2];
    let c1 = colIndex(ref[1]);
    let r2 = +(ref[4] || ref[2]);
    let c2 = colIndex(ref[3] || ref[1]);
    if (r2 < r1) [r1, r2] = [r2, r1];
    if (c2 < c1) [c1, c2] = [c2, c1];
    if (r1 > maxRow || c1 > maxCol || r1 < 1 || c1 < 1) { items.push(null); continue; }
    const nc2 = Math.min(c2, maxCol);
    const width = nc2 - c1 + 1;
    let height = Math.min(r2, maxRow) - r1 + 1;
    if (width * height > limits.maxArea) height = Math.max(1, Math.floor(limits.maxArea / width));
    const fr2 = r1 + height - 1;
    items.push({ r1, c1, r2: fr2, c2: nc2, cells: width * height, changed: fr2 !== r2 || nc2 !== c2 });
  }

  // Pass 2: keep ranges smallest first, within the budgets and without overlaps.
  const order = items.map((_, i) => i).filter((i) => items[i]).sort((a, b) => items[a].cells - items[b].cells);
  const taken = new Set();
  const keep = new Uint8Array(items.length);
  let kept = 0;
  let total = 0;
  for (const i of order) {
    const g = items[i];
    if (kept >= limits.maxMerges || total + g.cells > limits.totalArea) continue;
    let clash = false;
    for (let r = g.r1; r <= g.r2 && !clash; r++) {
      for (let c = g.c1; c <= g.c2; c++) if (taken.has(r * 1024 + c)) { clash = true; break; }
    }
    if (clash) continue;
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) taken.add(r * 1024 + c);
    keep[i] = 1;
    kept++;
    total += g.cells;
  }

  // Pass 3: rewrite in the original order.
  let k = 0;
  let clamped = 0;
  let dropped = 0;
  const out = xml.replace(TAG, (whole) => {
    const i = k++;
    const g = items[i];
    if (!g || !keep[i]) { dropped++; return ''; }
    if (!g.changed) return whole;
    clamped++;
    return `<mergeCell ref="${colName(g.c1)}${g.r1}:${colName(g.c2)}${g.r2}"/>`;
  });
  return { xml: clamped || dropped ? fixCount(out) : xml, clamped, dropped };
}

// Keeps <mergeCells count="N"> true to the ranges left, and removes an empty list.
function fixCount(xml) {
  return xml.replace(/<mergeCells\b[^>]*>([\s\S]*?)<\/mergeCells>/, (whole, inner) => {
    const n = (inner.match(/<mergeCell\b/g) || []).length;
    return n ? `<mergeCells count="${n}">${inner}</mergeCells>` : '';
  });
}

// Applies clampMerges to every worksheet in a JSZip archive. Returns the number of
// ranges changed or dropped; the zip is changed in place.
export async function sanitizeWorkbook(zip, limits = MERGE_LIMITS) {
  let changed = 0;
  const names = Object.keys(zip.files).filter((n) => /^xl\/worksheets\/[^/]+\.xml$/i.test(n));
  for (const name of names) {
    const xml = await zip.file(name).async('string');
    const res = clampMerges(xml, limits);
    if (res.clamped || res.dropped) {
      zip.file(name, res.xml);
      changed += res.clamped + res.dropped;
    }
  }
  return changed;
}

// Some programs write every tag with a prefix (<x:workbook>). That is valid, but ExcelJS
// only knows the plain names, so this rewrites those parts. Returns the number changed.
export async function unprefix(zip) {
  let changed = 0;
  for (const name of Object.keys(zip.files)) {
    if (!/^xl\/.*\.xml$/i.test(name)) continue;
    const xml = await zip.file(name).async('string');
    const root = /^\uFEFF?\s*(?:<\?[^>]*\?>\s*|<!--[\s\S]*?-->\s*)*<([A-Za-z_][\w.-]*):[A-Za-z]\w*\b([^>]*)>/.exec(xml);
    if (!root || !new RegExp(`\\bxmlns:${root[1]}\\s*=\\s*["']http://schemas\\.openxmlformats\\.org/spreadsheetml/2006/main["']`).test(root[2])) continue;
    const p = root[1];
    zip.file(name, xml.replace(new RegExp(`(</?)${p}:`, 'g'), '$1').replace(new RegExp(`(<[^>]*?\\s)xmlns:${p}(\\s*=)`, 'g'), '$1xmlns$2'));
    changed++;
  }
  return changed;
}

// Pitview draws charts and pictures itself (see ooxmldraw.js), so ExcelJS never needs
// the drawings. ExcelJS also fails on some valid drawings (for example ones that openpyxl
// writes), which would stop the whole workbook opening. This removes the sheets' links to
// their drawings and the drawing parts; restore() puts the parts back so they can be drawn.
const DRAWING_LINKS = /<(?:[A-Za-z_][\w.-]*:)?(?:drawing|legacyDrawing|legacyDrawingHF|picture)\b[^>]*?(?:\/>|>\s*<\/(?:[A-Za-z_][\w.-]*:)?(?:drawing|legacyDrawing|legacyDrawingHF|picture)>)/g;

// Table definitions go too: the cells hold everything shown, and ExcelJS fails when a
// table's path is written in full.
const TABLE_LINKS = /<((?:[A-Za-z_][\w.-]*:)?tableParts)\b(?:[^>]*\/>|[\s\S]*?<\/\1>)/g;

export function stripDrawingLinks(xml) {
  return xml.replace(DRAWING_LINKS, '').replace(TABLE_LINKS, '');
}

export async function stripDrawings(zip) {
  let changed = 0;
  const sheets = Object.keys(zip.files).filter((n) => /^xl\/worksheets\/[^/]+\.xml$/i.test(n));
  for (const name of sheets) {
    const xml = await zip.file(name).async('string');
    const out = stripDrawingLinks(xml);
    if (out !== xml) {
      zip.file(name, out);
      changed++;
    }
  }
  const saved = [];
  // Cell comments live partly in xl/drawings, and ExcelJS fails when only half of them is
  // there (or when their path is written in full). Pitview doesn't show them, so unlink them.
  for (const name of Object.keys(zip.files)) {
    if (!/^xl\/worksheets\/_rels\/[^/]+\.rels$/i.test(name)) continue;
    const xml = await zip.file(name).async('string');
    const out = xml.replace(/<(?:\w+:)?Relationship\b[^>]*\bType\s*=\s*["'][^"']*\/(?:comments|vmlDrawing|threadedComment)["'][^>]*?(?:\/>|>\s*<\/(?:\w+:)?Relationship>)/gi, '');
    if (out === xml) continue;
    saved.push([name, xml]);
    zip.file(name, out);
  }
  for (const name of Object.keys(zip.files)) {
    if (!/^xl\/drawings\//i.test(name) || zip.files[name].dir) continue;
    saved.push([name, await zip.file(name).async('uint8array')]);
    zip.remove(name);
  }
  return {
    changed: changed + saved.length,
    restore() { for (const [name, bytes] of saved) zip.file(name, bytes); },
  };
}
