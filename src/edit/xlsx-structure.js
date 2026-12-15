// Adds and removes whole rows and columns in a workbook. Everything in the file that points
// at a cell past that place moves with it: formulas on every sheet, named ranges, charts,
// merged cells, tables, filters, conditional formatting, drop-down lists, links, comments,
// pictures and page breaks. Where a part can't be moved safely the change is refused with a
// reason, and nothing is written.
import {
  kids, kid, make, cleanText, serializeXml, readPart, setContentType, resolveTarget, relsPath,
} from './xml.js';
import {
  colName, colNum, shiftFormula, movePoint, moveSpan, moveArea, moveRefs, mentions, MAX_ROW, MAX_COL,
} from '../lib/refs.js';

const all = (root, name) => Array.from(root.getElementsByTagNameNS('*', name));
const refOf = (r, c) => `${colName(c)}${r + 1}`;
const splitRef = (ref) => { const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(ref); return m && { r: +m[2] - 1, c: colNum(m[1]) }; };
const yes = (v) => /^(1|true)$/.test(v || '');

function readArea(ref) {
  const [a, b = a] = ref.replace(/\$/g, '').split(':');
  if (/^[A-Z]+$/i.test(a)) return { r1: 0, r2: MAX_ROW, c1: colNum(a), c2: colNum(b), kind: 'cols' };
  if (/^\d+$/.test(a)) return { r1: +a - 1, r2: +b - 1, c1: 0, c2: MAX_COL, kind: 'rows' };
  const x = splitRef(a);
  const y = splitRef(b);
  return x && y && { r1: Math.min(x.r, y.r), r2: Math.max(x.r, y.r), c1: Math.min(x.c, y.c), c2: Math.max(x.c, y.c) };
}
function writeArea(g) {
  if (g.kind === 'cols') return `${colName(g.c1)}:${colName(g.c2)}`;
  if (g.kind === 'rows') return `${g.r1 + 1}:${g.r2 + 1}`;
  const a = refOf(g.r1, g.c1);
  const b = refOf(g.r2, g.c2);
  return a === b ? a : `${a}:${b}`;
}
const moveRef = (ref, op) => { const g = readArea(ref); const to = g && moveArea(g, op); return to ? writeArea(to) : null; };

// The workbook's sheets in order, and what is needed to find its other parts.
export async function openBook(zip) {
  const rootRels = await readPart(zip, '_rels/.rels');
  const main = kids(rootRels?.documentElement, 'Relationship').find((r) => /\/officeDocument$/.test(r.getAttribute('Type')));
  const path = main ? resolveTarget('', main.getAttribute('Target')) : 'xl/workbook.xml';
  const doc = await readPart(zip, path);
  const rels = await readPart(zip, relsPath(path));
  const byId = new Map(kids(rels.documentElement, 'Relationship').map((r) => [r.getAttribute('Id'), r]));
  const idOf = (s) => { for (const a of Array.from(s.attributes)) if (a.localName === 'id') return a.value; return null; };
  const sheets = kids(kid(doc.documentElement, 'sheets'), 'sheet').map((s) => {
    const rel = byId.get(idOf(s));
    return { name: s.getAttribute('name'), part: rel ? resolveTarget(path, rel.getAttribute('Target')) : null, isSheet: /\/worksheet$/.test(rel?.getAttribute('Type') || '') };
  });
  return { path, doc, rels, sheets };
}

// Asks Excel to work every formula out again, and drops the list of formula cells.
export async function recalcOnOpen(zip, book, dropChain) {
  const root = book.doc.documentElement;
  let calc = kid(root, 'calcPr');
  if (!calc) {
    calc = make(root, 'calcPr');
    const after = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'];
    root.insertBefore(calc, kids(root).find((k) => after.includes(k.localName)) || null);
  }
  calc.setAttribute('fullCalcOnLoad', '1');
  zip.file(book.path, serializeXml(book.doc));
  const chain = kids(book.rels.documentElement, 'Relationship').find((r) => /\/calcChain$/.test(r.getAttribute('Type')));
  if (!dropChain || !chain) return;
  const path = resolveTarget(book.path, chain.getAttribute('Target'));
  chain.remove();
  zip.file(relsPath(book.path), serializeXml(book.rels));
  zip.remove(path);
  await setContentType(zip, path, null);
}

// "Shared" formulas are stored once and reused by their neighbours. Gives every neighbour
// its own copy where `wanted(text, ref)` says so.
export function unshare(data, wanted) {
  const masters = new Map();
  for (const f of all(data, 'f')) {
    if (f.getAttribute('t') !== 'shared') continue;
    const si = f.getAttribute('si');
    const ref = f.parentNode.getAttribute('r');
    if (f.textContent) masters.set(si, { f, ref, text: f.textContent, users: [] });
    else masters.get(si)?.users.push({ f, ref });
  }
  const free = (f) => { for (const a of ['t', 'si', 'ref']) f.removeAttribute(a); };
  for (const m of masters.values()) {
    if (!wanted(m.text, m.ref)) continue;
    const from = splitRef(m.ref);
    for (const u of m.users) {
      const to = splitRef(u.ref);
      u.f.textContent = shiftFormula(m.text, to.r - from.r, to.c - from.c);
      free(u.f);
    }
    free(m.f);
  }
}

// Gives every row and cell its address, which the format lets a file leave out.
function number(data) {
  let r = 0;
  for (const row of kids(data, 'row')) {
    if (row.hasAttribute('r')) r = +row.getAttribute('r') - 1; else row.setAttribute('r', r + 1);
    let c = 0;
    for (const cell of kids(row, 'c')) {
      if (cell.hasAttribute('r')) c = splitRef(cell.getAttribute('r')).c; else cell.setAttribute('r', refOf(r, c));
      c++;
    }
    r++;
  }
}

const WHAT = { row: 'rows', col: 'columns' };

// ops: changes to make in order on one sheet, each { axis, at, n, del }.
// Returns the formulas whose results may be different now: [{ name, r, c }].
export async function restructure(zip, name, ops) {
  const book = await openBook(zip);
  const target = book.sheets.find((s) => s.name === name);
  if (!target?.part || !target.isSheet) throw new Error('Pitview can\'t change the rows and columns of this sheet.');
  const order = book.sheets.map((s) => s.name);
  const cache = new Map();
  const open = async (path) => { if (!cache.has(path)) cache.set(path, await readPart(zip, path)); return cache.get(path); };
  const touched = new Set([target.part]);
  // Parts that never mention the sheet can be skipped without reading them in full.
  const plain = !/[&<>"']/.test(name);
  const maybe = async (path) => !plain || (await zip.file(path).async('string')).toLowerCase().includes(name.toLowerCase());

  const own = await open(target.part);
  const root = own.documentElement;
  const data = kid(root, 'sheetData');
  if (yes(kid(root, 'sheetProtection')?.getAttribute('sheet'))) throw new Error('This sheet is protected. Unprotect it in Excel to change it.');
  number(data);
  unshare(data, () => true);

  const others = [];
  for (const s of book.sheets) {
    if (!s.part || s === target || !zip.file(s.part) || !await maybe(s.part)) continue;
    const doc = await open(s.part);
    const cells = kid(doc.documentElement, 'sheetData');
    if (cells) { number(cells); unshare(cells, (text) => mentions(text, name, s.name, order)); }
    others.push({ ...s, doc, cells });
  }
  const outside = []; // charts, linked text, form controls, pivot sources
  for (const path of Object.keys(zip.files).filter((n) => /^xl\/(charts|ctrlProps|pivotCache|drawings|tables)\/[^/]+\.xml$/.test(n) && !/pivotCacheRecords/.test(n))) {
    if (await maybe(path)) outside.push({ path, doc: await open(path) });
  }
  const rels = await readPart(zip, relsPath(target.part));
  const linked = async (kind) => {
    const out = [];
    for (const r of kids(rels?.documentElement, 'Relationship')) {
      const path = r.getAttribute('TargetMode') === 'External' ? null : resolveTarget(target.part, r.getAttribute('Target'));
      if (path && r.getAttribute('Type').endsWith(`/${kind}`) && zip.file(path)) out.push({ path, doc: kind === 'vmlDrawing' ? null : await open(path) });
    }
    return out;
  };
  const tables = await linked('table');
  for (const t of tables) { const i = outside.findIndex((x) => x.path === t.path); if (i >= 0) outside.splice(i, 1); }
  const pivots = await linked('pivotTable');
  const drawings = await linked('drawing');
  const notes = [...await linked('comments'), ...await linked('threadedComment')];
  const vml = new Map();
  for (const { path } of await linked('vmlDrawing')) vml.set(path, await zip.file(path).async('string'));

  // A formula that adds up the same cell on a run of sheets can't follow the change.
  const refuseSpans = (text, on) => {
    if (text.includes(':') && mentions(text, name, on, order) === 'span') throw new Error(`Some formulas add up a range of sheets that includes "${name}" (like Jan:Dec!A1), and Pitview can't move those safely.`);
  };
  for (const s of [{ name, doc: own }, ...others]) for (const f of all(s.doc, 'f')) refuseSpans(f.textContent, s.name);
  for (const d of all(book.doc, 'definedName')) refuseSpans(d.textContent, null);

  const changed = new Set(); // formula elements whose text changed
  const formula = (el, op, on) => {
    const was = el.textContent;
    const now = moveRefs(was, op, name, on);
    if (now === was) return false;
    el.textContent = now;
    return true;
  };

  for (const op of ops) {
    checkArrays(data, op);
    for (const p of pivots) checkPivot(p.doc.documentElement, op);
    for (const t of tables) {
      moveTable(t.doc.documentElement, op);
      for (const f of [...all(t.doc, 'calculatedColumnFormula'), ...all(t.doc, 'totalsRowFormula')]) formula(f, op, name);
      touched.add(t.path);
    }
    moveCells(root, data, op);
    const filtered = kid(root, 'autoFilter');
    moveSheetParts(root, op, formula, name);
    if (filtered && !kid(root, 'autoFilter')) {
      const at = String(order.indexOf(name));
      for (const d of all(book.doc, 'definedName')) if (d.getAttribute('name') === '_xlnm._FilterDatabase' && d.getAttribute('localSheetId') === at) d.remove();
    }
    for (const f of all(data, 'f')) {
      if (formula(f, op, name)) changed.add(f);
      for (const a of ['ref', 'r1', 'r2']) {
        if (!f.hasAttribute(a)) continue;
        const to = moveRef(f.getAttribute(a), op);
        if (!to) throw new Error('A what-if table on this sheet uses those cells, so they can\'t be deleted here.');
        f.setAttribute(a, to);
      }
    }
    labelColumns(tables, data, op);
    for (const s of others) {
      if (s.cells) for (const f of all(s.cells, 'f')) if (formula(f, op, s.name)) { changed.add(f); touched.add(s.part); }
      if (moveRules(s.doc.documentElement, op, formula, s.name, name)) touched.add(s.part);
    }
    for (const d of all(book.doc, 'definedName')) {
      formula(d, op, null);
      if (/^_xlnm\./.test(d.getAttribute('name')) && d.textContent.includes('#REF!')) d.remove();
    }
    const names = kid(book.doc.documentElement, 'definedNames');
    if (names && !kids(names).length) names.remove();
    for (const { path, doc } of outside) if (moveOutside(doc, op, formula, name)) touched.add(path);
    for (const { path, doc } of drawings) if (moveAnchors(doc, op)) touched.add(path);
    for (const { path, doc } of notes) {
      for (const c of [...all(doc, 'comment'), ...all(doc, 'threadedComment')]) {
        const to = moveRef(c.getAttribute('ref'), op);
        if (to) c.setAttribute('ref', to); else c.remove();
      }
      touched.add(path);
    }
    for (const [path, text] of vml) vml.set(path, moveVml(text, op, name));
    for (const p of pivots) {
      const loc = kid(p.doc.documentElement, 'location');
      const to = loc && moveRef(loc.getAttribute('ref'), op);
      if (to) { loc.setAttribute('ref', to); touched.add(p.path); }
    }
  }
  checkColumnNames(ops, tables, [own, ...others.map((s) => s.doc)]);
  fixDimension(root, data);

  for (const path of touched) zip.file(path, serializeXml(cache.get(path)));
  for (const [path, text] of vml) zip.file(path, text);
  await recalcOnOpen(zip, book, true);

  const out = [];
  for (const s of [{ name, cells: data }, ...others]) {
    if (!s.cells) continue;
    for (const f of all(s.cells, 'f')) {
      if (changed.has(f) || (s.name === name && /\b(ROWS?|COLUMNS?|CELL)\(/i.test(f.textContent))) out.push({ name: s.name, ...splitRef(f.parentNode.getAttribute('r')) });
    }
  }
  return out;
}

// ---------- The cells ----------
function checkArrays(data, op) {
  for (const f of all(data, 'f')) {
    if (!/^(array|dataTable)$/.test(f.getAttribute('t') || '') || !f.hasAttribute('ref')) continue;
    const g = readArea(f.getAttribute('ref'));
    const [a, b] = op.axis === 'row' ? [g.r1, g.r2] : [g.c1, g.c2];
    if (a === b) continue;
    const inside = op.del ? op.at <= b && op.at + op.n > a && !(op.at <= a && op.at + op.n > b) : op.at > a && op.at <= b;
    if (inside) throw new Error(`An array formula covers ${writeArea(g)}, so ${WHAT[op.axis]} inside it can't be ${op.del ? 'deleted' : 'added'}.`);
  }
}

const isEmpty = (c) => !kid(c, 'v') && !kid(c, 'f') && !kid(c, 'is');

function moveCells(root, data, op) {
  if (op.del) keepMerged(data, kids(kid(root, 'mergeCells'), 'mergeCell'), op);
  const rows = kids(data, 'row');
  if (op.axis === 'row') {
    let above = null;
    let next = null;
    for (const row of rows) {
      const r = +row.getAttribute('r') - 1;
      if (r === op.at - 1) above = row;
      if (r >= op.at && !next) next = row;
      const to = movePoint(r, op);
      if (to === null) {
        if (!op.del && kids(row, 'c').some((c) => !isEmpty(c))) throw new Error('There is something in the last rows of this sheet, so there is no room to add more.');
        if (row === next) next = row.nextElementSibling;
        row.remove();
        continue;
      }
      if (to === r) continue;
      row.setAttribute('r', to + 1);
      for (const c of kids(row, 'c')) c.setAttribute('r', refOf(to, splitRef(c.getAttribute('r')).c));
    }
    // New rows take the look of the row above, as Excel does.
    if (!op.del && above) {
      for (let i = 0; i < op.n; i++) {
        const row = make(data, 'row', { r: op.at + i + 1 });
        for (const a of ['s', 'customFormat', 'ht', 'customHeight', 'outlineLevel', 'spans']) if (above.hasAttribute(a)) row.setAttribute(a, above.getAttribute(a));
        for (const c of kids(above, 'c')) if (c.hasAttribute('s')) row.append(make(data, 'c', { r: refOf(op.at + i, splitRef(c.getAttribute('r')).c), s: c.getAttribute('s') }));
        data.insertBefore(row, next);
      }
    }
    return;
  }
  for (const row of rows) {
    const r = +row.getAttribute('r') - 1;
    row.removeAttribute('spans');
    let left = null;
    let next = null;
    for (const c of kids(row, 'c')) {
      const at = splitRef(c.getAttribute('r')).c;
      if (at === op.at - 1) left = c;
      if (at >= op.at && !next) next = c;
      const to = movePoint(at, op);
      if (to === null) {
        if (!op.del && !isEmpty(c)) throw new Error('There is something in the last columns of this sheet, so there is no room to add more.');
        if (c === next) next = c.nextElementSibling;
        c.remove();
      } else if (to !== at) c.setAttribute('r', refOf(r, to));
    }
    if (!op.del && left?.hasAttribute('s')) {
      for (let i = 0; i < op.n; i++) row.insertBefore(make(data, 'c', { r: refOf(r, op.at + i), s: left.getAttribute('s') }), next || kid(row, 'extLst'));
    }
  }
  moveWidths(root, op);
}

// The cell at (r, c) in the XML, made if it isn't there.
function cellAt(data, r, c) {
  let row = kids(data, 'row').find((x) => +x.getAttribute('r') === r + 1);
  if (!row) {
    row = make(data, 'row', { r: r + 1 });
    data.insertBefore(row, kids(data, 'row').find((x) => +x.getAttribute('r') > r + 1) || null);
  }
  const ref = refOf(r, c);
  let cell = kids(row, 'c').find((x) => x.getAttribute('r') === ref);
  if (!cell) {
    cell = make(data, 'c', { r: ref });
    row.insertBefore(cell, kids(row).find((x) => x.localName !== 'c' || splitRef(x.getAttribute('r')).c > c) || null);
  }
  return cell;
}

// A merged area shows the value of its first cell. If only that part of the area goes, the
// value moves to the first cell that is left.
function keepMerged(data, merges, op) {
  let cells = null;
  const stop = op.at + op.n;
  for (const m of merges) {
    const g = readArea(m.getAttribute('ref'));
    const [a, b] = op.axis === 'row' ? [g.r1, g.r2] : [g.c1, g.c2];
    if (a < op.at || a >= stop || b < stop) continue;
    cells ||= new Map(all(data, 'c').map((c) => [c.getAttribute('r'), c]));
    const from = cells.get(refOf(g.r1, g.c1));
    if (!from || isEmpty(from)) continue;
    const to = cellAt(data, op.axis === 'row' ? stop : g.r1, op.axis === 'col' ? stop : g.c1);
    for (const k of kids(to)) k.remove();
    for (const at of ['t', 'cm', 'vm', 's']) if (from.hasAttribute(at)) to.setAttribute(at, from.getAttribute(at)); else to.removeAttribute(at);
    for (const k of kids(from)) to.append(k);
  }
}

function moveWidths(root, op) {
  const cols = kid(root, 'cols');
  for (const col of kids(cols, 'col')) {
    const a = +col.getAttribute('min') - 1;
    const b = +col.getAttribute('max') - 1;
    const s = moveSpan(a, b, op);
    if (!s) { col.remove(); continue; }
    // New columns take the width of the column to their left.
    if (!op.del && b === op.at - 1 && !yes(col.getAttribute('hidden'))) s[1] = Math.min(MAX_COL, b + op.n);
    col.setAttribute('min', s[0] + 1);
    col.setAttribute('max', s[1] + 1);
  }
  if (cols && !kids(cols).length) cols.remove();
}

function fixDimension(root, data) {
  const dim = kid(root, 'dimension');
  if (!dim) return;
  let r1 = Infinity; let r2 = 0; let c1 = Infinity; let c2 = 0;
  for (const row of kids(data, 'row')) {
    const cells = kids(row, 'c');
    if (!cells.length) continue;
    const r = +row.getAttribute('r') - 1;
    r1 = Math.min(r1, r);
    r2 = Math.max(r2, r);
    c1 = Math.min(c1, splitRef(cells[0].getAttribute('r')).c);
    c2 = Math.max(c2, splitRef(cells[cells.length - 1].getAttribute('r')).c);
  }
  dim.setAttribute('ref', r1 === Infinity ? 'A1' : writeArea({ r1, r2, c1, c2 }));
}

// ---------- The rest of the sheet's own part ----------
const isFormula = (el) => /^(f|formula|formula1|formula2)$/.test(el.localName) && !el.firstElementChild;
const isFormulaLimit = (el) => el.localName === 'cfvo' && el.getAttribute('type') === 'formula' && el.hasAttribute('val');

function moveSheetParts(root, op, formula, name) {
  for (const part of kids(root)) {
    if (['sheetData', 'cols', 'dimension'].includes(part.localName)) continue;
    const done = new Set();
    for (const el of [part, ...all(part, '*')]) {
      if (done.has(el)) continue;
      const n = el.localName;
      const move = (attr, gone = el) => { const to = moveRef(el.getAttribute(attr) || '', op); if (to) el.setAttribute(attr, to); else gone.remove(); };
      if (n === 'conditionalFormatting' || n === 'dataValidation') {
        for (const x of all(el, '*')) done.add(x);
        moveRule(el, op, formula, name);
      } else if (n === 'sparkline') {
        for (const x of all(el, '*')) done.add(x);
        const spot = kid(el, 'sqref');
        const to = spot && moveRef(spot.textContent.trim(), op);
        if (!to) { el.remove(); continue; }
        spot.textContent = to;
        for (const f of kids(el, 'f')) formula(f, op, name);
      } else if (n === 'mergeCell') {
        const to = moveRef(el.getAttribute('ref'), op);
        if (to?.includes(':')) el.setAttribute('ref', to); else el.remove();
      } else if (n === 'autoFilter') moveFilter(el, op);
      else if (n === 'sortState' || n === 'hyperlink') move('ref');
      else if (n === 'sortCondition') move('ref', el.parentNode);
      else if (n === 'inputCells' || n === 'cellWatch') move('r');
      else if (n === 'protectedRange' || n === 'ignoredError') {
        const to = moveList(el.getAttribute('sqref') || '', op);
        if (to) el.setAttribute('sqref', to); else el.remove();
      } else if (n === 'brk' && el.parentNode.localName === (op.axis === 'row' ? 'rowBreaks' : 'colBreaks')) {
        // A break sits just above the row (or left of the column) it names.
        const id = +el.getAttribute('id');
        if (id <= op.at) continue;
        if (!op.del) el.setAttribute('id', id + op.n);
        else if (id < op.at + op.n) el.remove();
        else el.setAttribute('id', id - op.n);
      } else if (isFormula(el)) formula(el, op, name);
    }
    moveAnchors(part, op);
    tidy(part);
  }
  for (const n of ['mergeCells', 'hyperlinks', 'dataValidations', 'ignoredErrors', 'protectedRanges', 'cellWatches', 'rowBreaks', 'colBreaks', 'scenarios']) {
    const list = kid(root, n);
    if (list && !kids(list).length) list.remove();
  }
}

// Keeps the counts right and drops lists that are now empty.
function tidy(part) {
  for (const el of [part, ...all(part, '*')].reverse()) {
    const items = kids(el);
    if (el.hasAttribute('count') && /^(mergeCells|dataValidations|rowBreaks|colBreaks)$/.test(el.localName)) el.setAttribute('count', items.length);
    if (el.hasAttribute('manualBreakCount')) el.setAttribute('manualBreakCount', items.filter((b) => yes(b.getAttribute('man'))).length);
    if (el === part) continue;
    if (!items.length && /^(conditionalFormattings|dataValidations|sparklines|sparklineGroups|ext)$/.test(el.localName)) el.remove();
    else if (el.localName === 'sparklineGroup' && !kid(el, 'sparklines')) el.remove();
  }
}

const moveList = (text, op) => text.trim().split(/\s+/).map((x) => moveRef(x, op)).filter(Boolean).join(' ');

// Conditional formatting and drop-down rules: where they apply, and their formulas. Those
// formulas are written for the first cell, so if that cell goes they are rewritten for the
// first one left.
function moveRule(el, op, formula, name) {
  const spot = kid(el, 'sqref');
  const was = (spot ? spot.textContent : el.getAttribute('sqref') || '').trim();
  const areas = was.split(/\s+/).map(readArea).filter(Boolean);
  // Rows and columns added just after a coloured area take its colouring too, like the rest
  // of their formatting.
  const grow = !op.del && el.localName === 'conditionalFormatting';
  const now = was.split(/\s+/).map((x) => {
    const g = readArea(x);
    if (!grow || !g) return moveRef(x, op);
    if (op.axis === 'row' ? g.r2 === op.at - 1 : g.c2 === op.at - 1) return writeArea(op.axis === 'row' ? { ...g, r2: g.r2 + op.n } : { ...g, c2: g.c2 + op.n });
    return moveRef(x, op);
  }).filter(Boolean).join(' ');
  if (!now) { el.remove(); return; }
  if (spot) spot.textContent = now; else el.setAttribute('sqref', now);
  let shift = null;
  if (op.del && areas.length) {
    const [a, b] = op.axis === 'row' ? ['r1', 'r2'] : ['c1', 'c2'];
    const stop = op.at + op.n;
    const first = Math.min(...areas.map((g) => g[a]));
    if (first >= op.at && first < stop) {
      const left = Math.min(...areas.filter((g) => g[b] >= stop).map((g) => Math.max(g[a], stop)));
      if (Number.isFinite(left)) shift = op.axis === 'row' ? [left - first, 0] : [0, left - first];
    }
  }
  const moved = (text) => (shift ? shiftFormula(text, ...shift) : text);
  for (const x of all(el, '*')) {
    if (isFormula(x)) { x.textContent = moved(x.textContent); formula(x, op, name); }
    if (isFormulaLimit(x)) x.setAttribute('val', moveRefs(moved(x.getAttribute('val')), op, name, name));
  }
}

function moveFilter(el, op) {
  const g = readArea(el.getAttribute('ref') || 'A1');
  const active = kids(el, 'filterColumn').length > 0;
  const to = moveArea(g, op);
  if (op.del && op.axis === 'row' && g.r1 >= op.at && g.r1 < op.at + op.n) {
    if (active) throw new Error('A filter is switched on for the headings in those rows. Clear the filter in Excel first.');
    el.remove();
    return;
  }
  if (!to) { if (active) throw new Error('A filter is switched on there. Clear it in Excel first.'); el.remove(); return; }
  if (op.axis === 'col') {
    for (const f of kids(el, 'filterColumn')) {
      const at = movePoint(g.c1 + +f.getAttribute('colId'), op);
      if (at === null) throw new Error('One of those columns is being filtered. Clear the filter in Excel first.');
      f.setAttribute('colId', at - to.c1);
    }
  }
  el.setAttribute('ref', writeArea(to));
}

// Rules and sparklines on another sheet (`own`) that read the changed one (`name`).
function moveRules(root, op, formula, own, name) {
  let hit = false;
  for (const part of kids(root)) {
    if (part.localName === 'sheetData') continue;
    for (const el of all(part, '*')) {
      if (isFormula(el)) hit = formula(el, op, own) || hit;
      else if (isFormulaLimit(el)) {
        const was = el.getAttribute('val');
        const now = moveRefs(was, op, name, own);
        if (now !== was) { el.setAttribute('val', now); hit = true; }
      }
    }
  }
  return hit;
}

// ---------- Charts, linked text, form controls and pivot sources ----------
const sizes = (text) => text.replace(/^\(|\)$/g, '').split(',').map((p) => { const g = readArea(p.slice(p.lastIndexOf('!') + 1)); return g ? (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) : 0; }).join();

function moveOutside(doc, op, formula, name) {
  let hit = false;
  for (const f of [...all(doc, 'f'), ...all(doc, 'calculatedColumnFormula'), ...all(doc, 'totalsRowFormula')]) {
    const was = f.textContent;
    if (!formula(f, op, null)) continue;
    hit = true;
    // A chart keeps a copy of its numbers. If its range covers other cells now, the copy goes.
    if (!f.textContent.includes('#REF!') && sizes(was) !== sizes(f.textContent)) {
      for (const c of kids(f.parentNode)) if (/^(num|str|multiLvlStr)Cache$/.test(c.localName)) c.remove();
    }
  }
  for (const el of all(doc, '*')) {
    for (const a of ['textlink', 'fmlaLink', 'fmlaRange', 'fmlaTxbx', 'fmlaGroup']) {
      const was = el.getAttribute(a);
      const now = was && moveRefs(was, op, name, null);
      if (was && now !== was) { el.setAttribute(a, now); hit = true; }
    }
    if (el.localName === 'worksheetSource' && el.getAttribute('sheet') === name && el.hasAttribute('ref')) {
      const to = moveRef(el.getAttribute('ref'), op);
      if (!to) throw new Error('A pivot table is built from those cells, so they can\'t be deleted here.');
      if (to !== el.getAttribute('ref')) { el.setAttribute('ref', to); hit = true; }
    }
  }
  return hit;
}

// Pictures, charts and controls move with their cells, and stretch if they are set to.
function moveAnchors(root, op) {
  const [posTag, offTag] = op.axis === 'row' ? ['row', 'rowOff'] : ['col', 'colOff'];
  const lost = (x) => op.del && x >= op.at && x < op.at + op.n;
  let hit = false;
  for (const from of all(root, 'from')) {
    const box = from.parentNode;
    const start = kid(from, posTag);
    if (!start) continue;
    const toEl = kid(box, 'to');
    const end = kid(toEl, posTag);
    const how = box.getAttribute('editAs');
    const control = box.localName === 'anchor';
    const moves = control ? yes(box.getAttribute('moveWithCells')) || yes(box.getAttribute('sizeWithCells')) : how !== 'absolute';
    if (!moves) continue;
    const keepSize = control ? !yes(box.getAttribute('sizeWithCells')) : how === 'oneCell';
    const a = +start.textContent;
    const b = end ? +end.textContent : a;
    const a2 = lost(a) ? op.at : movePoint(a, op) ?? a;
    // One that ends exactly where new rows start doesn't reach into them.
    const touching = !op.del && b === op.at && a < b && +(kid(toEl, offTag)?.textContent || 0) === 0;
    let b2 = touching ? b : lost(b) ? op.at : movePoint(b, op) ?? b;
    const rigid = keepSize || (lost(a) && lost(b));
    if (rigid) b2 = b + (a2 - a);
    if (a2 === a && b2 === b && !lost(a) && !lost(b)) continue;
    hit = true;
    start.textContent = String(a2);
    if (end) end.textContent = String(b2);
    const shift = lost(a) ? +(kid(from, offTag)?.textContent || 0) : 0;
    if (shift) kid(from, offTag).textContent = '0';
    if (rigid) {
      const o = kid(toEl, offTag);
      if (o && shift) o.textContent = String(Math.max(0, +o.textContent - shift));
      continue;
    }
    if (lost(b) && kid(toEl, offTag)) kid(toEl, offTag).textContent = '0';
  }
  return hit;
}

// Comment boxes and old form controls live in a format that isn't always valid XML.
function moveVml(text, op, name) {
  const tag = op.axis === 'row' ? 'Row' : 'Column';
  return text.replace(/<v:shape\b(?:(?!<v:shape\b)[\s\S])*?<\/v:shape>/g, (shape) => {
    let dead = false;
    let out = shape.replace(new RegExp(`(<x:${tag}>)\\s*(\\d+)\\s*(</x:${tag}>)`), (m, a, v, b) => {
      const to = movePoint(+v, op);
      if (to === null) { dead = true; return m; }
      return `${a}${to}${b}`;
    });
    if (dead) return '';
    out = out.replace(/(<x:Anchor>)([^<]*)(<\/x:Anchor>)/, (m, a, v, b) => {
      const p = v.split(',').map((x) => parseInt(x, 10));
      if (p.length !== 8 || p.some(Number.isNaN)) return m;
      const [i, j] = op.axis === 'row' ? [2, 6] : [0, 4];
      const to = op.del && p[i] >= op.at && p[i] < op.at + op.n ? op.at : movePoint(p[i], op) ?? p[i];
      p[j] += to - p[i];
      p[i] = to;
      return `${a}${p.join(', ')}${b}`;
    });
    return out.replace(/(<x:Fmla(?:Link|Range|Txbx|Group)>)([^<]*)(<\/x:)/g, (m, a, v, b) => `${a}${toXml(moveRefs(fromXml(v), op, name, name))}${b}`);
  });
}
const toXml = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const fromXml = (s) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&apos;/g, "'").replace(/&quot;/g, '"').replace(/&amp;/g, '&');

function checkPivot(root, op) {
  const loc = kid(root, 'location');
  const g = loc && readArea(loc.getAttribute('ref'));
  if (!g) return;
  const pages = +(loc.getAttribute('rowPageCount') || 0);
  const r1 = pages ? Math.max(0, g.r1 - pages - 1) : g.r1;
  const [a, b] = op.axis === 'row' ? [r1, g.r2] : [g.c1, g.c2];
  if (op.del ? op.at <= b && op.at + op.n > a : op.at > a && op.at <= b) throw new Error(`There is a pivot table at ${writeArea(g)}. Change its rows and columns in Excel.`);
}

// ---------- Tables ----------
const headerRows = (root) => +(root.getAttribute('headerRowCount') ?? 1);
const totalRows = (root) => +(root.getAttribute('totalsRowCount') || 0);

function moveTable(root, op) {
  const g = readArea(root.getAttribute('ref'));
  const title = root.getAttribute('displayName') || root.getAttribute('name');
  const to = moveArea(g, op);
  const stop = op.at + op.n;
  if (op.del && op.axis === 'row') {
    const hits = (a, b) => b >= a && op.at <= b && stop > a;
    const first = g.r1 + headerRows(root);
    const end = g.r2 - totalRows(root);
    if (hits(g.r1, first - 1) || hits(end + 1, g.r2) || (op.at <= first && stop > end)) {
      throw new Error(`Those rows hold the heading, the total or every row of the table "${title}". Change the table in Excel instead.`);
    }
  }
  if (!to) throw new Error(`Those ${WHAT[op.axis]} hold the whole table "${title}". Delete the table in Excel instead.`);
  if (op.axis === 'col' && (op.del ? op.at <= g.c2 && stop > g.c1 : op.at > g.c1 && op.at <= g.c2)) {
    if (/^(queryTable|xml)$/.test(root.getAttribute('tableType') || '')) throw new Error(`The table "${title}" is filled from outside this file, so its columns can't be changed here.`);
    const cols = kid(root, 'tableColumns');
    const list = kids(cols, 'tableColumn');
    if (op.del) list.slice(Math.max(0, op.at - g.c1), stop - g.c1).forEach((c) => c.remove());
    else {
      let id = Math.max(0, ...list.map((c) => +c.getAttribute('id') || 0));
      const taken = new Set(list.map((c) => c.getAttribute('name').toLowerCase()));
      let k = 1;
      for (let i = 0; i < op.n; i++) {
        while (taken.has(`column${k}`)) k++;
        taken.add(`column${k}`);
        const col = make(cols, 'tableColumn', { id: ++id, name: `Column${k}` });
        fresh.add(col);
        cols.insertBefore(col, list[op.at - g.c1]);
      }
    }
    cols.setAttribute('count', kids(cols, 'tableColumn').length);
  }
  root.setAttribute('ref', writeArea(to));
  const filter = kid(root, 'autoFilter');
  if (filter) moveFilter(filter, op);
  const sort = kid(root, 'sortState');
  for (const el of sort ? [sort, ...kids(sort, 'sortCondition')] : []) {
    const ref = moveRef(el.getAttribute('ref'), op);
    if (!ref) { sort.remove(); break; }
    el.setAttribute('ref', ref);
  }
}

// New table columns need their name in the heading cell too, or Excel calls the file damaged.
const fresh = new WeakSet();
function labelColumns(tables, data, op) {
  if (op.axis !== 'col' || op.del) return;
  for (const { doc } of tables) {
    const root = doc.documentElement;
    const g = readArea(root.getAttribute('ref'));
    kids(kid(root, 'tableColumns'), 'tableColumn').forEach((col, i) => {
      if (!fresh.has(col)) return;
      fresh.delete(col);
      if (!headerRows(root)) return;
      const c = cellAt(data, g.r1, g.c1 + i);
      for (const k of kids(c)) k.remove();
      c.setAttribute('t', 'inlineStr');
      const is = make(c, 'is');
      const t = make(c, 't');
      t.textContent = cleanText(col.getAttribute('name'));
      is.append(t);
      c.append(is);
    });
  }
}

// Formulas may name a table column (Sales[Qty]). If it was deleted they would break.
function checkColumnNames(ops, tables, docs) {
  if (!tables.length || !ops.some((op) => op.axis === 'col' && op.del)) return;
  const tidyName = (s) => s.replace(/_x000a_/gi, '\n').toLowerCase();
  const names = new Map(tables.map(({ doc }) => [String(doc.documentElement.getAttribute('displayName')).toLowerCase(), new Set(all(doc, 'tableColumn').map((c) => tidyName(c.getAttribute('name'))))]));
  const USE = /([A-Za-z_\\][\w.\\]*)\[((?:[^[\]']|'[\s\S]|\[(?:[^[\]']|'[\s\S])*\])*)\]/g;
  for (const doc of [...docs, ...tables.map((t) => t.doc)]) {
    for (const f of [...all(doc, 'f'), ...all(doc, 'calculatedColumnFormula'), ...all(doc, 'totalsRowFormula')]) {
      for (const m of f.textContent.includes('[') ? f.textContent.matchAll(USE) : []) {
        const cols = names.get(m[1].toLowerCase());
        if (!cols) continue;
        const used = m[2].includes('[') ? Array.from(m[2].matchAll(/\[((?:[^[\]']|'[\s\S])*)\]/g), (x) => x[1]) : [m[2].replace(/^@/, '')];
        for (const u of used) {
          if (u && !u.startsWith('#') && !cols.has(tidyName(u.replace(/'([\s\S])/g, '$1')))) throw new Error(`A formula uses the table column "${u}", so it can't be deleted here. Change that formula first.`);
        }
      }
    }
  }
}
