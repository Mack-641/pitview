// A small formula calculator, so totals update while a sheet is edited. It covers the
// functions everyday sheets use. Anything else throws Unsupported: the cell then keeps the
// result saved in the file, and Excel recalculates everything when it next opens it.
import { formatValue } from './numfmt.js';

export class Unsupported extends Error {}
export class FormulaSyntax extends Unsupported {}
export class CellError { constructor(code) { this.code = code; } toString() { return this.code; } }
const ERR = (c) => new CellError(c);
const isErr = (v) => v instanceof CellError;

const colNum = (s) => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };

// ---------- Reading ----------
const TOKEN = /\s*(?:(\d+\.?\d*(?:[eE][-+]?\d+)?|\.\d+(?:[eE][-+]?\d+)?)|"((?:[^"]|"")*)"|(#(?:REF!|DIV\/0!|N\/A|VALUE!|NAME\?|NUM!|NULL!))|((?:'(?:[^']|'')+'|[A-Za-z_À-￿][\w.À-￿]*)!)|(\$?[A-Za-z]{1,3}\$?\d{1,7})(?![\w(.])|(\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3})(?![\w(])|([A-Za-z_\\][\w.]*)|(<>|<=|>=|[-+*/^&=<>%(),:;{}]))/y;

function tokenize(src) {
  const out = [];
  TOKEN.lastIndex = 0;
  const text = src.trimEnd();
  while (TOKEN.lastIndex < text.length) {
    const at = TOKEN.lastIndex;
    const m = TOKEN.exec(text);
    if (!m) throw new FormulaSyntax(`at ${at}`);
    if (m[1] !== undefined) out.push({ t: 'num', v: +m[1] });
    else if (m[2] !== undefined) out.push({ t: 'str', v: m[2].replace(/""/g, '"') });
    else if (m[3]) out.push({ t: 'err', v: m[3] });
    else if (m[4]) out.push({ t: 'sheet', v: m[4].slice(0, -1).replace(/^'|'$/g, '').replace(/''/g, "'") });
    else if (m[5]) { const r = /\$?([A-Za-z]+)\$?(\d+)/.exec(m[5]); out.push({ t: 'ref', r: +r[2] - 1, c: colNum(r[1]) }); }
    else if (m[6]) { const [a, b] = m[6].replace(/\$/g, '').split(':').map(colNum); out.push({ t: 'cols', c1: Math.min(a, b), c2: Math.max(a, b) }); }
    else if (m[7]) out.push({ t: 'name', v: m[7].toUpperCase() });
    else out.push({ t: 'op', v: m[8] });
  }
  return out;
}

export function parseFormula(src) {
  const toks = tokenize(src.replace(/^=/, ''));
  let i = 0;
  const peek = (v) => toks[i]?.t === 'op' && toks[i].v === v;
  const eat = (v) => { if (!peek(v)) throw new FormulaSyntax(`expected ${v}`); i++; };
  const binary = (ops, next) => () => {
    let a = next();
    while (toks[i]?.t === 'op' && ops.includes(toks[i].v)) { const op = toks[i++].v; a = { k: 'bin', op, a, b: next() }; }
    return a;
  };
  const ref = (sheet) => {
    const t = toks[i++];
    if (t?.t === 'cols') return { k: 'range', sheet, r1: 0, r2: 1048575, c1: t.c1, c2: t.c2 };
    if (t?.t === 'err') return { k: 'lit', v: ERR(t.v) }; // Sheet1!#REF!
    if (t?.t !== 'ref') throw new FormulaSyntax('reference');
    if (peek(':')) {
      const b = toks[i + 1];
      if (b?.t !== 'ref') throw new FormulaSyntax('range');
      i += 2;
      return { k: 'range', sheet, r1: Math.min(t.r, b.r), r2: Math.max(t.r, b.r), c1: Math.min(t.c, b.c), c2: Math.max(t.c, b.c) };
    }
    return { k: 'range', sheet, r1: t.r, r2: t.r, c1: t.c, c2: t.c, one: true };
  };
  const atom = () => {
    const t = toks[i];
    if (!t) throw new FormulaSyntax('end');
    if (t.t === 'num' || t.t === 'str') { i++; return { k: 'lit', v: t.v }; }
    if (t.t === 'err') { i++; return { k: 'lit', v: ERR(t.v) }; }
    if (t.t === 'sheet') { i++; return ref(t.v); }
    if (t.t === 'ref' || t.t === 'cols') return ref(null);
    if (t.t === 'name') {
      i++;
      if (t.v === 'TRUE' || t.v === 'FALSE') { if (peek('(')) { eat('('); eat(')'); } return { k: 'lit', v: t.v === 'TRUE' }; }
      if (!peek('(')) return { k: 'unknown', name: t.v };
      eat('(');
      const args = [];
      while (!peek(')')) {
        if (peek(',') || peek(';')) { args.push({ k: 'lit', v: null }); i++; continue; }
        args.push(expr());
        if (peek(',') || peek(';')) { i++; if (peek(')')) args.push({ k: 'lit', v: null }); }
        else if (!peek(')')) throw new FormulaSyntax('arguments');
      }
      eat(')');
      return { k: 'fn', name: t.v.replace(/^_XLFN\.(_XLWS\.)?/, ''), args };
    }
    if (peek('(')) { i++; const e = expr(); eat(')'); return e; }
    throw new FormulaSyntax(t.v);
  };
  const percent = () => { let a = atom(); while (peek('%')) { i++; a = { k: 'pct', a }; } return a; };
  const unary = () => {
    if (peek('-')) { i++; return { k: 'neg', a: unary() }; }
    if (peek('+')) { i++; return unary(); }
    return percent();
  };
  const power = binary(['^'], unary);
  const term = binary(['*', '/'], power);
  const sum = binary(['+', '-'], term);
  const concat = binary(['&'], sum);
  const compareOps = binary(['=', '<>', '<', '>', '<=', '>='], concat);
  function expr() { return compareOps(); }
  const ast = expr();
  if (i < toks.length) throw new FormulaSyntax('trailing text');
  return ast;
}

// Every range a formula reads: [{ sheet, r1, r2, c1, c2 }].
export function refsOf(ast, out = []) {
  if (ast.k === 'range') out.push(ast);
  if (ast.a) refsOf(ast.a, out);
  if (ast.b) refsOf(ast.b, out);
  for (const x of ast.args || []) refsOf(x, out);
  return out;
}

// True when a formula reads cells we can't list (names, OFFSET, INDIRECT).
export function readsUnknown(ast) {
  return ast.k === 'unknown' || (ast.k === 'fn' && /^(INDIRECT|OFFSET)$/.test(ast.name))
    || [ast.a, ast.b, ...(ast.args || [])].some((x) => x && readsUnknown(x));
}

// How many values each function takes: [fewest, most]. Excel reports a file as damaged if a
// formula in it has the wrong number, so a typed formula is checked against this first.
const ARITY = {};
const many = 255;
for (const [list, lo, hi] of [
  ['PI NA TODAY NOW RAND', 0, 0],
  ['ROW COLUMN', 0, 1],
  ['ABS SQRT EXP LN LOG10 SIGN INT NOT ISBLANK ISERROR ISERR ISNUMBER ISTEXT ISNA ISFORMULA ISLOGICAL ISNONTEXT LEN UPPER LOWER TRIM PROPER VALUE CLEAN CHAR CODE T N YEAR MONTH DAY HOUR MINUTE SECOND DATEVALUE TIMEVALUE ROWS COLUMNS COUNTBLANK SIN COS TAN ASIN ACOS ATAN SINH COSH TANH RADIANS DEGREES FACT EVEN ODD TYPE ISEVEN ISODD', 1, 1],
  ['LOG TRUNC LEFT RIGHT WEEKDAY WEEKNUM INDIRECT IRR NUMBERVALUE', 1, 2],
  ['POWER MOD ROUND ROUNDUP ROUNDDOWN CEILING FLOOR MROUND EXACT REPT EDATE EOMONTH DAYS LARGE SMALL IFERROR IFNA COUNTIF TEXT QUOTIENT ATAN2 RANDBETWEEN COMBIN PERCENTILE QUARTILE CORREL', 2, 2],
  ['MID DATE TIME DATEDIF REPLACE SLN', 3, 3],
  ['IF MATCH SUMIF AVERAGEIF RANK RANK.EQ RANK.AVG FIND SEARCH NETWORKDAYS WORKDAY', 2, 3],
  ['INDEX SUBSTITUTE VLOOKUP HLOOKUP', 2, 4],
  ['XLOOKUP', 3, 6], ['OFFSET', 3, 5], ['PMT FV PV NPER RATE', 3, 6], ['HYPERLINK', 1, 2],
  ['SUM AVERAGE MIN MAX PRODUCT COUNT COUNTA MEDIAN STDEV VAR STDEVP VARP STDEV.S STDEV.P VAR.S VAR.P MODE SUMPRODUCT SUMSQ GCD LCM AND OR XOR CONCATENATE CONCAT', 1, many],
  ['COUNTIFS NPV CHOOSE SUBTOTAL IFS', 2, many],
  ['SUMIFS AVERAGEIFS MAXIFS MINIFS TEXTJOIN SWITCH', 3, many],
]) for (const n of list.split(' ')) ARITY[n] = [lo, hi];
const PREFIXED = new Set('CONCAT TEXTJOIN IFS IFNA SWITCH XOR XLOOKUP MAXIFS MINIFS STDEV.S STDEV.P VAR.S VAR.P RANK.EQ RANK.AVG DAYS NUMBERVALUE ISFORMULA'.split(' '));

// Checks a typed formula and returns the text to store in the file, without its "=".
// Throws with a message for the user when the formula can't be stored safely.
export function formulaForFile(typed, { sheets = [], names = [] } = {}) {
  let ast;
  const src = typed.replace(/^=/, '').trim();
  // Some countries separate values with ";", but the file always uses ",".
  const text = src.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'!|[^"';]+|[;'"]/g, (m) => (m === ';' ? ',' : m));
  try { ast = parseFormula(text); } catch { throw new Error('Pitview can\'t read that formula, so it wasn\'t entered. Check the brackets and commas.'); }
  const walk = (x) => {
    if (!x) return;
    if (x.k === 'unknown' && !names.some((n) => n.toUpperCase() === x.name)) throw new Error(`"${x.name}" isn't a name in this workbook.`);
    if (x.k === 'range' && x.sheet && !sheets.some((n) => n.toLowerCase() === x.sheet.toLowerCase())) throw new Error(`There is no sheet called "${x.sheet}".`);
    if (x.k === 'range' && (x.r1 < 0 || x.r2 > 1048575 || x.c2 > 16383)) throw new Error('That formula points outside the sheet.');
    if (x.k === 'fn') {
      const n = Object.hasOwn(ARITY, x.name) ? ARITY[x.name] : null;
      if (!n) throw new Error(`Pitview can't add the function ${x.name} yet.`);
      if (x.args.length < n[0] || x.args.length > n[1]) throw new Error(`${x.name} needs ${n[0] === n[1] ? n[0] : n[1] === many ? `at least ${n[0]}` : `${n[0]} to ${n[1]}`} value${n[1] === 1 ? '' : 's'} in its brackets.`);
    }
    walk(x.a);
    walk(x.b);
    for (const a of x.args || []) walk(a);
  };
  walk(ast);
  // Function names and cell references are stored in capitals; newer functions get a prefix.
  const file = text.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'!|[A-Za-z_][\w.]*!|[A-Za-z_\\$][\w.$]*/g, (m, at) => {
    if (/["!]$/.test(m)) return m;
    const up = m.toUpperCase();
    if (/^\s*\(/.test(text.slice(at + m.length))) return PREFIXED.has(up) ? `_xlfn.${up}` : up;
    return /^(\$?[A-Z]{1,3}\$?\d+|\$?[A-Z]{1,3}|TRUE|FALSE)$/.test(up) ? up : m;
  });
  return { text: file, ast };
}

// ---------- Values ----------
class Fail extends Error { constructor(err) { super(err.code); this.err = err; } }
const fail = (code) => { throw new Fail(ERR(code)); };
const check = (v) => { if (isErr(v)) throw new Fail(v); return v; };
function num(v) {
  check(v);
  if (v === null || v === undefined) return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const s = String(v).trim();
  const n = /%$/.test(s) ? Number(s.slice(0, -1)) / 100 : Number(s);
  return s === '' || Number.isNaN(n) ? fail('#VALUE!') : n;
}
const str = (v) => { check(v); return v === null || v === undefined ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : typeof v === 'number' ? String(+v.toPrecision(15)) : String(v); };
const bool = (v) => { check(v); if (typeof v === 'string') { if (/^true$/i.test(v)) return true; if (/^false$/i.test(v)) return false; fail('#VALUE!'); } return !!v; };
const rank = (v) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
function compare(a, b) {
  check(a); check(b);
  const none = (x) => (typeof x === 'string' ? '' : typeof x === 'boolean' ? false : 0);
  a ??= none(b);
  b ??= none(a);
  if (rank(a) !== rank(b)) return rank(a) - rank(b);
  if (typeof a === 'string') { const x = a.toLowerCase(); const y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
  return a - b;
}

// SUMIF-style criteria: ">5", "<>x", "a*", 12.
function criterion(c) {
  check(c);
  if (c === null) c = 0;
  if (typeof c !== 'string') return (v) => v !== null && v !== undefined && !isErr(v) && compare(v, c) === 0;
  const m = /^(<>|<=|>=|=|<|>)?([\s\S]*)$/.exec(c);
  const op = m[1] || '=';
  const raw = m[2];
  const n = raw.trim() !== '' && !Number.isNaN(Number(raw)) ? Number(raw) : null;
  if (op === '=' || op === '<>') {
    let hit;
    if (n !== null) hit = (v) => v === n || (typeof v === 'string' && v.trim() !== '' && Number(v) === n);
    else if (raw === '') hit = (v) => v === null || v === undefined || v === '';
    else {
      const re = new RegExp(`^${raw.replace(/~([*?~])|([.+^${}()|[\]\\])|(\*)|(\?)/g, (x, e, s, a) => (e ? `\\${e}` : s ? `\\${s}` : a ? '[\\s\\S]*' : '[\\s\\S]'))}$`, 'i');
      hit = (v) => typeof v === 'string' && re.test(v);
    }
    return op === '=' ? hit : (v) => !hit(v);
  }
  const want = n ?? raw;
  return (v) => {
    if (v === null || v === undefined || isErr(v) || typeof v !== typeof want) return false;
    const d = compare(v, want);
    return op === '<' ? d < 0 : op === '>' ? d > 0 : op === '<=' ? d <= 0 : d >= 0;
  };
}

const DAY = 86400000;
const EPOCH = Date.UTC(1899, 11, 30);
const toDate = (n) => new Date(EPOCH + Math.floor(num(n)) * DAY);
const fromYmd = (y, m, d) => Math.round((Date.UTC(y < 1900 ? y + 1900 : y, m - 1, d) - EPOCH) / DAY);
const today = () => { const d = new Date(); return fromYmd(d.getFullYear(), d.getMonth() + 1, d.getDate()); };
const roundTo = (x, d, f) => { const p = 10 ** Math.trunc(d); const s = Math.abs(x) * p; return Math.sign(x) * f(+s.toPrecision(15)) / p; };
const half = (s) => Math.floor(s + 0.5);
// Excel treats a sum that is almost nothing next to its parts as zero (0.1+0.2-0.3).
const tidy = (v, a, b) => (v !== 0 && Math.abs(v) < Math.max(Math.abs(a), Math.abs(b)) * 1e-15 ? 0 : v);

// ---------- Functions ----------
// Each gets (args, env). env.val(a) is a single value, env.flat(a) every value of a range.
const numbers = (args, env) => {
  const out = [];
  for (const a of args) {
    if (a.k === 'range') { for (const v of env.flat(a)) { check(v); if (typeof v === 'number') out.push(v); } }
    else { const v = env.val(a); if (v !== null) out.push(num(v)); }
  }
  return out;
};
const sumOf = (l) => l.reduce((a, b) => a + b, 0);
const V = (f) => (args, env) => f(...args.map((a) => env.val(a)));
const N = (f) => V((...v) => { const r = f(...v.map(num)); return Number.isFinite(r) ? r : fail('#NUM!'); });
const onNums = (f) => (args, env) => f(numbers(args, env));
const area = (a) => { if (a?.k !== 'range') throw new Unsupported('range'); return a; };

function pickIf(args, env, pairsAt) {
  const tests = [];
  for (let i = pairsAt; i + 1 < args.length; i += 2) tests.push([env.flat(area(args[i]), true), criterion(env.val(args[i + 1]))]);
  const n = Math.max(...tests.map(([l]) => l.length));
  const hits = [];
  for (let k = 0; k < n; k++) if (tests.every(([l, t]) => t(l[k]))) hits.push(k);
  return hits;
}
const spread = (args, env) => { const l = numbers(args, env); const m = sumOf(l) / l.length; return [sumOf(l.map((x) => (x - m) ** 2)), l.length]; };
const avg = (l) => (l.length ? sumOf(l) / l.length : fail('#DIV/0!'));
const atHits = (a, hits, env) => { const l = env.flat(area(a), true); return hits.map((k) => check(l[k])).filter((v) => typeof v === 'number'); };
const count = (test) => (args, env) => { let n = 0; for (const a of args) for (const v of a.k === 'range' ? env.flat(a) : [env.safe(a)]) if (test(v)) n++; return n; };
const logic = (how) => (args, env) => args.flatMap((x) => (x.k === 'range' ? env.flat(x).filter((v) => v !== null && typeof v !== 'string') : [env.val(x)])).map(bool)[how](Boolean);

const FN = {
  SUM: onNums(sumOf), AVERAGE: onNums(avg),
  MIN: onNums((l) => (l.length ? l.reduce((a, b) => Math.min(a, b)) : 0)),
  MAX: onNums((l) => (l.length ? l.reduce((a, b) => Math.max(a, b)) : 0)),
  PRODUCT: onNums((l) => (l.length ? l.reduce((a, b) => a * b, 1) : 0)),
  COUNT: count((v) => typeof v === 'number'),
  COUNTA: count((v) => v !== null && v !== undefined),
  COUNTBLANK: (a, e) => e.flat(area(a[0]), true).filter((v) => v === null || v === undefined || v === '').length,
  MEDIAN: onNums((l) => { if (!l.length) fail('#NUM!'); l.sort((a, b) => a - b); const m = l.length >> 1; return l.length % 2 ? l[m] : (l[m - 1] + l[m]) / 2; }),
  STDEV: (a, e) => { const [s, n] = spread(a, e); return n > 1 ? Math.sqrt(s / (n - 1)) : fail('#DIV/0!'); },
  VAR: (a, e) => { const [s, n] = spread(a, e); return n > 1 ? s / (n - 1) : fail('#DIV/0!'); },
  'STDEV.P': (a, e) => { const [s, n] = spread(a, e); return n ? Math.sqrt(s / n) : fail('#DIV/0!'); },
  LARGE: (a, e) => numbers([a[0]], e).sort((x, y) => y - x)[num(e.val(a[1])) - 1] ?? fail('#NUM!'),
  SMALL: (a, e) => numbers([a[0]], e).sort((x, y) => x - y)[num(e.val(a[1])) - 1] ?? fail('#NUM!'),
  RANK: (a, e) => { const x = num(e.val(a[0])); const l = numbers([a[1]], e); if (!l.includes(x)) fail('#N/A'); const up = a[2] && bool(e.val(a[2])); return l.filter((v) => (up ? v < x : v > x)).length + 1; },
  SUMIF: (a, e) => sumOf(atHits(a[2] ? e.resize(a[2], a[0]) : a[0], pickIf(a.slice(0, 2), e, 0), e)),
  AVERAGEIF: (a, e) => avg(atHits(a[2] ? e.resize(a[2], a[0]) : a[0], pickIf(a.slice(0, 2), e, 0), e)),
  COUNTIF: (a, e) => pickIf(a, e, 0).length,
  COUNTIFS: (a, e) => pickIf(a, e, 0).length,
  SUMIFS: (a, e) => sumOf(atHits(a[0], pickIf(a, e, 1), e)),
  AVERAGEIFS: (a, e) => avg(atHits(a[0], pickIf(a, e, 1), e)),
  MAXIFS: (a, e) => atHits(a[0], pickIf(a, e, 1), e).reduce((x, y) => (x === null ? y : Math.max(x, y)), null) ?? 0,
  MINIFS: (a, e) => atHits(a[0], pickIf(a, e, 1), e).reduce((x, y) => (x === null ? y : Math.min(x, y)), null) ?? 0,
  SUMPRODUCT: (a, e) => {
    const ls = a.map((x) => e.flat(area(x), true));
    if (ls.some((l) => l.length !== ls[0].length)) fail('#VALUE!');
    let t = 0;
    for (let i = 0; i < ls[0].length; i++) t += ls.reduce((p, l) => p * (typeof check(l[i]) === 'number' ? l[i] : 0), 1);
    return t;
  },
  IF: (a, e) => (bool(e.val(a[0])) ? e.val(a[1]) ?? 0 : a[2] ? e.val(a[2]) ?? 0 : false),
  IFS: (a, e) => { for (let i = 0; i + 1 < a.length; i += 2) if (bool(e.val(a[i]))) return e.val(a[i + 1]); return fail('#N/A'); },
  IFERROR: (a, e) => { const v = e.safe(a[0]); return isErr(v) ? e.val(a[1]) : v; },
  IFNA: (a, e) => { const v = e.safe(a[0]); return isErr(v) && v.code === '#N/A' ? e.val(a[1]) : v; },
  AND: logic('every'), OR: logic('some'), NOT: V((v) => !bool(v)),
  ISBLANK: (a, e) => (e.safe(a[0]) ?? null) === null,
  ISERROR: (a, e) => isErr(e.safe(a[0])),
  ISNUMBER: (a, e) => typeof e.safe(a[0]) === 'number',
  ISTEXT: (a, e) => typeof e.safe(a[0]) === 'string',
  ISNA: (a, e) => e.safe(a[0])?.code === '#N/A',
  NA: () => fail('#N/A'),
  ABS: N(Math.abs), SQRT: N(Math.sqrt), EXP: N(Math.exp), LN: N(Math.log), LOG10: N(Math.log10), SIGN: N(Math.sign), PI: () => Math.PI,
  LOG: N((x, b = 10) => Math.log(x) / Math.log(b)),
  INT: N(Math.floor), TRUNC: N((x, d = 0) => roundTo(x, d, Math.floor)), POWER: N((a, b) => a ** b),
  MOD: V((a, b) => { const y = num(b); return y ? num(a) - y * Math.floor(num(a) / y) : fail('#DIV/0!'); }),
  ROUND: N((x, d = 0) => roundTo(x, d, half)), ROUNDUP: N((x, d = 0) => roundTo(x, d, Math.ceil)), ROUNDDOWN: N((x, d = 0) => roundTo(x, d, Math.floor)),
  CEILING: N((x, s = 1) => (s ? Math.ceil(+(x / s).toPrecision(15)) * s : 0)),
  FLOOR: N((x, s = 1) => (s ? Math.floor(+(x / s).toPrecision(15)) * s : 0)),
  LEN: V((s) => str(s).length), UPPER: V((s) => str(s).toUpperCase()), LOWER: V((s) => str(s).toLowerCase()),
  TRIM: V((s) => str(s).replace(/^ +| +$/g, '').replace(/ +/g, ' ')),
  PROPER: V((s) => str(s).toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (m, a, b) => a + b.toUpperCase())),
  LEFT: V((s, n = 1) => str(s).slice(0, Math.max(0, num(n)))),
  RIGHT: V((s, n = 1) => (num(n) > 0 ? str(s).slice(-num(n)) : '')),
  MID: V((s, a, n) => (num(a) < 1 || num(n) < 0 ? fail('#VALUE!') : str(s).slice(num(a) - 1, num(a) - 1 + num(n)))),
  SUBSTITUTE: V((s, a, b, n) => {
    if (str(a) === '') return str(s);
    const p = str(s).split(str(a));
    if (n === undefined) return p.join(str(b));
    const k = num(n);
    return k < p.length ? p.slice(0, k).join(str(a)) + str(b) + p.slice(k).join(str(a)) : str(s);
  }),
  REPT: V((s, n) => str(s).repeat(Math.max(0, Math.min(32767, num(n))))), VALUE: V(num), EXACT: V((a, b) => str(a) === str(b)),
  TEXT: V((v, f) => (typeof v === 'string' ? v : formatValue(v === null ? 0 : check(v), str(f)))),
  FIND: V((a, b, s = 1) => { const i = str(b).indexOf(str(a), num(s) - 1); return i < 0 ? fail('#VALUE!') : i + 1; }),
  SEARCH: V((a, b, s = 1) => { if (/[*?~]/.test(str(a))) throw new Unsupported('wildcards'); const i = str(b).toLowerCase().indexOf(str(a).toLowerCase(), num(s) - 1); return i < 0 ? fail('#VALUE!') : i + 1; }),
  CONCATENATE: V((...l) => l.map(str).join('')),
  CONCAT: (a, e) => a.map((x) => (x.k === 'range' ? e.flat(x).map(str).join('') : str(e.val(x)))).join(''),
  TEXTJOIN: (a, e) => { const skip = bool(e.val(a[1])); const l = a.slice(2).flatMap((x) => (x.k === 'range' ? e.flat(x, true) : [e.val(x)])).map(str); return (skip ? l.filter(Boolean) : l).join(str(e.val(a[0]))); },
  TODAY: () => today(),
  NOW: () => { const d = new Date(); return today() + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400; },
  DATE: V((y, m, d) => fromYmd(num(y), num(m), num(d))),
  YEAR: V((n) => toDate(n).getUTCFullYear()), MONTH: V((n) => toDate(n).getUTCMonth() + 1), DAY: V((n) => toDate(n).getUTCDate()),
  WEEKDAY: V((n, t = 1) => { const d = toDate(n).getUTCDay(); const k = num(t); if (![1, 2, 3].includes(k)) throw new Unsupported('WEEKDAY type'); return k === 1 ? d + 1 : k === 2 ? (d || 7) : (d + 6) % 7; }),
  EDATE: V((n, m) => { const d = toDate(n); const last = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + num(m) + 1, 0)).getUTCDate(); return fromYmd(d.getUTCFullYear(), d.getUTCMonth() + 1 + num(m), Math.min(last, d.getUTCDate())); }),
  EOMONTH: V((n, m) => { const d = toDate(n); return fromYmd(d.getUTCFullYear(), d.getUTCMonth() + 2 + num(m), 0); }),
  DAYS: V((a, b) => Math.floor(num(a)) - Math.floor(num(b))),
  ROW: (a, e) => (a[0] ? area(a[0]).r1 : e.r) + 1, COLUMN: (a, e) => (a[0] ? area(a[0]).c1 : e.c) + 1,
  ROWS: (a) => area(a[0]).r2 - a[0].r1 + 1, COLUMNS: (a) => area(a[0]).c2 - a[0].c1 + 1,
  CHOOSE: (a, e) => { const i = Math.floor(num(e.val(a[0]))); return i >= 1 && i < a.length ? e.val(a[i]) : fail('#VALUE!'); },
  INDEX: (a, e) => {
    const g = area(a[0]);
    let r = num(e.val(a[1]));
    let c = a[2] ? num(e.val(a[2])) : 0;
    if (!a[2] && g.r1 === g.r2) { c = r; r = 1; }
    if ((!r && g.r1 !== g.r2) || (!c && g.c1 !== g.c2)) throw new Unsupported('array');
    r = r || 1;
    c = c || 1;
    if (r < 0 || c < 0 || g.r1 + r - 1 > g.r2 || g.c1 + c - 1 > g.c2) fail('#REF!');
    return e.cell(g.sheet, g.r1 + r - 1, g.c1 + c - 1) ?? 0;
  },
  MATCH: (a, e) => lookup(e.val(a[0]), e.flat(area(a[1]), true), a[2] ? num(e.val(a[2])) : 1) + 1,
  VLOOKUP: (a, e) => {
    const g = area(a[1]);
    const k = num(e.val(a[2]));
    if (k < 1) fail('#VALUE!');
    if (g.c1 + k - 1 > g.c2) fail('#REF!');
    const i = lookup(e.val(a[0]), e.flat({ ...g, c2: g.c1 }, true), a[3] === undefined || bool(e.val(a[3]) ?? false) ? 1 : 0);
    return e.cell(g.sheet, g.r1 + i, g.c1 + k - 1) ?? 0;
  },
  HLOOKUP: (a, e) => {
    const g = area(a[1]);
    const k = num(e.val(a[2]));
    if (k < 1) fail('#VALUE!');
    if (g.r1 + k - 1 > g.r2) fail('#REF!');
    const i = lookup(e.val(a[0]), e.flat({ ...g, r2: g.r1 }, true), a[3] === undefined || bool(e.val(a[3]) ?? false) ? 1 : 0);
    return e.cell(g.sheet, g.r1 + k - 1, g.c1 + i) ?? 0;
  },
  XLOOKUP: (a, e) => {
    if (a.length > 4) throw new Unsupported('XLOOKUP options');
    const l = e.flat(area(a[1]), true);
    const x = check(e.val(a[0]));
    const i = l.findIndex((v) => v !== null && v !== undefined && !isErr(v) && rank(v) === rank(x) && compare(v, x) === 0);
    if (i < 0) return a[3] ? e.val(a[3]) : fail('#N/A');
    const g = area(a[2]);
    if (g.r1 !== g.r2 && g.c1 !== g.c2) throw new Unsupported('array');
    return (g.r1 === g.r2 ? e.cell(g.sheet, g.r1, g.c1 + i) : e.cell(g.sheet, g.r1 + i, g.c1)) ?? 0;
  },
  PMT: N((r, n, pv, fv = 0, t = 0) => (r ? -(r * (pv * (1 + r) ** n + fv)) / ((1 + r * t) * ((1 + r) ** n - 1)) : -(pv + fv) / n)),
};
FN['STDEV.S'] = FN.STDEV;
FN['VAR.S'] = FN.VAR;
FN.STDEVP = FN['STDEV.P'];
FN['RANK.EQ'] = FN.RANK;

function lookup(x, list, mode) {
  check(x);
  if (x === null) fail('#N/A');
  if (mode === 0) {
    const t = typeof x === 'string' ? criterion(`=${x}`) : null;
    const i = list.findIndex((v) => v !== null && v !== undefined && !isErr(v) && (t && x !== '' ? typeof v === 'string' && t(v) : rank(v) === rank(x) && compare(v, x) === 0));
    return i < 0 ? fail('#N/A') : i;
  }
  let best = -1;
  for (let i = 0; i < list.length; i++) {
    const v = list[i];
    if (v === null || v === undefined || isErr(v) || rank(v) !== rank(x)) continue;
    const d = compare(v, x);
    if (mode > 0 ? d <= 0 : d >= 0) best = i; else break;
  }
  return best < 0 ? fail('#N/A') : best;
}

// get(sheet, r, c) → number | string | boolean | CellError | null; sheet null = own sheet.
// bounds(sheet) → { rows, cols } so whole-column ranges stop at the used area.
export function evaluate(ast, { get, bounds, sheet = null, r = 0, c = 0 }) {
  const env = {
    r, c,
    cell: (s, rr, cc) => get(s ?? sheet, rr, cc) ?? null,
    flat(a, blanks = false) {
      if (a.k !== 'range') return [env.val(a)];
      const b = bounds(a.sheet ?? sheet);
      // Cells past the used area are empty, so long ranges can stop there.
      const r2 = a.r2 - a.r1 > 5000 ? Math.min(a.r2, Math.max(a.r1, b.rows - 1)) : a.r2;
      if ((r2 - a.r1 + 1) * (a.c2 - a.c1 + 1) > 2_000_000) throw new Unsupported('size');
      const out = [];
      for (let y = a.r1; y <= r2; y++) for (let x = a.c1; x <= a.c2; x++) { const v = env.cell(a.sheet, y, x); if (blanks || v !== null) out.push(v); }
      return out;
    },
    resize: (a, like) => ({ ...area(a), r2: a.r1 + area(like).r2 - like.r1, c2: a.c1 + like.c2 - like.c1 }),
    safe(a) { try { return env.val(a); } catch (e) { if (e instanceof Fail) return e.err; throw e; } },
    val(a) {
      if (!a) throw new Unsupported('missing argument');
      if (a.k === 'lit') return a.v;
      if (a.k === 'range') { if (!a.one) throw new Unsupported('array'); return env.cell(a.sheet, a.r1, a.c1); }
      if (a.k === 'neg') return -num(env.val(a.a));
      if (a.k === 'pct') return num(env.val(a.a)) / 100;
      if (a.k === 'unknown') throw new Unsupported(a.name);
      if (a.k === 'fn') {
        if (!Object.hasOwn(FN, a.name)) throw new Unsupported(a.name);
        return FN[a.name](a.args, env);
      }
      const x = env.val(a.a);
      const y = env.val(a.b);
      switch (a.op) {
        case '+': return tidy(num(x) + num(y), num(x), num(y));
        case '-': return tidy(num(x) - num(y), num(x), num(y));
        case '*': return num(x) * num(y);
        case '/': return num(y) === 0 ? fail('#DIV/0!') : num(x) / num(y);
        case '^': { const p = num(x) ** num(y); return Number.isFinite(p) ? p : fail('#NUM!'); }
        case '&': return str(x) + str(y);
        case '=': return compare(x, y) === 0;
        case '<>': return compare(x, y) !== 0;
        case '<': return compare(x, y) < 0;
        case '>': return compare(x, y) > 0;
        case '<=': return compare(x, y) <= 0;
        default: return compare(x, y) >= 0;
      }
    },
  };
  try {
    const v = env.val(ast);
    if (v === null || v === undefined) return 0;
    return typeof v === 'number' && !Number.isFinite(v) ? ERR('#NUM!') : v;
  } catch (e) {
    if (e instanceof Fail) return e.err;
    throw e;
  }
}
