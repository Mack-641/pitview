// A small Excel number-format engine covering the formats people actually use:
// General, fixed decimals, thousands separators, percentages, currency, scientific, fractions,
// dates, and elapsed times ([h]:mm, [m]:ss, [s]).

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

export function formatGeneral(v) {
  if (typeof v !== 'number') return String(v);
  if (!Number.isFinite(v)) return String(v);
  if (Number.isInteger(v) && Math.abs(v) < 1e11) return String(v);
  const abs = Math.abs(v);
  if (abs !== 0 && (abs >= 1e11 || abs < 1e-9)) return v.toExponential(5).replace(/\.?0+e/, 'E').replace('E+', 'E+').toUpperCase();
  return String(Number(v.toPrecision(11)));
}

// Splits a format into its sections, respecting quoted text.
function sections(fmt) {
  const out = [];
  let cur = '';
  let quoted = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '"') quoted = !quoted;
    if (ch === '\\' && i + 1 < fmt.length) { cur += ch + fmt[++i]; continue; }
    if (ch === ';' && !quoted) { out.push(cur); cur = ''; continue; }
    cur += ch;
  }
  out.push(cur);
  return out;
}

// Removes colours, conditions and locale tags; turns [$€-409] into €.
function clean(sec) {
  return sec
    .replace(/\[\$([^\]-]*)(-[^\]]*)?\]/g, (_, sym) => (sym ? `"${sym}"` : ''))
    .replace(/\[(?:Red|Black|Blue|Green|White|Yellow|Cyan|Magenta|Color\s*\d+|[<>=][^\]]*)\]/gi, '');
}

function isDateFormat(sec) {
  const stripped = sec.replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/\[[^\]]*\]/g, '');
  if (/\[(h+|m+|s+)\]/i.test(sec.replace(/"[^"]*"/g, ''))) return true;
  return /[ymdhs]/i.test(stripped) && !/[0#?]/.test(stripped.replace(/s\.0+/i, ''));
}

function pad(n, w) { return String(n).padStart(w, '0'); }

function formatDate(d, fmt) {
  // Serial day number (days since 1899-12-30), used for elapsed [h], [m] and [s].
  const serial = d.getTime() / 86400000 + 25569;
  const tokens = fmt.match(/"[^"]*"|\\.|AM\/PM|A\/P|\[h+\]|\[m+\]|\[s+\]|y+|m+|d+|h+|s+(\.0+)?|./gi) || [];
  const ampm = tokens.some((t) => /^(AM\/PM|A\/P)$/i.test(t));
  const parts = [];
  tokens.forEach((t, i) => {
    const lower = t.toLowerCase();
    if (t.startsWith('"')) parts.push(t.slice(1, -1));
    else if (t.startsWith('\\')) parts.push(t.slice(1));
    else if (/^y+$/i.test(t)) parts.push(lower.length <= 2 ? pad(d.getUTCFullYear() % 100, 2) : String(d.getUTCFullYear()));
    else if (/^m+$/i.test(t)) {
      // "m" means minutes right after an hour or right before seconds.
      const prev = tokens.slice(0, i).reverse().find((x) => /^[a-z\[]/i.test(x));
      const next = tokens.slice(i + 1).find((x) => /^[a-z\[]/i.test(x));
      const minutes = (prev && /^\[?h/i.test(prev)) || (next && /^\[?s/i.test(next));
      if (minutes) parts.push(lower.length >= 2 ? pad(d.getUTCMinutes(), 2) : String(d.getUTCMinutes()));
      else if (lower.length === 1) parts.push(String(d.getUTCMonth() + 1));
      else if (lower.length === 2) parts.push(pad(d.getUTCMonth() + 1, 2));
      else if (lower.length === 3) parts.push(MONTHS[d.getUTCMonth()].slice(0, 3));
      else if (lower.length === 5) parts.push(MONTHS[d.getUTCMonth()][0]);
      else parts.push(MONTHS[d.getUTCMonth()]);
    } else if (/^d+$/i.test(t)) {
      if (lower.length === 1) parts.push(String(d.getUTCDate()));
      else if (lower.length === 2) parts.push(pad(d.getUTCDate(), 2));
      else if (lower.length === 3) parts.push(DAYS[d.getUTCDay()].slice(0, 3));
      else parts.push(DAYS[d.getUTCDay()]);
    } else if (/^h+$/i.test(t)) {
      let h = d.getUTCHours();
      if (ampm) h = h % 12 || 12;
      parts.push(lower.length >= 2 ? pad(h, 2) : String(h));
    } else if (/^s+/i.test(t)) {
      const frac = /\.(0+)$/.exec(t);
      let txt = pad(d.getUTCSeconds(), 2);
      if (frac) txt += `.${pad(d.getUTCMilliseconds(), 3).slice(0, frac[1].length).padEnd(frac[1].length, '0')}`;
      parts.push(txt);
    } else if (/^\[h+\]$/i.test(t)) {
      parts.push(pad(Math.floor(serial * 24 + 1e-9), t.length - 2));
    } else if (/^\[m+\]$/i.test(t)) {
      parts.push(pad(Math.floor(serial * 1440 + 1e-9), t.length - 2));
    } else if (/^\[s+\]$/i.test(t)) {
      parts.push(pad(Math.floor(serial * 86400 + 0.5), t.length - 2));
    } else if (/^AM\/PM$/i.test(t)) parts.push(d.getUTCHours() < 12 ? 'AM' : 'PM');
    else if (/^A\/P$/i.test(t)) parts.push(d.getUTCHours() < 12 ? 'A' : 'P');
    else parts.push(t);
  });
  return parts.join('');
}

function formatNumber(v, sec) {
  // Literal text and placeholders are handled separately; the numeric part is one run of 0#?,.
  let s = sec;
  let percent = 0;
  const literal = [];
  s = s.replace(/"([^"]*)"|\\(.)|_(.)|\*(.)/g, (m, q, esc, under) => {
    literal.push(q ?? esc ?? (under ? ' ' : ''));
    return `\u0001${String.fromCharCode(0xe000 + literal.length - 1)}\u0001`;
  });
  percent = (s.match(/%/g) || []).length;
  let n = v * 100 ** percent;

  const sci = /[0#?.]+E[+-][0#]+/i.exec(s);
  if (sci) {
    const decimals = (sci[0].split(/E/i)[0].split('.')[1] || '').length;
    const out = n.toExponential(decimals).toUpperCase().replace(/E([+-])(\d)$/, 'E$10$2');
    return restore(s.replace(sci[0], out), literal);
  }

  const frac = /(?:([0#?,]+)\s+)?([0#?]+)\/([0#?]+|[1-9]\d*)/.exec(s);
  if (frac) return restore(s.replace(frac[0], fraction(n, frac)), literal);

  const numRe = /[0#?][0#?,]*(?:\.[0#?]*)?|\.[0#?]+/;
  const found = numRe.exec(s);
  if (!found) return restore(s, literal);
  let pattern = found[0];
  // Trailing commas scale by thousands.
  let scale = 0;
  while (pattern.endsWith(',')) { scale++; pattern = pattern.slice(0, -1); }
  n /= 1000 ** scale;
  const [intPat, decPat = ''] = pattern.split('.');
  const minInt = (intPat.replace(/,/g, '').match(/0/g) || []).length;
  const decimals = decPat.length;
  const minDec = (decPat.match(/0/g) || []).length;
  const grouping = intPat.includes(',');

  let fixed = Math.abs(n).toFixed(decimals);
  let [ip, dp = ''] = fixed.split('.');
  if (ip === '0' && minInt === 0) ip = '';
  ip = ip.padStart(minInt, '0');
  if (grouping) ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  while (dp.length > minDec && dp.endsWith('0')) dp = dp.slice(0, -1);
  const num = dp ? `${ip}.${dp}` : decPat.length && minDec === 0 && dp === '' ? ip : ip + (decimals ? `.${dp}` : '');
  return restore(s.replace(found[0], num.replace(/\.$/, '')), literal);
}

// "# ?/?" style fractions. A fixed denominator ("?/8") rounds to eighths; otherwise the
// closest fraction with that many denominator digits is used.
function fraction(n, m) {
  const [, wholePat, , denPat] = m;
  const abs = Math.abs(n);
  let whole = wholePat ? Math.floor(abs) : 0;
  const rest = abs - whole;
  let num;
  let den;
  if (/^\d+$/.test(denPat)) {
    den = +denPat;
    num = Math.round(rest * den);
  } else {
    const maxDen = 10 ** denPat.length - 1;
    let best = { num: 0, den: 1, err: rest };
    for (let d = 1; d <= maxDen; d++) {
      const k = Math.round(rest * d);
      const err = Math.abs(rest - k / d);
      if (err < best.err - 1e-12) best = { num: k, den: d, err };
    }
    ({ num, den } = best);
  }
  if (wholePat && num === den) { whole += 1; num = 0; }
  if (num === 0) return wholePat ? String(whole) : '0';
  const f = `${num}/${den}`;
  return wholePat && whole ? `${whole} ${f}` : f;
}

function restore(s, literal) {
  return s.replace(/\u0001([\ue000-\uf8ff])\u0001/g, (_, c) => literal[c.charCodeAt(0) - 0xe000] ?? '');
}

export function formatValue(v, fmt) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'string') {
    const secs = fmt ? sections(fmt) : [];
    if (secs.length >= 4 && secs[3].includes('@')) return restore(clean(secs[3]).replace(/"([^"]*)"/g, '$1').replace('@', v), []);
    return v;
  }
  if (v instanceof Date) {
    if (Number.isNaN(v.getTime())) return '';
    const sec = fmt ? clean(sections(fmt)[0]) : '';
    if (sec && isDateFormat(sec)) return formatDate(v, sec);
    const iso = v.toISOString();
    return iso.endsWith('T00:00:00.000Z') ? iso.slice(0, 10) : iso.slice(0, 19).replace('T', ' ');
  }
  if (typeof v !== 'number') return String(v);
  if (!fmt || /^general$/i.test(fmt.trim())) return formatGeneral(v);
  try {
    const secs = sections(fmt).map(clean);
    let sec = secs[0];
    let value = v;
    if (v < 0 && secs.length >= 2 && secs[1].trim()) { sec = secs[1]; value = -v; } else if (v === 0 && secs.length >= 3 && secs[2].trim()) sec = secs[2];
    if (/^general$/i.test(sec.trim())) return formatGeneral(v);
    if (isDateFormat(sec)) return formatDate(excelSerialToDate(v), sec);
    if (!/[0#?]/.test(sec)) return restore(sec.replace(/"([^"]*)"/g, '$1'), []);
    const out = formatNumber(value, sec);
    return v < 0 && sec === secs[0] ? `-${out}` : out;
  } catch {
    return formatGeneral(v);
  }
}

export function excelSerialToDate(serial) {
  return new Date(Math.round((serial - 25569) * 86400000));
}

// True for a number format that shows a date or a time.
export function isDateFmt(fmt) {
  const f = String(fmt || '').replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '');
  return /[ymdhs]/i.test(f) && !/[0#?]/.test(f.replace(/s\.0+/i, '')) && !/general/i.test(f);
}
