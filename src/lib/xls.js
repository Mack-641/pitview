// Reads Excel 97-2003 workbooks (.xls, the BIFF8 format inside a compound file). It
// returns worksheet objects with the small part of ExcelJS's worksheet API that the grid
// uses, so .xls files get the same view, find, copy and print as .xlsx.
//
// What is read: cell values (numbers, text, booleans, errors and the saved results of
// formulas), number formats, fonts, fills, borders, alignment, merged cells, column widths,
// row heights, hidden rows and columns, frozen panes and the 1904 date system.
// Not read: formula text (only results), charts, pictures, comments and conditional formats.

import { readCfb } from './cfb.js';

export class XlsError extends Error {
  constructor(message, code) {
    super(message);
    this.name = 'XlsError';
    this.code = code;
  }
}

const MAX_ROWS = 1048576;
const MAX_COLS = 16384;
const MAX_CELLS = 5_000_000;
const MAX_MERGES = 10000;

const BUILTIN_FORMATS = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 5: '"$"#,##0_);("$"#,##0)', 6: '"$"#,##0_);[Red]("$"#,##0)',
  7: '"$"#,##0.00_);("$"#,##0.00)', 8: '"$"#,##0.00_);[Red]("$"#,##0.00)', 9: '0%', 10: '0.00%', 11: '0.00E+00',
  12: '# ?/?', 13: '# ??/??', 14: 'm/d/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yyyy h:mm', 37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@',
};

const ERRORS = { 0x00: '#NULL!', 0x07: '#DIV/0!', 0x0f: '#VALUE!', 0x17: '#REF!', 0x1d: '#NAME?', 0x24: '#NUM!', 0x2a: '#N/A' };

// The default colour palette (indexes 8 to 63); PALETTE records replace it.
const DEFAULT_PALETTE = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];
const FIXED_COLORS = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF'];

const BORDER_STYLES = [null, 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'];
const H_ALIGN = [null, 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'];
const V_ALIGN = ['top', 'middle', 'bottom', 'justify', 'distributed'];

function latin1(bytes, start, end) {
  let s = '';
  for (let i = start; i < end; i += 4096) s += String.fromCharCode.apply(null, bytes.subarray(i, Math.min(end, i + 4096)));
  return s;
}
function utf16(bytes, start, end) {
  let s = '';
  for (let i = start; i + 1 < end; i += 2) s += String.fromCharCode(bytes[i] | (bytes[i + 1] << 8));
  return s;
}

// Splits one substream of the Workbook stream into records: { type, data, at }. A sheet
// can hold whole substreams of its own (embedded charts, BOF to EOF); those are skipped.
function records(stream, from, until) {
  const out = [];
  let p = from;
  let depth = 0;
  while (p + 4 <= stream.length && p < until) {
    const type = stream[p] | (stream[p + 1] << 8);
    const len = stream[p + 2] | (stream[p + 3] << 8);
    const data = stream.subarray(p + 4, Math.min(stream.length, p + 4 + len));
    p += 4 + len;
    if (type === 0x0809) depth++;
    if (depth <= 1) out.push({ type, data, at: p - 4 - len });
    if (type === 0x000a) {
      depth--;
      if (depth <= 0) break; // the end of this substream
    }
  }
  return out;
}

// Reads strings that may run on into CONTINUE records, where each record that continues
// the characters starts with a fresh "16-bit or 8-bit" flag byte.
class Segments {
  constructor(parts) {
    this.parts = parts;
    this.i = 0;
    this.p = 0;
  }

  get done() { return this.i >= this.parts.length; }

  ensure() {
    while (this.i < this.parts.length && this.p >= this.parts[this.i].length) { this.i++; this.p = 0; }
    if (this.i >= this.parts.length) throw new XlsError('The workbook is damaged (string past the end).', 'corrupt');
  }

  u8() { this.ensure(); return this.parts[this.i][this.p++]; }
  u16() { return this.u8() | (this.u8() << 8); }
  u32() { return (this.u16() | (this.u16() << 16)) >>> 0; }

  skip(n) {
    while (n > 0) {
      this.ensure();
      const take = Math.min(n, this.parts[this.i].length - this.p);
      this.p += take;
      n -= take;
    }
  }

  chars(count, wide) {
    let s = '';
    let left = count;
    let w = wide;
    let first = true;
    while (left > 0) {
      if (!first) {
        // Moving into a CONTINUE record: its first byte says how the characters go on.
        this.i++;
        this.p = 0;
        if (this.i >= this.parts.length) throw new XlsError('The workbook is damaged (string past the end).', 'corrupt');
        w = (this.parts[this.i][this.p++] & 1) === 1;
      }
      first = false;
      const part = this.parts[this.i];
      const avail = Math.floor((part.length - this.p) / (w ? 2 : 1));
      const take = Math.min(left, avail);
      s += w ? utf16(part, this.p, this.p + take * 2) : latin1(part, this.p, this.p + take);
      this.p += take * (w ? 2 : 1);
      left -= take;
      if (left > 0 && take === 0 && this.p < part.length) throw new XlsError('The workbook is damaged (bad string).', 'corrupt');
    }
    return s;
  }

  // XLUnicodeRichExtendedString (shared strings).
  richString() {
    const cch = this.u16();
    const flags = this.u8();
    const runs = flags & 8 ? this.u16() : 0;
    const ext = flags & 4 ? this.u32() : 0;
    const s = this.chars(cch, (flags & 1) === 1);
    this.skip(runs * 4);
    this.skip(ext);
    return s;
  }
}

// XLUnicodeString inside one record: cch (u16 or u8), flags, characters.
function unicodeString(data, at, shortLen = false) {
  if (at >= data.length) return { text: '', end: at };
  const cch = shortLen ? data[at] : data[at] | (data[at + 1] << 8);
  let p = at + (shortLen ? 1 : 2);
  const flags = data[p++];
  const wide = (flags & 1) === 1;
  let runs = 0;
  let ext = 0;
  if (flags & 8) { runs = data[p] | (data[p + 1] << 8); p += 2; }
  if (flags & 4) { ext = (data[p] | (data[p + 1] << 8) | (data[p + 2] << 16) | (data[p + 3] << 24)) >>> 0; p += 4; }
  const end = Math.min(data.length, p + cch * (wide ? 2 : 1));
  const text = wide ? utf16(data, p, end) : latin1(data, p, end);
  return { text, end: end + runs * 4 + ext };
}

function rk(v) {
  let n;
  if (v & 2) n = v >> 2; // a 30-bit integer
  else {
    const buf = new DataView(new ArrayBuffer(8));
    buf.setUint32(4, v & 0xfffffffc, true);
    n = buf.getFloat64(0, true);
  }
  return v & 1 ? n / 100 : n;
}

const dvOf = (d) => new DataView(d.buffer, d.byteOffset, d.byteLength);

function colName(n) {
  let s = '';
  for (let c = n; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
  return s;
}

// ---------- Workbook ----------
export function readXls(input) {
  const cfb = readCfb(input);
  const name = cfb.has('Workbook') ? 'Workbook' : cfb.has('Book') ? 'Book' : null;
  if (!name) throw new XlsError("This file doesn't contain an Excel workbook.", 'not-xls');
  const stream = cfb.read(name);
  const globals = records(stream, 0, stream.length);
  const bof = globals[0];
  if (!bof || (bof.type !== 0x0809 && bof.type !== 0x0409 && bof.type !== 0x0209)) throw new XlsError('The workbook is damaged (no start record).', 'corrupt');
  const version = bof.data.length >= 2 ? bof.data[0] | (bof.data[1] << 8) : 0;
  if (bof.type !== 0x0809 || version < 0x0600) {
    throw new XlsError('This is an Excel 5.0 or older workbook, which LiteOffice does not open. Open it in Excel and save it as .xlsx.', 'old-biff');
  }

  const wb = {
    sheets: [], sst: [], formats: { ...BUILTIN_FORMATS }, xfs: [], fonts: [], palette: DEFAULT_PALETTE.slice(), date1904: false,
  };

  for (let k = 0; k < globals.length; k++) {
    const { type, data } = globals[k];
    const dv = dvOf(data);
    switch (type) {
      case 0x002f: // FILEPASS
        throw new XlsError('This workbook is password-protected. Open it in Excel, remove the password and save it again.', 'encrypted');
      case 0x0022: // DATEMODE
        wb.date1904 = data.length >= 2 && dv.getUint16(0, true) === 1;
        break;
      case 0x0085: { // BOUNDSHEET8
        if (data.length < 8) break;
        const pos = dv.getUint32(0, true);
        const hidden = data[4] & 3;
        const dt = data[5];
        const { text } = unicodeString(data, 6, true);
        wb.sheets.push({ name: text || `Sheet${wb.sheets.length + 1}`, pos, hidden, kind: dt });
        break;
      }
      case 0x041e: { // FORMAT
        if (data.length < 5) break;
        wb.formats[dv.getUint16(0, true)] = unicodeString(data, 2).text;
        break;
      }
      case 0x0031: { // FONT
        if (data.length < 15) break;
        const grbit = dv.getUint16(2, true);
        wb.fonts.push({
          size: dv.getUint16(0, true) / 20,
          italic: !!(grbit & 2),
          strike: !!(grbit & 8),
          color: dv.getUint16(4, true),
          bold: dv.getUint16(6, true) >= 700,
          underline: data[10] !== 0,
          name: unicodeString(data, 14, true).text,
        });
        break;
      }
      case 0x00e0: { // XF
        if (data.length < 20) break;
        const b10 = dv.getUint32(10, true);
        const b14 = dv.getUint32(14, true);
        const b18 = dv.getUint16(18, true);
        wb.xfs.push({
          font: dv.getUint16(0, true),
          fmt: dv.getUint16(2, true),
          h: data[6] & 7,
          wrap: !!(data[6] & 8),
          v: (data[6] >> 4) & 7,
          indent: data[8] & 15,
          border: {
            left: [b10 & 15, (b10 >> 16) & 0x7f],
            right: [(b10 >> 4) & 15, (b10 >> 23) & 0x7f],
            top: [(b10 >> 8) & 15, b14 & 0x7f],
            bottom: [(b10 >> 12) & 15, (b14 >> 7) & 0x7f],
          },
          pattern: (b14 >>> 26) & 0x3f,
          fore: b18 & 0x7f,
          back: (b18 >> 7) & 0x7f,
        });
        break;
      }
      case 0x0092: { // PALETTE
        const n = Math.min(56, data.length >= 2 ? dv.getUint16(0, true) : 0);
        for (let i = 0; i < n && 2 + i * 4 + 3 <= data.length; i++) {
          const o = 2 + i * 4;
          wb.palette[i] = [data[o], data[o + 1], data[o + 2]].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase();
        }
        break;
      }
      case 0x00fc: { // SST, with its CONTINUE records
        const parts = [data];
        while (globals[k + 1]?.type === 0x003c) parts.push(globals[++k].data);
        const seg = new Segments(parts);
        if (data.length < 8) break;
        const unique = dv.getUint32(4, true);
        seg.skip(8);
        for (let i = 0; i < unique && !seg.done; i++) {
          try { wb.sst.push(seg.richString()); } catch { break; }
        }
        break;
      }
      default:
    }
  }

  const colorOf = (icv) => {
    if (icv < 8) return FIXED_COLORS[icv];
    if (icv < 64) return wb.palette[icv - 8];
    return null; // system colours: leave the default
  };
  wb.colorOf = colorOf;

  const sheets = [];
  for (const sh of wb.sheets) {
    if (sh.kind !== 0) continue; // chart sheets and macro sheets aren't shown
    sheets.push(readSheet(stream, sh, wb));
  }
  if (!sheets.length) throw new XlsError('This workbook has no worksheets that LiteOffice can show.', 'empty');
  return { worksheets: sheets };
}

// Turns an XF index into an ExcelJS-style { font, fill, border, alignment } and number format.
function styleOf(wb, ixfe, cache) {
  if (cache.has(ixfe)) return cache.get(ixfe);
  const xf = wb.xfs[ixfe];
  const argb = (icv) => {
    const hex = wb.colorOf(icv);
    return hex ? { argb: `FF${hex}` } : undefined;
  };
  let out = { style: {}, numFmt: 'General' };
  if (xf) {
    const f = wb.fonts[xf.font >= 4 ? xf.font - 1 : xf.font];
    const style = {};
    if (f) {
      style.font = { bold: f.bold, italic: f.italic, underline: f.underline, strike: f.strike, size: f.size, name: f.name };
      if (f.color !== 0x7fff && f.color !== 8) style.font.color = argb(f.color);
    }
    if (xf.pattern) {
      const c = argb(xf.fore);
      if (c) style.fill = { type: 'pattern', pattern: 'solid', fgColor: c };
    }
    const border = {};
    for (const side of ['left', 'right', 'top', 'bottom']) {
      const [st, icv] = xf.border[side];
      if (st && BORDER_STYLES[st]) border[side] = { style: BORDER_STYLES[st], color: argb(icv) || { argb: 'FF000000' } };
    }
    if (Object.keys(border).length) style.border = border;
    style.alignment = { horizontal: H_ALIGN[xf.h] || undefined, vertical: V_ALIGN[xf.v] || undefined, wrapText: xf.wrap, indent: xf.indent };
    out = { style, numFmt: wb.formats[xf.fmt] || 'General' };
  }
  cache.set(ixfe, out);
  return out;
}

const DATE_FMT = /(^|[^\\"])[dmyhs]/i;
function isDateFormat(fmt) {
  if (!fmt || fmt === 'General') return false;
  const plain = fmt.replace(/"[^"]*"|\[[^\]]*\]|\\./g, '');
  return DATE_FMT.test(plain) && !/^[#0.,%E+-]+$/.test(plain);
}

function readSheet(stream, sh, wb) {
  if (sh.pos >= stream.length) throw new XlsError('The workbook is damaged (sheet past the end).', 'corrupt');
  const recs = records(stream, sh.pos, stream.length);
  const rows = new Map(); // r → Map(c → cell)
  const rowInfo = new Map();
  const cols = new Map(); // c → { width, hidden }
  const merges = [];
  let defColWidth = 8.43;
  let freeze = null;
  let frozenFlag = false;
  let maxRow = 0;
  let maxCol = 0;
  let cells = 0;
  const styles = new Map();
  let pendingString = null;

  const put = (r, c, ixfe, value) => {
    if (r >= MAX_ROWS || c >= MAX_COLS) return;
    if (cells >= MAX_CELLS) return;
    let row = rows.get(r);
    if (!row) { row = new Map(); rows.set(r, row); }
    const { style, numFmt } = styleOf(wb, ixfe, styles);
    let v = value;
    if (typeof v === 'number' && wb.date1904 && isDateFormat(numFmt)) v += 1462;
    if (!row.has(c)) cells++;
    row.set(c, { value: v, style, numFmt });
    if (r + 1 > maxRow) maxRow = r + 1;
    if (c + 1 > maxCol) maxCol = c + 1;
    return row.get(c);
  };

  for (let k = 1; k < recs.length; k++) {
    const { type, data } = recs[k];
    const dv = dvOf(data);
    const head = () => (data.length >= 6 ? [dv.getUint16(0, true), dv.getUint16(2, true), dv.getUint16(4, true)] : null);
    switch (type) {
      case 0x00fd: { // LABELSST
        const h = head();
        if (h && data.length >= 10) put(h[0], h[1], h[2], wb.sst[dv.getUint32(6, true)] ?? '');
        break;
      }
      case 0x0204: { // LABEL
        const h = head();
        if (h) put(h[0], h[1], h[2], unicodeString(data, 6).text);
        break;
      }
      case 0x0203: { // NUMBER
        const h = head();
        if (h && data.length >= 14) put(h[0], h[1], h[2], dv.getFloat64(6, true));
        break;
      }
      case 0x027e: { // RK
        const h = head();
        if (h && data.length >= 10) put(h[0], h[1], h[2], rk(dv.getUint32(6, true)));
        break;
      }
      case 0x00bd: { // MULRK
        if (data.length < 6) break;
        const r = dv.getUint16(0, true);
        const c0 = dv.getUint16(2, true);
        const n = Math.floor((data.length - 6) / 6);
        for (let i = 0; i < n; i++) put(r, c0 + i, dv.getUint16(4 + i * 6, true), rk(dv.getUint32(6 + i * 6, true)));
        break;
      }
      case 0x0201: { // BLANK: style only (fills and borders)
        const h = head();
        if (h) {
          const { style } = styleOf(wb, h[2], styles);
          if (style.fill || style.border) put(h[0], h[1], h[2], null);
        }
        break;
      }
      case 0x00be: { // MULBLANK
        if (data.length < 6) break;
        const r = dv.getUint16(0, true);
        const c0 = dv.getUint16(2, true);
        const n = Math.floor((data.length - 6) / 2);
        for (let i = 0; i < n; i++) {
          const ixfe = dv.getUint16(4 + i * 2, true);
          const { style } = styleOf(wb, ixfe, styles);
          if (style.fill || style.border) put(r, c0 + i, ixfe, null);
        }
        break;
      }
      case 0x0205: { // BOOLERR
        const h = head();
        if (h && data.length >= 8) put(h[0], h[1], h[2], data[7] ? { error: ERRORS[data[6]] || '#ERR' } : !!data[6]);
        break;
      }
      case 0x0006: { // FORMULA: the result saved with it
        const h = head();
        if (!h || data.length < 14) break;
        if (data[12] === 0xff && data[13] === 0xff) {
          const kind = data[6];
          if (kind === 0) pendingString = put(h[0], h[1], h[2], ''); // text follows in a STRING record
          else if (kind === 1) put(h[0], h[1], h[2], !!data[8]);
          else if (kind === 2) put(h[0], h[1], h[2], { error: ERRORS[data[8]] || '#ERR' });
          else put(h[0], h[1], h[2], '');
        } else {
          put(h[0], h[1], h[2], dv.getFloat64(6, true));
        }
        break;
      }
      case 0x0207: { // STRING (result of the formula before it)
        if (pendingString) {
          const parts = [data];
          while (recs[k + 1]?.type === 0x003c) parts.push(recs[++k].data);
          try {
            const seg = new Segments(parts);
            const cch = seg.u16();
            const flags = seg.u8();
            pendingString.value = seg.chars(cch, (flags & 1) === 1);
          } catch { /* keep it empty */ }
          pendingString = null;
        }
        break;
      }
      case 0x00e5: { // MERGECELLS
        if (data.length < 2) break;
        const n = dv.getUint16(0, true);
        for (let i = 0; i < n && 2 + i * 8 + 8 <= data.length && merges.length < MAX_MERGES; i++) {
          const o = 2 + i * 8;
          const r1 = dv.getUint16(o, true);
          const r2 = dv.getUint16(o + 2, true);
          const c1 = dv.getUint16(o + 4, true);
          const c2 = dv.getUint16(o + 6, true);
          if (r2 >= r1 && c2 >= c1 && (r2 > r1 || c2 > c1)) merges.push({ r1, r2, c1, c2 });
        }
        break;
      }
      case 0x007d: { // COLINFO
        if (data.length < 10) break;
        const first = dv.getUint16(0, true);
        const last = Math.min(dv.getUint16(2, true), first + 1000, MAX_COLS - 1);
        const width = dv.getUint16(4, true) / 256;
        const hidden = !!(dv.getUint16(8, true) & 1);
        for (let c = first; c <= last; c++) cols.set(c, { width, hidden });
        break;
      }
      case 0x0055: // DEFCOLWIDTH
        if (data.length >= 2) defColWidth = dv.getUint16(0, true) + 0.71;
        break;
      case 0x0208: { // ROW
        if (data.length < 16) break;
        const r = dv.getUint16(0, true);
        const miy = dv.getUint16(6, true);
        const flags = dv.getUint16(12, true);
        rowInfo.set(r, { height: miy & 0x8000 ? null : (miy & 0x7fff) / 20, hidden: !!(flags & 0x20) });
        break;
      }
      case 0x023e: // WINDOW2
        if (data.length >= 2) frozenFlag = !!(dv.getUint16(0, true) & 8);
        break;
      case 0x0041: // PANE
        if (data.length >= 4) freeze = { xSplit: dv.getUint16(0, true), ySplit: dv.getUint16(2, true) };
        break;
      default:
    }
  }

  // Merged ranges are clamped to the used area, as for .xlsx.
  const usedRows = Math.max(maxRow, 1);
  const usedCols = Math.max(maxCol, 1);
  const mergeRefs = [];
  let area = 0;
  for (const g of merges) {
    const r2 = Math.min(g.r2, usedRows - 1 + 1000);
    const c2 = Math.min(g.c2, usedCols - 1 + 50, 701);
    if (g.r1 > r2 || g.c1 > c2) continue;
    const a = (r2 - g.r1 + 1) * (c2 - g.c1 + 1);
    if (a > 100000 || area + a > 1000000) continue;
    area += a;
    mergeRefs.push(`${colName(g.c1 + 1)}${g.r1 + 1}:${colName(c2 + 1)}${r2 + 1}`);
  }

  return makeWorksheet({
    name: sh.name, state: sh.hidden === 1 ? 'hidden' : sh.hidden === 2 ? 'veryHidden' : 'visible',
    rows, rowInfo, cols, defColWidth, maxRow, maxCol, mergeRefs,
    freeze: frozenFlag && freeze ? freeze : null,
  });
}

// The parts of ExcelJS's Worksheet that the grid uses.
function makeWorksheet(s) {
  const rowObj = (r) => {
    const cells = s.rows.get(r - 1);
    const info = s.rowInfo.get(r - 1);
    return {
      hidden: !!info?.hidden,
      height: info?.height || undefined,
      eachCell(_opts, fn) {
        if (!cells) return;
        for (const c of [...cells.keys()].sort((a, b) => a - b)) {
          const cell = cells.get(c);
          fn({ value: cell.value, style: cell.style, numFmt: cell.numFmt, formula: null }, c + 1);
        }
      },
    };
  };
  return {
    name: s.name,
    state: s.state,
    rowCount: s.maxRow,
    columnCount: s.maxCol,
    properties: { defaultColWidth: s.defColWidth },
    views: s.freeze ? [{ state: 'frozen', xSplit: s.freeze.xSplit, ySplit: s.freeze.ySplit }] : [],
    model: { merges: s.mergeRefs },
    eachRow(_opts, fn) {
      for (const r of [...s.rows.keys()].sort((a, b) => a - b)) fn(rowObj(r + 1), r + 1);
    },
    findRow(r) {
      return s.rows.has(r - 1) || s.rowInfo.has(r - 1) ? rowObj(r) : undefined;
    },
    getColumn(c) {
      const info = s.cols.get(c - 1);
      return { width: info?.width || undefined, hidden: !!info?.hidden };
    },
  };
}
