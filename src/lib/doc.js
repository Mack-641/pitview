// Reads Word 97-2003 documents (.doc). It returns the main text as paragraphs and tables,
// with bold, italic, underline, strike, font size and colour, paragraph alignment,
// indents and heading styles. Field codes are dropped and their results kept.
// Not read: pictures (shown as a placeholder), headers, footers, footnotes, comments,
// list numbers (list items are indented without their number) and page layout.

import { readCfb } from './cfb.js';

export class DocError extends Error {
  constructor(message, code) {
    super(message);
    this.name = 'DocError';
    this.code = code;
  }
}

const MAX_CHARS = 20_000_000;
const MAX_PIECES = 100000;
const CP1252 = { 0x80: 0x20ac, 0x82: 0x201a, 0x83: 0x0192, 0x84: 0x201e, 0x85: 0x2026, 0x86: 0x2020, 0x87: 0x2021, 0x88: 0x02c6, 0x89: 0x2030, 0x8a: 0x0160, 0x8b: 0x2039, 0x8c: 0x0152, 0x8e: 0x017d, 0x91: 0x2018, 0x92: 0x2019, 0x93: 0x201c, 0x94: 0x201d, 0x95: 0x2022, 0x96: 0x2013, 0x97: 0x2014, 0x98: 0x02dc, 0x99: 0x2122, 0x9a: 0x0161, 0x9b: 0x203a, 0x9c: 0x0153, 0x9e: 0x017e, 0x9f: 0x0178 };
// Word's 16 basic colours (sprmCIco).
const ICO = [null, '000000', '0000FF', '00FFFF', '00FF00', 'FF00FF', 'FF0000', 'FFFF00', 'FFFFFF', '000080', '008080', '008000', '800080', '800000', '808000', '808080', 'C0C0C0'];

const dvOf = (d) => new DataView(d.buffer, d.byteOffset, d.byteLength);

// Size of a sprm's operand from its spra bits; 0 means "variable, read the length".
const OPERAND = [1, 1, 2, 4, 2, 2, 0, 3];

// Walks a grpprl and calls fn(sprm, operandOffset, operandLength) for each property.
function eachSprm(bytes, start, end, fn) {
  let p = start;
  while (p + 2 <= end) {
    const sprm = bytes[p] | (bytes[p + 1] << 8);
    p += 2;
    let len = OPERAND[sprm >> 13];
    if (len === 0) {
      if (sprm === 0xd608 || sprm === 0xd606) { // table definitions use a 2-byte length
        if (p + 2 > end) break;
        len = (bytes[p] | (bytes[p + 1] << 8)) - 1;
        p += 2;
      } else {
        if (p + 1 > end) break;
        len = bytes[p];
        p += 1;
      }
    }
    if (p + len > end) break;
    fn(sprm, p, len);
    p += len;
  }
}

function toggle(v, base) {
  if (v === 0x80) return base;
  if (v === 0x81) return !base;
  return v === 1;
}

// Reads one kind of formatting page table (PlcBteChpx or PlcBtePapx) into sorted runs
// { fc1, fc2, props }.
function readFkps(stream, table, fc, lcb, isPara, styles) {
  const runs = [];
  if (!lcb || fc + lcb > table.length) return runs;
  const n = Math.floor((lcb - 4) / 8);
  const dv = dvOf(table);
  const seenPages = new Set();
  for (let i = 0; i < n; i++) {
    const pn = dv.getUint32(fc + (n + 1) * 4 + i * 4, true) & 0x3fffff;
    if (seenPages.has(pn)) continue;
    seenPages.add(pn);
    const base = pn * 512;
    if (base + 512 > stream.length) continue;
    const page = stream.subarray(base, base + 512);
    const pdv = dvOf(page);
    const crun = page[511];
    if (!crun || (crun + 1) * 4 > 511) continue;
    for (let k = 0; k < crun; k++) {
      const fc1 = pdv.getUint32(k * 4, true);
      const fc2 = pdv.getUint32((k + 1) * 4, true);
      const props = {};
      if (isPara) {
        const bOff = page[(crun + 1) * 4 + k * 13] * 2;
        if (bOff && bOff < 511) {
          let cb = page[bOff];
          let q = bOff + 1;
          let len;
          if (cb === 0) { cb = page[q++]; len = cb * 2; } else len = cb * 2 - 1;
          const end = Math.min(511, q + len);
          if (q + 2 <= end) {
            props.istd = page[q] | (page[q + 1] << 8);
            parseParaSprms(page, q + 2, end, props);
          }
        }
      } else {
        const bOff = page[(crun + 1) * 4 + k] * 2;
        if (bOff && bOff < 511) {
          const cb = page[bOff];
          parseCharSprms(page, bOff + 1, Math.min(511, bOff + 1 + cb), props, styles);
        }
      }
      if (fc2 > fc1) runs.push({ fc1, fc2, props });
    }
  }
  runs.sort((a, b) => a.fc1 - b.fc1);
  return runs;
}

function parseCharSprms(bytes, start, end, out) {
  const dv = dvOf(bytes);
  eachSprm(bytes, start, end, (sprm, p, len) => {
    switch (sprm) {
      case 0x0835: out.bold = bytes[p]; break;
      case 0x0836: out.italic = bytes[p]; break;
      case 0x0837: out.strike = bytes[p]; break;
      case 0x083c: out.hidden = bytes[p]; break;
      case 0x2a3e: out.underline = bytes[p] !== 0; break;
      case 0x4a43: out.size = dv.getUint16(p, true) / 2; break;
      case 0x2a42: if (ICO[bytes[p]]) out.color = ICO[bytes[p]]; break;
      case 0x6870: if (len >= 4 && bytes[p + 3] === 0) out.color = [bytes[p], bytes[p + 1], bytes[p + 2]].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase(); break;
      case 0x0868: out.vanishMeta = bytes[p]; break;
      case 0x6a03: out.picLocation = dv.getUint32(p, true); break;
      default:
    }
  });
}

function parseParaSprms(bytes, start, end, out) {
  const dv = dvOf(bytes);
  eachSprm(bytes, start, end, (sprm, p) => {
    switch (sprm) {
      case 0x2403: case 0x2461: out.jc = bytes[p]; break;
      case 0x2416: out.inTable = bytes[p] === 1; break;
      case 0x2417: out.rowEnd = bytes[p] === 1; break;
      case 0x6649: out.itap = dv.getUint32(p, true); break;
      case 0x664a: out.itap = (out.itap || 0) + dv.getInt32(p, true); break;
      case 0x2419: out.innerCell = bytes[p] === 1; break;
      case 0x244b: out.innerRowEnd = bytes[p] === 1; break;
      case 0x260a: out.ilvl = bytes[p]; break;
      case 0x460b: out.ilfo = dv.getUint16(p, true); break;
      case 0x840f: case 0x845e: out.left = dv.getInt16(p, true); break;
      case 0x8411: case 0x8460: out.firstLine = dv.getInt16(p, true); break;
      case 0x2640: out.outline = bytes[p]; break;
      case 0xa413: out.before = dv.getUint16(p, true); break;
      case 0xa414: out.after = dv.getUint16(p, true); break;
      case 0x2407: out.pageBreakBefore = bytes[p] === 1; break;
      default:
    }
  });
}

// Style names, and the character formatting each paragraph style carries.
function readStyles(table, fc, lcb) {
  const styles = [];
  if (!lcb || fc + lcb > table.length || lcb < 4) return styles;
  const dv = dvOf(table);
  const cbStshi = dv.getUint16(fc, true);
  const stshi = fc + 2;
  const cstd = dv.getUint16(stshi, true);
  const cbBase = dv.getUint16(stshi + 2, true);
  let p = stshi + cbStshi;
  const end = fc + lcb;
  for (let i = 0; i < Math.min(cstd, 4000) && p + 2 <= end; i++) {
    const cb = dv.getUint16(p, true);
    const s = p + 2;
    p = s + cb;
    if (!cb || p > end) { styles.push(null); continue; }
    const sti = dv.getUint16(s, true) & 0x0fff;
    const sgc = dv.getUint16(s + 2, true) & 0x000f;
    const istdBase = dv.getUint16(s + 2, true) >> 4;
    const cupx = dv.getUint16(s + 4, true) & 0x000f;
    let q = s + cbBase;
    if (q + 2 > p) { styles.push({ sti, sgc, name: '' }); continue; }
    const cch = dv.getUint16(q, true);
    let name = '';
    for (let k = 0; k < Math.min(cch, 255) && q + 2 + k * 2 + 1 < p; k++) name += String.fromCharCode(dv.getUint16(q + 2 + k * 2, true));
    q += 2 + (cch + 1) * 2;
    const style = { sti, sgc, name, base: istdBase === 0x0fff ? null : istdBase, chp: {} };
    // UPX list: paragraph styles have a PAPX then a CHPX; character styles a CHPX.
    for (let u = 0; u < cupx && q + 2 <= p; u++) {
      if (q % 2) q++;
      const cbUpx = dv.getUint16(q, true);
      const us = q + 2;
      q = us + cbUpx;
      if (q > p) break;
      const isChp = (sgc === 1 && u === 1) || (sgc === 2 && u === 0);
      if (isChp) parseCharSprms(table, us, us + cbUpx, style.chp);
      else if (sgc === 1 && u === 0 && cbUpx >= 2) {
        style.pap = {};
        parseParaSprms(table, us + 2, us + cbUpx, style.pap);
      }
    }
    styles.push(style);
  }
  return styles;
}

// List formats: for each list (by its 1-based ilfo) and level, the number format and text.
function readLists(table, lst, lfo) {
  const [fcLst, lcbLst] = lst;
  const [fcLfo, lcbLfo] = lfo;
  const out = new Map();
  if (!lcbLst || !lcbLfo || fcLst + lcbLst > table.length || fcLfo + lcbLfo > table.length) return out;
  const dv = dvOf(table);
  const lists = new Map(); // lsid → [{ nfc, text, start }]
  const cLst = dv.getUint16(fcLst, true);
  let p = fcLst + 2 + cLst * 28; // the LVLs follow all the LSTFs
  for (let i = 0; i < Math.min(cLst, 1000); i++) {
    const f = fcLst + 2 + i * 28;
    if (f + 28 > table.length) break;
    const lsid = dv.getInt32(f, true);
    const simple = (table[f + 26] & 1) === 1;
    const levels = [];
    for (let l = 0; l < (simple ? 1 : 9); l++) {
      if (p + 28 > table.length) break; // the LVLs follow the PlfLst, outside its own length
      const start = dv.getInt32(p, true);
      const nfc = table[p + 4];
      const cbChpx = table[p + 24];
      const cbPapx = table[p + 25];
      p += 28 + cbPapx + cbChpx;
      if (p + 2 > table.length) break;
      const cch = dv.getUint16(p, true);
      let text = '';
      for (let k = 0; k < Math.min(cch, 64); k++) text += String.fromCharCode(dv.getUint16(p + 2 + k * 2, true));
      p += 2 + cch * 2;
      levels.push({ start, nfc, text });
    }
    lists.set(lsid, levels);
  }
  const nLfo = dv.getUint32(fcLfo, true);
  for (let i = 0; i < Math.min(nLfo, 10000); i++) {
    const o = fcLfo + 4 + i * 16;
    if (o + 4 > table.length) break;
    const levels = lists.get(dv.getInt32(o, true));
    if (levels) out.set(i + 1, levels);
  }
  return out;
}

function roman(n) {
  const map = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  let s = '';
  for (const [v, r] of map) while (n >= v) { s += r; n -= v; }
  return s;
}
function letters(n) {
  let s = '';
  for (let c = n; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(97 + ((c - 1) % 26)) + s;
  return s;
}
function formatNumber(n, nfc) {
  switch (nfc) {
    case 1: return roman(n).toUpperCase();
    case 2: return roman(n);
    case 3: return letters(n).toUpperCase();
    case 4: return letters(n);
    default: return String(n);
  }
}
const BULLET_MAP = { '\uF0B7': '\u2022', '\uF0A7': '\u25AA', '\uF0D8': '\u27A2', '\uF0FC': '\u2713', '\uF076': '\u2756', '\uF06E': '\u25A0', '\uF0A8': '\u25A1', '\uF0D2': '\u2022' };

function findRun(runs, fc) {
  let lo = 0;
  let hi = runs.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const r = runs[mid];
    if (fc < r.fc1) hi = mid - 1;
    else if (fc >= r.fc2) lo = mid + 1;
    else return r;
  }
  return null;
}

// Character formatting a style gives, following its base styles.
function styleChp(styles, istd, depth = 0) {
  const s = styles[istd];
  if (!s || depth > 10) return {};
  const base = s.base !== null && s.base !== undefined ? styleChp(styles, s.base, depth + 1) : {};
  const out = { ...base };
  for (const [k, v] of Object.entries(s.chp || {})) {
    out[k] = (k === 'bold' || k === 'italic' || k === 'strike' || k === 'hidden') ? (toggle(v, !!base[k]) ? 1 : 0) : v;
  }
  return out;
}
function stylePap(styles, istd, depth = 0) {
  const s = styles[istd];
  if (!s || depth > 10) return {};
  const base = s.base !== null && s.base !== undefined ? stylePap(styles, s.base, depth + 1) : {};
  return { ...base, ...(s.pap || {}) };
}

export function readDoc(input) {
  const cfb = readCfb(input);
  const main = cfb.read('WordDocument');
  if (!main || main.length < 0x200) throw new DocError("This file doesn't contain a Word document.", 'not-doc');
  const dv = dvOf(main);
  if (dv.getUint16(0, true) !== 0xa5ec) throw new DocError("This file doesn't contain a Word document.", 'not-doc');
  const nFib = dv.getUint16(2, true);
  if (nFib < 0xc0) throw new DocError('This is a Word 95 or older document, which LiteOffice does not open. Open it in Word and save it as .docx.', 'old-word');
  const flags = dv.getUint16(0x0a, true);
  if (flags & 0x0100) throw new DocError('This document is password-protected. Open it in Word, remove the password and save it again.', 'encrypted');
  const table = cfb.read(flags & 0x0200 ? '1Table' : '0Table');
  if (!table) throw new DocError('The document is damaged (no table stream).', 'corrupt');

  const csw = dv.getUint16(32, true);
  const lwAt = 34 + csw * 2;
  const cslw = dv.getUint16(lwAt, true);
  const ccpText = dv.getInt32(lwAt + 2 + 3 * 4, true);
  const fcAt = lwAt + 2 + cslw * 4 + 2;
  const pair = (k) => (fcAt + k * 8 + 8 <= main.length ? [dv.getUint32(fcAt + k * 8, true), dv.getUint32(fcAt + k * 8 + 4, true)] : [0, 0]);
  const [fcStshf, lcbStshf] = pair(1);
  const [fcChpx, lcbChpx] = pair(12);
  const [fcPapx, lcbPapx] = pair(13);
  const [fcClx, lcbClx] = pair(33);
  const lists = readLists(table, pair(73), pair(74));
  const counters = new Map(); // ilfo → numbers per level
  if (!lcbClx || fcClx + lcbClx > table.length) throw new DocError('The document is damaged (no text table).', 'corrupt');

  // Piece table: where each stretch of text lives and how it's stored.
  const tdv = dvOf(table);
  let p = fcClx;
  const end = fcClx + lcbClx;
  while (p < end && table[p] === 0x01) p += 3 + tdv.getUint16(p + 1, true); // skip Prc
  if (table[p] !== 0x02) throw new DocError('The document is damaged (bad text table).', 'corrupt');
  const lcb = tdv.getUint32(p + 1, true);
  const plc = p + 5;
  if (plc + lcb > table.length) throw new DocError('The document is damaged (bad text table).', 'corrupt');
  const nPieces = Math.min(MAX_PIECES, Math.floor((lcb - 4) / 12));
  const pieces = [];
  for (let i = 0; i < nPieces; i++) {
    const cp1 = tdv.getUint32(plc + i * 4, true);
    const cp2 = tdv.getUint32(plc + (i + 1) * 4, true);
    const raw = tdv.getUint32(plc + (nPieces + 1) * 4 + i * 8 + 2, true);
    const compressed = (raw & 0x40000000) !== 0;
    const fc = compressed ? (raw & 0x3fffffff) / 2 : raw;
    if (cp2 > cp1) pieces.push({ cp1, cp2, fc, compressed });
  }

  const styles = readStyles(table, fcStshf, lcbStshf);
  const chpRuns = readFkps(main, table, fcChpx, lcbChpx, false, styles);
  const papRuns = readFkps(main, table, fcPapx, lcbPapx, true, styles);

  // Walk the main text character by character, building paragraphs of runs.
  const limit = Math.min(Math.max(0, ccpText), MAX_CHARS);
  const blocks = [];
  let para = { runs: [] };
  let run = null;
  let runKey = '';
  const fieldStack = []; // 'code' or 'result' for each open field
  const truncated = ccpText > MAX_CHARS;

  const finishPara = (endFc, mark) => {
    const pr = findRun(papRuns, endFc);
    const pp = pr ? pr.props : {};
    const istd = pp.istd ?? 0;
    const pap = { ...stylePap(styles, istd), ...pp };
    para.style = styles[istd]?.name || '';
    para.sti = styles[istd]?.sti ?? 0;
    para.jc = pap.jc;
    para.left = pap.left;
    para.firstLine = pap.firstLine;
    para.list = !!pap.ilfo;
    para.ilvl = Math.min(8, pap.ilvl || 0);
    para.pageBreakBefore = !!pap.pageBreakBefore;
    if (pap.ilfo && mark === 'para') {
      const lvl = lists.get(pap.ilfo)?.[para.ilvl];
      if (lvl && lvl.nfc === 23) para.marker = BULLET_MAP[lvl.text] || (/^[\uF000-\uF0FF]$/.test(lvl.text) ? '\u2022' : lvl.text || '\u2022');
      else if (lvl && lvl.nfc !== 255) {
        const nums = counters.get(pap.ilfo) || [];
        counters.set(pap.ilfo, nums);
        nums[para.ilvl] = (nums[para.ilvl] ?? ((lists.get(pap.ilfo)[para.ilvl].start || 1) - 1)) + 1;
        nums.length = para.ilvl + 1; // deeper levels start again
        para.marker = lvl.text.replace(/[\x00-\x08]/g, (ch) => {
          const k = ch.charCodeAt(0);
          const lv = lists.get(pap.ilfo)[k];
          return formatNumber(nums[k] ?? lv?.start ?? 1, lv?.nfc ?? 0);
        });
      } else if (!lvl) para.marker = '\u2022';
    }
    para.inTable = !!pap.inTable || (pap.itap || 0) > 0;
    para.rowEnd = !!pap.rowEnd || !!pap.innerRowEnd;
    para.mark = mark;
    if (para.pageBreakBefore && blocks.length) blocks.push({ pageBreak: true });
    blocks.push(para);
    para = { runs: [] };
    run = null;
    runKey = '';
  };

  const pushText = (text, fc) => {
    const cr = findRun(chpRuns, fc);
    const pr = findRun(papRuns, fc);
    const istd = pr?.props?.istd ?? 0;
    const base = styleChp(styles, istd);
    const cp = cr ? cr.props : {};
    const props = {
      bold: cp.bold !== undefined ? toggle(cp.bold, !!base.bold) : !!base.bold,
      italic: cp.italic !== undefined ? toggle(cp.italic, !!base.italic) : !!base.italic,
      strike: cp.strike !== undefined ? toggle(cp.strike, !!base.strike) : !!base.strike,
      hidden: cp.hidden !== undefined ? toggle(cp.hidden, !!base.hidden) : !!base.hidden,
      underline: cp.underline ?? base.underline ?? false,
      size: cp.size ?? base.size ?? null,
      color: cp.color ?? base.color ?? null,
    };
    if (props.hidden) return;
    const key = `${+props.bold}${+props.italic}${+props.strike}${+props.underline}|${props.size}|${props.color}`;
    if (run && key === runKey) run.text += text;
    else {
      run = { text, ...props };
      runKey = key;
      para.runs.push(run);
    }
  };

  for (const pc of pieces) {
    if (pc.cp1 >= limit) break;
    const cpEnd = Math.min(pc.cp2, limit);
    const step = pc.compressed ? 1 : 2;
    for (let cp = pc.cp1; cp < cpEnd; cp++) {
      const fc = pc.fc + (cp - pc.cp1) * step;
      if (fc + step > main.length) break;
      let code = pc.compressed ? main[fc] : main[fc] | (main[fc + 1] << 8);
      if (pc.compressed && code >= 0x80 && code <= 0x9f) code = CP1252[code] || code;
      switch (code) {
        case 0x13: fieldStack.push('code'); continue;
        case 0x14: if (fieldStack.length) fieldStack[fieldStack.length - 1] = 'result'; continue;
        case 0x15: fieldStack.pop(); continue;
        default:
      }
      if (fieldStack.includes('code')) continue;
      if (code === 0x0d) { finishPara(fc, 'para'); continue; }
      if (code === 0x07) { finishPara(fc, 'cell'); continue; }
      if (code === 0x0c) { finishPara(fc, 'para'); blocks.push({ pageBreak: true }); continue; }
      if (code === 0x0b) { pushText('\n', fc); continue; }
      if (code === 0x01 || code === 0x08) { pushText('￼', fc); continue; } // picture or drawing
      if (code === 0x1e) { pushText('-', fc); continue; }
      if (code === 0x1f || code === 0x02 || code === 0x05 || code < 0x09) continue;
      if (code === 0x09) { pushText('\t', fc); continue; }
      pushText(String.fromCharCode(code), fc);
    }
  }
  if (para.runs.length) finishPara(-1, 'para');

  return { blocks: groupTables(blocks), truncated };
}

// Turns runs of table paragraphs into { table: [[cell paragraphs]] } blocks.
function groupTables(blocks) {
  const out = [];
  let table = null;
  let row = [];
  let cell = [];
  for (const b of blocks) {
    if (b.inTable) {
      if (!table) table = { table: [] };
      if (b.mark === 'cell' && b.rowEnd) {
        // the row-end mark carries no text of its own
        if (cell.length) row.push(cell);
        if (row.length) table.table.push(row);
        row = [];
        cell = [];
      } else if (b.mark === 'cell') {
        cell.push(b);
        row.push(cell);
        cell = [];
      } else {
        cell.push(b);
      }
      continue;
    }
    if (table) {
      if (cell.length) row.push(cell);
      if (row.length) table.table.push(row);
      out.push(table);
      table = null;
      row = [];
      cell = [];
    }
    out.push(b);
  }
  if (table) {
    if (cell.length) row.push(cell);
    if (row.length) table.table.push(row);
    out.push(table);
  }
  return out;
}

// ---------- HTML ----------
const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const JC = ['left', 'center', 'right', 'justify', 'justify', 'justify'];

function paraHtml(b) {
  let tag = 'p';
  const sti = b.sti;
  if (sti >= 1 && sti <= 6) tag = `h${sti}`;
  else if (sti === 62) tag = 'h1'; // Title
  const css = [];
  if (b.jc !== undefined && JC[b.jc] && b.jc !== 0) css.push(`text-align:${JC[b.jc]}`);
  const left = b.left ? b.left / 15 : (b.list ? 24 + b.ilvl * 24 : 0);
  if (left > 0) css.push(`margin-left:${Math.min(600, Math.round(left))}px`);
  if (b.firstLine) css.push(`text-indent:${Math.max(-300, Math.min(300, Math.round(b.firstLine / 15)))}px`);
  const inner = b.runs.map((r) => {
    if (r.text === '￼') return '<span class="doc-pic" title="Picture (not shown in this version)">Picture</span>';
    const rc = [];
    if (r.bold) rc.push('font-weight:700');
    if (r.italic) rc.push('font-style:italic');
    const deco = [r.underline ? 'underline' : '', r.strike ? 'line-through' : ''].filter(Boolean).join(' ');
    if (deco) rc.push(`text-decoration:${deco}`);
    if (r.size) rc.push(`font-size:${Math.max(5, Math.min(96, r.size))}pt`);
    if (r.color && r.color !== '000000') rc.push(`color:#${r.color}`);
    const text = esc(r.text.replace(/￼/g, '')).replace(/\n/g, '<br>');
    return rc.length ? `<span style="${rc.join(';')}">${text}</span>` : text;
  }).join('');
  const cls = b.list ? ' class="doc-li"' : '';
  const marker = b.marker ? `<span class="doc-marker">${esc(b.marker)}</span>` : '';
  return `<${tag}${cls}${css.length ? ` style="${css.join(';')}"` : ''}>${marker}${inner || '<br>'}</${tag}>`;
}

// One HTML string per page (split at manual page breaks).
export function docToHtml(model) {
  const pages = [];
  let html = '';
  for (const b of model.blocks) {
    if (b.pageBreak) { pages.push(html); html = ''; continue; }
    if (b.table) {
      html += `<table class="doc-table"><tbody>${b.table.map((row) => `<tr>${row.map((cell) => `<td>${cell.map(paraHtml).join('')}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
    } else html += paraHtml(b);
  }
  pages.push(html);
  return pages.filter((p, i) => p || i === 0);
}
