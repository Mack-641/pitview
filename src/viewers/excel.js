// Excel (.xlsx, .xlsm) and CSV viewer. Workbooks are read with ExcelJS (MIT);
// CSV uses our own parser. Both end up in the same grid.
//
// Only the rows near the viewport are in the page at any time (windowed rendering), so a
// sheet with a million rows scrolls as smoothly as one with ten.
import { formatValue, isDateFmt } from '../lib/numfmt.js';
import { calcMissing, keyOf, UNCALC } from '../lib/recalc.js';
import { parseCsv, decodeText } from '../lib/csv.js';
import { sanitizeWorkbook, stripDrawings, unprefix } from '../lib/xlsxsafe.js';
import { parseChart, parseRef, chartSvg } from '../lib/chart.js';
import { isCfb } from '../lib/cfb.js';
import { popMenu } from '../edit/toolbar.js';
import { readRels, readTheme, readXml, sheetParts, sheetObjects, pictureUrl } from '../lib/ooxmldraw.js';
import {
  ROW_H, FIND_CAP, buildPrefix, rowAt, windowMerges, mergeAt, findCells, rangeToTsv, cellKey,
} from '../lib/gridwin.js';

const MAX_COLS = 702;        // up to column ZZ
const OVERSCAN = 30;         // extra rows drawn above and below the visible ones
const HEADER_H = 20;         // column-letter row
const ROWHEAD_W = 46;        // row-number column (widened for 6- and 7-digit rows)
const PRINT_ROWS = 5000;     // rows sent to the printer at most
const REF_CELLS = 5000;      // cells read for one chart range when the file saved no values
const DEF_COL_W = 69;        // width of a column past the drawn ones, for placing objects
const DEFAULT_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];
const INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];

export function colName(n) {
  let s = '';
  for (let c = n; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
  return s;
}

function esc(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
}

function parseThemeColors(xml) {
  if (!xml) return DEFAULT_THEME;
  try {
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    const scheme = doc.getElementsByTagNameNS('*', 'clrScheme')[0];
    if (!scheme) return DEFAULT_THEME;
    const get = (name) => {
      const el = Array.from(scheme.children).find((c) => c.localName === name);
      const v = el?.firstElementChild;
      return (v?.getAttribute('val') && v.localName === 'srgbClr' ? v.getAttribute('val') : v?.getAttribute('lastClr')) || null;
    };
    // Excel's theme index order puts the light colour first.
    const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];
    return order.map((n, i) => get(n) || DEFAULT_THEME[i]);
  } catch {
    return DEFAULT_THEME;
  }
}

function applyTint(hex, tint) {
  if (!tint) return hex;
  const rgb = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
  const out = rgb.map((c) => Math.round(tint > 0 ? c + (255 - c) * tint : c * (1 + tint)));
  return out.map((c) => Math.max(0, Math.min(255, c)).toString(16).padStart(2, '0')).join('');
}

function makeColor(theme) {
  return (c) => {
    if (!c) return null;
    let hex = null;
    if (c.argb && /^[0-9a-f]{8}$/i.test(c.argb)) hex = c.argb.slice(2);
    else if (c.argb && /^[0-9a-f]{6}$/i.test(c.argb)) hex = c.argb;
    else if (Number.isInteger(c.theme)) hex = theme[c.theme] || null;
    else if (Number.isInteger(c.indexed)) hex = INDEXED[c.indexed] || null;
    if (!hex) return null;
    return `#${applyTint(hex, c.tint)}`;
  };
}

const BORDER = { thin: '1px solid', hair: '1px solid', medium: '2px solid', thick: '3px solid', dashed: '1px dashed', dotted: '1px dotted', double: '3px double', mediumDashed: '2px dashed', dashDot: '1px dashed', mediumDashDot: '2px dashed', dashDotDot: '1px dotted', slantDashDot: '2px dashed' };

function cellStyle(style, color, kind) {
  const css = [];
  let wrap = false;
  const f = style?.font;
  if (f) {
    if (f.bold) css.push('font-weight:700');
    if (f.italic) css.push('font-style:italic');
    const deco = [f.underline ? 'underline' : '', f.strike ? 'line-through' : ''].filter(Boolean).join(' ');
    if (deco) css.push(`text-decoration:${deco}`);
    if (f.size && f.size !== 11) css.push(`font-size:${Math.max(6, Math.min(72, f.size))}pt`);
    const fc = color(f.color);
    if (fc) css.push(`color:${fc}`);
    if (f.name && /^[\w .-]+$/.test(f.name)) css.push(`font-family:"${f.name}",Calibri,Arial,sans-serif`);
  }
  const fill = style?.fill;
  if (fill?.type === 'pattern' && fill.pattern && fill.pattern !== 'none') {
    const bg = color(fill.fgColor) || color(fill.bgColor);
    if (bg) css.push(`background-color:${bg}`);
  } else if (fill?.type === 'gradient' && fill.stops?.length) {
    const bg = color(fill.stops[0].color);
    if (bg) css.push(`background-color:${bg}`);
  }
  const a = style?.alignment;
  let h = a?.horizontal;
  if (!h || h === 'general') h = kind === 'n' ? 'right' : kind === 'b' ? 'center' : 'left';
  if (h === 'centerContinuous' || h === 'distributed') h = 'center';
  if (h === 'fill' || h === 'justify') h = 'left';
  if (h !== 'left') css.push(`text-align:${h}`);
  if (a?.vertical === 'top') css.push('vertical-align:top');
  else if (a?.vertical === 'middle') css.push('vertical-align:middle');
  if (a?.indent) css.push(`padding-left:${4 + a.indent * 9}px`);
  if (a?.wrapText) wrap = true;
  const b = style?.border;
  if (b) {
    for (const side of ['top', 'right', 'bottom', 'left']) {
      const s = b[side];
      if (s?.style && BORDER[s.style]) css.push(`border-${side}:${BORDER[s.style]} ${color(s.color) || '#000'}`);
    }
  }
  return { css: css.join(';'), wrap };
}

// `worked` is the result worked out on opening for a formula saved without one.
function cellParts(cell, worked, base1904 = 0) {
  let v = cell.value;
  let formula = null;
  let link = null;
  if (v && typeof v === 'object' && !(v instanceof Date)) {
    if ('formula' in v || 'sharedFormula' in v) {
      formula = cell.formula || v.formula || v.sharedFormula || null;
      v = v.result;
    } else if (Array.isArray(v.richText)) {
      v = v.richText.map((r) => r.text).join('');
    } else if ('hyperlink' in v) {
      link = v.hyperlink;
      v = typeof v.text === 'object' && v.text?.richText ? v.text.richText.map((r) => r.text).join('') : v.text;
    } else if ('error' in v) {
      v = v.error;
    }
  }
  if (v && typeof v === 'object' && !(v instanceof Date)) v = 'error' in v ? v.error : '';
  // Files saved by some tools keep the formula but no calculated value, so it is worked
  // out on opening (lib/recalc.js). The saved number of a date is already shifted for
  // workbooks that count from 1904; a worked-out one is not.
  if (formula && v === undefined && worked !== undefined) {
    v = typeof worked === 'object' ? worked.code : worked;
    if (base1904 && typeof v === 'number' && isDateFmt(cell.numFmt)) v += base1904;
  }
  // A formula Pitview can't work out shows a marker (muted) rather than an empty cell; the
  // formula itself is in the formula bar and the tooltip.
  if (formula && v === undefined) return { text: UNCALC, formula, link, kind: 'f' };
  const kind = typeof v === 'number' || v instanceof Date ? 'n' : typeof v === 'boolean' ? 'b' : 's';
  let text;
  try { text = formatValue(v, cell.numFmt); } catch { text = String(v ?? ''); }
  // The raw number, for charts that point at these cells.
  const raw = typeof v === 'number' ? v : v instanceof Date ? (v.getTime() - Date.UTC(1899, 11, 30)) / 86400000 : undefined;
  return raw === undefined ? { text, formula, link, kind } : { text, formula, link, kind, v: raw };
}

// Builds a plain model for one worksheet: rows of { text, formula, css, wrap, link }.
// `calc` holds the results worked out for formulas saved without one (see lib/recalc.js).
export function modelFromWorksheet(ws, color, calc = null, base1904 = 0) {
  const rows = Math.max(ws.rowCount || 0, 0);
  const allCols = Math.max(ws.columnCount || 0, 0);
  const cols = Math.min(allCols, MAX_COLS);
  const data = new Array(rows);
  ws.eachRow({ includeEmpty: false }, (row, r) => {
    const out = [];
    row.eachCell({ includeEmpty: true }, (cell, c) => {
      if (c > MAX_COLS) return;
      const hasValue = cell.value !== null && cell.value !== undefined;
      const hasStyle = cell.style && (cell.style.fill || cell.style.border);
      if (!hasValue && !hasStyle) return;
      const parts = hasValue ? cellParts(cell, calc?.get(keyOf(r - 1, c - 1)), base1904) : { text: '', kind: 's' };
      const st = cellStyle(cell.style, color, parts.kind);
      out[c - 1] = { ...parts, css: st.css, wrap: st.wrap };
    });
    data[r - 1] = out;
  });
  const widths = [];
  const hidden = new Set();
  const defW = ws.properties?.defaultColWidth || 8.43;
  for (let c = 1; c <= cols + 8; c++) {
    const col = ws.getColumn(c);
    if (col.hidden) hidden.add(c - 1);
    widths.push(Math.max(8, Math.min(2000, Math.round((col.width || defW) * 7 + 5))));
  }
  const heights = [];
  const hiddenRows = new Set();
  for (let r = 1; r <= rows; r++) {
    const row = ws.findRow(r);
    if (!row) continue;
    if (row.hidden) hiddenRows.add(r - 1);
    if (row.height) heights[r - 1] = Math.max(4, Math.min(600, Math.round(row.height * 4 / 3)));
  }
  const merges = [];
  for (const ref of ws.model?.merges || []) {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(ref);
    if (!m) continue;
    const g = { r1: +m[2] - 1, c1: colIndex(m[1]), r2: +m[4] - 1, c2: colIndex(m[3]) };
    if (g.c1 >= MAX_COLS || g.r1 >= rows) continue;
    g.c2 = Math.min(g.c2, MAX_COLS - 1);
    g.r2 = Math.min(g.r2, Math.max(rows - 1, g.r1));
    merges.push(g);
  }
  const view = (ws.views || []).find((v) => v.state === 'frozen');
  const freeze = view ? { rows: Math.max(0, Math.min(200, view.ySplit || 0)), cols: Math.max(0, Math.min(50, view.xSplit || 0)) } : { rows: 0, cols: 0 };
  return {
    name: ws.name, rows, cols, data, widths, hidden, heights, hiddenRows, merges, freeze,
    colsCut: allCols > MAX_COLS ? allCols : 0,
    cellOf: (row, c) => row?.[c],
  };
}

function colIndex(letters) {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

// CSV rows stay as plain strings; cell objects are made only for cells being drawn.
const NUMERIC = /^[-+]?(\d+[.,]?\d*|\d*[.,]\d+)([eE][-+]?\d+)?%?$/;
function csvCell(text) {
  if (text === undefined || text === '') return undefined;
  const numeric = NUMERIC.test(text.trim());
  return { text, css: numeric ? 'text-align:right' : '', kind: numeric ? 'n' : 's' };
}

function modelFromCsv(rows) {
  let allCols = 0;
  for (const r of rows) if (r.length > allCols) allCols = r.length;
  const cols = Math.min(allCols, MAX_COLS);
  const widths = [];
  for (let c = 0; c < cols + 8; c++) {
    let longest = 6;
    for (let r = 0; r < Math.min(rows.length, 200); r++) longest = Math.max(longest, (rows[r][c] || '').length);
    widths.push(Math.min(360, Math.round(longest * 7.2 + 14)));
  }
  return {
    name: 'Sheet1', rows: rows.length, cols, data: rows, widths, hidden: new Set(), heights: [], hiddenRows: new Set(),
    merges: [], freeze: { rows: 0, cols: 0 }, colsCut: allCols > MAX_COLS ? allCols : 0,
    cellOf: (row, c) => (c < MAX_COLS ? csvCell(row?.[c]) : undefined),
  };
}

function cellHtml(cell, r, c, attrs, cls, style0) {
  let style = style0 || '';
  if (cell?.css) style = style ? `${cell.css};${style}` : cell.css;
  if (cell?.link && /^(https?:|mailto:)/i.test(cell.link)) style += ';color:#0563C1;text-decoration:underline;cursor:pointer';
  const classes = [...cls];
  if (cell?.wrap) classes.push('wrap');
  if (cell?.kind === 'f') classes.push('uncalc');
  return `<td data-r="${r}" data-c="${c}"${attrs}${classes.length ? ` class="${classes.join(' ')}"` : ''}`
    + `${cell?.formula ? ` title="=${esc(cell.formula)}${cell.kind === 'f' ? '&#10;The file has no saved result for this formula, and Pitview can\'t work it out.' : ''}"` : ''}`
    + `${style ? ` style="${esc(style)}"` : ''}${cell?.link ? ` data-href="${esc(cell.link)}"` : ''}>${cell ? esc(cell.text) : ''}</td>`;
}

export async function createExcelView(file, ctx) {
  if (!ctx.edit || /\.csv$/i.test(file.name)) return openGrid(file, ctx);
  const { createWorkbookEditor } = await import('../edit/excel-host.js');
  return createWorkbookEditor(file, ctx, openGrid);
}

async function openGrid(file, ctx) {
  let sheets;
  let props = {};
  let note = '';
  const notices = [];
  let draw = null;              // { zip, parse, theme } for charts and pictures
  const hiddenSheets = new Map(); // name → { ws, model } for sheets that charts may point at
  let csv = null;
  let parts = new Map();
  let edit = null;               // set when the file is open for editing
  let base1904 = 0;              // 1462 when the workbook counts dates from 1904
  const isCsv = /\.csv$/i.test(file.name);
  const isXls = !isCsv && isCfb(new Uint8Array(file.data, 0, Math.min(512, file.data.byteLength)));
  if (isXls) {
    // Excel 97-2003: our own reader gives worksheets the grid can use directly.
    const { readXls } = await import('../lib/xls.js');
    const wb = readXls(file.data);
    const color = makeColor(DEFAULT_THEME);
    for (const ws of wb.worksheets) {
      if (ws.state !== 'visible') hiddenSheets.set(ws.name, { ws, model: null, color });
    }
    sheets = wb.worksheets.filter((ws) => ws.state === 'visible').map((ws) => ({ ws, name: ws.name, model: null, color }));
  } else if (isCsv) {
    const text = decodeText(file.data);
    const { rows, delimiter, truncated, reason } = parseCsv(text);
    csv = { text, delimiter, truncated };
    sheets = [{ model: modelFromCsv(rows), name: file.name.replace(/\.csv$/i, '') }];
    note = `CSV · ${delimiter === '\t' ? 'tab' : `"${delimiter}"`} separated`;
    if (truncated) {
      note += ` · first ${rows.length.toLocaleString()} rows`;
      notices.push(`This CSV is very large, so Pitview shows the first ${rows.length.toLocaleString()} rows${reason === 'cells' ? ' (5 million cells)' : ''}.`);
    }
  } else {
    const [{ default: ExcelJS }, { default: JSZip }] = await Promise.all([
      import('exceljs/dist/exceljs.bare.min.js'),
      import('jszip'),
    ]);
    // One JSZip read serves both the merged-cell check and the file info.
    const zip = await JSZip.loadAsync(file.data);
    props = await ctx.readProps(zip);
    let data = file.data;
    const plain = await unprefix(zip);
    const fixed = await sanitizeWorkbook(zip);
    const stripped = await stripDrawings(zip);
    if (plain || fixed || stripped.changed) data = await zip.generateAsync({ type: 'arraybuffer', compression: 'STORE' });
    stripped.restore();
    if (fixed) {
      notices.push(`Pitview trimmed or skipped ${fixed.toLocaleString()} merged-cell range${fixed === 1 ? '' : 's'} that ${fixed === 1 ? 'was' : 'were'} too big, too many or overlapping.`);
    }
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(data);
    const color = makeColor(parseThemeColors(wb._themes?.theme1));
    // Charts and pictures: found in the zip, drawn over the grid.
    const parse = (xml) => new DOMParser().parseFromString(xml, 'application/xml');
    let theme = {};
    try {
      parts = await sheetParts(zip, parse);
      const themeRel = [...(await readRels(zip, 'xl/workbook.xml', parse)).values()].find((r) => r.type === 'theme');
      if (themeRel?.target) theme = await readTheme(zip, themeRel.target, parse);
    } catch { /* a broken drawing never stops the cells from showing */ }
    draw = { zip, parse, theme };
    for (const ws of wb.worksheets) {
      if (ws.state === 'hidden' || ws.state === 'veryHidden') hiddenSheets.set(ws.name, { ws, name: ws.name, model: null, color, part: parts.get(ws.name) });
    }
    sheets = wb.worksheets
      .filter((ws) => ws.state !== 'hidden' && ws.state !== 'veryHidden')
      .map((ws) => ({ ws, name: ws.name, model: null, color, part: parts.get(ws.name) }));
    // Formulas saved without a result are worked out now, with every sheet to hand so
    // they can read each other. A workbook that can't be worked out still opens.
    base1904 = wb.properties?.date1904 ? 1462 : 0;
    const every = [...sheets, ...hiddenSheets.values()];
    try {
      calcMissing(every, { base1904 }).forEach((found, i) => { if (found.size) every[i].calc = found; });
    } catch (e) { console.error(e); }
  }
  if (!sheets.length) throw new Error('This workbook has no visible sheets.');

  const el = document.createElement('div');
  el.className = `view excel-view${ctx.edit ? ' editing' : ''}`;
  el.innerHTML = `
    <div class="formula-bar"><span class="cell-ref">A1</span><span class="fx">fx</span>${ctx.edit ? '<textarea class="cell-val" rows="1" spellcheck="false" aria-label="Cell contents"></textarea>' : '<div class="cell-val"></div>'}</div>
    <div class="grid-scroll" tabindex="0"><div class="grid-zoom"></div></div>
    <div class="sheet-tabs" role="tablist"></div>`;
  const refEl = el.querySelector('.cell-ref');
  const valEl = el.querySelector('.cell-val');
  const scroller = el.querySelector('.grid-scroll');
  const zoomEl = el.querySelector('.grid-zoom');
  const tabsEl = el.querySelector('.sheet-tabs');

  let active = 0;
  let zoom = 1;
  let tbody = null;
  let thead = null;
  let win = { a: 0, b: 0 };          // body rows currently drawn: [a, b)
  let sel = { r: 0, c: 0 };          // the active cell
  let anchor = { r: 0, c: 0 };       // the other corner of a shift-selected range
  let whole = null;                  // 'row' or 'col' when a heading was clicked
  let hits = [];
  let hitIndex = -1;
  let hitKeys = new Set();           // matches on the current sheet, for painting
  let activeHit = -1;
  let findCapped = false;
  let query = '';
  let raf = 0;
  let layer = null;              // the layer that holds this sheet's charts and pictures
  let layerOver = null;          // the same for objects that start in frozen rows or columns
  let drawToken = 0;
  const pictureUrls = [];

  function model(i = active) {
    const s = sheets[i];
    if (!s.model) { s.model = modelFromWorksheet(s.ws, s.color, s.calc, base1904); edit?.onModel(i); }
    return s.model;
  }
  const getCell = (m, r, c) => m.cellOf(m.data[r], c);

  sheets.forEach((s, i) => {
    const b = document.createElement('button');
    b.className = 'sheet-tab';
    b.setAttribute('role', 'tab');
    b.textContent = s.name;
    const tabColor = s.ws ? s.color(s.ws.properties?.tabColor) : null;
    if (tabColor) {
      const dot = document.createElement('span');
      dot.className = 'sheet-color';
      dot.style.background = tabColor;
      b.prepend(dot);
    }
    b.addEventListener('click', () => showSheet(i));
    tabsEl.append(b);
  });

  const rowHeight = (m, r) => (m.hiddenRows.has(r) ? 0 : (m.heights[r] || ROW_H));
  const fz = (m) => Math.min(m.freeze.rows, m.showRows);

  function prepare(m) {
    if (m.visibleCols) return;
    const showCols = Math.min(MAX_COLS, Math.max(m.cols + (ctx.edit ? 12 : 3), ctx.edit ? 26 : 12));
    while (m.widths.length < showCols) m.widths.push(DEF_COL_W - 5);
    const visibleCols = [];
    for (let c = 0; c < showCols && c < m.widths.length; c++) if (!m.hidden.has(c)) visibleCols.push(c);
    m.visibleCols = visibleCols;
    m.showRows = Math.max(m.rows + (ctx.edit ? 100 : 10), 40);
    m.headW = Math.max(ROWHEAD_W, 14 + 8 * String(m.showRows).length);
    m.P = buildPrefix(m.showRows, (r) => rowHeight(m, r));
    // Left offsets of frozen columns, for position: sticky.
    m.stickyLeft = new Map();
    let x = m.headW;
    for (const c of visibleCols) {
      if (c >= m.freeze.cols) break;
      m.stickyLeft.set(c, x);
      x += m.widths[c];
    }
    m.lastFrozenCol = m.freeze.cols ? visibleCols.filter((c) => c < m.freeze.cols).pop() : -1;
  }

  function showSheet(i, keep = false) {
    // A formula being typed may point at other sheets, so it stays open while looking at them.
    if (edit?.live && i !== active && !edit.live.was.startsWith('=') && !edit.commit()) return;
    active = i;
    tabsEl.querySelectorAll('.sheet-tab').forEach((b, k) => b.classList.toggle('active', k === i));
    const m = model();
    prepare(m);
    hitKeys = new Set(hits.filter((h) => h.s === active).map((h) => cellKey(h.r, h.c)));
    const vc = m.visibleCols;
    const width = m.headW + vc.reduce((s, c) => s + m.widths[c], 0);
    const headCells = vc.map((c) => {
      const left = m.stickyLeft.get(c);
      const st = left !== undefined ? ` style="left:${left}px"` : '';
      return `<th data-c="${c}"${left !== undefined ? ' class="fzc"' : ''}${st}>${colName(c + 1)}</th>`;
    }).join('');
    zoomEl.innerHTML = `<table class="grid" style="width:${width}px"><colgroup><col style="width:${m.headW}px">${vc.map((c) => `<col style="width:${m.widths[c]}px">`).join('')}</colgroup>`
      + `<thead><tr class="colhead"><th class="corner"></th>${headCells}</tr>${rowsHtml(m, 0, fz(m), true)}</thead><tbody></tbody></table>`;
    thead = zoomEl.querySelector('thead');
    tbody = zoomEl.querySelector('tbody');
    layer = document.createElement('div');
    layer.className = 'draw-layer';
    layerOver = document.createElement('div');
    layerOver.className = 'draw-layer over';
    zoomEl.append(layer, layerOver);
    win = { a: 0, b: 0 };
    if (!keep) {
      scroller.scrollTo(0, 0);
      sel = { r: 0, c: vc[0] ?? 0 };
      anchor = { ...sel };
    }
    renderWindow(true);
    paintSelection();
    if (edit) showBar();
    ctx.setStatus(statusText());
    const msgs = [...notices];
    notices.length = 0;
    if (m.colsCut && !m.colsCutShown) {
      m.colsCutShown = true;
      msgs.push(`"${m.name}" uses ${m.colsCut.toLocaleString()} columns; Pitview shows up to column ZZ (702).`);
    }
    if (msgs.length) ctx.toast(msgs.join(' '), 6000);
    showObjects(i);
  }

  // ---------- Charts and pictures ----------
  // Values of the cells a chart formula points at, for charts saved without their numbers.
  function resolveRef(f, defaultSheet) {
    const ref = parseRef(f);
    if (!ref) return null;
    const name = ref.sheet || defaultSheet;
    const i = sheets.findIndex((s) => s.name === name);
    let m;
    if (i >= 0) m = model(i);
    else {
      const h = hiddenSheets.get(name);
      if (!h) return null;
      if (!h.model) h.model = modelFromWorksheet(h.ws, h.color, h.calc, base1904);
      m = h.model;
    }
    const out = [];
    for (let r = ref.r1; r <= ref.r2 && out.length < REF_CELLS; r++) {
      for (let c = ref.c1; c <= ref.c2 && out.length < REF_CELLS; c++) {
        const cell = getCell(m, r, c);
        out.push(cell ? (cell.v ?? cell.text) : null);
      }
    }
    return out;
  }

  function loadObjects(i) {
    const s = sheets[i];
    if (!s.objects) {
      s.objects = (async () => {
        if (!draw || !s.part) return [];
        const list = await sheetObjects(draw.zip, s.part, draw.parse);
        for (const o of list) {
          try {
            if (o.kind === 'chart') {
              o.doc = await readXml(draw.zip, o.part, draw.parse);
              if (o.doc && edit && touched.length) edit.dropStaleCaches(o.doc, touched);
              o.parse = () => parseChart(o.doc, { theme: draw.theme, resolveRef: (f) => resolveRef(f, s.name) });
              o.chart = o.doc ? o.parse() : null;
            } else if (o.kind === 'picture') {
              o.url = await pictureUrl(draw.zip, o.part);
              if (o.url) pictureUrls.push(o.url);
            }
          } catch { /* drawn as a placeholder below */ }
        }
        return list;
      })().catch(() => []);
    }
    return s.objects;
  }

  function colLeft(m, c) {
    if (!m.colX) {
      const shown = new Set(m.visibleCols);
      m.colX = [m.headW];
      for (let k = 0; k < m.widths.length; k++) m.colX.push(m.colX[k] + (shown.has(k) ? m.widths[k] : 0));
    }
    const n = m.colX.length - 1;
    return c <= n ? m.colX[c] : m.colX[n] + (c - n) * DEF_COL_W;
  }
  const colWidth = (m, c) => colLeft(m, c + 1) - colLeft(m, c);
  function rowTop(m, r) {
    const n = m.showRows;
    return HEADER_H + (r <= n ? m.P[r] : m.P[n] + (r - n) * ROW_H);
  }
  const rowHeightAt = (m, r) => rowTop(m, r + 1) - rowTop(m, r);

  // Where an object sits, in grid pixels, from its cell anchors.
  function objectBox(m, o) {
    let x;
    let y;
    if (o.from) {
      x = colLeft(m, o.from.c) + Math.min(o.from.co, colWidth(m, o.from.c));
      y = rowTop(m, o.from.r) + Math.min(o.from.ro, rowHeightAt(m, o.from.r));
    } else if (o.pos) {
      x = m.headW + o.pos.x;
      y = HEADER_H + o.pos.y;
    } else return null;
    let w;
    let h;
    if (o.to) {
      w = colLeft(m, o.to.c) + Math.min(o.to.co, colWidth(m, o.to.c)) - x;
      h = rowTop(m, o.to.r) + Math.min(o.to.ro, rowHeightAt(m, o.to.r)) - y;
    } else if (o.ext) {
      w = o.ext.w;
      h = o.ext.h;
    } else return null;
    if (!(w >= 4 && h >= 4)) return null; // in hidden rows or columns
    return { x, y, w: Math.min(w, 4000), h: Math.min(h, 4000) };
  }

  function objectHtml(o, box) {
    if (o.kind === 'chart' && o.chart) return chartSvg(o.chart, box.w, box.h);
    if (o.kind === 'picture' && o.url) return `<img alt="" draggable="false" src="${esc(o.url)}">`;
    const what = o.kind === 'picture' ? 'Picture in a format Pitview can\'t show' : o.kind === 'chart' ? 'Chart that Pitview couldn\'t read' : 'Shapes (not shown in this version)';
    return `<div class="draw-missing">${esc(what)}</div>`;
  }

  // Positions every object on the current sheet; redraws a chart only when its size changes.
  function layoutObjects() {
    const objs = sheets[active].drawn;
    if (!layer || !objs) return;
    const m = model();
    for (const o of objs) {
      const box = objectBox(m, o);
      if (!box) { if (o.node) o.node.hidden = true; continue; }
      if (!o.node) {
        o.node = document.createElement('div');
        o.node.className = `draw-obj draw-${o.kind}`;
      }
      // An object that starts in the frozen rows or columns is drawn over them, as Excel does.
      const target = o.from && (o.from.r < fz(m) || o.from.c < m.freeze.cols) ? layerOver : layer;
      if (o.node.parentNode !== target) target.append(o.node);
      o.node.hidden = false;
      Object.assign(o.node.style, { left: `${box.x}px`, top: `${box.y}px`, width: `${box.w}px`, height: `${box.h}px` });
      const size = `${Math.round(box.w)}x${Math.round(box.h)}`;
      if (o.size !== size) { o.size = size; o.node.innerHTML = objectHtml(o, box); }
    }
  }

  function showObjects(i) {
    const token = ++drawToken;
    loadObjects(i).then((list) => {
      if (token !== drawToken || active !== i) return;
      const s = sheets[i];
      s.drawn = list.filter((o) => o.kind !== 'shape');
      for (const o of s.drawn) o.size = null;
      layoutObjects();
      const shapes = list.filter((o) => o.kind === 'shape').length;
      if (shapes && !s.shapesShown) {
        s.shapesShown = true;
        ctx.toast(`"${s.name}" has shapes or text boxes that this version doesn't show.`, 6000);
      }
    });
  }

  // HTML for rows [a, b). Frozen rows (in <thead>) stick below the column letters.
  function rowsHtml(m, a, b, frozen = false) {
    if (b <= a) return '';
    const { spans, covered } = windowMerges(m.merges, a, b, m.visibleCols, m.hiddenRows);
    let html = '';
    for (let r = a; r < b; r++) {
      if (m.hiddenRows.has(r)) continue;
      const h = m.heights[r];
      const top = frozen ? HEADER_H + m.P[r] : 0;
      const stickTop = frozen ? `top:${top}px;` : '';
      html += `<tr data-row="${r}"${h ? ` style="height:${h}px"` : ''}${frozen ? ' class="fzr"' : ''}><th data-r="${r}"${frozen ? ` style="${stickTop}"` : ''}>${r + 1}</th>`;
      const row = m.data[r];
      for (const c of m.visibleCols) {
        const key = cellKey(r, c);
        if (covered.has(key)) continue;
        const span = spans.get(key);
        const attrs = span ? `${span.rs > 1 ? ` rowspan="${span.rs}"` : ''}${span.cs > 1 ? ` colspan="${span.cs}"` : ''}` : '';
        const cell = span ? getCell(m, span.r, span.c) : m.cellOf(row, c);
        const cls = [];
        let st = stickTop;
        const left = m.stickyLeft.get(c);
        if (left !== undefined) { cls.push('fzc'); st += `left:${left}px;`; }
        if (frozen) cls.push('fzr');
        if (c === m.lastFrozenCol) cls.push('fz-edge-c');
        if (frozen && r === fz(m) - 1) cls.push('fz-edge-r');
        if (hitKeys.has(key)) cls.push(key === activeHit ? 'find-cell active' : 'find-cell');
        html += cellHtml(cell, r, c, attrs, cls, st);
      }
      html += '</tr>';
    }
    return html;
  }

  // Draws the body rows near the viewport, with spacer rows standing in for the rest.
  function renderWindow(force = false) {
    if (!tbody) return;
    const m = model();
    const f = fz(m);
    const n = m.showRows;
    const z = zoom || 1;
    const headH = thead.getBoundingClientRect().height / z || HEADER_H;
    const y0 = scroller.scrollTop / z - headH;
    const y1 = y0 + Math.max(scroller.clientHeight, 600) / z;
    const first = rowAt(m.P, y0, f);
    const last = rowAt(m.P, y1, f);
    if (!force && win.b > win.a && first >= win.a && last < win.b
      && (first - win.a >= OVERSCAN / 3 || win.a === f) && (win.b - last >= OVERSCAN / 3 || win.b === n)) return;
    const a = Math.max(f, first - OVERSCAN);
    const b = Math.min(n, last + OVERSCAN + 1);
    win = { a, b };
    const span = m.visibleCols.length + 1;
    const topH = m.P[a] - m.P[f];
    const botH = m.P[n] - m.P[b];
    tbody.innerHTML = `<tr class="spacer"><td colspan="${span}" style="height:${topH}px"></td></tr>${rowsHtml(m, a, b)}`
      + `<tr class="spacer"><td colspan="${span}" style="height:${botH}px"></td></tr>`;
    correctHeights(m);
    paintSelection();
  }

  // Rows can come out taller than the file says (big fonts, wrapped text). Measure the
  // drawn rows and fix the position table so scrolling stays accurate.
  function correctHeights(m) {
    const z = zoom || 1;
    let changed = false;
    for (const tr of tbody.children) {
      const r = tr.dataset.row;
      if (r === undefined) continue;
      const h = tr.getBoundingClientRect().height / z;
      if (!h) return; // not on screen (another tab is showing)
      const want = m.P[+r + 1] - m.P[+r];
      if (Math.abs(h - want) > 1) { m.heights[+r] = h; changed = true; }
    }
    if (changed) {
      m.P = buildPrefix(m.showRows, (r) => rowHeight(m, r));
      layoutObjects();
    }
  }

  function scheduleRender() {
    if (raf) return;
    raf = requestAnimationFrame(() => { raf = 0; renderWindow(); });
  }
  scroller.addEventListener('scroll', scheduleRender, { passive: true });
  const ro = new ResizeObserver(() => renderWindow(true));
  ro.observe(scroller);

  function cellEl(r, c) {
    return tbody?.querySelector(`td[data-r="${r}"][data-c="${c}"]`) || thead?.querySelector(`td[data-r="${r}"][data-c="${c}"]`);
  }

  function range() {
    return {
      r1: Math.min(sel.r, anchor.r), r2: Math.max(sel.r, anchor.r),
      c1: Math.min(sel.c, anchor.c), c2: Math.max(sel.c, anchor.c),
    };
  }

  // When editing, typing goes to the cell the selection started from, as in Excel.
  const focusCell = () => (edit ? anchor : sel);

  function paintSelection() {
    if (!tbody) return;
    const now = focusCell();
    zoomEl.querySelectorAll('.sel, .sel-h, .in-range').forEach((n) => n.classList.remove('sel', 'sel-h', 'in-range'));
    const g = range();
    const multi = g.r1 !== g.r2 || g.c1 !== g.c2;
    if (multi) {
      zoomEl.querySelectorAll('td[data-r]').forEach((td) => {
        const r = +td.dataset.r;
        const c = +td.dataset.c;
        if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) td.classList.add('in-range');
      });
    }
    cellEl(now.r, now.c)?.classList.add('sel');
    zoomEl.querySelector(`thead th[data-c="${now.c}"]`)?.classList.add('sel-h');
    zoomEl.querySelector(`th[data-r="${now.r}"]`)?.classList.add('sel-h');
  }

  // Scrolls so row r is in view (frozen rows are always in view).
  function scrollToRow(r) {
    const m = model();
    const f = fz(m);
    if (r < f) return;
    const z = zoom || 1;
    const headH = thead.getBoundingClientRect().height / z || HEADER_H;
    const top = (m.P[r] - m.P[f]) * z;
    const bottom = (m.P[r + 1] - m.P[f]) * z;
    const viewTop = scroller.scrollTop;
    const viewH = scroller.clientHeight - headH * z;
    if (top < viewTop) scroller.scrollTop = top;
    else if (bottom > viewTop + viewH) scroller.scrollTop = bottom - viewH;
    renderWindow();
  }

  function select(r, c, { scroll = false, extend = false } = {}) {
    const m = model();
    r = Math.max(0, Math.min(r, m.showRows - 1));
    if (!m.visibleCols.includes(c)) c = m.visibleCols[0];
    sel = { r, c };
    whole = null;
    if (!extend) anchor = { r, c };
    if (scroll) {
      scrollToRow(r);
      const td = cellEl(r, c);
      if (td && !td.classList.contains('fzc')) td.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }
    paintSelection();
    showBar();
    ctx.selection?.();
  }

  function showBar() {
    const m = model();
    const { r, c } = focusCell();
    const g = mergeAt(m.merges, r, c);
    const cell = g ? getCell(m, g.r1, g.c1) : getCell(m, r, c);
    const ref = `${colName(c + 1)}${r + 1}`;
    const rg = range();
    refEl.textContent = rg.r1 !== rg.r2 || rg.c1 !== rg.c2
      ? `${colName(rg.c1 + 1)}${rg.r1 + 1}:${colName(rg.c2 + 1)}${rg.r2 + 1}` : ref;
    if (edit) { if (!edit.live) valEl.value = edit.textOf(active, g ? g.r1 : r, g ? g.c1 : c); }
    else valEl.textContent = cell?.formula ? `=${cell.formula}` : cell?.text ?? '';
  }

  // ---------- Hooks for editing (see edit/excel-edit.js) ----------
  const touched = [];              // cells changed so far, for charts drawn later
  function refresh() {
    const m = model();
    if (m.rows > m.showRows - 20 || m.cols > m.visibleCols.length - 3) { m.visibleCols = null; m.colX = null; }
    const { scrollTop, scrollLeft } = scroller;
    showSheet(active, true);
    scroller.scrollTo(scrollLeft, scrollTop);
    renderWindow(true);
  }
  function chartsTouched(cells) {
    if (touched.length < 100000) touched.push(...cells);
    for (const s of sheets) {
      for (const o of s.drawn || []) {
        if (!o.doc || !o.chart) continue;
        if (edit.dropStaleCaches(o.doc, cells)) o.live = true;
        if (o.live) { o.chart = o.parse(); o.size = null; }
      }
    }
  }
  function place(box, r, c) {
    zoomEl.append(box);
    const td = cellEl(r, c);
    const z = zoom || 1;
    const a = zoomEl.getBoundingClientRect();
    const b = td?.getBoundingClientRect() || { left: a.left, top: a.top, width: 80, height: 20 };
    Object.assign(box.style, { left: `${(b.left - a.left) / z}px`, top: `${(b.top - a.top) / z}px`, width: `${b.width / z}px`, textAlign: 'left' });
  }
  function move(dr, dc) {
    const vc = model().visibleCols;
    const { r, c } = focusCell();
    const g = mergeAt(model().merges, r, c);
    const r0 = g && dr > 0 ? g.r2 : r;
    const i = vc.indexOf(g && dc > 0 ? g.c2 : c);
    select(r0 + dr, vc[Math.max(0, Math.min(vc.length - 1, i + dc))], { scroll: true });
  }
  function selectRange(r1, c1, r2, c2) {
    anchor = { r: r1, c: c1 };
    select(r2, c2, { extend: true });
  }

  // Where the person is, to come back to in another grid of the same file.
  const whereNow = () => ({ sheet: active, sel: range(), whole, scroll: [scroller.scrollLeft, scroller.scrollTop] });
  function goPlace(p) {
    const was = p.scroll || [scroller.scrollLeft, scroller.scrollTop];
    if (p.sheet !== active) showSheet(p.sheet);
    if (p.scroll) scroller.scrollTo(...was);
    renderWindow(true);
    if (p.reveal) select(p.sel.r1, p.sel.c1, { scroll: true });
    selectRange(p.sel.r1, p.sel.c1, p.sel.r2, p.sel.c2);
    whole = p.whole || null;
  }

  zoomEl.addEventListener('mousedown', (e) => {
    const td = e.target.closest('td[data-r]');
    if (!td || e.button !== 0) return;
    if (e.shiftKey) e.preventDefault(); // keep the browser from selecting text
    if (!edit) return;
    const r = +td.dataset.r;
    const c = +td.dataset.c;
    if (edit.live) {
      if (edit.pickRef(r, c, e.shiftKey)) { e.preventDefault(); picked = true; return; }
      if (!edit.commit()) { e.preventDefault(); picked = true; return; }
    }
    picked = false;
    e.preventDefault();
    scroller.focus({ preventScroll: true });
    select(r, c, { extend: e.shiftKey });
    dragging = true;
  });
  let dragging = false;            // selecting cells by dragging
  let picked = false;              // the click went into a formula instead of selecting
  zoomEl.addEventListener('mouseover', (e) => {
    if (!dragging || !(e.buttons & 1)) { dragging = false; return; }
    const td = e.target.closest('td[data-r]');
    if (td) select(+td.dataset.r, +td.dataset.c, { extend: true });
  });
  zoomEl.addEventListener('dblclick', (e) => { if (edit && !picked && e.target.closest('td[data-r]')) edit.begin('edit'); });
  zoomEl.addEventListener('click', (e) => {
    const td = e.target.closest('td[data-r]');
    if (edit && (e.target === valEl || e.target.closest('.cell-editor'))) return;
    const th = edit && e.target.closest('th');
    if (th && edit.commit()) {
      // Headings select their whole row or column, as far as the sheet is used.
      const m = model();
      const lastR = Math.max(0, m.rows - 1);
      const lastC = Math.max(0, m.cols - 1);
      const more = e.shiftKey && whole === (th.dataset.c ? 'col' : 'row'); // Shift adds to the last ones
      if (th.dataset.c) { selectRange(0, more ? anchor.c : +th.dataset.c, lastR, +th.dataset.c); whole = 'col'; }
      else if (th.dataset.r) { selectRange(more ? anchor.r : +th.dataset.r, 0, +th.dataset.r, lastC); whole = 'row'; }
      else selectRange(0, 0, lastR, lastC);
      scroller.focus({ preventScroll: true });
      return;
    }
    if (!td) return;
    if (edit) {
      if (!picked && td.dataset.href && (e.ctrlKey || e.metaKey)) ctx.openLink(td.dataset.href);
      return;
    }
    select(+td.dataset.r, +td.dataset.c, { extend: e.shiftKey });
    scroller.focus({ preventScroll: true });
    if (td.dataset.href && (e.ctrlKey || e.metaKey)) ctx.openLink(td.dataset.href);
    else if (td.dataset.href && !e.shiftKey) ctx.toast('Ctrl+click to open this link in your browser.');
  });
  zoomEl.addEventListener('contextmenu', (e) => {
    const spot = e.target.closest('td[data-r], th[data-r], th[data-c]');
    if (!edit || !spot || e.target.closest('textarea')) return;
    e.preventDefault();
    if (edit.live && !edit.commit()) return;
    const g = range();
    const { r, c } = spot.dataset;
    const inside = (r === undefined || (+r >= g.r1 && +r <= g.r2)) && (c === undefined || (+c >= g.c1 && +c <= g.c2));
    const kind = spot.localName === 'td' ? null : c === undefined ? 'row' : 'col';
    if (!inside || (kind && whole !== kind)) { if (kind) spot.click(); else select(+r, +c); }
    const now = range();
    const rows = now.r2 - now.r1 + 1;
    const cols = now.c2 - now.c1 + 1;
    const many = (n, one) => (n === 1 ? one : `${n.toLocaleString()} ${one}s`);
    const rowItems = [['rowsAbove', `Insert ${many(rows, 'row')} above`], ['rowsBelow', `Insert ${many(rows, 'row')} below`], ['rowsDelete', `Delete ${many(rows, 'row')}`]];
    const colItems = [['colsLeft', `Insert ${many(cols, 'column')} to the left`], ['colsRight', `Insert ${many(cols, 'column')} to the right`], ['colsDelete', `Delete ${many(cols, 'column')}`]];
    popMenu(e.clientX, e.clientY, kind === 'row' ? rowItems : kind === 'col' ? colItems : [...rowItems, null, ...colItems], (name) => edit.command(name));
  });
  // Middle-click on a link would otherwise try to open it in a new window.
  zoomEl.addEventListener('auxclick', (e) => { if (e.target.closest('[data-href]')) e.preventDefault(); });

  scroller.addEventListener('keydown', (e) => {
    if (edit) {
      const took = edit.key(e);
      if (took) { if (took !== 'through') e.preventDefault(); return; }
    }
    const m = model();
    const vc = m.visibleCols;
    const ci = vc.indexOf(sel.c);
    const mod = e.ctrlKey || e.metaKey;
    if (mod && e.key.toLowerCase() === 'a') {
      e.preventDefault();
      anchor = { r: 0, c: vc[0] };
      select(Math.max(0, m.rows - 1), vc[Math.max(0, Math.min(vc.length - 1, m.cols - 1))], { extend: true });
      return;
    }
    if (e.key === 'Home') {
      e.preventDefault();
      select(mod ? 0 : sel.r, vc[0], { scroll: true, extend: e.shiftKey });
      return;
    }
    if (e.key === 'End' && mod) {
      e.preventDefault();
      select(Math.max(0, m.rows - 1), vc[Math.max(0, Math.min(vc.length - 1, m.cols - 1))], { scroll: true, extend: e.shiftKey });
      return;
    }
    const page = Math.max(5, Math.floor(scroller.clientHeight / (ROW_H * (zoom || 1))) - 2);
    const moves = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1], PageDown: [page, 0], PageUp: [-page, 0], Enter: [e.shiftKey ? -1 : 1, 0], Tab: [0, e.shiftKey ? -1 : 1] };
    const mv = moves[e.key];
    if (!mv) return;
    e.preventDefault();
    const extend = e.shiftKey && e.key.startsWith('Arrow');
    if (edit && !extend) sel = { ...anchor };
    const at = extend ? ci : vc.indexOf(sel.c);
    select(sel.r + mv[0], vc[Math.max(0, Math.min(vc.length - 1, at + mv[1]))], { scroll: true, extend });
  });

  // Ctrl+C copies the selected cells as tab-separated text (pastes into Excel or Sheets).
  function onCopy(e) {
    if (el.closest('[hidden], [inert]') || !el.isConnected) return;
    if (!el.contains(document.activeElement) && document.activeElement !== document.body) return;
    if (window.getSelection()?.toString()) return; // let normal text copy work
    const m = model();
    const g = range();
    const { text, capped } = rangeToTsv((r, c) => getCell(m, r, c), g.r1, g.c1, g.r2, g.c2, m.visibleCols);
    e.clipboardData.setData('text/plain', text);
    e.preventDefault();
    if (capped) ctx.toast('Copied the first 200,000 cells of the selection.');
    if (edit) {
      edit.remember(text);
      if (e.type === 'cut' && !capped) edit.clear();
    }
  }
  document.addEventListener('copy', onCopy);
  function onPaste(e) {
    if (el.closest('[hidden], [inert]') || !el.isConnected || edit.live) return;
    if (!el.contains(document.activeElement) && document.activeElement !== document.body) return;
    const text = e.clipboardData.getData('text/plain');
    e.preventDefault();
    if (text) edit.paste(text);
  }

  // Find searches the sheet models (current sheet first), so rows that are not drawn yet
  // still match. It stops after FIND_CAP matches.
  function runFind(q) {
    query = q;
    hitIndex = -1;
    activeHit = -1;
    const order = [active, ...sheets.map((_, i) => i).filter((i) => i !== active)];
    const res = q ? findCells(order, (i) => model(i), q) : { hits: [], capped: false };
    hits = res.hits;
    findCapped = res.capped;
    hitKeys = new Set(hits.filter((h) => h.s === active).map((h) => cellKey(h.r, h.c)));
    renderWindow(true);
    zoomEl.querySelectorAll('thead .find-cell').forEach((n) => n.classList.remove('find-cell', 'active'));
    if (thead) {
      for (const td of thead.querySelectorAll('td[data-r]')) {
        if (hitKeys.has(cellKey(+td.dataset.r, +td.dataset.c))) td.classList.add('find-cell');
      }
    }
    return hits.length;
  }

  function stepFind(dir) {
    if (!hits.length) return -1;
    hitIndex = (hitIndex + dir + hits.length) % hits.length;
    const h = hits[hitIndex];
    if (h.s !== active) showSheet(h.s);
    activeHit = cellKey(h.r, h.c);
    zoomEl.querySelector('.find-cell.active')?.classList.remove('active');
    select(h.r, h.c, { scroll: true });
    cellEl(h.r, h.c)?.classList.add('find-cell', 'active');
    return hitIndex;
  }

  // Printing draws the current sheet as one plain table (up to PRINT_ROWS rows), since
  // the on-screen grid only holds the rows near the viewport.
  function print() {
    const m = model();
    prepare(m);
    const last = Math.min(m.rows, PRINT_ROWS);
    const cols = m.visibleCols.filter((c) => c < Math.max(m.cols, 1));
    const { spans, covered } = windowMerges(m.merges, 0, last, cols, m.hiddenRows);
    let body = '';
    for (let r = 0; r < last; r++) {
      if (m.hiddenRows.has(r)) continue;
      body += '<tr>';
      for (const c of cols) {
        const key = cellKey(r, c);
        if (covered.has(key)) continue;
        const span = spans.get(key);
        const attrs = span ? `${span.rs > 1 ? ` rowspan="${span.rs}"` : ''}${span.cs > 1 ? ` colspan="${span.cs}"` : ''}` : '';
        const cell = span ? getCell(m, span.r, span.c) : getCell(m, r, c);
        body += cellHtml(cell, r, c, attrs, [], '');
      }
      body += '</tr>';
    }
    const host = document.createElement('div');
    host.className = 'print-sheet';
    const more = m.rows > last ? `<p class="print-note">Rows ${(last + 1).toLocaleString()} to ${m.rows.toLocaleString()} are not printed.</p>` : '';
    host.innerHTML = `<h1 class="print-title"></h1><table class="grid print-grid"><colgroup>${cols.map((c) => `<col style="width:${m.widths[c]}px">`).join('')}</colgroup><tbody>${body}</tbody></table>${more}`;
    host.querySelector('.print-title').textContent = m.name;
    for (const o of sheets[active].drawn || []) {
      if (!o.node || o.node.hidden || o.kind === 'shape') continue;
      const fig = document.createElement('div');
      fig.className = 'print-object';
      fig.style.width = o.node.style.width;
      fig.style.height = o.node.style.height;
      fig.innerHTML = o.node.innerHTML;
      host.append(fig);
    }
    document.body.append(host);
    document.body.classList.add('printing-sheet');
    const done = () => {
      host.remove();
      document.body.classList.remove('printing-sheet');
      window.removeEventListener('afterprint', done);
    };
    window.addEventListener('afterprint', done);
    window.print();
    setTimeout(done, 1000);
  }

  function statusText() {
    const m = model();
    const kind = isCsv ? note : `${isXls ? 'Excel 97-2003 workbook' : 'Excel workbook'} · ${sheets.length} sheet${sheets.length === 1 ? '' : 's'}`;
    const cut = m.colsCut ? ` (of ${m.colsCut.toLocaleString()})` : '';
    return `${kind} · ${m.rows.toLocaleString()} rows × ${m.cols.toLocaleString()}${cut} columns`;
  }

  if (ctx.edit) {
    if (isXls) throw new Error('Pitview can only edit the newer .xlsx format.');
    if (csv?.truncated) throw new Error('This CSV is too large to edit in Pitview.');
    const { createExcelEditor, csvShape } = await import('../edit/excel-edit.js');
    edit = await createExcelEditor({
      isCsv, sheets, hidden: [...hiddenSheets.values()], zip: draw?.zip, file, bar: valEl, cellStyle, model, range, refresh, place, move, selectRange, showBar, chartsTouched, goPlace, whole: () => whole,
      csv: csv && csvShape(file.data, csv.text, csv.delimiter), active: () => active, activeCell: focusCell, maxCols: MAX_COLS,
      focus: () => scroller.focus({ preventScroll: true }),
    }, ctx);
    if (csv) csv.text = '';
    document.addEventListener('cut', onCopy);
    document.addEventListener('paste', onPaste);
    if (ctx.recalc?.length) edit.recalcCells(ctx.recalc);
  }
  showSheet(0);

  return {
    ...(edit ? {
      place: whereNow, goPlace, clearRedo: edit.clearRedo,
      editing: true, tools: edit.tools, command: edit.command, toolbarState: edit.state, serialize: edit.serialize,
      focus: () => scroller.focus({ preventScroll: true }),
    } : { canEdit: !isXls && !csv?.truncated }),
    el,
    kind: isCsv ? 'csv' : isXls ? 'xls' : 'excel',
    get canUndo() { return !!edit?.canUndo(); },
    get canRedo() { return !!edit?.canRedo(); },
    get live() { return edit?.live; },
    get status() { return statusText(); },
    props,
    canPrint: true,
    print,
    getZoom: () => zoom,
    setZoom(z) { zoom = z; zoomEl.style.zoom = String(z); renderWindow(true); },
    fitZoom: () => 1,
    afterShow() { renderWindow(true); },
    find: runFind,
    findStep: stepFind,
    get findCapped() { return findCapped; },
    findCap: FIND_CAP,
    destroy() {
      ro.disconnect();
      cancelAnimationFrame(raf);
      drawToken++;
      for (const u of pictureUrls) URL.revokeObjectURL(u);
      for (const t of ['copy', 'cut']) document.removeEventListener(t, onCopy);
      document.removeEventListener('paste', onPaste);
    },
  };
}
