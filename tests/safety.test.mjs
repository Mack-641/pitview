// Tests for the hostile-file guards and the windowed grid helpers.
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { checkZip, checkFile, isOleFile, FileCheckError } from '../src/lib/filecheck.js';
import { clampMerges, sanitizeWorkbook, unprefix, colIndex, colName } from '../src/lib/xlsxsafe.js';
import { buildPrefix, rowAt, windowMerges, findCells, rangeToTsv, cellKey } from '../src/lib/gridwin.js';
import { parseCsv } from '../src/lib/csv.js';
import { formatValue } from '../src/lib/numfmt.js';

globalThis.window = globalThis.window || {};
const { samePath } = await import('../src/platform.js');

// A zip with only a central directory: each entry declares the sizes we give it.
function fakeZip(entries, opts = {}) {
  const parts = [];
  for (const e of entries) {
    const name = new TextEncoder().encode(e.name);
    const h = new DataView(new ArrayBuffer(46));
    h.setUint32(0, 0x02014b50, true);
    h.setUint32(20, e.compressed, true);
    h.setUint32(24, e.size, true);
    h.setUint16(28, name.length, true);
    parts.push(new Uint8Array(h.buffer), name);
  }
  const cdSize = parts.reduce((a, p) => a + p.length, 0);
  const eocd = new DataView(new ArrayBuffer(22));
  eocd.setUint32(0, 0x06054b50, true);
  eocd.setUint16(10, opts.count ?? entries.length, true);
  eocd.setUint32(12, cdSize, true);
  eocd.setUint32(16, opts.offset ?? 2, true);
  const out = new Uint8Array(2 + cdSize + 22);
  out[0] = 0x50; out[1] = 0x4b;
  let p = 2;
  for (const part of parts) { out.set(part, p); p += part.length; }
  out.set(new Uint8Array(eocd.buffer), p);
  return out;
}

const codeOf = (fn) => { try { fn(); return null; } catch (e) { assert.ok(e instanceof FileCheckError, e.message); return e.code; } };

test('a real small workbook passes the zip check', async () => {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types/>');
  zip.file('xl/workbook.xml', '<workbook/>');
  const buf = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  const res = checkZip(buf);
  assert.ok(res.entries.some((e) => e.name === 'xl/workbook.xml'));
  const again = checkFile(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength), 'excel');
  assert.equal(again.entries.length, res.entries.length);
});

test('a real zip bomb is refused before it is unpacked', async () => {
  const zip = new JSZip();
  zip.file('word/document.xml', new Uint8Array(60 * 1024 * 1024)); // 60 MB of zeros, ~60 KB packed
  const buf = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  assert.ok(buf.length < 1024 * 1024);
  assert.equal(codeOf(() => checkZip(buf)), 'ratio');
});

test('declared sizes over the limits are refused', () => {
  assert.equal(codeOf(() => checkZip(fakeZip([{ name: 'xl/worksheets/sheet1.xml', size: 300e6, compressed: 3e6 }]))), 'part-too-big');
  const many = Array.from({ length: 8 }, (_, i) => ({ name: `ppt/media/image${i}.png`, size: 150e6, compressed: 150e6 }));
  assert.equal(codeOf(() => checkZip(fakeZip(many))), 'total-too-big');
  assert.equal(codeOf(() => checkZip(fakeZip([{ name: 'a.xml', size: 0xffffffff, compressed: 10 }]))), 'zip64');
  assert.equal(codeOf(() => checkZip(fakeZip([], { count: 0xffff }))), 'zip64');
  assert.equal(codeOf(() => checkZip(fakeZip([], { count: 20001 }))), 'too-many');
  assert.equal(codeOf(() => checkZip(fakeZip([{ name: 'a.xml', size: 10, compressed: 10 }], { offset: 9999 }))), 'corrupt');
});

test('pictures may be big, XML parts may not', () => {
  assert.equal(codeOf(() => checkZip(fakeZip([{ name: 'word/media/photo.jpg', size: 300e6, compressed: 290e6 }]))), null);
});

test('old binary and password-protected files get their own message', () => {
  const ole = new Uint8Array(512); ole.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  assert.ok(isOleFile(ole));
  assert.equal(codeOf(() => checkFile(ole.buffer, 'word')), 'corrupt');
  assert.equal(codeOf(() => checkFile(new TextEncoder().encode('hello world, not a zip').buffer, 'ppt')), 'not-zip');
  assert.equal(checkFile(new TextEncoder().encode('a,b\n1,2').buffer, 'csv'), null);
});

test('column letters round trip', () => {
  assert.equal(colIndex('A'), 1);
  assert.equal(colIndex('ZZ'), 702);
  assert.equal(colIndex('XFD'), 16384);
  for (const n of [1, 26, 27, 702, 703, 16384]) assert.equal(colIndex(colName(n)), n);
});

test('a whole-sheet merge is cut down to the used area', () => {
  const xml = '<worksheet><dimension ref="A1:C10"/><sheetData><row r="10"/></sheetData><mergeCells><mergeCell ref="A1:XFD1048576"/></mergeCells></worksheet>';
  const res = clampMerges(xml);
  assert.equal(res.clamped, 1);
  assert.match(res.xml, /<mergeCell ref="A1:C10"\/>/);
});

test('too many merges are dropped and ordinary merges are left alone', () => {
  const cells = Array.from({ length: 12000 }, (_, i) => `<mergeCell ref="A${i * 2 + 1}:B${i * 2 + 2}"/>`).join('');
  const xml = `<worksheet><dimension ref="A1:B24000"/><mergeCells>${cells}</mergeCells></worksheet>`;
  const res = clampMerges(xml);
  assert.equal(res.dropped, 2000);
  assert.equal(res.clamped, 0);
  const plain = '<worksheet><dimension ref="A1:D4"/><mergeCells><mergeCell ref="B2:C3"/></mergeCells></worksheet>';
  assert.equal(clampMerges(plain).xml, plain);
});

test('workbooks with prefixed tags are rewritten to plain ones', async () => {
  const zip = new JSZip();
  const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  zip.file('xl/workbook.xml', `<?xml version="1.0"?><x:workbook xmlns:x="${ns}"><x:sheets><x:sheet name="x:y" r:id="a" xmlns:r="urn:r"/></x:sheets></x:workbook>`);
  zip.file('xl/styles.xml', `<styleSheet xmlns="${ns}"/>`);
  assert.equal(await unprefix(zip), 1);
  assert.equal(await zip.file('xl/workbook.xml').async('string'), `<?xml version="1.0"?><workbook xmlns="${ns}"><sheets><sheet name="x:y" r:id="a" xmlns:r="urn:r"/></sheets></workbook>`);
});

test('sanitizeWorkbook rewrites only the sheets that need it', async () => {
  const zip = new JSZip();
  zip.file('xl/worksheets/sheet1.xml', '<worksheet><dimension ref="A1:B2"/><mergeCells><mergeCell ref="A1:XFD1048576"/></mergeCells></worksheet>');
  zip.file('xl/worksheets/sheet2.xml', '<worksheet><dimension ref="A1:B2"/></worksheet>');
  assert.equal(await sanitizeWorkbook(zip), 1);
  assert.match(await zip.file('xl/worksheets/sheet1.xml').async('string'), /ref="A1:B2"/);
});

test('row lookup by height', () => {
  const P = buildPrefix(5, (r) => (r === 2 ? 50 : 20));
  assert.deepEqual(Array.from(P), [0, 20, 40, 90, 110, 130]);
  assert.equal(rowAt(P, 0), 0);
  assert.equal(rowAt(P, 39), 1);
  assert.equal(rowAt(P, 40), 2);
  assert.equal(rowAt(P, 89), 2);
  assert.equal(rowAt(P, 1e9), 4);
  const big = buildPrefix(1_000_000, () => 20);
  assert.equal(rowAt(big, 20 * 765432 + 5), 765432);
});

test('merges are worked out only for the rows on screen', () => {
  const cols = [0, 1, 2, 3];
  const merges = [{ r1: 0, c1: 0, r2: 999_999, c2: 3 }];
  const t = performance.now();
  const { spans, covered } = windowMerges(merges, 500, 560, cols, new Set());
  assert.ok(performance.now() - t < 200);
  assert.deepEqual(spans.get(cellKey(500, 0)), { rs: 60, cs: 4, r: 0, c: 0 });
  assert.equal(covered.size, 60 * 4 - 1);
  const capped = windowMerges(merges, 0, 1_000_000, cols, new Set(), 1000);
  assert.ok(capped.covered.size <= 1000);
});

test('find stops at its cap', () => {
  const data = Array.from({ length: 100 }, () => ['x', 'x', 'x']);
  const sheet = { data, cellOf: (row, c) => ({ text: row[c] }) };
  const res = findCells([0], () => sheet, 'X', 50);
  assert.equal(res.hits.length, 50);
  assert.ok(res.capped);
  assert.equal(findCells([0], () => sheet, 'y').hits.length, 0);
});

test('copy gives tab-separated text, quoting where needed', () => {
  const grid = [[{ text: 'a' }, { text: 'b\tc' }], [{ text: 'say "hi"\nok' }, { text: '1', kind: 'f' }]];
  const get = (r, c) => grid[r]?.[c];
  const res = rangeToTsv(get, 0, 0, 1, 1, [0, 1]);
  assert.equal(res.text, 'a\t"b\tc"\r\n"say ""hi""\nok"\t');
  assert.equal(res.capped, false);
  assert.ok(rangeToTsv(get, 0, 0, 1, 1, [0, 1], 2).capped);
});

test('a large CSV parses fast and stops at the row cap', () => {
  const line = 'id,name,amount,date\n';
  const text = line + Array.from({ length: 200_000 }, (_, i) => `${i},Row ${i},${i * 1.5},2026-12-14`).join('\n');
  const t = performance.now();
  const all = parseCsv(text);
  assert.ok(performance.now() - t < 3000);
  assert.equal(all.rows.length, 200_001);
  assert.equal(all.truncated, false);
  const cut = parseCsv(text, ',', 1000);
  assert.equal(cut.rows.length, 1000);
  assert.equal(cut.reason, 'rows');
  const cells = parseCsv(text, ',', 1e6, 4000);
  assert.ok(cells.truncated);
  assert.equal(cells.reason, 'cells');
});

test('CSV edge cases', () => {
  assert.deepEqual(parseCsv('a,"b,""c"""\n', ',').rows, [['a', 'b,"c"']]);
  assert.deepEqual(parseCsv('a,b,\n', ',').rows, [['a', 'b', '']]);
  assert.deepEqual(parseCsv('a;b\r\n1;2', ';').rows, [['a', 'b'], ['1', '2']]);
});

test('elapsed time and fraction formats', () => {
  assert.equal(formatValue(1.5, '[h]:mm'), '36:00');
  assert.equal(formatValue(0.5, '[h]:mm:ss'), '12:00:00');
  assert.equal(formatValue(2.25, '[h]'), '54');
  assert.equal(formatValue(1 / 24, '[m]:ss'), '60:00');
  assert.equal(formatValue(1.25, '# ?/?'), '1 1/4');
  assert.equal(formatValue(0.3333, '?/?'), '1/3');
  assert.equal(formatValue(0.75, '# ??/??'), '3/4');
  assert.equal(formatValue(-1.5, '# ?/?'), '-1 1/2');
  assert.equal(formatValue(3, '# ?/?'), '3');
});

test('paths compare the way the operating system does', () => {
  assert.ok(samePath('C:\\Docs\\a.xlsx', 'c:\\docs\\A.xlsx'));
  assert.ok(samePath('C:/Docs/a.xlsx', 'C:\\Docs\\a.xlsx'));
  assert.ok(samePath('\\\\server\\Share\\a.docx', '\\\\SERVER\\share\\a.docx'));
  assert.ok(!samePath('/home/mack/a.xlsx', '/home/mack/A.xlsx'));
});

test('overlapping merges keep the smaller range', () => {
  const xml = '<worksheet><dimension ref="A1:E13"/><mergeCells count="2"><mergeCell ref="A1:XFD1048576"/><mergeCell ref="B2:C3"/></mergeCells></worksheet>';
  const res = clampMerges(xml);
  assert.equal(res.dropped, 1);
  assert.match(res.xml, /<mergeCells count="1"><mergeCell ref="B2:C3"\/><\/mergeCells>/);
});
