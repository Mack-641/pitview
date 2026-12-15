// Tests for saving Excel and CSV edits, and for working out formulas.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { JSDOM } from 'jsdom';
import JSZip from 'jszip';

const { window } = new JSDOM('');
for (const k of ['DOMParser', 'XMLSerializer', 'document', 'Node']) globalThis[k] = window[k];
const { csvBytes, csvShape, readTyped } = await import('../src/edit/excel-edit.js');
const { patchWorkbook, shiftFormula } = await import('../src/edit/xlsx-patch.js');
const { parseCsv, decodeText } = await import('../src/lib/csv.js');
const { parseFormula, evaluate, formulaForFile, CellError, Unsupported } = await import('../src/lib/formula.js');

// ---------- CSV ----------
function openCsv(bytes) {
  const buffer = Uint8Array.from(typeof bytes === 'string' ? Buffer.from(bytes) : bytes).buffer;
  const text = decodeText(buffer);
  const { rows, delimiter } = parseCsv(text);
  const index = new Map(rows.map((r, i) => [r, i]));
  return { rows, save: () => Buffer.from(csvBytes(rows, csvShape(buffer, text, delimiter), { buffer, index })) };
}

test('an unedited CSV is written back byte for byte', () => {
  for (const s of ['a,b\r\n1,2\r\n', '"a","b"\n"1",""\n', 'a;b\n1;"x;y"\n\n', 'a,b\r1,2', '﻿a,b\n1,2\n', '']) {
    const d = openCsv(s);
    if (s) assert.equal(d.save().toString(), s);
  }
  const utf16 = Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from('a,"b"\r\né,2\r\n', 'utf16le')]);
  assert.deepEqual(openCsv(utf16).save(), utf16);
  const ansi = Buffer.from([0x61, 0x2c, 0xe9, 0x0a]);
  assert.deepEqual(openCsv(ansi).save(), ansi);
});

test('only the edited CSV row is rewritten, in the file\'s own quoting style', () => {
  const d = openCsv('name,note\n"Rex","good"\n"Bo",""\nplain,"q"\n');
  d.rows[1][1] = 'say "hi"';
  d.rows[3][0] = 'a,b';
  assert.equal(d.save().toString(), 'name,note\n"Rex","say ""hi"""\n"Bo",""\n"a,b",q\n');
});

test('CSV rows can be added and deleted, keeping the file\'s ending', () => {
  const d = openCsv('a,b\r\n1,2\r\n3,4');
  d.rows.push(['5', '6']);
  assert.equal(d.save().toString(), 'a,b\r\n1,2\r\n3,4\r\n5,6');
  d.rows.length = 2;
  assert.equal(d.save().toString(), 'a,b\r\n1,2');
});

// ---------- Typing ----------
test('typed text becomes the value Excel would store', () => {
  assert.deepEqual(readTyped('12'), { value: 12 });
  assert.equal(readTyped('15%').value, 0.15);
  assert.equal(readTyped('TRUE').value, true);
  assert.equal(readTyped('2026-12-15').value, 46371);
  assert.equal(readTyped('2026-13-45').value, '2026-13-45');
  assert.equal(readTyped('0823456789012345678').value, '0823456789012345678');
  assert.equal(readTyped('12', { asText: true }).value, '12');
});

// ---------- Formulas ----------
const grid = [[1, 2, 'x'], [3, 4, 'y'], [null, true, 'x']];
const calc = (f) => evaluate(parseFormula(f), { sheet: 0, r: 9, c: 9, bounds: () => ({ rows: 3 }), get: (_, r, c) => grid[r]?.[c] ?? null });

test('formulas give Excel\'s answers', () => {
  const want = {
    '1+2*3': 7, '-2^2': 4, '2^3^2': 64, '"a"&1': 'a1', '50%': 0.5, 'SUM(A1:B3)': 10, 'AVERAGE(A1:A3)': 2, 'COUNT(A1:C3)': 4, 'COUNTA(A1:C3)': 8,
    'IF(A1>0,"yes","no")': 'yes', 'SUMIF(C1:C3,"x",A1:A3)': 1, 'COUNTIF(A1:B2,">=2")': 3, 'VLOOKUP(3,A1:C2,3,FALSE)': 'y', 'IFERROR(1/0,"n/a")': 'n/a', 'ROUND(2.5,0)': 3, 'ROUND(-2.5,0)': -3, 'MAX(A:A)': 3,
  };
  for (const [f, v] of Object.entries(want)) assert.equal(calc(f), v, f);
  assert.ok(calc('1/0') instanceof CellError);
  assert.throws(() => calc('INDIRECT("A1")'), Unsupported);
});

test('a reference that was deleted on another sheet reads as #REF!', () => {
  assert.equal(evaluate(parseFormula("SUM('My Data'!#REF!)"), { sheet: 0, r: 0, c: 0, bounds: () => ({ rows: 1 }), get: () => 1 }).code, '#REF!');
});

test('formulas Pitview cannot check are refused, never written broken', () => {
  for (const f of ['=SUM(A1', '=1+', '=SUM(A1))', '=Nope!A1', '=IF()']) assert.throws(() => formulaForFile(f, { sheets: ['Sheet1'], names: [] }), undefined, f);
  assert.equal(formulaForFile('=SUM(A1;B1)', { sheets: [], names: [] }).text, 'SUM(A1,B1)');
});

test('copied formulas shift their relative references only', () => {
  assert.equal(shiftFormula('A1+$B$1+C$2+"A1"', 1, 1), 'B2+$B$1+D$2+"A1"');
});

// ---------- Workbooks ----------
test('editing the sample workbook changes only the cells asked for', async () => {
  const file = 'samples/sample.xlsx';
  if (!fs.existsSync(file)) return;
  const data = fs.readFileSync(file);
  const out = await JSZip.loadAsync(await patchWorkbook(await JSZip.loadAsync(data), [{
    name: 'Budget', part: 'xl/worksheets/sheet1.xml', cells: [{ r: 3, c: 2, value: 1 }, { r: 19, c: 1, value: ' <b>&' }, { r: 20, c: 0, formula: 'SUM(C4:C5)', result: 4201 }],
  }]));
  const was = await JSZip.loadAsync(data);
  for (const n of Object.keys(was.files)) {
    if (was.files[n].dir || /sheet1\.xml$|workbook\.xml|calcChain|Content_Types|charts\/chart/.test(n)) continue;
    assert.deepEqual(await out.file(n).async('uint8array'), await was.file(n).async('uint8array'), n);
  }
  // The chart of these cells forgets its stored copy of them, so it can't show old numbers.
  const chart = await out.file('xl/charts/chart1.xml').async('string');
  assert.match(chart, /\$C\$4/);
  assert.doesNotMatch(chart, /<c:v>9500</);
  const doc = new window.DOMParser().parseFromString(await out.file('xl/worksheets/sheet1.xml').async('string'), 'application/xml');
  const cell = (ref) => Array.from(doc.getElementsByTagName('c')).find((c) => c.getAttribute('r') === ref);
  assert.equal(cell('C4').textContent, '1');
  assert.equal(cell('B20').textContent, ' <b>&');
  assert.equal(cell('A21').getElementsByTagName('f')[0].textContent, 'SUM(C4:C5)');
  const order = Array.from(doc.getElementsByTagName('row')).map((x) => +x.getAttribute('r'));
  assert.deepEqual(order, [...order].sort((a, b) => a - b));
});
