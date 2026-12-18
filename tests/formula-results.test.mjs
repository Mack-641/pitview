// Tests for what a formula cell shows: the result saved in the file when there is one,
// and a result worked out from the whole workbook when there isn't.
import test from 'node:test';
import assert from 'node:assert/strict';
import { JSDOM } from 'jsdom';
import JSZip from 'jszip';
import ExcelJS from 'exceljs';

const { window } = new JSDOM('');
for (const k of ['DOMParser', 'XMLSerializer', 'document', 'Node']) globalThis[k] = window[k];
const { modelFromWorksheet } = await import('../src/viewers/excel.js');
const { calcMissing, keyOf, UNCALC } = await import('../src/lib/recalc.js');
const { CellError } = await import('../src/lib/formula.js');

// Writes a workbook to .xlsx bytes and reads it back, as opening a real file does.
async function roundTrip(build) {
  const wb = new ExcelJS.Workbook();
  build(wb);
  const bytes = await wb.xlsx.writeBuffer();
  const back = new ExcelJS.Workbook();
  await back.xlsx.load(bytes);
  return { wb: back, zip: await JSZip.loadAsync(bytes) };
}

function open(wb) {
  const sheets = wb.worksheets.map((ws) => ({ name: ws.name, ws }));
  calcMissing(sheets).forEach((found, i) => { sheets[i].calc = found; });
  const cell = (sheet, ref) => {
    const s = sheets.find((x) => x.name === sheet);
    s.model ??= modelFromWorksheet(s.ws, () => null, s.calc);
    const { row, col } = s.ws.getCell(ref);
    return s.model.data[row - 1]?.[col - 1];
  };
  return { sheets, cell };
}

function sample(wb) {
  const data = wb.addWorksheet('Data');
  [10, 20, 30, 40, 50].forEach((n, i) => { data.getCell(`A${i + 1}`).value = n; });
  data.getCell('A6').value = { formula: 'SUM(A1:A5)', result: 150 };            // saved result
  data.getCell('A7').value = { formula: 'SUM(A1:A5)' };                         // no saved result
  data.getCell('B1').value = { formula: 'A1/0' };
  data.getCell('B2').value = { formula: 'SOMEADDIN(A1)' };
  data.getCell('B3').value = { formula: 'B4+1' };
  data.getCell('B4').value = { formula: 'B3+1' };
  const rates = wb.addWorksheet('Tax Rates');
  rates.getCell('A1').value = 0.15;
  const sum = wb.addWorksheet('Summary');
  sum.getCell('A1').value = { formula: 'Data!A6*2', result: 300 };              // saved, cross-sheet
  sum.getCell('A2').value = { formula: 'SUM(Data!A1:A5)' };                     // unsaved, cross-sheet
  sum.getCell('A3').value = { formula: "A2*'Tax Rates'!A1" };                   // reads an unsaved formula
  sum.getCell('A3').numFmt = '0.00';
  sum.getCell('A4').value = { formula: 'Data!A7+A3+A1' };                       // unsaved and saved inputs mixed
  sum.getCell('A5').value = { formula: 'IF(A2>100,"over","under")' };
}

test('the test workbook really has formulas with and without a saved result', async () => {
  const { zip } = await roundTrip(sample);
  const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
  assert.match(xml, /<c r="A6"[^>]*><f>SUM\(A1:A5\)<\/f><v>150<\/v><\/c>/);
  assert.match(xml, /<c r="A7"[^>]*><f>SUM\(A1:A5\)<\/f><\/c>/);
});

test('a formula with a saved result shows that result, and keeps its formula for the formula bar', async () => {
  const { cell } = open((await roundTrip(sample)).wb);
  assert.deepEqual([cell('Data', 'A6').text, cell('Data', 'A6').formula, cell('Data', 'A6').kind], ['150', 'SUM(A1:A5)', 'n']);
  assert.deepEqual([cell('Summary', 'A1').text, cell('Summary', 'A1').formula], ['300', 'Data!A6*2']);
});

test('a saved result is shown as it is, not worked out again', async () => {
  const { sheets, cell } = open((await roundTrip((wb) => {
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.getCell('A2').value = { formula: 'SUM(A1:A1)', result: 99 };
    ws.getCell('A3').value = { formula: 'A2+1' };
  })).wb);
  assert.equal(cell('S', 'A2').text, '99');
  assert.equal(sheets[0].calc.has(keyOf(1, 0)), false);
  assert.equal(cell('S', 'A3').text, '100');
});

test('a formula with no saved result is worked out: SUM, other sheets, and chains', async () => {
  const { cell } = open((await roundTrip(sample)).wb);
  assert.equal(cell('Data', 'A7').text, '150');
  assert.equal(cell('Data', 'A7').formula, 'SUM(A1:A5)');
  assert.equal(cell('Data', 'A7').v, 150);
  assert.equal(cell('Summary', 'A2').text, '150');
  assert.equal(cell('Summary', 'A3').text, '22.50');
  assert.equal(cell('Summary', 'A4').text, '472.5');
  assert.equal(cell('Summary', 'A5').text, 'over');
  for (const ref of ['A2', 'A3', 'A4', 'A5']) assert.notEqual(cell('Summary', ref).kind, 'f');
});

test('errors show as errors; formulas that can\'t be worked out show a marker, not their text', async () => {
  const { sheets, cell } = open((await roundTrip(sample)).wb);
  assert.ok(sheets[0].calc.get(keyOf(0, 1)) instanceof CellError);
  assert.equal(cell('Data', 'B1').text, '#DIV/0!');
  assert.equal(UNCALC, '#?');
  // The formula stays on the cell for the formula bar and the tooltip.
  assert.deepEqual({ ...cell('Data', 'B2'), css: undefined, wrap: undefined }, { text: UNCALC, formula: 'SOMEADDIN(A1)', link: null, kind: 'f', css: undefined, wrap: undefined });
  // Two formulas that read each other.
  assert.deepEqual([cell('Data', 'B3').text, cell('Data', 'B3').formula, cell('Data', 'B3').kind], [UNCALC, 'B4+1', 'f']);
  assert.deepEqual([cell('Data', 'B4').text, cell('Data', 'B4').kind], [UNCALC, 'f']);
});

test('a long chain of unsaved formulas is worked out without running out of stack', async () => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('S');
  const n = 30000;
  ws.getCell('A1').value = 1;
  // Bottom to top, so each one is met before the one it reads.
  for (let r = n; r >= 2; r--) ws.getCell(`A${r}`).value = { formula: `A${r - 1}+1` };
  ws.getCell('B1').value = { formula: `SUM(A1:A${n})` };
  const [found] = calcMissing([{ name: 'S', ws }], { budget: 60000 });
  assert.equal(found.get(keyOf(n - 1, 0)), n);
  assert.equal(found.get(keyOf(0, 1)), (n * (n + 1)) / 2);
});
