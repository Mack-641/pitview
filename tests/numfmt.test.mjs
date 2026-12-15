import test from 'node:test';
import assert from 'node:assert/strict';
import { formatValue, formatGeneral } from '../src/lib/numfmt.js';
import { parseCsv, detectDelimiter } from '../src/lib/csv.js';

test('general numbers', () => {
  assert.equal(formatGeneral(42), '42');
  assert.equal(formatGeneral(0.1 + 0.2), '0.3');
  assert.equal(formatValue(1234.5, 'General'), '1234.5');
});

test('fixed, thousands and percent', () => {
  assert.equal(formatValue(1234.567, '0.00'), '1234.57');
  assert.equal(formatValue(1234567.891, '#,##0.00'), '1,234,567.89');
  assert.equal(formatValue(1234567, '#,##0'), '1,234,567');
  assert.equal(formatValue(0.256, '0%'), '26%');
  assert.equal(formatValue(0.2567, '0.0%'), '25.7%');
  assert.equal(formatValue(-5, '0.00'), '-5.00');
  assert.equal(formatValue(-5, '0.00;(0.00)'), '(5.00)');
  assert.equal(formatValue(0, '0.00;-0.00;"-"'), '-');
  assert.equal(formatValue(12.5, '"R" #,##0.00'), 'R 12.50');
  assert.equal(formatValue(1500, '[$€-407] #,##0.00'), '€ 1,500.00');
  assert.equal(formatValue(1500, '#,##0.00 [$kr-41D]'), '1,500.00 kr');
  assert.equal(formatValue(0.5, '#.##'), '.5');
  assert.equal(formatValue(123456, '0.00E+00'), '1.23E+05');
});

test('dates', () => {
  const d = new Date(Date.UTC(2026, 11, 14, 17, 5, 9));
  assert.equal(formatValue(d, 'yyyy-mm-dd'), '2026-12-14');
  assert.equal(formatValue(d, 'dd/mm/yyyy'), '14/12/2026');
  assert.equal(formatValue(d, 'd mmm yyyy'), '14 Dec 2026');
  assert.equal(formatValue(d, 'hh:mm:ss'), '17:05:09');
  assert.equal(formatValue(d, 'h:mm AM/PM'), '5:05 PM');
  assert.equal(formatValue(d, 'dddd, mmmm d'), 'Monday, December 14');
  assert.equal(formatValue(46005, 'yyyy-mm-dd'), '2025-12-14');
});

test('csv', () => {
  const t = 'a,b,c\n1,"two, quoted","say ""hi"""\r\n3,,\n';
  assert.equal(detectDelimiter(t), ',');
  const { rows } = parseCsv(t);
  assert.deepEqual(rows, [['a', 'b', 'c'], ['1', 'two, quoted', 'say "hi"'], ['3', '', '']]);
  assert.equal(detectDelimiter('x;y;z\n1;2;3\n'), ';');
  assert.deepEqual(parseCsv('a\tb\n1\t2').rows, [['a', 'b'], ['1', '2']]);
});
