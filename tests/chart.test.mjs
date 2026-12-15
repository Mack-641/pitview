// Tests for chart reading and drawing, and for keeping drawings away from ExcelJS.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import { JSDOM } from 'jsdom';
import { parseChart, parseRef, chartSvg, niceScale } from '../src/lib/chart.js';
import { stripDrawingLinks, stripDrawings } from '../src/lib/xlsxsafe.js';
import { sheetParts, sheetObjects, resolvePath } from '../src/lib/ooxmldraw.js';

const { DOMParser } = new JSDOM('').window;
const parse = (s) => new DOMParser().parseFromString(s, 'application/xml');
const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

function chartXml(plot, extra = '') {
  return `<c:chartSpace ${C}><c:chart>${extra}<c:plotArea>${plot}</c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart></c:chartSpace>`;
}
const ser = (name, vals, cats) => `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>${name}</c:v></c:tx>`
  + (cats ? `<c:cat><c:strRef><c:f>Sheet1!$A$1:$A$${cats.length}</c:f><c:strCache><c:ptCount val="${cats.length}"/>${cats.map((c, i) => `<c:pt idx="${i}"><c:v>${c}</c:v></c:pt>`).join('')}</c:strCache></c:strRef></c:cat>` : '')
  + `<c:val><c:numRef><c:f>Sheet1!$B$1:$B$${vals.length}</c:f><c:numCache><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:val></c:ser>`;

test('parseRef reads sheet names and ranges', () => {
  assert.deepEqual(parseRef("'My sheet'!$A$2:$C$5"), { sheet: 'My sheet', r1: 1, c1: 0, r2: 4, c2: 2 });
  assert.deepEqual(parseRef('Data!B3'), { sheet: 'Data', r1: 2, c1: 1, r2: 2, c2: 1 });
  assert.equal(parseRef('not a ref'), null);
});

test('a bar chart is read from its cached values and drawn', () => {
  const m = parseChart(parse(chartXml(`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser('Walks', [3, 5, 8], ['Mon', 'Tue', 'Wed'])}</c:barChart><c:catAx/><c:valAx><c:majorGridlines/></c:valAx>`)));
  assert.equal(m.groups[0].type, 'bar');
  assert.deepEqual(m.groups[0].series[0].values, [3, 5, 8]);
  assert.deepEqual(m.groups[0].series[0].cats, ['Mon', 'Tue', 'Wed']);
  const svg = chartSvg(m, 400, 300);
  assert.match(svg, /^<svg /);
  assert.equal((svg.match(/<rect /g) || []).length >= 4, true); // background + 3 bars
  assert.doesNotMatch(svg, /NaN|undefined/);
});

test('charts with no saved values read the cells they point at', () => {
  const xml = chartXml('<c:lineChart><c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Sheet1!$B$1:$B$3</c:f></c:numRef></c:val></c:ser></c:lineChart>');
  const asked = [];
  const m = parseChart(parse(xml), { resolveRef: (f) => { asked.push(f); return [1, 2, 4]; } });
  assert.deepEqual(asked, ['Sheet1!$B$1:$B$3']);
  assert.deepEqual(m.groups[0].series[0].values, [1, 2, 4]);
});

test('unknown chart kinds draw a placeholder, and text is escaped', () => {
  const m = parseChart(parse(chartXml('<c:radarChart/>')));
  assert.equal(m.unsupported, 'Radar chart');
  assert.match(chartSvg(m, 300, 200), /Radar chart \(not shown in this version\)/);
  const evil = parseChart(parse(chartXml(`<c:pieChart>${ser('&lt;script&gt;x', [1, 2], ['&lt;b&gt;', 'b'])}</c:pieChart>`)));
  const svg = chartSvg(evil, 300, 200);
  assert.doesNotMatch(svg, /<script|<b>/);
});

test('huge charts are capped', () => {
  const vals = Array.from({ length: 20000 }, (_, i) => i);
  const m = parseChart(parse(chartXml(`<c:lineChart>${ser('Big', vals)}</c:lineChart>`)));
  assert.equal(m.groups[0].series[0].values.length, 5000);
  const svg = chartSvg(m, 1e9, -5);
  assert.match(svg, /width="4000" height="40"/);
});

test('niceScale picks round steps', () => {
  const s = niceScale(0, 97);
  assert.equal(s.min, 0);
  assert.equal(s.max >= 97, true);
  assert.equal([10, 20, 25, 50].includes(s.step), true);
});

test('drawing links are removed for ExcelJS and the parts can be put back', async () => {
  assert.equal(stripDrawingLinks('<sheetData/><drawing r:id="rId1"/><legacyDrawing r:id="rId2"/><pageMargins/>'), '<sheetData/><pageMargins/>');
  const zip = new JSZip();
  zip.file('xl/worksheets/sheet1.xml', '<worksheet><sheetData/><drawing r:id="rId1"/></worksheet>');
  zip.file('xl/drawings/drawing1.xml', '<wsDr/>');
  const res = await stripDrawings(zip);
  assert.equal(res.changed, 2);
  assert.equal(zip.file('xl/drawings/drawing1.xml'), null);
  res.restore();
  assert.equal(await zip.file('xl/drawings/drawing1.xml').async('string'), '<wsDr/>');
});

test('cell comments are unlinked before ExcelJS reads the file, then put back', async () => {
  const zip = new JSZip();
  const rels = '<Relationships><Relationship Id="rId2" Type="http://x/comments" Target="/xl/comments1.xml"/><Relationship Id="rId1" Type="http://x/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="rId3" Type="http://x/table" Target="../tables/table1.xml"/></Relationships>';
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', rels);
  zip.file('xl/drawings/vmlDrawing1.vml', '<xml/>');
  const res = await stripDrawings(zip);
  const out = await zip.file('xl/worksheets/_rels/sheet1.xml.rels').async('string');
  assert.doesNotMatch(out, /comments|vmlDrawing/);
  assert.match(out, /table1/);
  res.restore();
  assert.equal(await zip.file('xl/worksheets/_rels/sheet1.xml.rels').async('string'), rels);
});

test('links to table parts are removed, with or without content', () => {
  assert.equal(stripDrawingLinks('<a/><tableParts count="1"><tablePart r:id="rId1"/></tableParts><b/>'), '<a/><b/>');
  assert.equal(stripDrawingLinks('<a/><tableParts count="0"/><b/>'), '<a/><b/>');
});

test('resolvePath handles relative and absolute targets', () => {
  assert.equal(resolvePath('xl/worksheets/', '../drawings/drawing1.xml'), 'xl/drawings/drawing1.xml');
  assert.equal(resolvePath('xl/worksheets/', '/xl/drawings/drawing1.xml'), 'xl/drawings/drawing1.xml');
});

test('the sample workbooks place their charts on the right cells', async () => {
  for (const file of ['samples/sample.xlsx', 'samples/sample-charts-nocache.xlsx']) {
    if (!fs.existsSync(file)) continue;
    const zip = await JSZip.loadAsync(fs.readFileSync(file));
    const parts = await sheetParts(zip, parse);
    const objs = await sheetObjects(zip, parts.get('Budget'), parse);
    assert.equal(objs.length, 1, file);
    assert.equal(objs[0].kind, 'chart');
    assert.equal(objs[0].from.c, 6); // column G
    assert.equal(objs[0].from.r <= 2, true); // row 3 (LibreOffice re-anchors it to row 2 plus an offset)
  }
});
