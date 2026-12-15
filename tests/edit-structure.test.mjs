// Tests for adding and deleting whole rows and columns in a workbook.
import test from 'node:test';
import assert from 'node:assert/strict';
import { JSDOM } from 'jsdom';
import JSZip from 'jszip';

const { window } = new JSDOM('');
for (const k of ['DOMParser', 'XMLSerializer', 'document', 'Node']) globalThis[k] = window[k];
const { moveRefs, shiftFormula } = await import('../src/lib/refs.js');
const { restructure } = await import('../src/edit/xlsx-structure.js');

const ins = (axis, at, n = 1) => ({ axis, at, n, del: false });
const del = (axis, at, n = 1) => ({ axis, at, n, del: true });

// ---------- Formulas ----------
test('references past the change move, whether or not they have $', () => {
  const f = (text, op) => moveRefs(text, op, 'Data', 'Data');
  assert.equal(f('A1+A5+$A$5', ins('row', 2)), 'A1+A6+$A$6');
  assert.equal(f('SUM(A1:A10)', ins('row', 4, 3)), 'SUM(A1:A13)');
  assert.equal(f('SUM(A1:A10)', ins('row', 10)), 'SUM(A1:A10)');
  assert.equal(f('SUM(A1:A10)', del('row', 0, 2)), 'SUM(A1:A8)');
  assert.equal(f('SUM(A1:A10)', del('row', 8, 5)), 'SUM(A1:A8)');
  assert.equal(f('A5*2', del('row', 4)), '#REF!*2');
  assert.equal(f('SUM(B2:B3)+C1', del('row', 1, 2)), 'SUM(#REF!)+C1');
  assert.equal(f('SUM(A:C)+SUM(2:4)', ins('col', 1)), 'SUM(A:D)+SUM(2:4)');
  assert.equal(f('SUM(A:C)+SUM(2:4)', ins('row', 1)), 'SUM(A:C)+SUM(3:5)');
  assert.equal(f('SUM(B9:B2)', ins('row', 3)), 'SUM(B10:B2)');
  assert.equal(f('A1:A1048576', del('row', 3)), 'A1:A1048576');
});

test('text, names, numbers, table columns and functions are left alone', () => {
  for (const s of ['"A5"&"it""s A5"', 'Table1[Q5]', 'Table1[[#This Row],[A5]]', '1E10', 'LOG10(2)', 'Rate_A5', 'A5.x', '#REF!+#N/A', "Table1[it'[s A5]"]) {
    assert.equal(moveRefs(s, ins('row', 0), 'Data', 'Data'), s, s);
    assert.equal(shiftFormula(s, 1, 1), s, s);
  }
});

test('only references to the changed sheet move', () => {
  const f = (text, name = 'My Data') => moveRefs(text, ins('row', 0), name, 'Other');
  assert.equal(f("A1+'My Data'!A1+Data!A1"), "A1+'My Data'!A2+Data!A1");
  assert.equal(f("'my data'!$B$2:$B$9"), "'my data'!$B$3:$B$10");
  assert.equal(f("'Rex''s'!A1", "Rex's"), "'Rex''s'!A2");
  assert.equal(f('[1]Data!A1', 'Data'), '[1]Data!A1');
  assert.equal(moveRefs("'My Data'!A1", del('row', 0), 'My Data', null), "'My Data'!#REF!");
});

// ---------- Whole files ----------
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels = (...list) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
function book({ rows = '', tail = '', head = '', sheet2 = '', names = '', sheetRels = [], files = {} }) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/calcChain.xml" ContentType="x"/></Types>');
  zip.file('_rels/.rels', rels(['rId1', 'officeDocument', 'xl/workbook.xml']));
  zip.file('xl/workbook.xml', `<workbook ${NS}><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId2"/></sheets>${names ? `<definedNames>${names}</definedNames>` : ''}</workbook>`);
  zip.file('xl/_rels/workbook.xml.rels', rels(['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'worksheet', 'worksheets/sheet2.xml'], ['rId3', 'calcChain', 'calcChain.xml']));
  zip.file('xl/calcChain.xml', '<calcChain/>');
  zip.file('xl/worksheets/sheet1.xml', `<worksheet ${NS}>${head}<sheetData>${rows}</sheetData>${tail}</worksheet>`);
  zip.file('xl/worksheets/sheet2.xml', `<worksheet ${NS}><sheetData>${sheet2}</sheetData></worksheet>`);
  if (sheetRels.length) zip.file('xl/worksheets/_rels/sheet1.xml.rels', rels(...sheetRels));
  for (const [k, v] of Object.entries(files)) zip.file(k, v);
  return zip;
}
const read = async (zip, part = 'xl/worksheets/sheet1.xml') => (await zip.file(part).async('string')).replace(/ xmlns(:\w+)?="[^"]*"/g, '').replace(/^<\?xml[^>]*\?>\s*/, '');
const body = async (zip, part) => /<sheetData>([\s\S]*)<\/sheetData>/.exec(await read(zip, part))[1];

test('inserting a row moves cells and formulas and copies the look of the row above', async () => {
  const zip = book({
    rows: '<row r="1" ht="30" customHeight="1"><c r="A1" s="4"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><f>SUM(A1:A2)</f><v>3</v></c></row>',
    sheet2: '<row r="1"><c r="A1"><f>Data!A3</f><v>3</v></c><c r="B1"><f>A3</f></c></row>',
    names: '<definedName name="Total">Data!$A$3</definedName>',
  });
  const changed = await restructure(zip, 'Data', [ins('row', 1)]);
  assert.equal(await body(zip), '<row r="1" ht="30" customHeight="1"><c r="A1" s="4"><v>1</v></c></row><row r="2" ht="30" customHeight="1"><c r="A2" s="4"/></row><row r="3"><c r="A3"><v>2</v></c></row><row r="4"><c r="A4"><f>SUM(A1:A3)</f><v>3</v></c></row>');
  assert.equal(await body(zip, 'xl/worksheets/sheet2.xml'), '<row r="1"><c r="A1"><f>Data!A4</f><v>3</v></c><c r="B1"><f>A3</f></c></row>');
  const wb = await read(zip, 'xl/workbook.xml');
  assert.match(wb, /Data!\$A\$4/);
  assert.match(wb, /fullCalcOnLoad="1"/);
  assert.equal(zip.file('xl/calcChain.xml'), null);
  assert.deepEqual(changed, [{ name: 'Data', r: 3, c: 0 }, { name: 'Other', r: 0, c: 0 }]);
});

test('cells with no address of their own are counted, and shared formulas stay right', async () => {
  const zip = book({ rows: '<row><c><v>1</v></c><c><f t="shared" si="0" ref="B1:B3">A1*2</f></c></row><row><c><v>2</v></c><c><f t="shared" si="0"/></c></row><row><c><v>3</v></c><c><f t="shared" si="0"/></c></row>' });
  await restructure(zip, 'Data', [del('row', 0)]);
  assert.equal(await body(zip), '<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*2</f></c></row><row r="2"><c r="A2"><v>3</v></c><c r="B2"><f>A2*2</f></c></row>');
});

test('columns move widths, merges, filters, rules, lists, links and breaks', async () => {
  const x14 = '<extLst><ext uri="x"><x14:dataValidations xmlns:x14="a" xmlns:xm="b" count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>Data!$C$1:$C$3</xm:f></x14:formula1><xm:sqref>C5</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>';
  const make = () => book({
    head: '<dimension ref="A1:C2"/><cols><col min="1" max="1" width="20"/><col min="2" max="3" width="9"/></cols>',
    rows: '<row r="1" spans="1:3"><c r="A1" s="2"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row>',
    tail: '<autoFilter ref="A1:C9"/><mergeCells count="2"><mergeCell ref="A3:C3"/><mergeCell ref="B4:B5"/></mergeCells>'
      + '<conditionalFormatting sqref="B1:B9 C1 A5"><cfRule type="expression"><formula>B1&gt;$C1</formula></cfRule></conditionalFormatting>'
      + '<dataValidations count="1"><dataValidation type="list" sqref="C2"><formula1>$B$1:$B$3</formula1></dataValidation></dataValidations>'
      + '<hyperlinks><hyperlink ref="C1" location="A1"/></hyperlinks><colBreaks count="1" manualBreakCount="1"><brk id="2" man="1"/></colBreaks>' + x14,
  });
  let zip = make();
  await restructure(zip, 'Data', [ins('col', 1)]);
  let xml = await read(zip);
  for (const want of ['<dimension ref="A1:D1"/>', '<col min="1" max="2" width="20"/><col min="3" max="4" width="9"/>', '<row r="1"><c r="A1" s="2"><v>1</v></c><c r="B1" s="2"/><c r="C1"><v>2</v></c><c r="D1"><v>3</v></c></row>',
    'autoFilter ref="A1:D9"', 'ref="A3:D3"', 'ref="C4:C5"', 'sqref="C1:C9 D1 A5:B5"', 'C1&gt;$D1', 'sqref="D2"', '<formula1>$C$1:$C$3</formula1>', 'hyperlink ref="D1" location="A1"', 'brk id="3"',
    '<xm:f>Data!$D$1:$D$3</xm:f>', '<xm:sqref>D5</xm:sqref>']) assert.ok(xml.includes(want), `${want}\n${xml}`);
  zip = make();
  await restructure(zip, 'Data', [del('col', 1, 2)]);
  xml = await read(zip);
  assert.match(xml, /conditionalFormatting sqref="A5"/);
  for (const gone of ['mergeCell', 'dataValidation', 'hyperlink']) assert.ok(!xml.includes(gone), gone);
  assert.match(xml, /<col min="1" max="1" width="20"\/><\/cols>/);
});

test('a merged heading keeps its text when its first row goes', async () => {
  const zip = book({ rows: '<row r="1"><c r="A1" t="str" s="3"><v>Title</v></c></row><row r="2"><c r="A2" s="1"/></row><row r="3"><c r="A3"><v>9</v></c></row>', tail: '<mergeCells count="1"><mergeCell ref="A1:B3"/></mergeCells>' });
  await restructure(zip, 'Data', [del('row', 0)]);
  assert.match(await body(zip), /^<row r="1"><c r="A1" s="3" t="str"><v>Title<\/v><\/c><\/row>/);
  assert.match(await read(zip), /mergeCell ref="A1:B2"/);
});

test('a rule written for a deleted first cell is rewritten for the next one', async () => {
  const zip = book({ tail: '<conditionalFormatting sqref="B2:B9"><cfRule type="expression"><formula>A2&gt;$D$20</formula></cfRule></conditionalFormatting>' });
  await restructure(zip, 'Data', [del('row', 1)]);
  assert.match(await read(zip), /sqref="B2:B8"><cfRule type="expression"><formula>A2&gt;\$D\$19</);
});

const TABLE = (cols, extra = '') => `<table ${NS} id="1" name="Sales" displayName="Sales" ref="A1:C4"${extra}><autoFilter ref="A1:C4"/><tableColumns count="3">${cols}</tableColumns></table>`;
const COLS = '<tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/><tableColumn id="3" name="Column1"/>';
const tableBook = (over = {}) => book({
  rows: '<row r="1"><c r="A1" t="str"><v>Item</v></c><c r="B1" t="str"><v>Qty</v></c><c r="C1" t="str"><v>Column1</v></c></row><row r="2"><c r="A2"><v>1</v></c></row>',
  sheetRels: [['rId1', 'table', '../tables/table1.xml']], files: { 'xl/tables/table1.xml': TABLE(COLS) }, ...over,
});

test('tables grow, get named columns, and refuse to lose their heading', async () => {
  const zip = tableBook();
  await restructure(zip, 'Data', [ins('row', 2, 2), ins('col', 1)]);
  const xml = await read(zip, 'xl/tables/table1.xml');
  assert.match(xml, /ref="A1:D6"/);
  assert.match(xml, /count="4"><tableColumn id="1" name="Item"\/><tableColumn id="4" name="Column2"\/><tableColumn id="2" name="Qty"\/>/);
  assert.match(await body(zip), /<c r="B1" t="inlineStr"><is><t>Column2<\/t><\/is><\/c>/);
  await assert.rejects(restructure(tableBook(), 'Data', [del('row', 0)]), /heading/);
  await assert.rejects(restructure(tableBook(), 'Data', [del('row', 1, 3)]), /every row/);
  await assert.rejects(restructure(tableBook(), 'Data', [del('col', 0, 3)]), /whole table/);
  await assert.rejects(restructure(tableBook({ sheet2: '<row r="1"><c r="A1"><f>SUM(Sales[Qty])</f></c></row>' }), 'Data', [del('col', 1)]), /"Qty"/);
  await restructure(tableBook({ sheet2: '<row r="1"><c r="A1"><f>SUM(Sales[Qty])</f></c></row>' }), 'Data', [del('col', 2)]);
});

test('charts, pictures, comments and pivot sources follow their cells', async () => {
  const anchor = (edit, a, b) => `<xdr:twoCellAnchor${edit ? ` editAs="${edit}"` : ''}><xdr:from><xdr:col>1</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>${a}</xdr:row><xdr:rowOff>7</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>${b}</xdr:row><xdr:rowOff>9</xdr:rowOff></xdr:to></xdr:twoCellAnchor>`;
  const zip = book({
    sheetRels: [['rId1', 'drawing', '../drawings/drawing1.xml'], ['rId2', 'comments', '../comments1.xml'], ['rId3', 'vmlDrawing', '../drawings/vmlDrawing1.vml']],
    files: {
      'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="d">${anchor('', 2, 6)}${anchor('oneCell', 2, 6)}${anchor('absolute', 2, 6)}${anchor('', 8, 9)}</xdr:wsDr>`,
      'xl/charts/chart1.xml': '<c:chart xmlns:c="c"><c:numRef><c:f>Data!$A$2:$A$9</c:f><c:numCache/></c:numRef><c:numRef><c:f>Data!$B$1:$B$2</c:f><c:numCache/></c:numRef></c:chart>',
      'xl/comments1.xml': `<comments ${NS}><commentList><comment ref="A2"/><comment ref="A9"/></commentList></comments>`,
      'xl/drawings/vmlDrawing1.vml': '<xml><v:shape id="a"><br><x:ClientData><x:Anchor>1, 2, 8, 4, 3, 5, 11, 6</x:Anchor><x:Row>8</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>',
      'xl/pivotCache/pivotCacheDefinition1.xml': `<pivotCacheDefinition ${NS}><cacheSource type="worksheet"><worksheetSource ref="A1:C9" sheet="Data"/></cacheSource></pivotCacheDefinition>`,
    },
  });
  await restructure(zip, 'Data', [ins('row', 4, 2)]);
  const rows = [...(await read(zip, 'xl/drawings/drawing1.xml')).matchAll(/<xdr:row>(\d+)/g)].map((m) => +m[1]);
  assert.deepEqual(rows, [2, 8, 2, 6, 2, 6, 10, 11]);
  assert.equal(await read(zip, 'xl/charts/chart1.xml'), '<c:chart><c:numRef><c:f>Data!$A$2:$A$11</c:f></c:numRef><c:numRef><c:f>Data!$B$1:$B$2</c:f><c:numCache/></c:numRef></c:chart>');
  assert.match(await read(zip, 'xl/comments1.xml'), /ref="A2".*ref="A11"/);
  assert.match(await zip.file('xl/drawings/vmlDrawing1.vml').async('string'), /<br><x:ClientData><x:Anchor>1, 2, 10, 4, 3, 5, 13, 6<\/x:Anchor><x:Row>10</);
  assert.match(await read(zip, 'xl/pivotCache/pivotCacheDefinition1.xml'), /ref="A1:C11"/);
});

test('changes that would break something are refused', async () => {
  const no = (b, op, why) => assert.rejects(restructure(book(b), 'Data', [op]), why);
  await no({ tail: '<sheetProtection sheet="1"/>' }, ins('row', 0), /protected/);
  await no({ rows: '<row r="1"><c r="A1"><f t="array" ref="A1:A3">B1:B3</f></c></row>' }, ins('row', 1), /array formula/);
  await no({ sheet2: '<row r="1"><c r="A1"><f>SUM(Data:Other!A1)</f></c></row>' }, ins('row', 0), /range of sheets/);
  await no({ rows: '<row r="1048576"><c r="A1048576"><v>1</v></c></row>' }, ins('row', 0), /no room/);
  await no({ tail: '<autoFilter ref="A1:C9"><filterColumn colId="1"/></autoFilter>' }, del('col', 1), /filter/);
});
