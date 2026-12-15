// Tests for saving Word edits: the page is stood in for by small HTML that mirrors what
// the editor shows, and the checks look at the XML that would be written.
import test from 'node:test';
import assert from 'node:assert/strict';
import { JSDOM } from 'jsdom';

const { window } = new JSDOM('');
for (const k of ['DOMParser', 'XMLSerializer', 'document', 'Node']) globalThis[k] = window[k];
const { splitRuns, indexBody, signature, readBases, syncDocument, isLineBreak } = await import('../src/edit/docx-sync.js');
const { parseXml, serializeXml, kids, kid } = await import('../src/edit/xml.js');

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const p = (...runs) => `<w:p>${runs.join('')}</w:p>`;
const r = (text, props = '') => `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ''}<w:t>${text}</w:t></w:r>`;

// Opens a body for editing the way the app does, but with a bare-bones page.
function open(body) {
  const doc = parseXml(`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`);
  splitRuns(doc);
  const xml = serializeXml(doc);
  const ix = indexBody(parseXml(xml));
  const page = document.createElement('div');
  const snap = { runs: new Set(), paras: new Set(), rows: new Set(), tables: new Set(), sigs: new Map(), bases: null };
  const draw = (el, into) => {
    for (const c of kids(el)) {
      if (c.localName === 'p') {
        const d = document.createElement('p');
        d.dataset.p = ix.p.indexOf(c);
        snap.paras.add(ix.p.indexOf(c));
        into.append(d);
        for (const run of Array.from(c.getElementsByTagNameNS('*', 'r'))) {
          const id = ix.r.indexOf(run);
          const t = kid(run, 't');
          if (id < 0 || (!t && !kid(run, 'br') && !kid(run, 'drawing') && !kid(run, 'tab'))) continue;
          const s = document.createElement('span');
          s.dataset.r = id;
          snap.runs.add(id);
          if (t) s.textContent = t.textContent;
          else if (kid(run, 'br')) s.append(document.createElement('br'));
          else s.dataset.atom = '';
          if (kid(kid(run, 'rPr'), 'b')) s.style.fontWeight = 'bold';
          d.append(s);
        }
      } else if (c.localName === 'tbl') {
        const t = document.createElement('table');
        t.dataset.t = ix.t.indexOf(c);
        snap.tables.add(ix.t.indexOf(c));
        for (const tr of kids(c, 'tr')) {
          const row = document.createElement('tr');
          row.dataset.tr = ix.tr.indexOf(tr);
          snap.rows.add(ix.tr.indexOf(tr));
          for (const tc of kids(tr, 'tc')) { const td = document.createElement('td'); td.dataset.tc = ix.tc.indexOf(tc); draw(tc, td); row.append(td); }
          t.append(row);
        }
        into.append(t);
      }
    }
  };
  const host = document.createElement('article');
  host.dataset.host = '';
  page.append(host);
  draw(kid(ix.p[0].ownerDocument.documentElement, 'body'), host);
  snap.bases = readBases(page);
  const breaks = (id) => isLineBreak(ix.r[id]);
  page.querySelectorAll('[data-p]').forEach((x) => snap.sigs.set(+x.dataset.p, signature(x, snap.bases, breaks)));
  return {
    page, host, xml,
    ps: () => Array.from(page.querySelectorAll('[data-p]')),
    save: (lists) => { const out = parseXml(xml); syncDocument(page, out, snap, lists); return serializeXml(out); },
  };
}
const texts = (xml) => Array.from(parseXml(xml).getElementsByTagNameNS(W, 'p')).map((x) => Array.from(x.getElementsByTagNameNS(W, 't')).map((t) => t.textContent).join(''));

test('saving without edits changes nothing', () => {
  const d = open(`${p(r('One'), r('two', '<w:b/>'))}${p()}<w:tbl><w:tr><w:tc>${p(r('cell'))}</w:tc></w:tr></w:tbl>${p(r('End'))}`);
  assert.equal(d.save(), d.xml);
});

test('runs holding several things keep every letter', () => {
  const mixed = '<w:r><w:rPr><w:b/></w:rPr><w:lastRenderedPageBreak/><w:t>after a page</w:t></w:r><w:r><w:br/><w:t>next line</w:t></w:r><w:r><w:t>a</w:t><w:t>b</w:t><w:tab/><w:t>c</w:t><w:br/></w:r>';
  const d = open(p(mixed));
  assert.deepEqual(texts(d.save()), ['after a pagenext lineabc']);
  assert.equal((d.save().match(/<w:br\/>/g) || []).length, 2);
  d.ps()[0].firstChild.textContent = 'after the page';
  assert.deepEqual(texts(d.save()), ['after the pagenext lineabc']);
});

test('changed text stays in its run, with its formatting', () => {
  const d = open(p(r('Plain '), r('bold', '<w:b/>')));
  d.ps()[0].children[1].textContent = 'bolder';
  const out = d.save();
  assert.deepEqual(texts(out), ['Plain bolder']);
  assert.match(out, /<w:rPr><w:b\/><\/w:rPr><w:t[^>]*>bolder</);
});

test('making part of a run bold splits it', () => {
  const d = open(p(r('one two three', '<w:i/>')));
  d.ps()[0].firstChild.innerHTML = 'one <span style="font-weight: bold">two</span> three';
  const out = d.save();
  assert.deepEqual(texts(out), ['one two three']);
  assert.equal(parseXml(out).getElementsByTagNameNS(W, 'r').length, 3);
  assert.match(out, /<w:rPr><w:b\/><w:bCs\/><w:i\/><\/w:rPr><w:t[^>]*>two</);
});

test('turning bold off is written as off', () => {
  const d = open(p(r('loud', '<w:b/>')));
  d.ps()[0].firstChild.style.fontWeight = 'normal';
  assert.match(d.save(), /<w:b w:val="0"\/>/);
});

test('a split paragraph keeps bookmarks and field codes in order', () => {
  const field = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const d = open(p('<w:pPr><w:jc w:val="center"/></w:pPr>', r('first'), '<w:bookmarkStart w:id="1" w:name="b"/>', r('second'), '<w:bookmarkEnd w:id="1"/>', field));
  const a = d.ps()[0];
  const b = a.cloneNode(false);
  b.append(a.children[1]);
  a.after(b);
  const out = parseXml(d.save());
  const [x, y] = Array.from(out.getElementsByTagNameNS(W, 'p'));
  assert.equal(x.textContent, 'first');
  assert.equal(y.textContent, 'secondPAGE');
  assert.equal(kids(y, 'r').length, 4);
  assert.ok(kid(kid(y, 'pPr'), 'jc'));
  assert.equal(out.getElementsByTagNameNS(W, 'bookmarkEnd').length, 1);
});

test('splitting inside one run gives both halves their text once', () => {
  const d = open(p(r('hello world', '<w:b/>')));
  const a = d.ps()[0];
  const b = a.cloneNode(true);
  a.firstChild.textContent = 'hello ';
  b.firstChild.textContent = 'world';
  a.after(b);
  assert.deepEqual(texts(d.save()), ['hello ', 'world']);
});

test('joining two paragraphs moves the runs across', () => {
  const d = open(`${p(r('one'))}${p(r('two', '<w:b/>'), '<w:bookmarkStart w:id="4" w:name="x"/><w:bookmarkEnd w:id="4"/>')}${p(r('three'))}`);
  const [a, b] = d.ps();
  a.append(...b.childNodes);
  b.remove();
  const out = d.save();
  assert.deepEqual(texts(out), ['onetwo', 'three']);
  assert.match(out, /bookmarkStart/);
});

test('deleting paragraphs, and everything, leaves a valid body', () => {
  const d = open(`${p(r('one'))}${p(r('two'))}`);
  d.ps()[1].remove();
  assert.deepEqual(texts(d.save()), ['one']);
  d.host.replaceChildren();
  const body = kid(parseXml(d.save()).documentElement, 'body');
  assert.equal(kids(body).pop().localName, 'sectPr');
});

test('a section break survives deleting or splitting its paragraph', () => {
  const body = `${p('<w:pPr><w:sectPr><w:cols w:num="2"/></w:sectPr></w:pPr>', r('end of part one'))}${p(r('part two'))}`;
  const d = open(body);
  d.ps()[0].remove();
  assert.match(d.save(), /<w:cols w:num="2"\/>/);
  const e = open(body);
  const a = e.ps()[0];
  const b = a.cloneNode(true);
  a.firstChild.textContent = 'end of ';
  b.firstChild.textContent = 'part one';
  a.after(b);
  const ps = Array.from(parseXml(e.save()).getElementsByTagNameNS(W, 'p'));
  assert.ok(!kid(kid(ps[0], 'pPr'), 'sectPr'));
  assert.ok(kid(kid(ps[1], 'pPr'), 'sectPr'));
});

test('pictures and links move with their text and are dropped when deleted', () => {
  const d = open(p(r('see '), `<w:hyperlink w:history="1">${r('the site')}</w:hyperlink>`, '<w:r><w:drawing/></w:r>'));
  d.ps()[0].children[1].textContent = 'our site';
  const out = d.save();
  assert.match(out, /<w:hyperlink w:history="1"><w:r><w:t[^>]*>our site/);
  assert.match(out, /<w:drawing\/>/);
  d.ps()[0].children[2].remove();
  d.ps()[0].children[1].remove();
  assert.doesNotMatch(d.save(), /drawing|hyperlink/);
});

test('table rows can be added and removed; cells always keep a paragraph', () => {
  const cell = (t) => `<w:tc><w:tcPr/>${p(r(t))}</w:tc>`;
  const d = open(`<w:tbl><w:tr>${cell('a')}${cell('b')}</w:tr><w:tr>${cell('c')}${cell('d')}</w:tr></w:tbl>${p(r('after'))}`);
  const rows = d.page.querySelectorAll('tr');
  const copy = rows[0].cloneNode(true);
  copy.querySelectorAll('p').forEach((x, i) => { x.textContent = `new ${i}`; });
  rows[0].after(copy);
  rows[1].remove();
  const out = d.save();
  assert.deepEqual(texts(out), ['a', 'b', 'new 0', 'new 1', 'after']);
  assert.equal(parseXml(out).getElementsByTagNameNS(W, 'tr').length, 2);
  d.page.querySelector('td').replaceChildren();
  for (const tc of Array.from(parseXml(d.save()).getElementsByTagNameNS(W, 'tc'))) assert.equal(kids(tc).pop().localName, 'p');
});

test('a cell ending in a bookmark gets no extra paragraph', () => {
  const d = open(`<w:tbl><w:tr><w:tc>${p(r('x'))}<w:bookmarkEnd w:id="3"/></w:tc></w:tr></w:tbl>${p(r('end'))}`);
  assert.equal(d.save(), d.xml);
});

test('text with tabs, line breaks and odd characters is written safely', () => {
  const d = open(p(r('x')));
  d.ps()[0].innerHTML = '<span data-r="0">a\tb<br>c &lt;&amp;\u0007</span>';
  const out = d.save();
  assert.match(out, /<w:tab\/>/);
  assert.match(out, /<w:br\/>/);
  assert.match(out, /c &lt;&amp;</);
  assert.doesNotMatch(out, /\u0007/);
});

test('styles, alignment and lists go into the paragraph in the order Word needs', () => {
  const d = open(p('<w:pPr><w:spacing w:after="0"/><w:ind w:left="10"/></w:pPr>', r('x')));
  Object.assign(d.ps()[0].dataset, { style: 'Heading1', jc: 'right', list: 'bullet', ilvl: '1' });
  const names = kids(kid(parseXml(d.save({ bullet: '7' })).getElementsByTagNameNS(W, 'p')[0], 'pPr')).map((x) => x.localName);
  assert.deepEqual(names, ['pStyle', 'numPr', 'spacing', 'jc']);
});

test('tracked deletions stay untouched when the text around them changes', () => {
  const d = open(p(r('keep '), '<w:del w:id="1"><w:r><w:delText>gone</w:delText></w:r></w:del>', r('this')));
  d.ps()[0].lastChild.textContent = 'that';
  assert.match(d.save(), /<w:del w:id="1"><w:r><w:delText>gone<\/w:delText><\/w:r><\/w:del>/);
});
