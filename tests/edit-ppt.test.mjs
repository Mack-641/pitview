// Tests for saving PowerPoint edits: text, objects and slides.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { JSDOM } from 'jsdom';
import JSZip from 'jszip';

const { window } = new JSDOM('');
for (const k of ['DOMParser', 'XMLSerializer', 'document', 'Node']) globalThis[k] = window[k];
const { snapshotText, syncText, setPara, setFill, setBox, newTextBox, nextId, duplicateSlide, deleteSlide, moveSlide } = await import('../src/edit/pptx-sync.js');
const { parseXml, serializeXml, kids, kid } = await import('../src/edit/xml.js');

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const slide = (body) => parseXml(`<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp></p:spTree></p:cSld></p:sld>`);

function open(body) {
  const doc = slide(body);
  const txBody = doc.getElementsByTagName('p:txBody')[0];
  const nodes = [txBody];
  const host = document.createElement('div');
  host.dataset.tx = '0';
  for (const p of kids(txBody, 'p')) {
    const el = document.createElement('p');
    el.dataset.p = nodes.push(p) - 1;
    for (const r of kids(p, 'r')) { const s = document.createElement('span'); s.dataset.r = nodes.push(r) - 1; s.textContent = kid(r, 't').textContent; el.append(s); }
    host.append(el);
  }
  const snap = snapshotText(host, nodes);
  return { doc, txBody, host, save: () => { syncText(host, txBody, nodes, snap); return serializeXml(txBody); } };
}
const lines = (txBody) => kids(txBody, 'p').map((p) => kids(p, 'r').map((r) => kid(r, 't').textContent).join(''));

test('slide text edits keep the formatting around them', () => {
  const d = open('<a:p><a:pPr lvl="1"/><a:r><a:rPr b="1"/><a:t>Hello</a:t></a:r><a:r><a:t> there</a:t></a:r></a:p><a:p><a:endParaRPr/></a:p>');
  d.host.firstChild.firstChild.textContent = 'Goodbye';
  const xml = d.save();
  assert.deepEqual(lines(d.txBody), ['Goodbye there', '']);
  assert.match(xml, /<a:rPr b="1"\/><a:t>Goodbye</);
  assert.match(xml, /lvl="1"/);
});

test('a split slide paragraph keeps its level; a deleted one goes', () => {
  const d = open('<a:p><a:pPr lvl="2"/><a:r><a:t>one two</a:t></a:r></a:p><a:p><a:r><a:t>gone</a:t></a:r></a:p>');
  const a = d.host.firstChild;
  const b = a.cloneNode(true);
  a.firstChild.textContent = 'one';
  b.firstChild.textContent = 'two';
  a.after(b);
  d.host.lastChild.remove();
  d.save();
  assert.deepEqual(lines(d.txBody), ['one', 'two']);
  assert.equal(kids(d.txBody, 'p').every((p) => kid(p, 'pPr')?.getAttribute('lvl') === '2'), true);
});

test('a slide text box always keeps one paragraph', () => {
  const d = open('<a:p><a:r><a:t>x</a:t></a:r></a:p>');
  d.host.replaceChildren();
  d.save();
  assert.equal(kids(d.txBody, 'p').length, 1);
});

test('objects can be added, moved and filled', () => {
  const doc = slide('<a:p/>');
  const box = newTextBox(doc.documentElement, { x: 10.4, y: 20, w: 300, h: 40 });
  assert.equal(box.getElementsByTagName('p:cNvPr')[0].getAttribute('id'), '3');
  assert.equal(nextId(doc.documentElement), 4);
  setBox(box, { x: -5, y: 6, w: 70.6, h: 8 });
  setFill(box, 'FF0000');
  setPara(kids(kid(box, 'txBody'), 'p')[0], { align: 'center' });
  const xml = serializeXml(box);
  assert.match(xml, /<a:off x="-5" y="6"\/><a:ext cx="71" cy="8"\/>/);
  assert.match(xml, /<a:srgbClr val="FF0000"\/>/);
  assert.match(xml, /algn="ctr"/);
  assert.ok(parseXml(xml));
});

test('slides can be copied, moved and deleted without loose ends', async () => {
  const file = 'samples/sample.pptx';
  if (!fs.existsSync(file)) return;
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const order = async () => {
    const rels = Object.fromEntries(Array.from((await zip.file('ppt/_rels/presentation.xml.rels').async('string')).matchAll(/<Relationship\b[^>]*>/g), ([x]) => [/ Id="([^"]+)/.exec(x)[1], /Target="([^"]+)/.exec(x)[1].replace('/ppt/', '')]));
    return Array.from((await zip.file('ppt/presentation.xml').async('string')).matchAll(/<p:sldId [^>]*r:id="([^"]+)"/g), (m) => rels[m[1]]);
  };
  const first = await order();
  const path = await duplicateSlide(zip, 'ppt/slides/slide1.xml');
  assert.equal((await order()).length, first.length + 1);
  assert.equal(`ppt/${(await order())[1]}`, path);
  assert.match(await zip.file('[Content_Types].xml').async('string'), new RegExp(path));
  await moveSlide(zip, path, 1);
  assert.equal(`ppt/${(await order())[2]}`, path);
  await deleteSlide(zip, path);
  assert.deepEqual(await order(), first);
  assert.equal(zip.file(path), null);
  assert.doesNotMatch(await zip.file('[Content_Types].xml').async('string'), new RegExp(path));
});
