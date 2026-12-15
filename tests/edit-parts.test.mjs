// Tests for pictures, headers, footers and page numbers in Word, and pictures and speaker
// notes in PowerPoint.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { JSDOM } from 'jsdom';
import JSZip from 'jszip';

const { window } = new JSDOM('');
for (const k of ['DOMParser', 'XMLSerializer', 'document', 'Node']) globalThis[k] = window[k];
const { indexBody, syncDocument, readBases } = await import('../src/edit/docx-sync.js');
const parts = await import('../src/edit/docx-parts.js');
const { readNotes, writeNotes, newPicture, dropUnused } = await import('../src/edit/pptx-parts.js');
const { sniff, turnOf, fitPicture } = await import('../src/edit/picture.js');
const { parseXml, serializeXml, kids, readPart, freeName, addImage, relsPath, resolveTarget } = await import('../src/edit/xml.js');

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PNG = { bytes: new Uint8Array([1, 2, 3]), ext: 'png', type: 'image/png' };

// One paragraph shown as `html`, saved against its XML.
function save(xml, html, build) {
  const hidden = (r) => ['fldChar', 'instrText'].includes(r.lastElementChild?.localName); // never on the page
  const doc = parseXml(xml);
  const ix = indexBody(doc);
  const page = document.createElement('div');
  page.innerHTML = `<article data-host="">${html}</article>`;
  const snap = { runs: new Set([...ix.r.keys()].filter((i) => !hidden(ix.r[i]))), paras: new Set(ix.p.keys()), rows: new Set(), tables: new Set(), sigs: new Map(), bases: readBases(page) };
  const out = parseXml(xml);
  syncDocument(page, out, snap, {}, build);
  return serializeXml(out);
}
const body = (inner) => `<w:document xmlns:w="${W}"><w:body>${inner}<w:sectPr/></w:body></w:document>`;
const FIELD = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';

test('a picture put in the middle of a run splits it and keeps its formatting', () => {
  const xml = save(body('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>before after</w:t></w:r></w:p>'),
    '<p data-p="0"><span data-r="0" style="font-weight:bold">before <span data-put="1" data-w="40" data-h="20"></span>after</span></p>',
    (piece, like) => [parts.pictureRun(like, { rId: 'rId9', id: 5, name: 'a "dog" & cat' }, piece)]);
  assert.match(xml, /<w:b\/><\/w:rPr><w:t[^>]*>before <.*cx="381000" cy="190500".*r:embed="rId9".*<w:b\/><\/w:rPr><w:t[^>]*>after</s);
  assert.match(xml, /name="a &quot;dog&quot; &amp; cat"/);
});

test('a page number is written as a field with the look of the text around it', () => {
  const xml = save(body('<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Page </w:t></w:r></w:p>'),
    '<p data-p="0"><span data-r="0" style="font-style:italic">Page <span data-put="1">1</span></span></p>',
    (piece, like, rPr) => parts.pageNumberRuns(like, rPr));
  assert.equal((xml.match(/<w:fldChar /g) || []).length, 3);
  assert.equal((xml.match(/<w:i\/>/g) || []).length, 6);
  assert.match(xml, /Page <.*begin.*PAGE.*separate.*>1<.*end/s);
});

test('a page number is kept whole, or removed whole', () => {
  const src = body(`<w:p><w:r><w:t>Page </w:t></w:r>${FIELD}</w:p>`);
  const kept = save(src, '<p data-p="0"><span data-r="0">Sheet </span><span data-r="4" data-atom="">7</span></p>');
  assert.match(kept, /Sheet <.*begin.*PAGE.*separate.*>7<.*end/s);
  const gone = save(src, '<p data-p="0"><span data-r="0">Page </span></p>');
  assert.doesNotMatch(gone, /fldChar|instrText|>7</);
});

test('resizing a picture already in the file changes both of its sizes', () => {
  const pic = '<w:r><w:drawing><wp:inline xmlns:wp="wp"><wp:extent cx="1" cy="1"/><a:graphic xmlns:a="a"><pic:pic xmlns:pic="pic"><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></pic:spPr></pic:pic></a:graphic></wp:inline></w:drawing></w:r>';
  const xml = save(body(`<w:p>${pic}</w:p>`), '<p data-p="0"><span data-r="0" data-atom="" data-w="10" data-h="20"></span></p>');
  assert.equal((xml.match(/cx="95250" cy="190500"/g) || []).length, 2);
});

test('short fields are opened up without losing their contents', () => {
  const doc = parseXml(`<w:hdr xmlns:w="${W}"><w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>3</w:t></w:r></w:fldSimple></w:p></w:hdr>`);
  parts.openFields(doc);
  const xml = serializeXml(doc);
  assert.doesNotMatch(xml, /fldSimple/);
  assert.match(xml, /begin.* PAGE .*separate.*>3<.*end/s);
  assert.equal(indexBody(doc).field.size, 1);
});

async function word(sect, files = {}, rels = '') {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>');
  zip.file('word/document.xml', `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body><w:p/>${sect}</w:body></w:document>`);
  zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`);
  for (const [n, t] of Object.entries(files)) zip.file(n, t);
  return { zip, doc: await readPart(zip, 'word/document.xml') };
}

test('only headers Word shows are listed, and a missing one is offered', async () => {
  const rel = (n, kind, f) => `<Relationship Id="rId${n}" Type="${R}/${kind}" Target="${f}"/>`;
  const refs = '<w:headerReference w:type="default" r:id="rId1"/><w:headerReference w:type="first" r:id="rId2"/><w:headerReference w:type="even" r:id="rId3"/>';
  const files = { 'word/h1.xml': 'x', 'word/h2.xml': 'x', 'word/h3.xml': 'x' };
  const rels = rel(1, 'header', 'h1.xml') + rel(2, 'header', 'h2.xml') + rel(3, 'header', 'h3.xml');
  const a = await word(`<w:sectPr>${refs}<w:titlePg/></w:sectPr>`, files, rels);
  assert.deepEqual((await parts.headerParts(a.zip, 'word/document.xml', a.doc, null)).map((h) => [h.label, !!h.isNew]),
    [['Header', false], ['Header on the first page', false], ['Footer', true]]);
  const b = await word(`<w:sectPr>${refs}<w:titlePg w:val="0"/></w:sectPr>`, files, rels);
  const settings = parseXml(`<w:settings xmlns:w="${W}"><w:evenAndOddHeaders/></w:settings>`);
  assert.deepEqual((await parts.headerParts(b.zip, 'word/document.xml', b.doc, settings)).map((h) => h.label), ['Header', 'Header on even pages', 'Footer']);
});

test('a new header is linked from the first section and listed in the file', async () => {
  const { zip, doc } = await word('<w:sectPr><w:pgSz/></w:sectPr>');
  assert.equal(await parts.addHeaderPart(zip, 'word/document.xml', doc, 'header'), 'word/header1.xml');
  assert.match(serializeXml(doc), /<w:sectPr><w:headerReference w:type="default" r:id="rId1"\/><w:pgSz/);
  assert.match(await zip.file('word/_rels/document.xml.rels').async('string'), /Target="header1.xml"/);
  assert.match(await zip.file('[Content_Types].xml').async('string'), /\/word\/header1.xml"[^>]*header\+xml/);
});

test('new parts never share a name with one that differs only in capitals', async () => {
  const zip = new JSZip();
  zip.file('word/media/image1.PNG', 'x');
  assert.equal(freeName(zip, 'word/media/image1.png'), 'word/media/image2.png');
});

test('pictures are recognised by their contents and fitted without being enlarged', () => {
  assert.equal(sniff(new Uint8Array([0x89, 0x50, 0x4e, 0x47])), 'png');
  assert.equal(sniff(new Uint8Array([0x3c, 0x73, 0x76, 0x67])), null);
  assert.equal(turnOf(new Uint8Array([0xff, 0xd8, 0xff, 0xe1, 0, 24, 0x45, 0x78, 0x69, 0x66, 0, 0, 0x49, 0x49, 42, 0, 8, 0, 0, 0, 1, 0, 0x12, 1, 3, 0, 1, 0, 0, 0, 6, 0, 0, 0])), 6);
  assert.equal(turnOf(new Uint8Array([0xff, 0xd8, 0xff, 0xe1, 0, 4])), 1);
  assert.deepEqual(fitPicture({ w: 1600, h: 900 }, 400, 900), { w: 400, h: 225 });
  assert.deepEqual(fitPicture({ w: 30, h: 20 }, 400, 900), { w: 30, h: 20 });
});

// ---------- PowerPoint ----------
const deck = () => JSZip.loadAsync(fs.readFileSync(new URL('../samples/sample.pptx', import.meta.url)));
async function deckWithoutNotes() {
  const zip = await deck();
  const strip = async (name, re) => zip.file(name, (await zip.file(name).async('string')).replace(re, ''));
  await strip('[Content_Types].xml', /<Override [^>]*\/notes(Slides|Masters)\/[^>]*>/g);
  await strip('ppt/presentation.xml', /<p:notesMasterIdLst>.*?<\/p:notesMasterIdLst>/s);
  for (const n of Object.keys(zip.files)) {
    if (/\/notes(Slides|Masters)\//.test(n)) zip.remove(n);
    else if (n.endsWith('.rels')) await strip(n, /<Relationship [^>]*notes(Slide|Master)"[^>]*>/g);
  }
  return zip;
}
// Every relationship leads to a part, and every part has a content type.
async function sound(zip) {
  const types = (await readPart(zip, '[Content_Types].xml')).documentElement;
  const over = new Set(kids(types, 'Override').map((o) => o.getAttribute('PartName')));
  const exts = new Set(kids(types, 'Default').map((o) => o.getAttribute('Extension').toLowerCase()));
  for (const o of over) assert.ok(zip.file(o.slice(1)), `${o} is listed but missing`);
  for (const n of Object.keys(zip.files).filter((x) => !zip.files[x].dir)) {
    if (n !== '[Content_Types].xml') assert.ok(over.has(`/${n}`) || exts.has(n.split('.').pop().toLowerCase()), `${n} has no type`);
    if (!n.endsWith('.rels')) continue;
    const part = n.replace('_rels/', '').replace(/\.rels$/, '');
    for (const r of kids((await readPart(zip, n)).documentElement)) if (r.getAttribute('TargetMode') !== 'External') assert.ok(zip.file(resolveTarget(part, r.getAttribute('Target'))), `${n} → ${r.getAttribute('Target')}`);
  }
}

test('notes can be added to a deck that has none, then changed', async () => {
  const zip = await deckWithoutNotes();
  await writeNotes(zip, 'ppt/slides/slide1.xml', 'First line\nSecond & last');
  await writeNotes(zip, 'ppt/slides/slide2.xml', 'Other');
  await sound(zip);
  assert.equal(Object.keys(zip.files).filter((n) => /notesMasters\/[^/]+\.xml$/.test(n)).length, 1);
  assert.equal(await readNotes(zip, 'ppt/slides/slide1.xml'), 'First line\nSecond & last');
  assert.equal(await readNotes(zip, 'ppt/slides/slide2.xml'), 'Other');
  assert.equal(await readNotes(zip, 'ppt/slides/slide3.xml'), '');
  assert.match(await zip.file('ppt/presentation.xml').async('string'), /<\/p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id/);
  await writeNotes(zip, 'ppt/slides/slide1.xml', '');
  assert.equal(await readNotes(zip, 'ppt/slides/slide1.xml'), '');
});

test('changing one line of notes leaves the others as they were', async () => {
  const zip = await deckWithoutNotes();
  await writeNotes(zip, 'ppt/slides/slide1.xml', 'x');
  const path = Object.keys(zip.files).find((n) => /notesSlides\/[^/]+\.xml$/.test(n));
  const xml = await zip.file(path).async('string');
  const p = (inner) => `<a:p>${inner}</a:p>`;
  zip.file(path, xml.replace(/<a:p>.*<\/a:p>/, [
    p('<a:r><a:rPr b="1"/><a:t>on</a:t></a:r><a:r><a:t>e</a:t></a:r>'), p('<a:pPr lvl="2"/><a:r><a:rPr i="1"/><a:t>two</a:t></a:r>'), p('<a:r><a:t>soft</a:t></a:r><a:br/><a:r><a:t>break</a:t></a:r>'),
  ].join('')));
  assert.equal(await readNotes(zip, 'ppt/slides/slide1.xml'), 'one\ntwo\nsoft\nbreak');
  await writeNotes(zip, 'ppt/slides/slide1.xml', 'one\nTWO\nand more\nsoft\nbreak');
  const now = await zip.file(path).async('string');
  assert.match(now, /<a:t>on<\/a:t><\/a:r><a:r><a:t>e</);
  assert.match(now, /<a:pPr lvl="2"\/><a:r><a:rPr i="1"\/><a:t>TWO</);
  assert.match(now, /<a:br\/>/);
  assert.equal(await readNotes(zip, 'ppt/slides/slide1.xml'), 'one\nTWO\nand more\nsoft\nbreak');
});

test('an added picture is linked; one that was undone is not left in the file', async () => {
  const zip = await deck();
  const slide = 'ppt/slides/slide1.xml';
  const doc = await readPart(zip, slide);
  const a = await addImage(zip, slide, 'ppt/media/', PNG);
  const b = await addImage(zip, slide, 'ppt/media/', PNG);
  assert.notEqual(a.path, b.path);
  const pic = newPicture(doc.documentElement, a.rId, 'dog', { x: 1, y: 2, w: 3, h: 4 });
  assert.equal(pic.parentNode.localName, 'spTree');
  zip.file(slide, serializeXml(doc));
  await dropUnused(zip, new Set([a.path, b.path]));
  assert.ok(zip.file(a.path));
  assert.equal(zip.file(b.path), null);
  assert.equal((await zip.file(relsPath(slide)).async('string')).includes(b.rId), false);
  await sound(zip);
});
