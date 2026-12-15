// Old binary Office formats (.doc, .xls, .ppt): the compound-file reader, the sniffing that
// routes a file to the right viewer, the three readers, and hostile input.
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { readCfb, CfbError } from '../src/lib/cfb.js';
import { checkFile, sniffOle, FileCheckError } from '../src/lib/filecheck.js';
import { readDoc, docToHtml } from '../src/lib/doc.js';
import { readXls } from '../src/lib/xls.js';
import { readPpt } from '../src/lib/ppt.js';

const sample = (name) => readFileSync(new URL(`../samples/${name}`, import.meta.url));
const FREE = 0xffffffff;
const END = 0xfffffffe;

// Builds a small version-3 compound file. Every stream is padded to 4096 bytes so it lives
// in ordinary sectors. `patch(fat, dirView)` can break it on purpose.
function makeCfb(streams, patch) {
  const SEC = 512;
  const data = streams.map(({ data }) => {
    const d = new Uint8Array(Math.max(4096, data.length));
    d.set(data);
    return d;
  });
  const sectorsFor = data.map((d) => Math.ceil(d.length / SEC));
  const total = 2 + sectorsFor.reduce((a, b) => a + b, 0);
  const out = new Uint8Array(SEC * (total + 1));
  const dv = new DataView(out.buffer);
  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  dv.setUint16(0x18, 0x3e, true);
  dv.setUint16(0x1a, 3, true);
  dv.setUint16(0x1c, 0xfffe, true);
  dv.setUint16(0x1e, 9, true);
  dv.setUint16(0x20, 6, true);
  dv.setUint32(0x2c, 1, true);
  dv.setUint32(0x30, 1, true);
  dv.setUint32(0x38, 4096, true);
  dv.setUint32(0x3c, END, true);
  dv.setUint32(0x44, END, true);
  for (let i = 0; i < 109; i++) dv.setUint32(0x4c + i * 4, i === 0 ? 0 : FREE, true);
  const fat = new Uint32Array(SEC / 4).fill(FREE);
  fat[0] = 0xfffffffd;
  fat[1] = END;
  let next = 2;
  const starts = [];
  for (let k = 0; k < data.length; k++) {
    starts.push(next);
    for (let i = 0; i < sectorsFor[k]; i++, next++) fat[next] = i === sectorsFor[k] - 1 ? END : next + 1;
    out.set(data[k], SEC * (starts[k] + 1));
  }
  const dirAt = SEC * 2;
  const entry = (i, name, type, child, right, start, size) => {
    const e = dirAt + i * 128;
    for (let k = 0; k < name.length; k++) dv.setUint16(e + k * 2, name.charCodeAt(k), true);
    dv.setUint16(e + 64, (name.length + 1) * 2, true);
    out[e + 66] = type;
    out[e + 67] = 1;
    dv.setUint32(e + 68, FREE, true);
    dv.setUint32(e + 72, right, true);
    dv.setUint32(e + 76, child, true);
    dv.setUint32(e + 116, start, true);
    dv.setUint32(e + 120, size, true);
  };
  entry(0, 'Root Entry', 5, streams.length ? 1 : FREE, FREE, END, 0);
  streams.forEach((s, k) => entry(k + 1, s.name, 2, FREE, k + 1 < streams.length ? k + 2 : FREE, starts[k], data[k].length));
  if (patch) patch(fat, dv, starts);
  fat.forEach((v, i) => dv.setUint32(SEC + i * 4, v, true));
  return out;
}

const codeOf = (fn) => {
  try { fn(); } catch (e) { return e.code || e.name; }
  return null;
};

test('compound files are routed by what is inside them, not by their name', () => {
  assert.deepEqual(sniffOle(sample('sample.doc')), { kind: 'word', legacy: true });
  assert.deepEqual(sniffOle(sample('sample.xls')), { kind: 'excel', legacy: true });
  assert.deepEqual(sniffOle(sample('sample.ppt')), { kind: 'ppt', legacy: true });
  // A .doc renamed to .xls still opens as Word.
  assert.equal(checkFile(new Uint8Array(sample('sample.doc')).buffer, 'excel').kind, 'word');
});

test('password-protected and unknown compound files get a plain message', () => {
  const enc = makeCfb([{ name: 'EncryptionInfo', data: new Uint8Array(10) }, { name: 'EncryptedPackage', data: new Uint8Array(10) }]);
  assert.equal(codeOf(() => checkFile(enc.buffer, 'word')), 'encrypted');
  const other = makeCfb([{ name: 'Contents', data: new Uint8Array(10) }]);
  assert.equal(codeOf(() => checkFile(other.buffer, 'ppt')), 'ole');
  assert.equal(readCfb(other).has('Contents'), true);
});

test('broken compound files fail fast instead of looping', () => {
  const loopChain = makeCfb([{ name: 'WordDocument', data: new Uint8Array(5000) }], (fat, dv, starts) => { fat[starts[0] + 1] = starts[0]; });
  assert.throws(() => readCfb(loopChain).read('WordDocument'), CfbError);
  const loopDir = makeCfb([{ name: 'WordDocument', data: new Uint8Array(10) }], (fat) => { fat[1] = 1; });
  assert.throws(() => readCfb(loopDir), CfbError);
  const huge = makeCfb([{ name: 'WordDocument', data: new Uint8Array(10) }], (fat, dv) => { dv.setUint32(512 * 2 + 128 + 120, 0x7fffffff, true); });
  assert.throws(() => readCfb(huge).read('WordDocument'));
  assert.equal(codeOf(() => checkFile(new Uint8Array(512).fill(0).map((v, i) => [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1][i] ?? 0).buffer, 'word')), 'corrupt');
  // A Word stream that is too short is refused by the Word reader.
  const tiny = makeCfb([{ name: 'WordDocument', data: new Uint8Array(20) }]);
  assert.ok(['not-doc', 'corrupt', 'old-word'].includes(codeOf(() => readDoc(tiny))));
});

test('Word 97-2003: text, styles, lists and tables', () => {
  const model = readDoc(sample('sample.doc'));
  const html = docToHtml(model).join('');
  assert.match(html, /<h1[^>]*>.*Dog walking service: Quarterly report/);
  assert.match(html, /<span class="doc-marker">1\.<\/span>.*Hire one more walker/);
  assert.match(html, /<span class="doc-marker">•<\/span>/);
  assert.match(html, /<table class="doc-table">/);
  assert.equal((html.match(/<tr>/g) || []).length, 4);
  assert.doesNotMatch(html, /<script|onerror|javascript:/i);
});

test('Excel 97-2003: sheets, values, merges and styles', () => {
  const wb = readXls(sample('sample.xls'));
  const names = wb.worksheets.map((w) => w.name);
  assert.ok(names.includes('Budget') && names.includes('Walks'), names.join(','));
  const ws = wb.worksheets.find((w) => w.name === 'Budget');
  let header = null;
  ws.eachRow({ includeEmpty: false }, (row, r) => { if (!header && r <= 3) row.eachCell({ includeEmpty: false }, (c) => { if (!header && typeof c.value === 'string') header = c; }); });
  assert.ok(header, 'a text cell near the top');
  assert.ok(ws.rowCount > 3 && ws.columnCount >= 2);
});

test('PowerPoint 97-2003: slides, text, shapes and notes', () => {
  const pres = readPpt(sample('sample.ppt'));
  assert.equal(pres.slides.length, 6);
  assert.equal(Math.round(pres.width), 1280);
  assert.equal(Math.round(pres.height), 720);
  assert.match(pres.slides[0].text, /Pitbull Pack/);
  const body = pres.slides[1].shapes.find((s) => s.text?.paras.length > 2);
  assert.equal(body.text.paras[0].bullet, true);
  assert.equal(body.text.paras[1].level, 1);
  assert.ok(pres.slides[2].shapes.filter((s) => s.fill === '#4f81bd').length >= 4, 'table header cells');
  assert.match(pres.slides[3].notes, /Agree owners/);
  assert.ok(pres.slides[4].shapes.some((s) => s.picture?.format === 'emf'));
});

test('damaged old files throw a reader error instead of hanging', () => {
  const garbage = makeCfb([{ name: 'PowerPoint Document', data: new Uint8Array(6000).map((_, i) => (i * 7919) & 0xff) }]);
  const t0 = Date.now();
  try { readPpt(garbage); } catch (e) { assert.ok(e instanceof Error); }
  assert.ok(Date.now() - t0 < 2000);

  // Flip bytes all over the three samples: every read must end, with a model or an Error.
  let seed = 12345;
  const rand = () => (seed = (seed * 1103515245 + 12345) >>> 0) / 2 ** 32;
  for (const [name, read] of [['sample.doc', (b) => docToHtml(readDoc(b))], ['sample.xls', (b) => readXls(b).worksheets.forEach((w) => w.eachRow({}, () => {}))], ['sample.ppt', readPpt]]) {
    const base = sample(name);
    for (let k = 0; k < 60; k++) {
      const b = new Uint8Array(base);
      for (let i = 0; i < 40; i++) b[512 + Math.floor(rand() * (b.length - 512))] = Math.floor(rand() * 256);
      const start = Date.now();
      try { read(b); } catch (e) { assert.ok(e instanceof Error, `${name}: ${e}`); }
      assert.ok(Date.now() - start < 3000, `${name} took too long`);
    }
    // Cut short.
    assert.throws(() => read(base.subarray(0, Math.floor(base.length / 3))));
  }
});

test('FileCheckError stays the error type for container problems', () => {
  assert.ok(new FileCheckError('x', 'ole') instanceof Error);
});
