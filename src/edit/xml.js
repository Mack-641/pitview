// Small helpers for changing Office XML in place. Prefixes vary between files, so elements
// are matched by local name and new ones copy the prefix of an element already there.
export const kids = (el, name) => (el ? Array.from(el.children).filter((c) => !name || c.localName === name) : []);
export const kid = (el, name) => (el ? Array.from(el.children).find((c) => c.localName === name) || null : null);

export function attrOf(el, local) {
  if (!el) return null;
  for (const a of Array.from(el.attributes)) if (a.localName === local) return a.value;
  return null;
}

export function parseXml(text) {
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('A part of this file is damaged, so it can\'t be edited.');
  return doc;
}

export function serializeXml(doc) {
  const body = new XMLSerializer().serializeToString(doc.documentElement || doc);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${body}`;
}

// A new element in the same namespace, with the same prefix, as `like`.
export function make(like, local, attrs = {}) {
  const el = like.ownerDocument.createElementNS(like.namespaceURI, like.prefix ? `${like.prefix}:${local}` : local);
  for (const [k, v] of Object.entries(attrs)) if (v !== null && v !== undefined) el.setAttribute(k, v);
  return el;
}

// Word attributes carry the namespace too (w:val), unlike Excel and PowerPoint ones.
export function setNs(el, local, value) {
  for (const a of Array.from(el.attributes)) if (a.localName === local) { a.value = String(value); return el; }
  el.setAttributeNS(el.namespaceURI, el.prefix ? `${el.prefix}:${local}` : local, String(value));
  return el;
}

export function insertAfter(parent, node, ref) {
  parent.insertBefore(node, ref ? ref.nextSibling : parent.firstChild);
  return node;
}

// Office refuses files whose child elements are out of schema order.
export function putOrdered(parent, node, order) {
  const old = kid(parent, node.localName);
  if (old) { parent.replaceChild(node, old); return node; }
  const at = order.indexOf(node.localName);
  const next = kids(parent).find((c) => order.indexOf(c.localName) > at);
  parent.insertBefore(node, next || null);
  return node;
}

export function drop(parent, name) {
  for (const k of kids(parent, name)) k.remove();
}

// Characters XML 1.0 can't hold would make the whole file unreadable.
export function cleanText(s) {
  // eslint-disable-next-line no-control-regex
  return String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '').replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, '');
}

export function resolveTarget(partPath, target) {
  if (target.startsWith('/')) return target.slice(1);
  const out = partPath.split('/').slice(0, -1);
  for (const p of target.split('/')) {
    if (p === '..') out.pop();
    else if (p && p !== '.') out.push(p);
  }
  return out.join('/');
}

export function relsPath(partPath) {
  const i = partPath.lastIndexOf('/') + 1;
  return `${partPath.slice(0, i)}_rels/${partPath.slice(i)}.rels`;
}

export async function readPart(zip, path) {
  const f = zip.file(path);
  return f ? parseXml(await f.async('string')) : null;
}

// A path like the given one that isn't taken: image1.png, image2.png and so on. Office reads
// image1.png and image1.PNG as the same part, and calls a file that has both corrupted.
export function freeName(zip, path) {
  const m = /^(.*?)(\d*)(\.[^./]+)$/.exec(path);
  const taken = new Set(Object.keys(zip.files).map((f) => f.toLowerCase()));
  let n = 1;
  while (taken.has(`${m[1]}${n}${m[3]}`.toLowerCase())) n++;
  return `${m[1]}${n}${m[3]}`;
}

export function relative(from, to) {
  const a = from.split('/').slice(0, -1);
  const b = to.split('/');
  while (a.length && b.length > 1 && a[0] === b[0]) { a.shift(); b.shift(); }
  return `${'../'.repeat(a.length)}${b.join('/')}`;
}

// Puts a picture in the file and links it to a part. Returns { rId, path }.
export async function addImage(zip, partPath, folder, pic) {
  const path = freeName(zip, `${folder}image1.${pic.ext}`);
  zip.file(path, pic.bytes);
  const doc = await readPart(zip, '[Content_Types].xml');
  const root = doc.documentElement;
  if (!kids(root, 'Default').some((d) => d.getAttribute('Extension').toLowerCase() === pic.ext)) {
    root.insertBefore(make(root, 'Default', { Extension: pic.ext, ContentType: pic.type }), root.firstChild);
    zip.file('[Content_Types].xml', serializeXml(doc));
  }
  return { rId: await addRel(zip, partPath, 'image', relative(partPath, path)), path };
}

// Adds a relationship to a part and returns its id.
export async function addRel(zip, partPath, type, target) {
  const path = relsPath(partPath);
  const doc = (await readPart(zip, path))
    || parseXml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
  const root = doc.documentElement;
  const used = new Set(kids(root).map((r) => r.getAttribute('Id')));
  let n = used.size + 1;
  while (used.has(`rId${n}`)) n++;
  root.append(make(root, 'Relationship', { Id: `rId${n}`, Type: `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}`, Target: target }));
  zip.file(path, serializeXml(doc));
  return `rId${n}`;
}

export async function setContentType(zip, partPath, type) {
  const doc = await readPart(zip, '[Content_Types].xml');
  const root = doc.documentElement;
  for (const o of kids(root, 'Override')) if (o.getAttribute('PartName') === `/${partPath}`) o.remove();
  if (type) root.append(make(root, 'Override', { PartName: `/${partPath}`, ContentType: type }));
  zip.file('[Content_Types].xml', serializeXml(doc));
}

// [Content_Types].xml goes first, as Office writes it.
export async function zipBytes(zip) {
  const { default: JSZip } = await import('jszip');
  const out = new JSZip();
  const names = Object.keys(zip.files).filter((n) => !zip.files[n].dir);
  names.sort((a, b) => (b === '[Content_Types].xml') - (a === '[Content_Types].xml'));
  for (const n of names) out.file(n, await zip.files[n].async('uint8array'), { createFolders: false });
  return out.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
}
