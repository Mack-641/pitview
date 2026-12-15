// Finds the charts and pictures placed on Excel sheets (xl/drawings/drawingN.xml) and
// gives the cell anchors they sit on. Works on a JSZip archive.

const MAX_OBJECTS = 200;     // per sheet
const EMU_PER_PX = 9525;
const IMAGE_MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' };

const elems = (el) => (el ? Array.prototype.filter.call(el.childNodes, (n) => n.nodeType === 1) : []);
const kid = (el, name) => elems(el).find((c) => c.localName === name) || null;
const at = (el, ...names) => names.reduce((e, n) => kid(e, n), el);
function relId(el, local) {
  if (!el) return null;
  for (const a of Array.from(el.attributes)) if (a.localName === local && /relationships/.test(a.namespaceURI || a.name)) return a.value;
  return el.getAttribute(`r:${local}`);
}

export function resolvePath(dir, target) {
  if (target.startsWith('/')) return target.slice(1);
  const out = [];
  for (const p of (dir + target).split('/')) {
    if (p === '..') out.pop();
    else if (p !== '.' && p !== '') out.push(p);
  }
  return out.join('/');
}

export async function readXml(zip, partPath, parse) {
  const f = zip.file(partPath);
  if (!f) return null;
  return parse(await f.async('string'));
}

// Relationship id → { type, target } for a part.
export async function readRels(zip, partPath, parse) {
  const dir = partPath.slice(0, partPath.lastIndexOf('/') + 1);
  const doc = await readXml(zip, `${dir}_rels/${partPath.slice(dir.length)}.rels`, parse);
  const map = new Map();
  if (!doc) return map;
  for (const r of elems(doc.documentElement)) {
    if (r.localName !== 'Relationship') continue;
    const external = r.getAttribute('TargetMode') === 'External';
    const target = r.getAttribute('Target') || '';
    map.set(r.getAttribute('Id'), { type: (r.getAttribute('Type') || '').split('/').pop(), target: external ? null : resolvePath(dir, target) });
  }
  return map;
}

// Theme colours by name (dk1, lt1, accent1 …) from a theme part.
export async function readTheme(zip, partPath, parse) {
  const doc = await readXml(zip, partPath, parse);
  const theme = {};
  const scheme = doc && doc.getElementsByTagNameNS('*', 'clrScheme')[0];
  for (const c of elems(scheme)) {
    const v = elems(c)[0];
    const hex = v?.localName === 'srgbClr' ? v.getAttribute('val') : v?.getAttribute('lastClr');
    if (hex && /^[0-9A-F]{6}$/i.test(hex)) theme[c.localName] = hex.toUpperCase();
  }
  return theme;
}

// Sheet name → worksheet part path.
export async function sheetParts(zip, parse) {
  const wb = await readXml(zip, 'xl/workbook.xml', parse);
  const rels = await readRels(zip, 'xl/workbook.xml', parse);
  const out = new Map();
  const sheets = wb && kid(wb.documentElement, 'sheets');
  for (const s of elems(sheets)) {
    const rel = rels.get(relId(s, 'id'));
    if (rel?.target) out.set(s.getAttribute('name'), rel.target);
  }
  return out;
}

function anchorPoint(el) {
  if (!el) return null;
  const n = (name) => Math.max(0, Number(kid(el, name)?.textContent) || 0);
  return { c: n('col'), co: n('colOff') / EMU_PER_PX, r: n('row'), ro: n('rowOff') / EMU_PER_PX };
}

// The objects on one sheet: [{ kind: 'chart' | 'picture' | 'other', name, from, to, ext, part }].
// from/to are cell anchors (0-based column and row plus a pixel offset); ext is a size in px
// for anchors that give one cell and a size.
export async function sheetObjects(zip, sheetPath, parse) {
  const rels = await readRels(zip, sheetPath, parse);
  const out = [];
  for (const rel of rels.values()) {
    if (rel.type !== 'drawing' || !rel.target) continue;
    const doc = await readXml(zip, rel.target, parse);
    if (!doc) continue;
    const drels = await readRels(zip, rel.target, parse);
    for (const anchor of elems(doc.documentElement)) {
      if (out.length >= MAX_OBJECTS) break;
      if (!/Anchor$/.test(anchor.localName)) continue;
      const from = anchorPoint(kid(anchor, 'from'));
      const to = anchorPoint(kid(anchor, 'to'));
      const extEl = kid(anchor, 'ext');
      const ext = extEl ? { w: Number(extEl.getAttribute('cx')) / EMU_PER_PX, h: Number(extEl.getAttribute('cy')) / EMU_PER_PX } : null;
      const posEl = kid(anchor, 'pos');
      const pos = posEl ? { x: Number(posEl.getAttribute('x')) / EMU_PER_PX, y: Number(posEl.getAttribute('y')) / EMU_PER_PX } : null;
      for (const obj of elems(anchor)) {
        const name = at(obj, 'nvGraphicFramePr', 'cNvPr')?.getAttribute('name') || at(obj, 'nvPicPr', 'cNvPr')?.getAttribute('name') || '';
        if (obj.localName === 'graphicFrame') {
          const data = at(obj, 'graphic', 'graphicData');
          const chartEl = data && elems(data).find((c) => c.localName === 'chart');
          const target = chartEl ? drels.get(relId(chartEl, 'id'))?.target : null;
          out.push({ kind: target ? 'chart' : 'other', name, from, to, ext, pos, part: target });
        } else if (obj.localName === 'pic') {
          const blip = at(obj, 'blipFill', 'blip');
          const target = drels.get(relId(blip, 'embed'))?.target || null;
          out.push({ kind: 'picture', name, from, to, ext, pos, part: target });
        } else if (obj.localName === 'grpSp' || obj.localName === 'sp' || obj.localName === 'cxnSp') {
          // Shapes, text boxes and groups aren't drawn; listed so the sheet can say so.
          out.push({ kind: 'shape', name, from, to, ext, pos, part: null });
        }
      }
    }
  }
  return out;
}

// A blob: URL for a picture part, or null for formats a browser can't show (EMF, WMF, TIFF).
export async function pictureUrl(zip, part) {
  const f = part && zip.file(part);
  const mime = IMAGE_MIME[(part || '').split('.').pop().toLowerCase()];
  if (!f || !mime) return null;
  const blob = await f.async('blob');
  return URL.createObjectURL(new Blob([blob], { type: mime }));
}
