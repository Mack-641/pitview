// A small reader for the compound file container (also called OLE2 or CFB) that the old
// Office formats (.doc, .xls, .ppt) and password-protected Office files use. It's written
// for hostile input: every sector number, chain and size is checked, chains that loop are
// caught, and nothing is read past the end of the file.

export class CfbError extends Error {
  constructor(message) {
    super(message);
    this.name = 'CfbError';
  }
}

const MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const FREE = 0xffffffff;
const END = 0xfffffffe;
const MAX_ENTRIES = 50000;
const MAX_STREAM = 512 * 1024 * 1024;

export function isCfb(bytes) {
  return bytes.length >= 512 && MAGIC.every((b, i) => bytes[i] === b);
}

// Returns { entries: [{ name, path, type, size }], has(path), read(path) => Uint8Array }.
// Paths join storage names with '/', e.g. 'WordDocument' or 'ObjectPool/_1234/Ole10Native'.
export function readCfb(input) {
  const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
  if (!isCfb(bytes)) throw new CfbError('Not a compound file.');
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (o) => dv.getUint16(o, true);
  const u32 = (o) => dv.getUint32(o, true);

  const shift = u16(0x1e);
  if (shift !== 9 && shift !== 12) throw new CfbError('Unsupported sector size.');
  const secSize = 1 << shift;
  const miniShift = u16(0x20);
  if (miniShift !== 6) throw new CfbError('Unsupported mini sector size.');
  const miniSize = 1 << miniShift;
  const nFat = u32(0x2c);
  const firstDir = u32(0x30);
  const cutoff = u32(0x38) || 4096;
  const firstMiniFat = u32(0x3c);
  const nMiniFat = u32(0x40);
  let difat = u32(0x44);
  const nDifat = u32(0x48);
  const nSectors = Math.floor((bytes.length - secSize) / secSize) + (((bytes.length - secSize) % secSize) ? 1 : 0);
  if (nSectors <= 0) throw new CfbError('The file is too short.');
  if (nFat > nSectors || nDifat > nSectors || nMiniFat > nSectors) throw new CfbError('The file is damaged (bad header).');

  const sectorOffset = (s) => {
    if (s >= nSectors) throw new CfbError('The file is damaged (sector out of range).');
    return (s + 1) * secSize;
  };
  const sector = (s) => {
    const o = sectorOffset(s);
    return bytes.subarray(o, Math.min(o + secSize, bytes.length));
  };

  // FAT sector list: 109 in the header, then the DIFAT chain.
  const fatSectors = [];
  for (let i = 0; i < 109 && fatSectors.length < nFat; i++) {
    const s = u32(0x4c + i * 4);
    if (s === FREE || s === END) break;
    fatSectors.push(s);
  }
  const perSector = secSize / 4;
  const seenDifat = new Set();
  for (let k = 0; k < nDifat && fatSectors.length < nFat && difat !== END && difat !== FREE; k++) {
    if (seenDifat.has(difat)) throw new CfbError('The file is damaged (looping sector list).');
    seenDifat.add(difat);
    const o = sectorOffset(difat);
    for (let i = 0; i < perSector - 1 && fatSectors.length < nFat; i++) {
      const s = u32(o + i * 4);
      if (s !== FREE && s !== END) fatSectors.push(s);
    }
    difat = u32(o + (perSector - 1) * 4);
  }
  const fat = new Uint32Array(fatSectors.length * perSector);
  fatSectors.forEach((s, k) => {
    const o = sectorOffset(s);
    for (let i = 0; i < perSector && o + i * 4 + 4 <= bytes.length; i++) fat[k * perSector + i] = u32(o + i * 4);
  });

  // Follows a chain of sectors, stopping on loops and bad links.
  function chain(start, table, limit) {
    const out = [];
    const seen = new Set();
    for (let s = start; s !== END && s !== FREE; s = table[s]) {
      if (s >= table.length || seen.has(s)) throw new CfbError('The file is damaged (broken sector chain).');
      if (out.length >= limit) throw new CfbError('The file is damaged (sector chain too long).');
      seen.add(s);
      out.push(s);
    }
    return out;
  }

  function readChain(start, size) {
    const sectors = chain(start, fat, Math.ceil(size / secSize) + 1);
    const out = new Uint8Array(size);
    let at = 0;
    for (const s of sectors) {
      if (at >= size) break;
      const part = sector(s).subarray(0, size - at);
      out.set(part, at);
      at += part.length;
    }
    if (at < size) throw new CfbError('The file is damaged (stream shorter than its size).');
    return out;
  }

  // Directory entries.
  const dirSectors = chain(firstDir, fat, nSectors);
  const entries = [];
  for (const s of dirSectors) {
    const o = sectorOffset(s);
    for (let i = 0; i < secSize / 128 && entries.length < MAX_ENTRIES; i++) {
      const e = o + i * 128;
      if (e + 128 > bytes.length) break;
      const nameLen = Math.min(64, u16(e + 64));
      let name = '';
      for (let k = 0; k + 1 < nameLen - 1; k += 2) name += String.fromCharCode(u16(e + k));
      entries.push({
        name,
        type: bytes[e + 66],
        left: u32(e + 68), right: u32(e + 72), child: u32(e + 76),
        start: u32(e + 116),
        size: shift === 9 ? u32(e + 120) : u32(e + 120) + u32(e + 124) * 2 ** 32,
      });
    }
  }
  const root = entries[0];
  if (!root || root.type !== 5) throw new CfbError('The file is damaged (no root entry).');

  // Mini stream and mini FAT (for streams under the cutoff).
  let miniFat = null;
  let miniStream = null;
  function loadMini() {
    if (miniStream) return;
    if (root.size > MAX_STREAM) throw new CfbError('The file is damaged (mini stream too large).');
    miniStream = readChain(root.start, root.size);
    const mf = firstMiniFat === END || firstMiniFat === FREE ? [] : chain(firstMiniFat, fat, nMiniFat + 1);
    miniFat = new Uint32Array(mf.length * perSector);
    mf.forEach((s, k) => {
      const o = sectorOffset(s);
      for (let i = 0; i < perSector && o + i * 4 + 4 <= bytes.length; i++) miniFat[k * perSector + i] = u32(o + i * 4);
    });
  }
  function readMini(start, size) {
    loadMini();
    const sectors = chain(start, miniFat, Math.ceil(size / miniSize) + 1);
    const out = new Uint8Array(size);
    let at = 0;
    for (const s of sectors) {
      if (at >= size) break;
      const o = s * miniSize;
      if (o >= miniStream.length) throw new CfbError('The file is damaged (mini sector out of range).');
      const part = miniStream.subarray(o, Math.min(o + miniSize, o + size - at, miniStream.length));
      out.set(part, at);
      at += part.length;
    }
    if (at < size) throw new CfbError('The file is damaged (stream shorter than its size).');
    return out;
  }

  // Walks the red-black trees of each storage to build paths.
  const list = [];
  const byPath = new Map();
  const visited = new Set();
  const stack = [[root.child, '']];
  while (stack.length) {
    const [id, prefix] = stack.pop();
    if (id === FREE || id >= entries.length) continue;
    if (visited.has(id)) throw new CfbError('The file is damaged (looping directory).');
    visited.add(id);
    const e = entries[id];
    stack.push([e.left, prefix], [e.right, prefix]);
    const path = prefix + e.name;
    if (e.type === 2) {
      const item = { name: e.name, path, type: 'stream', size: e.size, id };
      list.push(item);
      byPath.set(path, item);
    } else if (e.type === 1) {
      list.push({ name: e.name, path, type: 'storage', size: 0, id });
      stack.push([e.child, `${path}/`]);
    }
  }

  const cache = new Map();
  return {
    entries: list,
    has: (path) => byPath.has(path),
    size: (path) => byPath.get(path)?.size ?? -1,
    read(path) {
      const item = byPath.get(path);
      if (!item) return null;
      if (cache.has(path)) return cache.get(path);
      const e = entries[item.id];
      if (e.size > MAX_STREAM || e.size > bytes.length * 2) throw new CfbError('The file is damaged (stream too large).');
      const data = e.size < cutoff ? readMini(e.start, e.size) : readChain(e.start, e.size);
      cache.set(path, data);
      return data;
    },
  };
}
