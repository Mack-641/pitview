// Checks a file before any parser touches it.
//
// Office files are zip archives. A small file can declare parts that expand to many
// gigabytes (a "zip bomb"), which would hang or crash the viewer. The zip's central
// directory lists every part with its compressed and uncompressed size, so we read that
// first and refuse files whose parts are far too big. Old binary Office files (.doc, .xls,
// .ppt) and password-protected files use a different container (an OLE compound file).
// We read its directory to tell which app wrote it, or that it is password-protected.
import { readCfb } from './cfb.js';

export const LIMITS = {
  totalUncompressed: 1024 * 1024 * 1024, // 1 GB for all parts together
  xmlPart: 200 * 1024 * 1024,            // 200 MB for any one XML or text part
  maxEntries: 20000,                      // parts in one file
  maxRatio: 200,                          // uncompressed / compressed, checked on big parts
  ratioFloor: 20 * 1024 * 1024,           // only parts over 20 MB are ratio-checked
};

const OLE_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

export class FileCheckError extends Error {
  constructor(message, code) {
    super(message);
    this.name = 'FileCheckError';
    this.code = code;
  }
}

export function isOleFile(bytes) {
  return bytes.length >= 8 && OLE_MAGIC.every((b, i) => bytes[i] === b);
}

// Reads the central directory and returns { entries, total }. Throws FileCheckError
// when the archive is malformed, uses Zip64, or breaks a limit.
export function checkZip(buffer, limits = LIMITS) {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const n = bytes.length;
  if (n < 22) throw new FileCheckError('The file is too short to be an Office document.', 'not-zip');

  // End of central directory record: within the last 65,557 bytes (22 + max comment).
  let eocd = -1;
  for (let i = n - 22; i >= Math.max(0, n - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new FileCheckError('The file is not a valid Office document (no zip directory).', 'not-zip');

  const count = view.getUint16(eocd + 10, true);
  const cdSize = view.getUint32(eocd + 12, true);
  const cdOffset = view.getUint32(eocd + 16, true);
  if (count === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
    throw new FileCheckError('The file uses a zip format for files over 4 GB, which LiteOffice does not open.', 'zip64');
  }
  if (count > limits.maxEntries) throw new FileCheckError(`The file has ${count.toLocaleString()} parts, more than LiteOffice opens.`, 'too-many');
  if (cdOffset + cdSize > n) throw new FileCheckError('The file is damaged (its zip directory points past the end).', 'corrupt');

  const entries = [];
  let total = 0;
  let p = cdOffset;
  for (let k = 0; k < count; k++) {
    if (p + 46 > n || view.getUint32(p, true) !== 0x02014b50) {
      throw new FileCheckError('The file is damaged (bad zip directory entry).', 'corrupt');
    }
    const compressed = view.getUint32(p + 20, true);
    const size = view.getUint32(p + 24, true);
    const nameLen = view.getUint16(p + 28, true);
    const extraLen = view.getUint16(p + 30, true);
    const commentLen = view.getUint16(p + 32, true);
    if (p + 46 + nameLen > n) throw new FileCheckError('The file is damaged (bad zip directory entry).', 'corrupt');
    const name = new TextDecoder().decode(bytes.subarray(p + 46, p + 46 + nameLen));
    if (size === 0xffffffff || compressed === 0xffffffff) {
      throw new FileCheckError('The file uses a zip format for files over 4 GB, which LiteOffice does not open.', 'zip64');
    }
    const media = /(^|\/)(media|embeddings)\//i.test(name);
    if (!media && size > limits.xmlPart) {
      throw new FileCheckError(`Part "${name}" would expand to ${mb(size)}, which is too big to show safely.`, 'part-too-big');
    }
    if (size > limits.ratioFloor && size / Math.max(1, compressed) > limits.maxRatio) {
      throw new FileCheckError(`Part "${name}" expands ${Math.round(size / Math.max(1, compressed))} times, which looks like a zip bomb.`, 'ratio');
    }
    total += size;
    if (total > limits.totalUncompressed) {
      throw new FileCheckError(`The file would expand to more than ${mb(limits.totalUncompressed)}, which is too big to show safely.`, 'total-too-big');
    }
    entries.push({ name, size, compressed });
    p += 46 + nameLen + extraLen + commentLen;
  }
  return { entries, total };
}

// Which app wrote an OLE compound file: { kind: 'word' | 'excel' | 'ppt' }. Throws for
// password-protected files and for compound files that are not Office documents.
export function sniffOle(bytes) {
  let cfb;
  try { cfb = readCfb(bytes); } catch {
    throw new FileCheckError('This file is damaged, so LiteOffice can\'t read it.', 'corrupt');
  }
  if (cfb.has('EncryptionInfo') || cfb.has('EncryptedPackage')) {
    throw new FileCheckError('This file is protected with a password. Open it in Office, remove the password and save it again, then open it here.', 'encrypted');
  }
  if (cfb.has('WordDocument')) return { kind: 'word', legacy: true };
  if (cfb.has('Workbook') || cfb.has('Book')) return { kind: 'excel', legacy: true };
  if (cfb.has('PowerPoint Document')) return { kind: 'ppt', legacy: true };
  throw new FileCheckError("This is an older kind of Office or Windows file that LiteOffice doesn't open.", 'ole');
}

// Checks the bytes of a file of the given kind (word, excel, ppt, csv) before parsing.
// For an old binary Office file it returns { kind, legacy: true } with the kind its
// content shows, which can differ from its name.
export function checkFile(buffer, kind) {
  if (kind === 'csv') return null;
  const bytes = new Uint8Array(buffer);
  if (isOleFile(bytes)) return sniffOle(bytes);
  if (!(bytes[0] === 0x50 && bytes[1] === 0x4b)) {
    throw new FileCheckError("This doesn't look like an Office document. It may be damaged or a different kind of file with an Office name.", 'not-zip');
  }
  return checkZip(bytes);
}

function mb(n) {
  return n >= 1024 ** 3 ? `${(n / 1024 ** 3).toFixed(1)} GB` : `${Math.round(n / 1024 ** 2)} MB`;
}
