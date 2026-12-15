// Pictures added to Word and PowerPoint files: choosing one, checking it, and getting it
// into a format every version of Office can show.
const MAX_BYTES = 40 * 1024 * 1024;
const TYPES = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif' };

// The real format, whatever the file is called.
export function sniff(b) {
  if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return 'png';
  if (b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return 'jpeg';
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return 'gif';
  return null;
}

// Photos from phones are often stored sideways with a note to turn them. Returns that note
// (1 is upright).
export function turnOf(b) {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  for (let i = 2; i + 4 < b.length && b[i] === 0xff;) {
    const size = v.getUint16(i + 2);
    if (b[i + 1] === 0xe1 && i + 18 < b.length && v.getUint32(i + 4) === 0x45786966) {
      const t = i + 10;
      const le = v.getUint16(t) === 0x4949;
      const dir = t + v.getUint32(t + 4, le);
      if (dir + 2 > b.length) return 1;
      const n = v.getUint16(dir, le);
      for (let k = 0; k < n && dir + 14 + k * 12 <= b.length; k++) if (v.getUint16(dir + 2 + k * 12, le) === 0x0112) return v.getUint16(dir + 10 + k * 12, le);
      return 1;
    }
    if (b[i + 1] === 0xda) break;
    i += 2 + size;
  }
  return 1;
}

export function choosePicture() {
  return new Promise((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = 'image/png,image/jpeg,image/gif,image/webp,image/bmp';
    input.addEventListener('change', () => resolve(input.files[0] || null));
    input.addEventListener('cancel', () => resolve(null));
    input.click();
  });
}

export const pictureIn = (data) => Array.from(data?.files || []).find((f) => /^image\//.test(f.type)) || null;

// Returns { bytes, ext, type, w, h, url, name }; w and h are in pixels.
export async function readPicture(file) {
  if (file.size > MAX_BYTES) throw new Error('That picture is over 40 MB. Make it smaller and try again.');
  let bytes = new Uint8Array(await file.arrayBuffer());
  let ext = sniff(bytes);
  let bmp;
  try { bmp = await createImageBitmap(new Blob([bytes], { type: TYPES[ext] || file.type })); } catch { throw new Error('Pitview can\'t read that picture. Use a PNG, JPEG or GIF file.'); }
  const { width: w, height: h } = bmp;
  if (!ext || (ext === 'jpeg' && turnOf(bytes) > 1)) {
    const c = document.createElement('canvas');
    c.width = w;
    c.height = h;
    c.getContext('2d').drawImage(bmp, 0, 0);
    ext = ext || 'png';
    const blob = await new Promise((done) => { c.toBlob(done, TYPES[ext], 0.92); });
    if (!blob) throw new Error('That picture is too large for Pitview to convert.');
    bytes = new Uint8Array(await blob.arrayBuffer());
  }
  bmp.close();
  const type = TYPES[ext];
  return { bytes, ext, type, w, h, url: URL.createObjectURL(new Blob([bytes], { type })), name: (file.name || 'Picture').replace(/\.\w+$/, '') };
}

// The size that fits in maxW by maxH without making the picture bigger than it is.
export function fitPicture(p, maxW, maxH) {
  const k = Math.min(1, maxW / p.w, maxH / p.h);
  return { w: Math.max(1, Math.round(p.w * k)), h: Math.max(1, Math.round(p.h * k)) };
}
