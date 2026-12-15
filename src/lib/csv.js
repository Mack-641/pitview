// RFC 4180 CSV parser with delimiter detection (comma, semicolon, tab or pipe).
export function detectDelimiter(text) {
  const sample = text.slice(0, 20000).split(/\r?\n/).slice(0, 20);
  let best = ',';
  let bestScore = -1;
  for (const d of [',', ';', '\t', '|']) {
    const counts = sample.map((line) => countOutsideQuotes(line, d)).filter((c) => c > 0);
    if (!counts.length) continue;
    const same = counts.filter((c) => c === counts[0]).length;
    const score = same * 10 + counts[0];
    if (score > bestScore) { bestScore = score; best = d; }
  }
  return best;
}

function countOutsideQuotes(line, d) {
  let n = 0;
  let q = false;
  for (const ch of line) {
    if (ch === '"') q = !q;
    else if (ch === d && !q) n++;
  }
  return n;
}

// Parses CSV text into rows of strings. Stops at maxRows rows or maxCells fields so a huge
// file can't exhaust memory; `truncated` then says so. Fields are sliced from the text
// rather than built a character at a time, which keeps big files fast. Give `ends` an array
// to also learn where each row's text ends, line break included.
export function parseCsv(text, delimiter = detectDelimiter(text), maxRows = 1_000_000, maxCells = 5_000_000, ends = null) {
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const D = delimiter.charCodeAt(0);
  const Q = 34;
  const CR = 13;
  const LF = 10;
  const rows = [];
  let row = [];
  let cells = 0;
  let i = 0;
  const n = text.length;
  let endedOnDelimiter = false;
  while (i < n) {
    let field;
    if (text.charCodeAt(i) === Q) {
      // Quoted field: "" inside is a literal quote.
      let j = i + 1;
      let out = '';
      for (;;) {
        const k = text.indexOf('"', j);
        if (k < 0) { out += text.slice(j); j = n; break; }
        out += text.slice(j, k);
        if (text.charCodeAt(k + 1) === Q) { out += '"'; j = k + 2; continue; }
        j = k + 1;
        break;
      }
      // Anything between the closing quote and the next separator is kept, as Excel does.
      let e = j;
      while (e < n) { const c = text.charCodeAt(e); if (c === D || c === CR || c === LF) break; e++; }
      field = e > j ? out + text.slice(j, e) : out;
      i = e;
    } else {
      let e = i;
      while (e < n) { const c = text.charCodeAt(e); if (c === D || c === CR || c === LF) break; e++; }
      field = text.slice(i, e);
      i = e;
    }
    row.push(field);
    cells++;
    endedOnDelimiter = false;
    if (i >= n) break;
    const c = text.charCodeAt(i);
    if (c === D) {
      i++;
      endedOnDelimiter = true;
      continue;
    }
    // End of line.
    rows.push(row);
    row = [];
    i += c === CR && text.charCodeAt(i + 1) === LF ? 2 : 1;
    ends?.push(i);
    if (rows.length >= maxRows) return { rows, delimiter, truncated: i < n, reason: 'rows' };
    if (cells >= maxCells) return { rows, delimiter, truncated: i < n, reason: 'cells' };
  }
  if (endedOnDelimiter) row.push('');
  if (row.length) { rows.push(row); ends?.push(n); }
  return { rows, delimiter, truncated: false };
}

export function decodeText(buffer) {
  const bytes = new Uint8Array(buffer);
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}
