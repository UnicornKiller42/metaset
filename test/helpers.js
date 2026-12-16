// Test helpers: hand-written fixture PDFs, pdf.js read-back, and byte
// searches that also look inside every compressed stream.

import assert from 'node:assert/strict';
import { deflateSync, inflateSync, constants as zc } from 'node:zlib';
import * as pdfjs from '../vendor/pdfjs/pdf.min.mjs';

pdfjs.GlobalWorkerOptions.workerSrc = new URL('../vendor/pdfjs/pdf.worker.min.mjs', import.meta.url).href;

const latin1 = (b) => Buffer.from(b).toString('latin1');

// ---------------------------------------------------------------- fixture builder

// A stream object body with the right /Length. data: string (latin1) or bytes.
export function stream(dict, data, { flate = false } = {}) {
  let bytes = typeof data === 'string' ? Buffer.from(data, 'latin1') : Buffer.from(data);
  if (flate) {
    bytes = deflateSync(bytes);
    dict = `${dict} /Filter /FlateDecode`;
  }
  return Buffer.concat([Buffer.from(`<< ${dict} /Length ${bytes.length} >>\nstream\n`, 'latin1'), bytes, Buffer.from('\nendstream', 'latin1')]);
}

// A PDF built from revisions; each later revision is an incremental update.
// revision = {
//   objects: [[num, body]],              // body: string or Buffer
//   objStm: { num, objects: [[num, body]] },  // packed into an object stream
//   trailer: '/Root 1 0 R /Info 5 0 R',  // extra trailer keys
//   xrefStream: 99,                      // write an xref stream with this number
// }
export function makePdf(revisions, { version = '1.4' } = {}) {
  const chunks = [];
  let size = 0;
  const push = (x) => {
    const b = typeof x === 'string' ? Buffer.from(x, 'latin1') : Buffer.from(x);
    chunks.push(b);
    size += b.length;
  };
  push(`%PDF-${version}\n%\xe2\xe3\xcf\xd3\n`);
  let prev = null;
  let maxNum = 0;
  revisions.forEach((rev, ri) => {
    const entries = new Map();
    for (const [num, body] of rev.objects ?? []) {
      entries.set(num, { off: size });
      push(`${num} 0 obj\n`);
      push(body);
      push('\nendobj\n');
    }
    if (rev.objStm) {
      let head = '';
      let data = '';
      rev.objStm.objects.forEach(([n, body], i) => {
        head += `${n} ${data.length} `;
        data += `${body}\n`;
        entries.set(n, { stm: rev.objStm.num, idx: i });
      });
      const z = deflateSync(Buffer.from(head + data, 'latin1'));
      entries.set(rev.objStm.num, { off: size });
      push(`${rev.objStm.num} 0 obj\n<< /Type /ObjStm /N ${rev.objStm.objects.length} /First ${head.length} /Filter /FlateDecode /Length ${z.length} >>\nstream\n`);
      push(z);
      push('\nendstream\nendobj\n');
    }
    if (ri === 0) entries.set(0, { free: true });
    if (rev.xrefStream) entries.set(rev.xrefStream, { off: null });
    maxNum = Math.max(maxNum, ...entries.keys());
    const xrefAt = size;
    const prevKey = prev != null ? ` /Prev ${prev}` : '';
    const nums = [...entries.keys()].sort((a, b) => a - b);
    if (rev.xrefStream) {
      entries.get(rev.xrefStream).off = xrefAt;
      const rows = [];
      const index = [];
      for (const n of nums) {
        index.push(n, 1);
        const e = entries.get(n);
        const row = Buffer.alloc(7);
        if (e.free) row.writeUInt8(0, 0), row.writeUInt32BE(0, 1), row.writeUInt16BE(65535, 5);
        else if (e.stm != null) row.writeUInt8(2, 0), row.writeUInt32BE(e.stm, 1), row.writeUInt16BE(e.idx, 5);
        else row.writeUInt8(1, 0), row.writeUInt32BE(e.off, 1), row.writeUInt16BE(0, 5);
        rows.push(row);
      }
      const z = deflateSync(Buffer.concat(rows));
      push(`${rev.xrefStream} 0 obj\n<< /Type /XRef /W [1 4 2] /Index [${index.join(' ')}] /Size ${maxNum + 1} ${rev.trailer ?? ''}${prevKey} /Filter /FlateDecode /Length ${z.length} >>\nstream\n`);
      push(z);
      push('\nendstream\nendobj\n');
    } else {
      let x = 'xref\n';
      for (const n of nums) {
        const e = entries.get(n);
        x += `${n} 1\n${e.free ? '0000000000 65535 f' : `${String(e.off).padStart(10, '0')} 00000 n`}\r\n`;
      }
      push(`${x}trailer\n<< /Size ${maxNum + 1} ${rev.trailer ?? ''}${prevKey} >>\n`);
    }
    push(`startxref\n${xrefAt}\n%%EOF\n`);
    prev = xrefAt;
  });
  return new Uint8Array(Buffer.concat(chunks));
}

// Page objects 2 (Pages), 3.. (Page), content and a font, for `texts`
// (one per page). Returns [[num, body]] starting at `first`.
export function pages(texts, { first = 2, flate = false } = {}) {
  const objs = [];
  const font = first + 1 + texts.length * 2;
  const kids = texts.map((_, i) => `${first + 1 + i * 2} 0 R`).join(' ');
  objs.push([first, `<< /Type /Pages /Kids [${kids}] /Count ${texts.length} >>`]);
  texts.forEach((t, i) => {
    const page = first + 1 + i * 2;
    objs.push([page, `<< /Type /Page /Parent ${first} 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 ${font} 0 R >> >> /Contents ${page + 1} 0 R >>`]);
    objs.push([page + 1, stream('', `BT /F1 24 Tf 72 700 Td (${t}) Tj ET`, { flate })]);
  });
  objs.push([font, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>']);
  return objs;
}

// ---------------------------------------------------------------- byte searches

// Every encoding a string can take in a PDF file: Latin-1/UTF-8, UTF-16BE,
// and those as hex (either case).
function forms(value) {
  const out = new Set();
  const encs = [Buffer.from(value, 'latin1'), Buffer.from(value, 'utf8')];
  const u16 = Buffer.alloc(value.length * 2);
  for (let i = 0; i < value.length; i++) u16.writeUInt16BE(value.charCodeAt(i), i * 2);
  encs.push(u16);
  for (const b of encs) {
    out.add(latin1(b));
    out.add(b.toString('hex'));
    out.add(b.toString('hex').toUpperCase());
  }
  return [...out].filter((s) => s.length >= 3);
}

// The data of every stream in the file, inflated with zlib where it is
// FlateDecode (independent of metaset's own inflate).
export function inflatedStreams(bytes) {
  const src = latin1(bytes);
  const out = [];
  const re = /(?<!end)stream\r?\n/g;
  let m;
  while ((m = re.exec(src))) {
    const start = m.index + m[0].length;
    const end = src.indexOf('endstream', start);
    if (end < 0) break;
    const data = Buffer.from(bytes.subarray(start, end));
    try {
      out.push(inflateSync(data, { finishFlush: zc.Z_SYNC_FLUSH }));
    } catch {
      // not Flate data
    }
    re.lastIndex = end + 9;
  }
  return out;
}

// Where `value` occurs in the file bytes or in any inflated stream: [] if nowhere.
export function findValue(bytes, value) {
  const hay = [latin1(bytes), ...inflatedStreams(bytes).map(latin1)];
  const hits = [];
  for (const f of forms(value)) for (const h of hay) if (h.includes(f)) hits.push(f);
  return hits;
}

export function assertAbsent(bytes, values) {
  for (const v of values) assert.deepEqual(findValue(bytes, v), [], `old value still in output: ${JSON.stringify(v)}`);
}

// ---------------------------------------------------------------- pdf.js

export async function openPdf(bytes) {
  const task = pdfjs.getDocument({
    data: new Uint8Array(bytes), // pdf.js takes ownership of the buffer
    isEvalSupported: false,
    useSystemFonts: false,
    disableFontFace: true,
    verbosity: 0,
  });
  return task.promise;
}

// { pages, text: [per page], info, metadata (Map-like or null) } via pdf.js.
export async function pdfjsRead(bytes) {
  const doc = await openPdf(bytes);
  try {
    const text = [];
    for (let i = 1; i <= doc.numPages; i++) {
      const page = await doc.getPage(i);
      const tc = await page.getTextContent();
      text.push(tc.items.map((it) => it.str).join(''));
    }
    const { info, metadata } = await doc.getMetadata();
    return { pages: doc.numPages, text, info, metadata };
  } finally {
    await (doc.destroy ? doc.destroy() : doc.loadingTask.destroy());
  }
}

export { pdfjs };
