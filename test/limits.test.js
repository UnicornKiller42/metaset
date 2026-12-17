// Hostile and broken files: each must end quickly, in a clear error or a
// plain result, instead of hanging the tab or filling its memory. Inputs are
// small (a few hundred KB at most); the checks are on time and on the error.
// Each case took seconds, ran out of memory or overflowed the stack before
// its limit was added.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { deflateRawSync, deflateSync } from 'node:zlib';
import { inflate, InflateLimitError } from '../src/inflate.js';
import { readZip, crc32, ZipError, ZipLimitError } from '../src/zip.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readMetadata, writeMetadata, parseXmp } from '../src/pdf.js';
import { PDFDocument, PDFLimitError } from '../src/document.js';
import { Lexer, ParseError, parseValue } from '../src/objects.js';
import { parsePdfDate, parseIsoDate } from '../src/text.js';
import { checkGone, zipEntries, VerifyLimitError } from '../src/verify.js';

// fn() must finish within `ms`; returns what it returned or threw.
function within(ms, fn) {
  const t = performance.now();
  let out;
  try {
    out = { value: fn() };
  } catch (err) {
    out = { error: err };
  }
  const took = performance.now() - t;
  assert.ok(took < ms, `took ${Math.round(took)} ms, more than ${ms} ms`);
  return out;
}

// ---------------------------------------------------------------- builders

// Raw deflate (one fixed-Huffman block) that unpacks to `n` zero bytes:
// a literal 0, then copies of 258 bytes at distance 1 (13 bits each).
function bombRaw(n) {
  const out = [];
  let buf = 0;
  let cnt = 0;
  const bits = (v, k) => {
    buf |= v << cnt;
    cnt += k;
    while (cnt >= 8) {
      out.push(buf & 255);
      buf >>>= 8;
      cnt -= 8;
    }
  };
  bits(1, 1);
  bits(1, 2);
  bits(0x0c, 8); // literal 0 (code 0x30, bit-reversed)
  let left = n - 1;
  for (; left >= 258; left -= 258) {
    bits(0xa3, 8); // length 258 (code 0xc5, bit-reversed)
    bits(0, 5); // distance 1
  }
  for (; left > 0; left--) bits(0x0c, 8);
  bits(0, 7); // end of block
  if (cnt) bits(0, 8 - cnt);
  return Buffer.from(out);
}
const bombZlib = (n) => Buffer.concat([Buffer.from([0x78, 0x01]), bombRaw(n)]);

const u16 = (v) => Buffer.from([v & 255, (v >>> 8) & 255]);
const u32 = (v) => {
  const b = Buffer.alloc(4);
  b.writeUInt32LE(v >>> 0);
  return b;
};

// entries: [{ name, data (as stored in the zip), method, size, crc, at? }]
// `at` puts the central record on the local header of an earlier entry.
function zip(entries) {
  const parts = [];
  const cd = [];
  const offsets = [];
  let off = 0;
  for (const e of entries) {
    const name = Buffer.from(e.name);
    let lo = off;
    if (e.at !== undefined) lo = offsets[e.at];
    else {
      const h = Buffer.concat([u32(0x04034b50), u16(20), u16(0), u16(e.method), u16(0), u16(0x21), u32(e.crc), u32(e.data.length), u32(e.size), u16(name.length), u16(0), name, e.data]);
      parts.push(h);
      off += h.length;
    }
    offsets.push(lo);
    cd.push(Buffer.concat([u32(0x02014b50), u16(20), u16(20), u16(0), u16(e.method), u16(0), u16(0x21), u32(e.crc), u32(e.data.length), u32(e.size), u16(name.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(lo), name]));
  }
  const cdb = Buffer.concat(cd);
  const eocd = Buffer.concat([u32(0x06054b50), u16(0), u16(0), u16(entries.length), u16(entries.length), u32(cdb.length), u32(off), u16(0)]);
  return Buffer.concat([...parts, cdb, eocd]);
}
const stored = (name, s) => {
  const d = Buffer.from(s);
  return { name, data: d, method: 0, size: d.length, crc: crc32(d) };
};
const deflated = (name, s) => {
  const d = Buffer.from(s);
  return { name, data: deflateRawSync(d), method: 8, size: d.length, crc: crc32(d) };
};
const CT = '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
const docx = (...extra) => zip([stored('[Content_Types].xml', CT), ...extra]);

// A PDF with a classic xref table. objects: [[num, body (string or Buffer)]].
function pdf(objects, trailer = '/Root 1 0 R') {
  const chunks = [Buffer.from('%PDF-1.7\n')];
  let size = chunks[0].length;
  const offs = new Map();
  let max = 0;
  for (const [n, body] of objects) {
    offs.set(n, size);
    max = Math.max(max, n);
    const b = Buffer.concat([Buffer.from(`${n} 0 obj\n`), Buffer.isBuffer(body) ? body : Buffer.from(body, 'latin1'), Buffer.from('\nendobj\n')]);
    chunks.push(b);
    size += b.length;
  }
  const rows = [];
  for (let i = 1; i <= max; i++) rows.push(offs.has(i) ? `${String(offs.get(i)).padStart(10, '0')} 00000 n\r\n` : '0000000000 65535 f\r\n');
  chunks.push(Buffer.from(`xref\n0 ${max + 1}\n0000000000 65535 f\r\n${rows.join('')}trailer\n<< /Size ${max + 1} ${trailer} >>\nstartxref\n${size}\n%%EOF\n`, 'latin1'));
  return Buffer.concat(chunks);
}
const streamObj = (dict, data) => Buffer.concat([Buffer.from(`<< ${dict} /Length ${data.length} >>\nstream\n`, 'latin1'), data, Buffer.from('\nendstream', 'latin1')]);
const PAGES = [[2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'], [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] >>']];
const CATALOG = [1, '<< /Type /Catalog /Pages 2 0 R >>'];

// ---------------------------------------------------------------- inflate

describe('inflate limit', () => {
  test('stops at the limit instead of unpacking a bomb', () => {
    const { error } = within(500, () => inflate(bombZlib(4 << 20), { max: 64 * 1024 }));
    assert.ok(error instanceof InflateLimitError, String(error));
    assert.match(error.message, /more than 64 KB/);
  });

  test('a stream that fits is unpacked as before', () => {
    assert.equal(inflate(bombZlib(100000), { max: 100000 }).length, 100000);
  });
});

// ---------------------------------------------------------------- zip

describe('zip limits', () => {
  test('an entry stops unpacking at the size its header declares', () => {
    const f = docx({ name: 'docProps/core.xml', data: bombRaw(8 << 20), method: 8, size: 100, crc: 0 });
    const e = readZip(f).entries.find((x) => x.name === 'docProps/core.xml');
    const { error } = within(500, () => e.read());
    assert.ok(error instanceof ZipError, String(error));
    assert.match(error.message, /more than the 100 bytes its header declares/);
  });

  test('entries that share bytes (an overlapping zip bomb) are refused', () => {
    const bomb = { name: 'word/a.xml', data: bombRaw(1 << 20), method: 8, size: 1 << 20, crc: 0 };
    const f = zip([stored('[Content_Types].xml', CT), bomb, { ...bomb, name: 'word/b.xml', at: 1 }, { ...bomb, name: 'word/c.xml', at: 1 }]);
    assert.throws(() => readZip(f), /share the same bytes/);
    assert.throws(() => readOfficeMetadata(f), /share the same bytes/);
  });

  test('a part or all parts together may unpack only so far', () => {
    const f = zip([stored('a', 'x'.repeat(1000)), stored('b', 'y'.repeat(1000)), stored('c', 'z'.repeat(3000))]);
    const z = readZip(f, { maxPart: 2000, maxTotal: 1500, perByte: 0 });
    assert.equal(z.entries[0].read().length, 1000);
    assert.throws(() => z.entries[1].read(), (err) => err instanceof ZipLimitError && /more than 1.5 KB together/.test(err.message));
    assert.throws(() => z.entries[2].read(), (err) => err instanceof ZipLimitError && /more than the 2 KB/.test(err.message));
  });

  test('the total grows with the file: a file whose parts are its size can be read twice over', () => {
    // Pictures barely compress, so reading every one unpacks about the file's
    // own size; a deck of 600 MB of photos must not hit a fixed 512 MB.
    const f = zip([stored('a', 'x'.repeat(1000)), stored('b', 'y'.repeat(1000)), stored('c', 'z'.repeat(1000))]);
    const z = readZip(f, { maxTotal: 1500 });
    for (let round = 0; round < 2; round++) for (const e of z.entries) assert.equal(e.read().length, 1000);
  });

  test('a video or embedded file past the part limit does not stop the read or the save', () => {
    // Each declares 300 MB (as a long video would); its first bytes are not a
    // picture or an Office package, so metaset never unpacks it.
    const big = (name) => ({ name, data: Buffer.from([3, 0]), method: 8, size: 300 * 1024 * 1024, crc: 0 });
    const f = docx(big('word/media/media1.mp4'), big('word/embeddings/oleObject1.bin'), stored('word/media/media2.mp4', 'ftypisom video'));
    const { value, error } = within(500, () => readOfficeMetadata(f));
    assert.equal(error, undefined, String(error));
    assert.ok(value.warnings.some((w) => w.type === 'embedded-files' && w.parts.includes('word/embeddings/oleObject1.bin')));
    const out = writeOfficeMetadata(f, { core: { title: 'x' } }, { removeAll: true });
    const names = readZip(out).entries.map((e) => e.name);
    assert.ok(names.includes('word/media/media1.mp4') && names.includes('word/embeddings/oleObject1.bin'));
  });

  test('a scanned part that declares more than the part limit ends the read with that error', () => {
    const f = docx({ name: 'word/document.xml', data: Buffer.from([3, 0]), method: 8, size: 300 * 1024 * 1024, crc: 0 });
    const { error } = within(500, () => readOfficeMetadata(f));
    assert.ok(error instanceof ZipLimitError, String(error));
    assert.match(error.message, /word\/document\.xml unpacks to 300 MB, more than the 256 MB/);
  });
});

// ---------------------------------------------------------------- Office XML

describe('Office XML limits', () => {
  test('deep nesting in core.xml is a warning, not a stack overflow', () => {
    const n = 100000;
    const core = `<cp:coreProperties xmlns:cp="x" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>${'<a>'.repeat(n)}${'</a>'.repeat(n)}</dc:title></cp:coreProperties>`;
    const { value, error } = within(1000, () => readOfficeMetadata(docx(deflated('docProps/core.xml', core))));
    assert.equal(error, undefined, String(error));
    assert.equal(value.core.title, null);
    assert.ok(value.warnings.some((w) => /nested more than 256 levels/.test(w.message)));
  });

  test('a metadata part with more than a million elements is a warning', () => {
    const core = `<cp:coreProperties xmlns:cp="x">${'<a/>'.repeat(1000001)}</cp:coreProperties>`;
    const { value } = within(3000, () => readOfficeMetadata(docx(deflated('docProps/core.xml', core))));
    assert.ok(value.warnings.some((w) => /more than 1000000 elements/.test(w.message)));
  });

  test('unclosed tags do not make the name scans quadratic', () => {
    within(500, () => readOfficeMetadata(docx(deflated('word/document.xml', '<w:ins '.repeat(30000)), deflated('word/comments.xml', '<w:comment '.repeat(20000)))));
    within(500, () => writeOfficeMetadata(docx(deflated('word/document.xml', '<w:ins w:author="a '.repeat(11000))), {}, { trackedChangeAuthors: 'Z' }));
    within(500, () => writeOfficeMetadata(docx(deflated('xl/comments1.xml', `<author>a</author>${'<t '.repeat(70000)}`)), {}, { commentAuthors: 'Z' }));
    const people = deflated('word/people.xml', '<w15:person w15:author="a">'.repeat(30000));
    within(500, () => writeOfficeMetadata(docx(people, deflated('word/comments.xml', '<w:comment w:author="a">')), {}, { commentAuthors: 'Z' }));
  });

  test('200,000 tracked-change authors do not overflow the stack', () => {
    let x = '';
    for (let i = 0; i < 200000; i++) x += `<w:ins w:author="a${i}">`;
    const { value, error } = within(2000, () => readOfficeMetadata(docx(deflated('word/document.xml', x))));
    assert.equal(error, undefined, String(error));
    assert.equal(value.warnings.find((w) => w.type === 'tracked-change-authors').names.length, 200000);
  });
});

// ---------------------------------------------------------------- PDF

describe('PDF limits', () => {
  test('nesting deeper than 256 is a parse error, not a stack overflow', () => {
    assert.throws(() => parseValue(new Lexer(Buffer.from('['.repeat(5000)))), (err) => err instanceof ParseError && /nested more than 256/.test(err.message));
    assert.throws(() => parseValue(new Lexer(Buffer.from('<< /A '.repeat(5000)))), ParseError);
    assert.equal(parseValue(new Lexer(Buffer.from(`${'['.repeat(200)}1${']'.repeat(200)}`))).length, 1);
  });

  test('an xref stream with zero-byte rows does not make entries out of nothing', () => {
    const f = pdf([CATALOG, ...PAGES]).toString('latin1');
    const at = f.indexOf('xref\n');
    const xs = streamObj('/Type /XRef /Size 5000000 /W [0 0 0] /Root 1 0 R', Buffer.alloc(0));
    const bad = Buffer.concat([Buffer.from(f.slice(0, at), 'latin1'), Buffer.from('9 0 obj\n'), xs, Buffer.from(`\nendobj\nstartxref\n${at}\n%%EOF\n`)]);
    const { value, error } = within(500, () => readMetadata(bad));
    assert.equal(error, undefined, String(error));
    assert.equal(value.pageCount, 1);
  });

  test('a Flate or ASCII85 stream stops at the unpack limit', () => {
    const f = pdf([CATALOG, ...PAGES, [4, streamObj('/Filter /FlateDecode', bombZlib(1 << 20))], [5, streamObj('/Filter /ASCII85Decode', Buffer.alloc(100000, 'z'))]]);
    const doc = new PDFDocument(f, { maxInflate: 64 * 1024 });
    for (const num of [4, 5]) {
      assert.throws(() => doc.decodeStream(doc.getObject(num)), (err) => err instanceof PDFLimitError && /more than 64 KB/.test(err.message));
    }
    assert.equal(new PDFDocument(f).decodeStream(new PDFDocument(f).getObject(5)).length, 400000);
  });

  test('objects whose offsets are all off are found with one scan, not one per object', () => {
    const objs = [...PAGES];
    let refs = '';
    for (let i = 10; i < 16010; i++) {
      objs.push([i, '(x)']);
      refs += `${i} 0 R `;
    }
    objs.unshift([1, `<< /Type /Catalog /Pages 2 0 R /X [${refs}] >>`]);
    const s = pdf(objs).toString('latin1').replace(/(\d{10}) 00000 n/g, (m, o) => `${String(+o + 1).padStart(10, '0')} 00000 n`);
    const { error } = within(1500, () => writeMetadata(Buffer.from(s, 'latin1'), {}));
    assert.equal(error, undefined, String(error));
  });

  test('a file of unclosed trailers, dictionaries or strings ends quickly', () => {
    const cases = [
      '%PDF-1.4\n' + 'trailer <<'.repeat(10000),
      '%PDF-1.4\n' + Array.from({ length: 9000 }, (_, i) => `${i + 1} 0 obj <<`).join(''),
      '%PDF-1.4\n' + Array.from({ length: 9000 }, (_, i) => `${i + 1} 0 obj (`).join(''),
      '%PDF-1.4\n' + Array.from({ length: 5000 }, (_, i) => `${i + 1} 0 obj <<>> stream\n`).join(''),
    ];
    for (const s of cases) {
      const { error } = within(1000, () => readMetadata(Buffer.from(s, 'latin1')));
      assert.ok(error, 'a clear error, not a result');
      assert.match(error.message, /could not find the document catalog|too damaged to read/);
    }
  });

  test('130,000 objects are written in linear time, also in the Quartz layout', () => {
    const objs = [...PAGES];
    let refs = '';
    for (let i = 10; i < 130010; i++) {
      objs.push([i, '1']);
      refs += `${i} 0 R `;
    }
    objs.unshift([1, `<< /Type /Catalog /Pages 2 0 R /X [${refs}] >>`]);
    const f = pdf(objs);
    const { error } = within(4000, () => writeMetadata(f, { syntax: 'quartz' }));
    assert.equal(error, undefined, String(error));
  });

  test('dates followed by long runs of spaces are rejected in linear time', () => {
    const spaces = ' '.repeat(100000);
    within(100, () => {
      assert.equal(parsePdfDate(`D:2020${spaces}x`), null);
      assert.equal(parsePdfDate(`D:2020+${spaces}x`), null);
      assert.equal(parseIsoDate(`2020-01-02T03:04${spaces}x`), null);
    });
    assert.equal(parsePdfDate(" D:20200102030405+01'00' ").tz, '+01:00');
    assert.equal(parseIsoDate(' 2020-01-02T03:04:05 Z ').tz, 'Z');
  });

  test('XMP: deep nesting is a clear error, unclosed comments are linear', () => {
    const deep = `<x:xmpmeta xmlns:x="adobe:ns:meta/">${'<a>'.repeat(100000)}${'</a>'.repeat(100000)}</x:xmpmeta>`;
    assert.throws(() => parseXmp(deep), /nested more than 256 levels deep/);
    within(300, () => parseXmp('<!--'.repeat(50000)));
    within(300, () => parseXmp('<?'.repeat(100000)));
  });
});

// ---------------------------------------------------------------- verify

describe('verify limits', () => {
  test('the search stops with a clear error once the file unpacks to too much', () => {
    const bomb = bombZlib(1 << 20);
    const f = pdf([CATALOG, ...PAGES, [4, streamObj('/Filter /FlateDecode', bomb)], [5, streamObj('/Filter /FlateDecode', bomb)]]);
    const limits = { maxTotal: 1536 * 1024, minTotal: 1536 * 1024 };
    assert.throws(() => checkGone(f, ['hello'], limits), (err) => err instanceof VerifyLimitError && /more than 1.5 MB/.test(err.message));
    assert.deepEqual(checkGone(f, ['hello'], { maxTotal: 4 << 20, minTotal: 4 << 20 }), [{ value: 'hello', found: [] }]);
  });

  test('a real-looking PDF whose images unpack to 50+ times its size is still searched', () => {
    // A flat screenshot (1600x1200 RGB, light background, a few short runs
    // of detail per row) deflates about 54:1. System manuals and icons with
    // such images unpack to 34 to 63 times their size.
    const w = 1600 * 3;
    const h = 1200;
    const img = Buffer.alloc(w * h, 0xf0);
    let seed = 1;
    const rnd = () => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) >> 16;
    for (let y = 0; y < h; y++) {
      for (let k = 0; k < 4; k++) {
        const o = y * w + (rnd() % (w - 16));
        for (let i = 0; i < 16; i++) img[o + i] = rnd() & 255;
      }
    }
    const z = deflateSync(img);
    const f = pdf([CATALOG, ...PAGES, [4, streamObj('/Type /XObject /Subtype /Image /Width 1600 /Height 1200 /BitsPerComponent 8 /ColorSpace /DeviceRGB /Filter /FlateDecode', z)]]);
    assert.ok(img.length / f.length > 40, 'the file unpacks to more than 40 times its size');
    // minTotal: 0 so the per-byte share decides, as it does for files over 4 MB.
    assert.deepEqual(checkGone(f, ['hello'], { minTotal: 0 }), [{ value: 'hello', found: [] }]);
    assert.throws(() => checkGone(f, ['hello'], { minTotal: 0, perByte: 32 }), VerifyLimitError);
  });

  test('a part too big to search whole is searched at its start, and named', () => {
    // A long video: the check must not give up on the whole file because of it.
    let seed = 7;
    const noise = Buffer.from(Array.from({ length: 20000 }, () => 97 + ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) % 26)));
    const body = Buffer.concat([Buffer.from('Jane Head '), noise, Buffer.from(' Jane Tail')]);
    const limits = { maxPart: 4096, headSize: 1024 };
    const f = docx(deflated('ppt/media/media1.mp4', body.toString('latin1')));
    const report = {};
    const r = checkGone(f, ['Jane Head', 'Jane Tail'], limits, report);
    assert.deepEqual(r.map((x) => x.found.length > 0), [true, false]);
    assert.deepEqual(report.partial, ['ppt/media/media1.mp4']);
    const p = pdf([CATALOG, ...PAGES, [4, streamObj('/Filter /FlateDecode', deflateSync(body))]]);
    const pr = {};
    const r2 = checkGone(p, ['Jane Head'], limits, pr);
    assert.equal(r2[0].found.length > 0, true);
    assert.equal(pr.partial.length, 1);
  });

  test('a zip entry is unpacked no further than its declared size', () => {
    const f = docx({ name: 'word/media/a.bin', data: bombRaw(8 << 20), method: 8, size: 100, crc: 0 });
    const entries = within(500, () => zipEntries(f)).value;
    assert.ok(entries.every((e) => e.length <= 1000), 'the bomb entry is skipped as damaged');
  });
});
