// Exact edges of the unpack limits: output of exactly the limit is
// unpacked and one byte more is not; a part of exactly the part limit, and
// parts that fill exactly the total, can be read. The helpers are the ones
// limits.test.js builds its streams and ZIPs with.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { inflate, InflateLimitError } from '../src/inflate.js';
import { readZip, crc32, ZipLimitError } from '../src/zip.js';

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

test('output of exactly the limit is unpacked, one byte more is not', () => {
  // A literal and four 258-byte copies: the last copy outgrows the first
  // 1024-byte buffer and ends exactly on the limit.
  assert.equal(inflate(bombZlib(1033), { max: 1033 }).length, 1033);
  assert.throws(() => inflate(bombZlib(1033), { max: 1032 }), InflateLimitError);
});

test('a part of exactly the part limit, and parts filling exactly the total, are read', () => {
  const f = zip([stored('a', 'x'.repeat(1000)), stored('b', 'y'.repeat(500)), stored('c', 'z')]);
  const z = readZip(f, { maxPart: 1000, maxTotal: 1500, perByte: 0 });
  assert.equal(z.entries[0].read().length, 1000);
  assert.equal(z.entries[1].read().length, 500);
  assert.throws(() => z.entries[2].read(), (err) => err instanceof ZipLimitError && /together/.test(err.message));
});
