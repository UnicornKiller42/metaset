// A hand-built ZIP64 archive: the end record points to a ZIP64 end record,
// and each central record keeps in its ZIP64 extra field only the values it
// set to 0xffffffff, in the order size, compressed size, local offset. The
// Python ZIP64 test writes small entries whose central records carry none.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { deflateRawSync } from 'node:zlib';
import { readZip, crc32 } from '../src/zip.js';

const MAX32 = 0xffffffff;
const u16 = (v) => Buffer.from([v & 255, (v >>> 8) & 255]);
const u32 = (v) => {
  const b = Buffer.alloc(4);
  b.writeUInt32LE(v >>> 0);
  return b;
};
const u64 = (v) => {
  const b = Buffer.alloc(8);
  b.writeBigUInt64LE(BigInt(v));
  return b;
};
const zip64Extra = (...values) => Buffer.concat([u16(1), u16(values.length * 8), ...values.map(u64)]);

function local(name, method, crc, csize, size, extra) {
  const n = Buffer.from(name);
  return Buffer.concat([u32(0x04034b50), u16(45), u16(0), u16(method), u16(0), u16(0x21), u32(crc), u32(csize), u32(size), u16(n.length), u16(extra.length), n, extra]);
}
function central(name, method, crc, csize, size, offset, extra) {
  const n = Buffer.from(name);
  return Buffer.concat([u32(0x02014b50), u16(45), u16(45), u16(0), u16(method), u16(0), u16(0x21), u32(crc), u32(csize), u32(size), u16(n.length), u16(extra.length), u16(0), u16(0), u16(0), u32(0), u32(offset), n, extra]);
}

test('ZIP64 extra fields hold only the values set to 0xffffffff, and the ZIP64 end record is followed', () => {
  // a.txt: only its local offset is in the extra field.
  const a = Buffer.from('first entry');
  const aLocal = Buffer.concat([local('a.txt', 0, crc32(a), a.length, a.length, Buffer.alloc(0)), a]);
  const aCentral = central('a.txt', 0, crc32(a), a.length, a.length, MAX32, zip64Extra(0));
  // b.xml: deflated, so its two sizes differ; both are in the extra field.
  const b = Buffer.from('zip64 '.repeat(50));
  const bData = deflateRawSync(b);
  const bLocal = Buffer.concat([local('b.xml', 8, crc32(b), MAX32, MAX32, zip64Extra(b.length, bData.length)), bData]);
  const bCentral = central('b.xml', 8, crc32(b), MAX32, MAX32, aLocal.length, zip64Extra(b.length, bData.length));

  const cdOffset = aLocal.length + bLocal.length;
  const cd = Buffer.concat([aCentral, bCentral]);
  const eocd64At = cdOffset + cd.length;
  const eocd64 = Buffer.concat([u32(0x06064b50), u64(44), u16(45), u16(45), u32(0), u32(0), u64(2), u64(2), u64(cd.length), u64(cdOffset)]);
  const locator = Buffer.concat([u32(0x07064b50), u32(0), u64(eocd64At), u32(1)]);
  const eocd = Buffer.concat([u32(0x06054b50), u16(0), u16(0), u16(0xffff), u16(0xffff), u32(MAX32), u32(MAX32), u16(0)]);
  const f = new Uint8Array(Buffer.concat([aLocal, bLocal, cd, eocd64, locator, eocd]));

  const { entries } = readZip(f);
  assert.deepEqual(entries.map((e) => e.name), ['a.txt', 'b.xml']);
  assert.deepEqual(
    entries.map((e) => [e.size, e.compressedSize, e.localOffset]),
    [[a.length, a.length, 0], [b.length, bData.length, aLocal.length]],
  );
  assert.deepEqual(entries[0].zip64, { size: false, compressedSize: false, localOffset: true });
  assert.deepEqual(entries[1].zip64, { size: true, compressedSize: true, localOffset: false });
  assert.equal(Buffer.from(entries[0].read()).toString(), 'first entry');
  assert.equal(Buffer.from(entries[1].read()).toString(), 'zip64 '.repeat(50));
});
